#Requires AutoHotkey v2.0
; https://www.reddit.com/r/AutoHotkey/comments/1fvsm2y/force_windows_11_to_open_file_explorer_in_new_tab/
; 版本号：统一在类内 ForceOneExplorerWindow.Version 维护
; 按路径判断是否合并，不再依赖窗口文字（解决中文系统与时序竞争）：
; - 控制面板类别视图整族（::{26EE0668-…} 开头）与"所有控制面板项"：导航前直接排除
; - 已知"导航会弹新窗口"的页：按末尾 CLSID 直接跳过（KnownBadCLSIDs）
; - 已知可合并的页：按末尾 CLSID 直通，跳过弹窗检测与宽限期（KnownGoodCLSIDs）
; - 普通文件系统路径：直接合并，不做弹窗检测与宽限期（避免 1 秒延迟与连开误判）
; - 未知虚拟路径：运行时自动识别（Navigate2 后检测新窗口），记入 BadPaths 本次运行内不再尝试
; - 已验证可合并的虚拟路径记入 GoodPaths，再次合并时跳过检测与宽限期
; 调试：右键托盘图标切"调试模式"，或带 --debug 参数启动；日志写入脚本同目录 1explorer_debug.log
Persistent

ForceOneExplorerWindow()

class ForceOneExplorerWindow {
    static Version := '1.0.0'  ; 修改此处即可同步托盘提示、菜单、日志

    ; ===== 可配置项 =====
    static KnownBadCLSIDs := [
        'F942C606-0914-47AB-BE56-1321B8035096',  ; 管理存储空间
        'D9EF8727-CAC2-4E60-809E-86F80A666C91',  ; BitLocker 驱动器加密
    ]
    static KnownGoodCLSIDs := [
        '7007ACC7-3202-11D1-AAD2-00805FC1270E',  ; 网络和共享中心
    ]
    static PopupCheckMs := 1000   ; 未知虚拟路径导航后等待检测弹窗的时长（ms）
    static GracePeriodMs := 2000  ; 宽限期时长（ms）
    ; ====================

    static IID_IShellBrowser := '{000214E2-0000-0000-C000-000000000046}'

    static __New() {
        this.FirstWindow := 0
        this.hHook := 0
        this.pWinEventHook := CallbackCreate(ObjBindMethod(this, 'WinEventProc'),, 7)
        this.IgnoreWindows := Map()
        this.InFlightWindows := Map()          ; 防止同一 hwnd 重复进入合并流程
        this.BadPaths := this.CreateCIMap()      ; 实测无法在标签页打开的虚拟路径
        this.GoodPaths := this.CreateCIMap()     ; 已确认无弹窗、可合并的虚拟路径
        this.PendingMerges := this.CreateCIMap() ; path -> 原窗口 hwnd（0 表示原窗口已提前关闭）
        this.LastTabItem := 0
        this.LastTabPrevURL := ''
        this.MergeLock := false
        this.shellWindows := ComObject('Shell.Application').Windows
        this.KnownBadRegex := this.BuildCLSIDRegex(this.KnownBadCLSIDs)
        this.KnownGoodRegex := this.BuildCLSIDRegex(this.KnownGoodCLSIDs)

        this.DebugLog := A_ScriptDir '\1explorer_debug.log'
        this.DebugMode := false
        for arg in A_Args {
            if arg = '--debug' || arg = '/debug'
                this.DebugMode := true
        }

        A_IconTip := '1explorer v' this.Version
        A_TrayMenu.Add()
        verItem := '版本 v' this.Version
        A_TrayMenu.Add(verItem, (*) => 0)
        A_TrayMenu.Disable(verItem)
        A_TrayMenu.Add('调试模式', ObjBindMethod(this, 'ToggleDebug'))
        if this.DebugMode
            A_TrayMenu.Check('调试模式')

        OnExit(ObjBindMethod(this, 'Cleanup'))
        this.Log('脚本启动 v' this.Version)
    }

    static Call() {
        this.MergeWindows()
        if !this.hHook {
            this.hHook := DllCall('SetWinEventHook', 'uint', 0x8000, 'uint', 0x8002, 'ptr', 0, 'ptr', this.pWinEventHook
                                , 'uint', 0, 'uint', 0, 'uint', 0x2, 'ptr')
        }
    }

    static Cleanup(*) {
        if this.hHook {
            DllCall('UnhookWinEvent', 'ptr', this.hHook)
            this.hHook := 0
        }
        if this.pWinEventHook {
            CallbackFree(this.pWinEventHook)
            this.pWinEventHook := 0
        }
        ; 退出/重载时恢复仍处于透明隐藏状态的窗口
        try {
            for hwnd in WinGetList('ahk_class CabinetWClass') {
                try {
                    if WinGetTransparent(hwnd) = 0
                        WinSetTransparent('Off', hwnd)
                }
            }
        }
    }

    static CreateCIMap() {
        m := Map()
        m.CaseSense := 'Off'
        return m
    }

    static BuildCLSIDRegex(list) {
        if list.Length = 0
            return ''
        out := ''
        for i, id in list
            out .= (i > 1 ? '|' : '') id
        return 'i)::\{(?:' out ')\}$'
    }

    static GetTabHwnd(w) {
        tabHwnd := 0
        try {
            shellBrowser := ComObjQuery(w, this.IID_IShellBrowser, this.IID_IShellBrowser)
            ComCall(3, shellBrowser, 'ptr*', &tabHwnd)
        }
        return tabHwnd
    }

    static GetPath(hwnd) {
        shellWindows := this.shellWindows
        lastBad := ''
        this.WaitForSameWindowCount()
        activeTab := 0
        try activeTab := ControlGetHwnd('ShellTabWindowClass1', hwnd)
        loop 20 {  ; 等待新窗口的 COM 对象就绪，最多约 2 秒
            if !WinExist(hwnd)
                return ''
            if !activeTab
                try activeTab := ControlGetHwnd('ShellTabWindowClass1', hwnd)
            for w in shellWindows {
                path := ''
                try {
                    if w.hwnd != hwnd
                        continue
                    if activeTab {
                        if this.GetTabHwnd(w) = activeTab
                            path := w.Document.Folder.Self.Path
                    } else {
                        path := w.Document.Folder.Self.Path
                    }
                }
                if this.IsValidPath(path)
                    return path
                if path != ''
                    lastBad := path
            }
            sleep 100
        }
        this.Log('GetPath 超时，取不到有效路径 hwnd=' hwnd '，最后读到：' lastBad)
        return ''
    }

    static IsVirtualPath(path) {
        return SubStr(path, 1, 3) = '::{'
    }

    ; ShellWindows 里可能残留刚关闭窗口的对象，读到的可能是已释放内存里的垃圾串，必须校验后再用
    static IsValidPath(path) {
        if path = ''
            return false
        if path ~= 'i)^::\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}'
            return true
        return FileExist(path) != ''
    }

    static IsKnownGoodPath(path) {
        return this.KnownGoodRegex != '' && path ~= this.KnownGoodRegex
    }

    ; 在导航前排除无法作为标签页打开的页（KnownGood 白名单优先）
    static IsExcludedPath(path) {
        if this.IsKnownGoodPath(path)
            return false
        return path ~= 'i)^::\{26EE0668-A00A-44D7-9371-BEB064C98683\}'
            || path ~= 'i)::\{21EC2020-3AEA-1069-A2DD-08002B30309D\}(?:\\[^\\]*)?$'
            || (this.KnownBadRegex != '' && path ~= this.KnownBadRegex)
    }

    static MergeWindows() {
        windows := WinGetList('ahk_class CabinetWClass')
        if windows.Length = 0
            return

        ; 按窗口分组收集标签页路径，避免多标签窗口含排除项时把其他标签页重复合并
        winInfo := Map()  ; hwnd -> { paths: [], excluded: false }
        for w in this.shellWindows {
            try {
                wh := w.hwnd
                if !winInfo.Has(wh)
                    winInfo[wh] := { paths: [], excluded: false }
                path := ''
                try path := w.Document.Folder.Self.Path
                if !this.IsValidPath(path) || this.IsExcludedPath(path) {
                    winInfo[wh].excluded := true
                    this.Log('启动合并：标记保留窗口 hwnd=' wh ' path=' path)
                } else {
                    winInfo[wh].paths.push(path)
                }
            }
        }

        ; 选择第一个可读且不含排除项的窗口作为 FirstWindow
        this.FirstWindow := 0
        for hwnd in windows {
            if winInfo.Has(hwnd) && !winInfo[hwnd].excluded && winInfo[hwnd].paths.Length > 0 {
                this.FirstWindow := hwnd
                break
            }
        }
        if !this.FirstWindow {
            this.Log('启动：无可用主窗口（全部为独立/不可读窗口）')
            for hwnd in windows
                this.RestoreTransparency(hwnd)
            return
        }

        this.RestoreTransparency(this.FirstWindow)
        this.Log('启动：主窗口 hwnd=' this.FirstWindow)

        pathsToOpen := []
        for hwnd in windows {
            if hwnd = this.FirstWindow
                continue
            if !winInfo.Has(hwnd) || winInfo[hwnd].excluded || winInfo[hwnd].paths.Length = 0 {
                this.RestoreTransparency(hwnd)
                continue
            }
            for p in winInfo[hwnd].paths
                pathsToOpen.push(p)
            PostMessage(0x0112, 0xF060,,, hwnd)  ; WM_SYSCOMMAND, SC_CLOSE
            WinWaitClose(hwnd,, 3)
        }
        for path in pathsToOpen {
            this.Log('启动合并：新标签页打开 ' path)
            this.OpenInNewTab(path)
        }
    }

    static RestoreTransparency(hwnd) {
        try {
            if WinGetTransparent(hwnd) = 0
                WinSetTransparent('Off', hwnd)
        }
    }

    static WinEventProc(hWinEventHook, event, hwnd, idObject, idChild, idEventThread, dwmsEventTime) {
        Critical(-1)
        if !(idObject = 0 && idChild = 0)
            return
        switch event {
            case 0x8000:  ; EVENT_OBJECT_CREATE
                ancestor := DllCall('GetAncestor', 'ptr', hwnd, 'uint', 2, 'ptr')
                try {
                    if !this.IgnoreWindows.Has(ancestor) && WinExist(ancestor) && WinGetClass(ancestor) = 'CabinetWClass' {
                        if ancestor = this.FirstWindow
                            return
                        if WinGetTransparent(ancestor) = '' {
                            WinSetTransparent(0, ancestor)
                            this.Log('CREATE：隐藏新窗口 hwnd=' ancestor)
                        }
                    }
                }
            case 0x8002:  ; EVENT_OBJECT_SHOW
                try {
                    if WinExist(hwnd) && WinGetClass(hwnd) = 'CabinetWClass' {
                        if this.IgnoreWindows.Has(hwnd)
                            return
                        if !WinExist(this.FirstWindow) {
                            this.FirstWindow := hwnd
                            WinSetTransparent('Off', hwnd)
                            this.Log('SHOW：设为主窗口 hwnd=' hwnd)
                            SetTimer(() => this.CheckFirstWindow(hwnd), -1)
                            return
                        }
                        if WinGetTransparent(hwnd) = 0 && !this.InFlightWindows.Has(hwnd) {
                            this.InFlightWindows[hwnd] := 1
                            this.Log('SHOW：进入合并流程 hwnd=' hwnd)
                            SetTimer(() => this.MergeWindow(hwnd), -1)
                        }
                    }
                }
            case 0x8001:  ; EVENT_OBJECT_DESTROY
                if this.IgnoreWindows.Has(hwnd) {
                    this.IgnoreWindows.Delete(hwnd)
                    this.Log('DESTROY：清理忽略列表 hwnd=' hwnd)
                }
                if this.InFlightWindows.Has(hwnd)
                    this.InFlightWindows.Delete(hwnd)
        }
    }

    static MergeWindow(hwnd) {
        timeout := A_TickCount + 15000
        while this.MergeLock {
            sleep 50
            if A_TickCount > timeout {
                this.Log('等合并锁超时，放弃合并并恢复窗口 hwnd=' hwnd)
                this.RestoreWindow(hwnd)
                return
            }
        }
        if !WinExist(hwnd) {
            if this.InFlightWindows.Has(hwnd)
                this.InFlightWindows.Delete(hwnd)
            return
        }
        if hwnd = this.FirstWindow {
            this.RestoreTransparency(hwnd)
            if this.InFlightWindows.Has(hwnd)
                this.InFlightWindows.Delete(hwnd)
            return
        }
        if !WinExist(this.FirstWindow) {
            this.FirstWindow := hwnd
            this.RestoreTransparency(hwnd)
            if this.InFlightWindows.Has(hwnd)
                this.InFlightWindows.Delete(hwnd)
            this.Log('合并前主窗口已关闭，晋升为主窗口 hwnd=' hwnd)
            this.CheckFirstWindow(hwnd)
            return
        }

        this.Log('开始合并 hwnd=' hwnd)
        path := this.GetPath(hwnd)
        if path = '' || this.IsExcludedPath(path) || this.BadPaths.Has(path) {
            reason := path = '' ? '取不到路径' : this.IsExcludedPath(path) ? '排除列表' : 'BadPaths'
            this.Log('跳过合并（' reason '）hwnd=' hwnd ' path=' path)
            this.RestoreWindow(hwnd)
            return
        }

        isVirtual := this.IsVirtualPath(path)
        ; 仅虚拟路径需要检测迟到弹窗（普通文件夹不会弹控制面板新窗口）
        if isVirtual && this.PendingMerges.Has(path) {
            orig := this.PendingMerges[path]
            this.PendingMerges.Delete(path)
            if orig = 0 {
                this.Log('迟到弹窗：已知可合并路径，关闭复制品 hwnd=' hwnd ' path=' path)
                this.CloseWindow(hwnd)
                return
            }
            this.BadPaths[path] := 1
            if this.GoodPaths.Has(path)
                this.GoodPaths.Delete(path)
            this.Log('迟到弹窗：关闭复制品 hwnd=' hwnd '，恢复原窗口 hwnd=' orig '；判定不可合并 path=' path)
            this.CloseWindow(hwnd)
            this.RestoreWindow(orig)
            return
        }

        spawned := 0
        ok := false
        isFast := !isVirtual || this.GoodPaths.Has(path) || this.IsKnownGoodPath(path)
        this.MergeLock := true
        try {
            before := Map()
            for h in WinGetList('ahk_class CabinetWClass')
                before[h] := 1
            ok := this.OpenInNewTab(path)
            if ok && !isFast {
                sleep this.PopupCheckMs
                for h in WinGetList('ahk_class CabinetWClass') {
                    if !before.Has(h) && h != hwnd {
                        spawned := h
                        break
                    }
                }
            }
        } finally {
            this.MergeLock := false
        }

        if ok && !spawned {
            if !isVirtual {
                this.Log('合并成功（普通路径，立即关闭原窗口）hwnd=' hwnd ' path=' path)
                this.CloseWindow(hwnd)
            } else if isFast {
                this.Log('合并成功（已知可合并虚拟路径，立即关闭原窗口）hwnd=' hwnd ' path=' path)
                this.CloseWindow(hwnd)
                this.PendingMerges[path] := 0
                SetTimer(ObjBindMethod(this, 'FinalizeMerge', path), -this.GracePeriodMs)
            } else {
                this.PendingMerges[path] := hwnd
                SetTimer(ObjBindMethod(this, 'FinalizeMerge', path), -this.GracePeriodMs)
                this.Log('合并成功，宽限 ' this.GracePeriodMs 'ms 后关闭原窗口 hwnd=' hwnd ' path=' path)
            }
            try {
                if WinExist(this.FirstWindow) && WinGetMinMax(this.FirstWindow) = -1
                    WinRestore(this.FirstWindow)
            }
        } else {
            if spawned {
                this.BadPaths[path] := 1
                if this.GoodPaths.Has(path)
                    this.GoodPaths.Delete(path)
                this.Log('导航弹出新窗口 hwnd=' spawned '；判定不可合并 path=' path '（可把末尾 CLSID 加入 KnownBadCLSIDs）')
                this.CloseWindow(spawned)
                this.UndoTab()
            } else {
                this.Log('OpenInNewTab 失败 path=' path)
            }
            this.RestoreWindow(hwnd)
        }
    }

    static CloseWindow(hwnd) {
        if this.InFlightWindows.Has(hwnd)
            this.InFlightWindows.Delete(hwnd)
        if WinExist(hwnd)
            try WinClose(hwnd)
    }

    static RestoreWindow(hwnd) {
        if this.InFlightWindows.Has(hwnd)
            this.InFlightWindows.Delete(hwnd)
        this.IgnoreWindows.Set(hwnd, 1)
        this.Log('恢复窗口显示并忽略 hwnd=' hwnd)
        this.RestoreTransparency(hwnd)
    }

    static UndoTab() {
        item := this.LastTabItem
        url := this.LastTabPrevURL
        this.LastTabItem := 0
        this.LastTabPrevURL := ''
        if !IsObject(item) || url = ''
            return
        try {
            item.Navigate2(url)
            this.Log('已撤销标签页导航，回到 ' url)
        } catch {
            this.Log('撤销标签页导航失败（多余标签页需手动关闭）')
        }
    }

    static FinalizeMerge(path) {
        if !this.PendingMerges.Has(path)
            return
        hwnd := this.PendingMerges[path]
        this.PendingMerges.Delete(path)
        this.GoodPaths[path] := 1
        if hwnd {
            this.Log('宽限期无弹窗，关闭原窗口 hwnd=' hwnd ' path=' path)
            this.CloseWindow(hwnd)
        } else {
            this.Log('宽限期无弹窗（原窗口已提前关闭）path=' path)
        }
    }

    static CheckFirstWindow(hwnd) {
        if hwnd != this.FirstWindow || !WinExist(hwnd)
            return
        path := this.GetPath(hwnd)
        if path = '' || this.IsExcludedPath(path) || this.BadPaths.Has(path) {
            this.IgnoreWindows.Set(hwnd, 1)
            this.Log('主窗口不可合并，降级为独立窗口 hwnd=' hwnd ' path=' path)
            if hwnd = this.FirstWindow
                this.FirstWindow := 0
        }
    }

    static ToggleDebug(*) {
        if this.DebugMode {
            this.Log('=== 调试模式关闭 ===')
            this.DebugMode := false
            A_TrayMenu.Uncheck('调试模式')
        } else {
            this.DebugMode := true
            A_TrayMenu.Check('调试模式')
            this.Log('=== 调试模式开启 ===')
            TrayTip('日志写入 ' this.DebugLog, '1explorer v' this.Version ' 调试模式已开启')
        }
    }

    static Log(msg) {
        if !this.DebugMode
            return
        line := FormatTime(, 'HH:mm:ss') '.' Format('{:03}', A_MSec) ' ' msg
        OutputDebug('1explorer ' line)
        try FileAppend(line '`n', this.DebugLog, 'UTF-8')
    }

    static WaitForSameWindowCount() {
        shellWindows := this.shellWindows
        windowCount := 0
        for hwnd in WinGetList('ahk_class CabinetWClass') {
            if this.IgnoreWindows.Has(hwnd)
                continue
            try {
                for classNN in WinGetControls(hwnd) {
                    if SubStr(classNN, 1, 19) = 'ShellTabWindowClass'
                        windowCount++
                }
            }
        }
        timeout := A_TickCount + 3000
        expected := -1
        while windowCount != expected {
            expected := 0
            for w in shellWindows {
                try {
                    wh := w.hwnd
                    if !this.IgnoreWindows.Has(wh) && WinExist(wh) && WinGetClass(wh) = 'CabinetWClass'
                        expected++
                }
            }
            if windowCount = expected
                break
            sleep 50
            if A_TickCount > timeout {
                this.Log('WaitForSameWindowCount 超时：标签数=' windowCount ' shell窗口数=' expected)
                break
            }
        }
    }

    static OpenInNewTab(path) {
        shellWindows := this.shellWindows
        PIDL := 0
        if !FileExist(path) {
            parsePath := path
            if parsePath ~= 'i)^::{[0-9A-F-]+}$'
                parsePath := 'shell:' parsePath
            if DllCall('shell32\SHParseDisplayName', 'wstr', parsePath, 'ptr', 0, 'ptr*', &PIDL, 'uint', 0, 'ptr', 0) != 0 || PIDL = 0 {
                this.Log('SHParseDisplayName 解析失败 path=' path)
                return false
            }
        }

        try {
            if !WinExist(this.FirstWindow)
                return false
            this.WaitForSameWindowCount()
            this.LastTabItem := 0
            this.LastTabPrevURL := ''
            hwnd := this.FirstWindow

            ; 快照主窗口现有标签页，避免用 Item(Count) 在并发开关窗口时抓错对象
            existingTabs := Map()
            for w in shellWindows {
                try {
                    if w.hwnd = hwnd {
                        th := this.GetTabHwnd(w)
                        if th
                            existingTabs[th] := 1
                    }
                }
            }
            prevCount := shellWindows.Count

            try {
                SendMessage(0x0111, 0xA21B, 0, 'ShellTabWindowClass1', hwnd)
            } catch {
                this.Log('发送新建标签页消息失败 hwnd=' hwnd)
                return false
            }

            ; 等待新标签页出现在 shellWindows 中
            Item := 0
            timeout := A_TickCount + 3000
            while !IsObject(Item) {
                for w in shellWindows {
                    try {
                        if w.hwnd != hwnd
                            continue
                        th := this.GetTabHwnd(w)
                        if th && !existingTabs.Has(th) {
                            Item := w
                            break
                        }
                    }
                }
                if !IsObject(Item) && shellWindows.Count > prevCount {
                    try {
                        candidate := shellWindows.Item(shellWindows.Count - 1)
                        if candidate.hwnd = hwnd && !existingTabs.Has(this.GetTabHwnd(candidate))
                            Item := candidate
                    }
                }
                if IsObject(Item)
                    break
                if A_TickCount > timeout {
                    this.Log('新建标签页超时 path=' path)
                    return false
                }
                sleep 50
            }

            this.LastTabItem := Item
            try this.LastTabPrevURL := Item.LocationURL

            success := true
            try {
                if PIDL {
                    byteCount := DllCall('shell32\ILGetSize', 'ptr', PIDL, 'uint')
                    SAFEARRAY := Buffer(16 + 2 * A_PtrSize, 0)
                    NumPut 'ushort', 1, SAFEARRAY, 0               ; cDims
                    NumPut 'uint', 1, SAFEARRAY, 4                 ; cbElements
                    NumPut 'ptr', PIDL, SAFEARRAY, 8 + A_PtrSize   ; pvData
                    NumPut 'uint', byteCount, SAFEARRAY, 8 + 2 * A_PtrSize
                    Item.Navigate2(ComValue(0x2011, SAFEARRAY.ptr))
                } else {
                    Item.Navigate2(path)
                }
            } catch {
                this.Log('Navigate2 失败 path=' path)
                success := false
            }
        } finally {
            if PIDL
                DllCall('ole32\CoTaskMemFree', 'ptr', PIDL)
        }

        ; 某些页（如"管理存储空间"）导航后 Item 会失效，访问 Busy 会抛 E_FAIL，忽略即可
        try {
            deadline := A_TickCount + 5000
            while Item.Busy {
                sleep 50
                if A_TickCount > deadline
                    break
            }
        }
        return success
    }
}