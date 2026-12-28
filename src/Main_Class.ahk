Class Main_Class extends ThumbWindow {
    Static  WM_DESTROY := 0x02,
            WM_SIZE := 0x05,
            WM_NCCALCSIZE := 0x83,
            WM_NCHITTEST := 0x84,
            WM_NCLBUTTONDOWN := 0xA1,
            WM_SYSKEYDOWN := 0x104,
            WM_SYSKEYUP := 0x105,
            WM_MOUSEMOVE := 0x200,
            WM_LBUTTONDOWN := 0x201,
            WM_LBUTTONUP := 0x0202,
            WM_RBUTTONDOWN := 0x0204,
            WM_RBUTTONUP := 0x0205,
            WM_KEYDOWN := 0x0100,
            WM_MOVE := 0x03,
            WM_MOUSELEAVE := 0x02A2

    ;! This key is for the internal Hotkey to bring the Window in forgeround 
    ;! it is possible this key needs to be changed if Windows updates and changes the unused virtual keys 
    static virtualKey := "vk0xE8"
    activationHotkeysSuspended := false
    QuickGroupEnabled := false
    groupPositions := Map()
    pendingEVEActivation := 0
    unfocusedBorderSince := -1
    shortcutMatchCache := Map()

    LISTENERS := [
        Main_Class.WM_LBUTTONDOWN,
        Main_Class.WM_RBUTTONDOWN
        ;Main_Class.WM_SIZE,
        ;Main_Class.WM_MOVE
    ]


    EVEExe := "ahk_Exe exefile.exe"
    
    ; Values for WM_NCHITTEST
    ; Size from the invisible edge for resizing    
    border_size := 4
    HT_VALUES := [[13, 12, 14], [10, 1, 11], [16, 15, 17]]

    ;### Predifining Arrays and Maps #########
    EventHooks := Map() 
    ThumbWindows := {}
    systemColors := SystemColorManager()
    ThumbHwnd_EvEHwnd := Map()
    previewQueue := PreviewStartupQueue()
    livePreviewsPaused := false
    previewGeneration := 0
    previewDwmCalls := 0
    releasingLivePreviews := false
    livePreviewPauseReason := ""
    _debugToolTipText := ""
    debugToolTipText {
        get => This._debugToolTipText
        set {
            previous := This._debugToolTipText
            This._debugToolTipText := value
            if value != "" {
                addition := SubStr(value, 1, StrLen(previous)) = previous ? SubStr(value, StrLen(previous) + 1) : value
                if RegExMatch(addition, "i)^(?:Error\b|\w+: Error\b)")
                    ProgramLog.Error(Error(addition), "Program event")
                else
                    ProgramLog.Add(addition)
            }
        }
    }

    __New() { 

        ; Advertise startup before reading configuration so an offline editor
        ; hands its draft to this runtime instead of becoming a competing writer.
        This.settingsBridge := SettingsBridge(This)
        phase := ProgramLog.Start()
        This._JSON := Load_JSON(This)
        ProgramLog.Finish("configuration.load", phase)
        Localization.Initialize(This._JSON.Get("InterfaceLanguage", "en"))
        This.default_JSON := JSON.Load(default_JSON)
        This.runningProfile := This.LastUsedProfile
        phase := ProgramLog.Start()
        EventAudioOutput.WarmUp()
        ProgramLog.Finish("audio.warmup", phase)
        phase := ProgramLog.Start()
       
        This.ProfileOverride()
        if This._JSON.Get("CollectStatistics", false)
            This.usageStatistics := UsageStatistics(This, , true)
        This.TrayMenu()
        This.MinimizeDelay := This.Minimizeclients_Delay    
        
        ;Hotkey to trigger by the script to get permissions t bring a Window in foreground
        ;Register all posible modifire combinations 
        prefixArr := ["","^","!", "#", "+", "+^", "+#", "+!", "^#", "^!","#!", "^+!", "^+#", "^#!", "+!#","^+#!"]
        for index, prefix in prefixArr
            Hotkey(  prefix . Main_Class.virtualKey, ObjBindMethod(This, "ActivateForgroundWindow"), "S0 P1")

        This.Save_Settings_Delay_Timer := ObjBindMethod(This, "SaveDeferredSettings")

        This.RegisterPauseHotkeys()

        ; Register Hotkey for Hide Thumbnails if the user has is Set
        if (This.HideThumbnailsHotkey != "") {
            HotIf (*) => !HotkeyCapture.Active && This.anyWinExists()
            if !This.SwitchLangOnErr {
                try
                    Hotkey This.HideThumbnailsHotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "HideThumbnailsHotkey"), "S0"
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Hide Thumbnails - Hotkey" )
            }
            else
                This.RegisterHotkeyWithLanguageRetry(This.HideThumbnailsHotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "HideThumbnailsHotkey"), "S0", "Hide thumbnails")
        }

        ; Register Hotkey for Click Through if the user has is Set
        if (This.ClickThroughHotkey != "") {
            HotIf (*) => !HotkeyCapture.Active && This.anyWinExists()
            if !This.SwitchLangOnErr {
                try
                    Hotkey This.ClickThroughHotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "ClickThroughHotkey"), "S0"
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Click Through Thumbnails - Hotkey" )
            }
            else
                This.RegisterHotkeyWithLanguageRetry(This.ClickThroughHotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "ClickThroughHotkey"), "S0", "Click through thumbnails")
        }

        ; Register Hotkey for Login Screen Cycle Hotkey if user set
        if (This.SwitchToPreviousWindow_Hotkey != "") {
            if This.Global_Hotkeys
                HotIf (*) => !This.activationHotkeysSuspended && !HotkeyCapture.Active && !This.SettingsEditingActive() && WinExist(This.EVEExe)
            else
                HotIf (*) => !This.activationHotkeysSuspended && !HotkeyCapture.Active && !This.SettingsEditingActive() && WinActive(This.EVEExe)
            
            try This.RegisterEVESwitchHotkey(This.SwitchToPreviousWindow_Hotkey, ObjBindMethod(This, "SwitchToPrevWin"), "Previous window")
            catch ValueError as e
                MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Switch to Previous Window - Hotkey")
        }

        ; Register Hotkey for Login Screen Cycle Hotkey if user set
        if (This.CycleEveryLoggedIn_Hotkey != "") {
            if This.Global_Hotkeys
                HotIf (*) => !This.activationHotkeysSuspended && !HotkeyCapture.Active && !This.SettingsEditingActive() && WinExist(This.EVEExe)
            else
                HotIf (*) => !This.activationHotkeysSuspended && !HotkeyCapture.Active && !This.SettingsEditingActive() && WinActive(This.EVEExe)
            
            try This.RegisterEVESwitchHotkey(This.CycleEveryLoggedIn_Hotkey, ObjBindMethod(This, "CycleEveryLoggedInWin"), "Cycle logged in windows")
            catch ValueError as e
                MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Cycle Every Logged in Window - Hotkey")
        }

        ; Register Hotkey for Login Screen Cycle Hotkey if user set
        if (This.Login_Screen_Cycle_Hotkey != "") {
            if This.Global_Hotkeys
                HotIf (*) => !This.activationHotkeysSuspended && !HotkeyCapture.Active && !This.SettingsEditingActive() && WinExist(This.EVEExe)
            else
                HotIf (*) => !This.activationHotkeysSuspended && !HotkeyCapture.Active && !This.SettingsEditingActive() && WinActive(This.EVEExe)
            
            try This.RegisterEVESwitchHotkey(This.Login_Screen_Cycle_Hotkey, ObjBindMethod(This, "Cycle_Login_Windows"), "Cycle login screens")
            catch ValueError as e
                MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Cycle Login Screens - Hotkey")
        }

        ; Register Hotkey for Close Active EVE Window Hotkey if user set
        if (This.Close_Active_EVE_Win_Hotkey != "") {
            HotIf (*) => !HotkeyCapture.Active && !This.SettingsEditingActive() && WinExist(This.EVEExe)
            if !This.SwitchLangOnErr {
                try
                    Hotkey(This.Close_Active_EVE_Win_Hotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "Close_Active_EVE_Win_Hotkey"),"P1" )
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Close Active EVE Window - Hotkey")
            }
            else
                This.RegisterHotkeyWithLanguageRetry(This.Close_Active_EVE_Win_Hotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "Close_Active_EVE_Win_Hotkey"), "P1", "Close active EVE window")
        }

        ; Register Hotkey for Close All EVE Windows Hotkey if user set
        if (This.Close_All_EVE_Win_Hotkey != "") {
            HotIf (*) => !HotkeyCapture.Active && !This.SettingsEditingActive() && WinExist(This.EVEExe)
            if !This.SwitchLangOnErr {
                try
                    Hotkey(This.Close_All_EVE_Win_Hotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "Close_All_EVE_Win_Hotkey"),"P1" )
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Close All EVE Windows - Hotkey")
            }
            else
                This.RegisterHotkeyWithLanguageRetry(This.Close_All_EVE_Win_Hotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "Close_All_EVE_Win_Hotkey"), "P1", "Close all EVE windows")
        }

        ; Register Hotkey for Reload EVE-X-Preview Hotkey if user set
        if (This.Reload_Program_Hotkey != "") {
            HotIf (*) => !HotkeyCapture.Active && This.anyWinExists()
            if !This.SwitchLangOnErr {
                try
                    Hotkey This.Reload_Program_Hotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "Reload_Program_Hotkey"), "S0"
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Reload EVE-X-Preview - Hotkey")
            }
            else
                This.RegisterHotkeyWithLanguageRetry(This.Reload_Program_Hotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "Reload_Program_Hotkey"), "S0", "Reload program")
        }

        HotIf (*) => !HotkeyCapture.Active && !This.SettingsEditingActive() ; Available without EVE, outside settings editors.
        if (This.ToggleLivePreviewsHotkey != "") {
            if !This.SwitchLangOnErr {
                try
                    Hotkey This.ToggleLivePreviewsHotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "ToggleLivePreviewsHotkey"), "S0"
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Pause/Resume Live Previews - Hotkey")
            }
            else
                This.RegisterHotkeyWithLanguageRetry(This.ToggleLivePreviewsHotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "ToggleLivePreviewsHotkey"), "S0", "Toggle live previews")
        }
        if (This.Exit_Program_Hotkey != "") {
            if !This.SwitchLangOnErr {
                try
                    Hotkey This.Exit_Program_Hotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "Exit_Program_Hotkey"), "S0"
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in: Hotkeys Settings -> Exit EVE-X-Preview - Hotkey")
            }
            else
                This.RegisterHotkeyWithLanguageRetry(This.Exit_Program_Hotkey, ObjBindMethod(HotkeyFeedback, "Run", This, "Exit_Program_Hotkey"), "S0", "Exit program")
        }

        This.RegisterProfileHotkeys()

        ; ##############################
        ; Global vars and funcs/timers registration

        This.cycleTick := 0
        This.WinActivationHistory := []

        ; Profiling
        This.ProfActive := false
        ProfEnabled := false
        if ProfEnabled
            This.StartProfiling()

        ; Map of Disabled and Quickgroup chars
        This.DisabledChars := Map()
        This.QuickGroupChars := Map()
        This.QuickGroupOrder := []

        ; Inited monitoring check
        This.monitoringInitialized := 0

        ; Initiate the variable to store the last active thumbnail hwnd
        This.LastActiveThumbHwnd := 0

        ; Resets the position of Shifting thubmnails
        This.allLoginClosed := false

        ; Skips collision check and thumb move if thumb "touch" screen edge
        This.skipShiftThumbs := false

        ; List for NonEVE Apps to manage thumbnails
        This.CreateNonEVEAppsList()
        This.allTrackedApps := Map("exefile.exe", true)
        for NonEVEapp in This.NonEVEAppsList {
            This.allTrackedApps[NonEVEapp["exe"]] := true
        }

        ; Debug tooltip method
        This.debugToolTipMethod := ObjBindMethod(This, "debugToolTip")
        This.debugToolTipText := ""
        This.debugToolTipDelay := -1000

        ; The Timer property for Asycn Minimizing.
        this.timer := ObjBindMethod(this, "EVEMinimize")
        
        ;margins for DwmExtendFrameIntoClientArea. higher values extends the shadow
        This.margins := Buffer(16, 0)
        NumPut("Int", 0, This.margins)
        
        ; Build Interaction Map for OnMessage listener
        This.BuildThumbnailsInteractionsMap()

        ;Register all messages wich are inside LISTENERS
        for i, message in this.LISTENERS
            OnMessage(message, ObjBindMethod(This, "_OnMessage"))

        ;Property for the delay to hide Thumbnails if not client is in foreground and user has set Hide on lost Focus
        This.CheckforActiveWindow := ObjBindMethod(This, "HideOnLostFocusTimer")

        ;The Main Timer who checks for new EVE Windows or closes Windows 
        This.previewQueue := PreviewStartupQueue(A_TickCount, This.SlowThumbnailCreation)
        OnMessage(0x031E, ObjBindMethod(This, "OnDwmCompositionChanged"))
        ProgramLog.Add("Monitoring started; profile=" This.LastUsedProfile "; EVE windows=" WinGetList(This.EVEExe).Length "; slow thumbnail creation=" This.SlowThumbnailCreation)
        SetTimer(ObjBindMethod(This, "HandleMainTimer"), This.ThumbnailPollingInterval)
        This.StartForegroundThumbnailRefresh()
        This.CharacterListWindow := CharacterList(This)
        OnExit(ObjBindMethod(This, "CloseLivePreviews"))
        
        ;Timer property to remove Thumbnails for closed EVE windows 
        This.DestroyThumbnails := ObjBindMethod(This, "EvEWindowDestroy")
        This.DestroyThumbnailsToggle := 1
        
        ;Register the Hotkeys for cycle groups
        This.Register_Hotkey_Groups()
        if This.CycleEveryLoggedIn_Hotkey != "" {
            This.HotkGroups.Push("")
            This.HotkGroupsInds.Push(0)
        }
        This.RegisterNonEVEGroups()
        This.BorderActive := 0

        ProgramLog.Finish("startup.registration", phase)
        phase := ProgramLog.Start()
        ; Trigger logs monitoring
        This.gameLogsMonitoring()
        This.startSystemTracking()
        ProgramLog.Finish("monitoring.init", phase)

        This.ShowPostUpdateChangelog()
        if This._JSON.Has("HotkeyFeedbackOnStartup") {
            feedback := This._JSON["HotkeyFeedbackOnStartup"]
            This._JSON.Delete("HotkeyFeedbackOnStartup")
            SetTimer(This.Save_Settings_Delay_Timer, -200)
            SetTimer((*) => This.HotkeyFeedback(feedback), -300)
        }
        if SettingsBackup.TakeFirstRunNotice(This._JSON) {
            SetTimer(This.Save_Settings_Delay_Timer, -200)
            SetTimer((*) => SettingsBackup.ShowGuidance(A_ScriptDir), -700)
        }
        This.RestoreSettingsAfterApply()
        This.settingsBridge.ready := true
        SetTimer(ObjBindMethod(This, "SuggestSettingsDownload"), -1000)
        return This
    }

    SuggestSettingsDownload(*) {
        if !SettingsDownload.ShouldSuggest(This._JSON, A_ScriptDir "\EVE-X-Preview-Settings.exe")
            return
        This._JSON["SettingsDownloadSuggested"] := 1
        This.SaveJsonToFile()
        if MsgBox("The new settings editor is available as an optional download. Download it into this application folder and open it now? You can also download it later from About.", "New settings editor", "YesNo Icon?") != "Yes"
            return
        This.settingsDownloadCheck := UpdateChecker()
        This.settingsDownloadCheck.Start()
        poll := (*) => CheckReady()
        SetTimer(poll, 200)
        CheckReady() {
            if This.settingsDownloadCheck.busy
                return
            SetTimer(poll, 0)
            This.settingsDownloader := SettingsDownload(This)
            try This.settingsDownloader.Start(This.settingsDownloadCheck.settingsUrl, This.settingsDownloadCheck.settingsTag)
            catch as err
                MsgBox(err.Message " Download can be retried from About.", "Settings download", "Icon!")
        }
    }

    RestoreSettingsAfterApply() {
        state := SettingsWorkbench.TakeResume()
        if !IsObject(state)
            return
        this.settingsWorkbench := SettingsWorkbench(this, false)
        this.S_Gui := this.settingsWorkbench.S_Gui
        this.settingsWorkbench.RestoreSession(state)
        this.settingsWorkbench.StartUpdateCheck(false)
    }

    ShowPostUpdateChangelog() {
        if !This.First_Start_After_Update
            return
        This.First_Start_After_Update := 0
        SetTimer(This.Save_Settings_Delay_Timer, -200)
        ; Initialization and monitoring finish before opening the modeless notice.
        SetTimer((*) => ChangelogWindow.Show(true), -1)
        ; Give the updater time to exit without delaying startup or the UI.
        SetTimer(ObjBindMethod(This, "CleanupUpdater"), -3000)
    }

    CleanupUpdater(*) {
        ; Keep the adjacent recovery updater for future updates and offline repair.
        for path in [A_Temp "\EVE-X-Preview-Updater.exe"] {
            try {
                if FileExist(path)
                    FileDelete(path)
            } catch as err {
                ProgramLog.Add("Updater cleanup skipped; path=" path "; " err.Message, "WARN")
            }
        }
    }

    RegisterPauseHotkeys() {
        This.pauseHotkeyCondition := (*) => !HotkeyCapture.Active
        HotIf(This.pauseHotkeyCondition)
        try {
            for name, method in Map("Suspend_Hotkeys_Hotkey", "Suspend_Hotkeys", "Suspend_All_Hotkeys_Hotkey", "Suspend_All_Hotkeys") {
                key := This.%name%
                if key = ""
                    continue
                options := name = "Suspend_All_Hotkeys_Hotkey" ? "S1" : "S0"
                try {
                    if This.SwitchLangOnErr
                        This.RegisterHotkeyWithLanguageRetry(key, ObjBindMethod(HotkeyFeedback, "Run", This, name), options, HotkeyBindings.Settings[name])
                    else
                        Hotkey(key, ObjBindMethod(HotkeyFeedback, "Run", This, name), options)
                } catch ValueError as err
                    MsgBox(err.Message ": " key " — " HotkeyBindings.Settings[name])
            }
        } finally HotIf()
    }

    RegisterProfileHotkeys() {
        ; All profiles remain reachable, even without an EVE window. Avoid firing while editing settings.
        This.profileHotkeyCondition := (*) => !HotkeyCapture.Active && !This.SettingsEditingActive()
        HotIf(This.profileHotkeyCondition)
        This.profileHotkeys := Map()
        try {
            for profileName, profile in This.Profiles {
                keyName := Trim(profile.Get("ActivationHotkey", ""), "`r`n `t")
                if keyName = ""
                    continue
                ; Ask AHK so equivalent spellings (e.g. ^!F1 and !^f1) cannot replace a callback.
                exists := false
                try {
                    Hotkey(keyName, "On")
                    exists := true
                } catch TargetError {
                    ; No hotkey with this key combination and condition has been registered.
                } catch ValueError {
                    ; Let the registration below handle invalid names and keyboard-layout retry.
                }
                if exists {
                    ProgramLog.Add("Duplicate profile hotkey skipped; profile=" profileName "; key=" keyName)
                    continue
                }
                callback := ObjBindMethod(This, "ActivateProfileFromHotkey", profileName)
                if This.TryRegisterProfileHotkey(keyName, callback, profileName)
                    This.profileHotkeys[keyName] := profileName
            }
        } finally {
            HotIf()
        }
    }

    TryRegisterProfileHotkey(keyName, callback, profileName) {
        try {
            if This.SwitchLangOnErr
                return This.RegisterHotkeyWithLanguageRetry(keyName, callback, "P1", "Activate profile " profileName)
            Hotkey(keyName, callback, "P1")
            return true
        } catch Error as err {
            ProgramLog.Error(err, "Profile hotkey registration; profile=" profileName "; key=" keyName)
            return false
        }
    }

    SettingsOwnsWindow(hwnd) {
        if !hwnd
            return false
        try {
            if This.HasOwnProp("settingsBridge") && This.settingsBridge.HasExternal && WinGetPID(hwnd) = This.settingsBridge.ExternalPid
                return true
            if This.HasOwnProp("settingsWorkbench") && !This.settingsWorkbench.closed
                return DllCall("GetAncestor", "Ptr", hwnd, "UInt", 3, "Ptr") = This.settingsWorkbench.S_Gui.Hwnd
            if This.HasOwnProp("S_Gui")
                return DllCall("GetAncestor", "Ptr", hwnd, "UInt", 3, "Ptr") = This.S_Gui.Hwnd
        }
        return false
    }

    SettingsEditingActive() => This.SettingsOwnsWindow(DllCall("GetForegroundWindow", "Ptr")) || !!WinActive("EVE-X-Preview - Settings")

    ActivateProfileFromHotkey(profileName, *) {
        ; Holding a shortcut through reload must not repeatedly restart the active profile.
        if profileName = This.runningProfile {
            This.HotkeyFeedback(T("Profile already active: {1}", profileName))
            return false
        }
        if !This.ActivateProfile(profileName, "Hotkey") {
            This.HotkeyFeedback(T("Profile activation needs attention in Settings: {1}", profileName))
            return false
        }
        return true
    }

    HotkeyFeedback(message) => HotkeyFeedback.Show(message)

    RegisterEVESwitchHotkey(keyName, callback, context) {
        return This.RegisterWindowHotkey(keyName, ObjBindMethod(This, "DispatchEVESwitchHotkey", callback), context)
    }
    DispatchEVESwitchHotkey(callback, keyName) {
        if This.activationHotkeysSuspended
            return
        if This.QuickGroupShortcutAvailable(keyName)
            return This.CycleQuickGroup()
        return callback.Call(keyName)
    }

    RegisterWindowHotkey(keyName, callback, context) {
        keyName := HotkeyBindings.ForWindowSwitch(keyName, This.AutoWildcardWindowHotkeys)
        if This.SwitchLangOnErr
            return This.RegisterHotkeyWithLanguageRetry(keyName, callback, "P1 S0", context)
        Hotkey(keyName, callback, "P1 S0")
        return true
    }

    RegisterHotkeyWithLanguageRetry(keyName, callback, options, context) {
        try {
            Hotkey(keyName, callback, options)
            return true
        } catch ValueError as firstError {
            if firstError.Message != "Invalid key name."
                throw firstError
            if This.TrySwitchKeyboardToEnglish() {
                try {
                    Hotkey(keyName, callback, options)
                    return true
                } catch ValueError as retryError {
                    firstError := retryError
                }
            }
            ProgramLog.Error(firstError, "Hotkey registration: " context "; profile=" This.LastUsedProfile "; key=" keyName)
            return false
        }
    }

    TrySwitchKeyboardToEnglish() {
        hkl := DllCall("LoadKeyboardLayoutW", "Str", "00000409", "UInt", 1, "Ptr")
        if !hkl
            return false
        hwnd := WinActive("A")
        if hwnd {
            try PostMessage(0x50, 0, hkl, , hwnd) ; WM_INPUTLANGCHANGEREQUEST
        }
        Sleep(50)
        return true
    }


    ; Profiling for optimization testing
    StartProfiling(minutes := 1) {
        This.TickCount := 0
        This.TotalTime := 0
        This.MaxTime := 0

        This.ProfStart := A_TickCount
        This.ProfActive := true

        SetTimer(ObjBindMethod(This, "StopProfiling"), -(minutes * 60000))
    }

    
    StopProfiling() {
        This.ProfActive := false

        elapsedS := (A_TickCount - This.ProfStart) / 1000
        avg := This.TotalTime / This.TickCount
        rate := This.TickCount / This.TotalTime

        MsgBox(
            "Profiling results:`n`n"
            "Duration: " Round(elapsedS, 1) " s`n"
            "Total Time: " This.TotalTime " ms`n"
            "Ticks: " This.TickCount "`n"
            "Rate: " Round(rate, 2) "/ms`n"
            "Avg time: " Round(avg, 2) " ms`n"
            "Max spike: " This.MaxTime " ms"
        )
    }


    StartForegroundThumbnailRefresh() {
        if !This.HasOwnProp("foregroundRefreshTimer")
            This.foregroundRefreshTimer := ObjBindMethod(This, "RefreshForegroundThumbnail")
        ; Match switching priority so held P1 callbacks cannot starve this small
        ; refresh. Keep window discovery and other main-timer work at priority 0.
        SetTimer(This.foregroundRefreshTimer, This.ThumbnailPollingInterval, 1)
    }

    RefreshForegroundThumbnail() {
        if (This.HasOwnProp("foregroundRefreshBusy") && This.foregroundRefreshBusy)
            || This.livePreviewsPaused || This.releasingLivePreviews || This.previewDwmCalls
            || This.HideThumbnails
            return
        This.foregroundRefreshBusy := true
        try {
            hwnd := This._GetForegroundHwnd()
            if !hwnd || !This.ThumbWindows.HasOwnProp(hwnd)
                return
            thumb := This.ThumbWindows.%hwnd%
            if !thumb.Has("Window") || !thumb.Has("Thumbnail") || !thumb.Has("Border")
                return
            if !thumb["Thumbnail"].THUMB_ID
                return
            if This.HideThumbForActiveWin {
                previous := This.HasOwnProp("foregroundHiddenThumb") ? This.foregroundHiddenThumb : 0
                if previous = hwnd
                    return
                if previous && This.ThumbWindows.HasOwnProp(previous) {
                    This.ShowThumb(previous, "Show")
                    This.UpdateThumb_AfterActivation(, previous)
                }
                This.ShowThumb(hwnd, "Hide")
                This.foregroundHiddenThumb := hwnd
                return
            }
            if hwnd = This.BorderActive
                return
            This.ShowActiveBorder(hwnd)
            This.UpdateThumb_AfterActivation(, hwnd)
            This.BorderActive := hwnd
        } catch as err {
            ProgramLog.Error(err, "Foreground thumbnail refresh")
        } finally This.foregroundRefreshBusy := false
    }

    HandleMainTimer() {
        if This.HasOwnProp("previewTimerBusy") && This.previewTimerBusy
            return
        This.previewTimerBusy := true
        started := A_TickCount
        sample := ProgramLog.Start()
        try This.PollMainWindows()
        finally {
            ProgramLog.Finish("windows.poll", sample)
            This.previewTimerBusy := false
            ProgramLog.SlowOperation("Window polling", started)
        }
    }

    PollMainWindows() {
        ; Reconcile painted highlights even when activation/event code reset the
        ; polling cache, and before any window-discovery work can fail or defer.
        This.UpdateThumbnailFocusLoss(This._GetForegroundHwnd())
        ; if This.ProfActive ; Profiling
        static __t1 := 0
        __t0 := A_TickCount
        if __t0 - __t1 > 1000 { ; Check every second to avoid lag and not check for new windows on every tick
            This.UpdateActiveNonEVEApps()
            __t1 := __t0
        }

        static HideShowToggle := 0, LastActiveHWND := 0, WinList := [], activeExe := ""

        try
            WinList := WinGetList(This.EVEExe)
        Catch 
            return

        WinList.Push(This.ActiveNonEVEApps*)
        ; A client can exit while its preview is queued for recreation or paused.
        for hwnd in This.creationTimes
            if !DllCall("IsWindow", "Ptr", hwnd)
                This.creationTimes.Delete(hwnd)
        for entries in [This.QuickGroupChars.Clone(), This.DisabledChars.Clone()]
            for hwnd in entries
                if !DllCall("IsWindow", "Ptr", hwnd)
                    This.ForgetWindowGroups(hwnd)
        ; If any EVE Window exist
        if WinList.Length {
            try { ; Another++ attempt to fix error on thumbnail destruction
                ;Check if a window exist without Thumbnail and if the user is in Character selection screen or not
                for index, hwnd in WinList {
                    WinList.%hwnd% := { Title: WinGetTitle(hwnd) }

                    if !This.ThumbWindows.HasProp(hwnd) {
                        This.QueuePreview(hwnd, WinList.%hwnd%.title)
                    }
                    else { ; This change improved performance by ~15-17%
                        ; Writes character name to OldTitle if PreserveHotkeysOnLogout enabled
                        if This.PreserveHotkeysOnLogout && This.ThumbWindows.%hwnd%["Window"].Title != "EVE" && This.ThumbWindows.%hwnd%["Window"].Title != "Char Screen" {
                            This.ThumbWindows.%hwnd%["Window"].OldTitle := This.ThumbWindows.%hwnd%["Window"].Title
                        }

                        ; If PreserveThumbPosOnLogout is false we move thumbnail after logout to default position
                        if !This.PreserveThumbPosOnLogout && This.ThumbWindows.%hwnd%["Window"].Title != "Char Screen" && This.ThumbWindows.%hwnd%["Window"].Title != WinList.%hwnd%.Title && WinList.%hwnd%.Title == "EVE" {
                            if This.ShiftThumbsForLoginScreen
                                This.ShiftThumbs(hwnd)
                            else
                                This.ThumbMove( This.ThumbnailStartLocation["x"],
                                                This.ThumbnailStartLocation["y"],
                                                This.ThumbnailStartLocation["width"],
                                                This.ThumbnailStartLocation["height"],
                                                This.ThumbWindows.%hwnd%)
                        }

                        if This.monitoringInitialized && WinList.%hwnd%.Title != "EVE" && !This.monitoredChars.Has(WinList.%hwnd%.Title) && !This.waitingMonitoringChars.Has(WinList.%hwnd%.Title) && This.IsGameLogCharacterSelected(WinList.%hwnd%.Title) { ; Check if for some reason char isn't monitored and add it to monitoring list
                            ; ToolTip "Adding new -> " WinList.%hwnd%.Title
                            ; SetTimer () => ToolTip(), -1000
                            This.waitingMonitoringChars[WinList.%hwnd%.Title] := ObjBindMethod(This, "startLogMonitoring", WinList.%hwnd%.Title, This.charsIds.Has(WinList.%hwnd%.Title) ? This.charsIds[WinList.%hwnd%.Title] : 0)
                            SetTimer(This.waitingMonitoringChars[WinList.%hwnd%.Title], -5000) ; Wait 5 sec to initialize file
                        }
                    
                        ; if in Character selection screen 
                        if (This.ThumbWindows.%hwnd%["Window"].Title != WinList.%hwnd%.Title && WinList.%hwnd%.Title = "EVE" && This.PreserveCharNameOnLogout) {
                            This.UpdateWindowGroupsOnTitleChange(hwnd, WinList.%hwnd%.Title)
                            if This.monitoringInitialized && This.monitoredChars.Has(This.ThumbWindows.%hwnd%["Window"].Title)
                                This.stopLogMonitoring(This.ThumbWindows.%hwnd%["Window"].Title)
                            This.ThumbWindows.%hwnd%["Window"].Title := "Char Screen"
                        }
                        else if (This.ThumbWindows.%hwnd%["Window"].Title != WinList.%hwnd%.Title) {
                            if This.monitoringInitialized && This.monitoredChars.Has(This.ThumbWindows.%hwnd%["Window"].Title)
                                This.stopLogMonitoring(This.ThumbWindows.%hwnd%["Window"].Title)
                            This.EVENameChange(hwnd, WinList.%hwnd%.Title)
                        }
                    }
                }
            }
            catch as err {
                ProgramLog.Error(err, "Main timer window check")
                This._debugToolTipText .= "Error in Main Timer EVE Window Check`n"
                SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
            }

            try {
                ;if HideThumbnailsOnLostFocus is selectet check if a eve window is still in foreground, runs a timer once with a delay to prevent stuck thumbnails
                foreground := This._GetForegroundInfo(LastActiveHWND, activeExe)
                Ahwnd := foreground.hwnd
                activeExe := foreground.exe
                This._ObserveEVEActivation(Ahwnd)
                activeWinTracked := 0
                if This.allTrackedApps.Has(activeExe) {
                    activeWinTracked := 1
                }

                if This.HideThumbnailsOnLostFocus && !HideShowToggle && !activeWinTracked {
                    SetTimer(This.CheckforActiveWindow, -500)
                    HideShowToggle := 1
                }
                else if activeWinTracked && This.ThumbWindows.HasProp(Ahwnd) && !This.livePreviewsPaused {
                    if This.HideThumbForActiveWin && !HideShowToggle {
                        This.ShowThumb(Ahwnd, "Hide")

                        if LastActiveHWND && LastActiveHWND != Ahwnd {
                            This.ShowThumb(LastActiveHWND, "Show")
                            This.UpdateThumb_AfterActivation(, Ahwnd)
                        }
                        
                    }
                    else if HideShowToggle {
                        for EVEHWND in This.ThumbWindows.OwnProps() {
                            This.ShowThumb(EVEHWND, "Show")
                        }
                        HideShowToggle := 0
                        This.BorderActive := 0
                    }
                    ; sets the Border to the active window thumbnail 
                    else if Ahwnd != This.BorderActive {
                        ; Shows the Thumbnail on top of other thumbnails
                        if This.ShowThumbnailsAlwaysOnTop
                            WinSetAlwaysOnTop(1,This.ThumbWindows.%Ahwnd%["Window"].Hwnd )
                        else
                            This.RestackThumbnail(This.ThumbWindows.%Ahwnd%)

                        This.ShowActiveBorder(Ahwnd)
                        This.UpdateThumb_AfterActivation(, Ahwnd)
                        This.BorderActive := Ahwnd
                    }
                }
                This.UpdateThumbnailFocusLoss(Ahwnd)
                LastActiveHWND := Ahwnd
            }
            catch as err {
                ProgramLog.Error(err, "Main timer foreground check")
                This._debugToolTipText .= "Error in Main Timer Active Window Check`n"
                SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
            }
        }

        This.ProcessPreviewQueue(WinList)

        ; Check if a Thumbnail exist without EVE Window. if so destroy the Thumbnail and free memory
        if ( This.DestroyThumbnailsToggle ) {
            try {
                for k, v in This.ThumbWindows.Clone().OwnProps() {
                    if !Winlist.HasProp(k) {
                        SetTimer(This.DestroyThumbnails, -500)
                        This.DestroyThumbnailsToggle := 0
                    }
                }
                if !WinList.Length
                    This.allLoginClosed := true
                else if This.ShiftThumbsForLoggedInCharacters
                    ; Keep sequential shifting advancing while logged-in clients remain.
                    This.allLoginClosed := false
                else {
                    for EVEHWND in This.ThumbWindows.OwnProps() {
                        if This.ThumbWindows.%EVEHWND%["Window"].Title == "EVE" {
                            This.allLoginClosed := false
                            break
                        }
                        This.allLoginClosed := true
                    }
                }
            }
        }

        if This.ProfActive { ; Profiling
            elapsed := A_TickCount - __t0

            This.TickCount++
            This.TotalTime += elapsed

            if elapsed > This.MaxTime
                This.MaxTime := elapsed
        }
    }
    

    ; The function for the timer which gets started if no EVE window is in focus 
    HideOnLostFocusTimer() {
        Try {
            ForegroundPName := WinGetProcessName("A")
            if (ForegroundPName = "exefile.exe") {
                if (DllCall("IsIconic", "UInt", WinActive("ahk_exe exefile.exe"))) {
                    for EVEHWND in This.ThumbWindows.OwnProps() {
                        This.ShowThumb(EVEHWND, "Hide")
                    }
                }
            }
            else if (ForegroundPName != "exefile.exe") {
                for EVEHWND in This.ThumbWindows.OwnProps() {
                    This.ShowThumb(EVEHWND, "Hide")
                }
            }
        }
    }

    anyWinExists() {
        if HotkeyCapture.Active || This.SettingsEditingActive()
            return false
        try
            if WinGetList(This.EVEExe).Length != 0 || This.ActiveNonEVEApps.Length != 0
                return true

        return false
    }

    ; Returns 1 if within hold delay window, 0 if delay has elapsed and resets the timer
    IsWithinCycleHoldDelay() {
        tick := A_TickCount
        if tick - This.cycleTick < This.GroupsHoldDelay
            return 1
        This.cycleTick := tick
        return 0
    }

    ;Register set Hotkeys by the user in settings
    RegisterHotkeys(title) {
        SelectedHotkey := This.HasOwnProp("directKeys") && This.directSource = This._Hotkeys
            ? This.directKeys.Get(title, [0])[1] : This._Hotkeys[title]
        if !SelectedHotkey
            return

        This.debugToolTipText .= "Registering hotkeys for " title "`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
    
        if This.Global_Hotkeys
            HotIf (*) => !This.activationHotkeysSuspended && !HotkeyCapture.Active && WinExist(title " " This.EVEExe) && !This.SettingsEditingActive()
        else    
            HotIf (*) => !This.activationHotkeysSuspended && !HotkeyCapture.Active && WinExist(title " " This.EVEExe) && WinActive(This.EVEExe) && !This.SettingsEditingActive()
    
        try This.RegisterEVESwitchHotkey(SelectedHotkey, (*) => This.ActivateEVEWindow(, title), "Activate " title)
        catch ValueError as e
            MsgBox(e.Message ": --> " e.Extra " <-- in Hotkey Settings - " This.LastUsedProfile " Hotkeys")
    }    

    ;Register the Hotkeys for cycle Groups if any set
    IndexDirectShortcuts() {
        This.directSource := This._Hotkeys
        This.directKeys := Map()
        for item in This.directSource
            for title, key in item {
                if !This.directKeys.Has(title)
                    This.directKeys[title] := []
                This.directKeys[title].Push(key)
            }
    }

    ; Only registered profile arrays have stable positions. Quick groups and the
    ; dynamic all-clients array always follow the current order.
    IndexCharacterGroup(arr) {
        if arr.Length < 64
            return
        exact := Map(), folded := Map()
        folded.CaseSense := "Off"
        for i, title in arr {
            if Type(title) != "String"
                return
            if !exact.Has(title)
                exact[title] := []
            if !folded.Has(title)
                folded[title] := []
            exact[title].Push(i)
            folded[title].Push(i)
        }
        This.groupPositions[arr] := {exact: exact, folded: folded, size: arr.Length}
    }

    PositionsFor(arr) {
        positions := This.groupPositions.Get(arr, 0)
        return positions && positions.size = arr.Length ? positions : 0
    }

    Register_Hotkey_Groups() {
        This.IndexDirectShortcuts()
        This.groupPositions := Map()
        keys := Map()
        This.HotkGroups := []
        This.HotkGroupsInds := []
        index := 1

        if !IsObject(This.Hotkey_Groups) || This.Hotkey_Groups.Count = 0
            return

        This.debugToolTipText .= "Registering Hotkey Groups`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)

        for k, v in This.Hotkey_Groups {
            This.HotkGroups.Push(v["Characters"])
            This.IndexCharacterGroup(v["Characters"])
            This.HotkGroupsInds.Push(0)

            if v["ForwardsHotkey"] != ""
                keys["ForwardsHotkey"] := v["ForwardsHotkey"]
            if v["BackwardsHotkey"] != ""
                keys["BackwardsHotkey"] := v["BackwardsHotkey"]

            HotIf ObjBindMethod(This, "CharacterGroupCycleAvailable", This.HotkGroups[index])
            for direction, key in keys {
                try This.RegisterEVESwitchHotkey(key, ObjBindMethod(This, "Cycle_Hotkey_Groups", index, direction), "Hotkey group " k " " direction)
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in Hotkeys Groups - " This.LastUsedProfile " - " k "  - " direction)
            }

            if v["FirstCharHotkey"] != "" && v["Characters"].Length > 0 {
                ; A separate condition keeps this fallback from replacing a cycle
                ; binding, including when both actions belong to the same group.
                HotIf ObjBindMethod(This, "FirstCharacterGroupAvailable", This.HotkGroups[index])
                try This.RegisterEVESwitchHotkey(v["FirstCharHotkey"], ObjBindMethod(This, "ActivateFirstActiveCharInGroup", index), "First character in hotkey group " k)
                catch ValueError as e
                    MsgBox(e.Message ": --> " e.Extra " <-- in Hotkeys Groups - " This.LastUsedProfile " - First Active Character Hotkey")
            }

            index += 1
            keys := Map()
        }
    }

    ; One snapshot per decision. HotIf and the callback take independent
    ; snapshots because focus retries can yield while a client logs out.
    GroupWindows() {
        live := Map(), logout := Map()
        logout.CaseSense := "Off" ; OldTitle used case-insensitive equality.
        preserve := This.PreserveHotkeysOnLogout
        for hwnd in WinGetList(This.EVEExe) {
            try title := WinGetTitle(hwnd)
            catch TargetError
                continue
            ; WinExist with title mode 3 returns the topmost exact match.
            if !live.Has(title)
                live[title] := hwnd
            if preserve && title == "EVE" && This.ThumbWindows.HasProp(hwnd) {
                old := This.ThumbWindows.%hwnd%["Window"].OldTitle
                if !logout.Has(old)
                    logout[old] := hwnd
            }
        }
        return {live: live, logout: logout}
    }

    GroupPresent(characters, windows) {
        if positions := This.PositionsFor(characters) {
            for title in windows.live
                if positions.exact.Has(title)
                    return true
            for title in windows.logout
                if positions.folded.Has(title)
                    return true
            return false
        }
        for title in characters
            if windows.live.Has(title) || windows.logout.Has(title)
                return true
        return false
    }

    GroupInputBlocked() => This.activationHotkeysSuspended || HotkeyCapture.Active || This.SettingsEditingActive()

    CharacterGroupCycleAvailable(characters, keyName := "", *) {
        if !This.ShortcutScopeActive() || This.GroupInputBlocked()
            return false
        windows := This.GroupWindows()
        return !This.DirectShortcutAvailable(keyName, windows) && This.CycleHasPriority(characters, keyName, windows)
    }

    CycleHasPriority(characters, keyName, windows) {
        if positions := This.PositionsFor(characters) {
            for title in windows.live
                if positions.exact.Has(title)
                    return true
            preserved := This.GroupPresent(characters, windows)
        } else {
            preserved := false
            for title in characters {
                if windows.live.Has(title)
                    return true
                if windows.logout.Has(title)
                    preserved := true
            }
        }
        if !preserved
            return false
        ; A group with only login screens yields to a first-available fallback.
        for name, group in This.Hotkey_Groups
            if This.ShortcutMatches(group.Get("FirstCharHotkey", ""), keyName)
                && This.GroupPresent(group["Characters"], windows)
                return false
        return true
    }

    FirstCharacterGroupAvailable(characters, keyName := "", *) {
        if !This.ShortcutScopeActive() || This.GroupInputBlocked()
            return false
        windows := This.GroupWindows()
        if This.DirectShortcutAvailable(keyName, windows) || !This.GroupPresent(characters, windows)
            return false
        for name, group in This.Hotkey_Groups {
            for direction in ["ForwardsHotkey", "BackwardsHotkey"] {
                if This.ShortcutMatches(group.Get(direction, ""), keyName)
                    && This.CycleHasPriority(group["Characters"], keyName, windows)
                    return false
            }
        }
        return true
    }

    ActivateFirstActiveCharInGroup(ArrInd, *) {
        windows := This.GroupWindows()
        found := false
        arr := This.HotkGroups[ArrInd]
        if positions := This.PositionsFor(arr) {
            best := arr.Length + 1
            for title, hwnd in windows.live {
                if positions.exact.Has(title) && positions.exact[title][1] < best && This.IsWinAllowed(hwnd)
                    best := positions.exact[title][1], hwndEVE := hwnd, found := true
            }
        } else {
            for title in arr {
                hwndEVE := windows.live.Get(title, 0)
                if hwndEVE && This.IsWinAllowed(hwndEVE) {
                    found := true
                    break
                }
            }
        }

        ; Reset flag, because we activating first window
        if This.ResetPosAfterQuickGroupTrigger
            This.ResetPosAfterQuickGroupTrigger := false

        if found && This.IsWinAllowed(hwndEVE)
            try This.ActivateEVEWindow(hwndEVE) 
    }

    ; The method to make it possible to cycle throw the EVE Windows. Used with the Hotkey Groups
    Cycle_Hotkey_Groups(ArrInd, direction, *) {
        if This.IsWithinCycleHoldDelay()
            return

        arr := This.HotkGroups[ArrInd]
        length := arr.Length

        if This.KeepGroupsPositions || This.KeepPosAfterQuickGroupTrigger {
            ; Trust stored index always — no re-sync ever
            index := This.HotkGroupsInds[ArrInd]
        } else if This.ResetPosAfterQuickGroupTrigger {
            index := 0
            This.ResetPosAfterQuickGroupTrigger := false
        } else {
            ; Derive from active window, reset to start if not found
            currentIndex := This._GetCurrentGroupIndex(arr)
            index := currentIndex = -1 ? 0 : currentIndex
        }

        index := DirectionHandler(direction, index, length)
    
        if This.GroupInputBlocked()
            return
        windows := This.GroupWindows()
        sample := ProgramLog.Start()
        hwndEVE := 0
        if positions := This.PositionsFor(arr) {
            ; Minimum circular distance preserves duplicates, wraparound and
            ; live-before-logout priority at the same position.
            best := length
            for source in [windows.live, windows.logout] {
                lookup := source = windows.live ? positions.exact : positions.folded
                for title, candidate in source {
                    if !lookup.Has(title) || !This.IsWinAllowed(candidate)
                        continue
                    for position in lookup[title] {
                        distance := direction = "ForwardsHotkey" ? position - index : index - position
                        if distance < 0
                            distance += length
                        if distance < best
                            best := distance, chosen := position, hwndEVE := candidate
                    }
                }
            }
            if hwndEVE
                index := chosen
        } else {
            loop length {
                title := arr[index]
                candidate := windows.live.Get(title, 0)
                if !candidate || !This.IsWinAllowed(candidate)
                    candidate := windows.logout.Get(title, 0)
                if candidate && This.IsWinAllowed(candidate) {
                    hwndEVE := candidate
                    break
                }
                index := DirectionHandler(direction, index, length)
            }
        }
        ProgramLog.Finish("switch.select", sample)
        if !hwndEVE
            return

        activated := false
        try activated := This.ActivateEVEWindow(hwndEVE)

        ; Only persist index when KeepGroupsPositions or KeepPosAfterQuickGroupTrigger is on
        if activated && (This.KeepGroupsPositions || This.KeepPosAfterQuickGroupTrigger) {
            This.KeepPosAfterQuickGroupTrigger := false
            This.HotkGroupsInds[ArrInd] := index
        }

        ; Get index by specified direction
        DirectionHandler(direction, index, length) {
            if (direction == "ForwardsHotkey") {
                index += 1
                if index > length
                    index := 1
            }
            else if (direction == "BackwardsHotkey") {
                index -= 1
                if index <= 0
                    index := length
            }
            return index
        }
    }

    IsWinAllowed(hwnd) {
        if This.QuickGroupIgnoredInOtherGroups
            return !This.DisabledChars.Has(hwnd) && !This.QuickGroupChars.Has(hwnd)
        else
            return !This.DisabledChars.Has(hwnd)
    }

    ; Retry only for a recent activation into this group that has not focused yet.
    ; arr: can be either array of titles or hwnds


    _GetCurrentGroupIndex(arr) {
        loop This.MaxActiveWindowRetries {
            hwnd := This._GetForegroundHwnd()
            pending := This._ObserveEVEActivation(hwnd)
            ; A pending request within this group takes precedence over the old
            ; foreground member, otherwise a second press could select it again.
            if !IsObject(pending) || This._FindGroupWindowIndex(arr, pending.hwnd) = -1
                return This._FindGroupWindowIndex(arr, hwnd)
            if A_Index >= This.MaxActiveWindowRetries
                break
            Sleep Min(This.ActiveWindowRetryInterval, Max(1, pending.expires - A_TickCount))
        }
        ; The wait budget expired: use the actual foreground, never an assumed focus.
        hwnd := This._GetForegroundHwnd()
        if This._ObserveEVEActivation(hwnd)
            This.EndActivation("retry-limit")

        return This._FindGroupWindowIndex(arr, hwnd)
    }

    _GetForegroundHwnd() {
        return DllCall("GetForegroundWindow", "Ptr")
    }

    _GetForegroundInfo(previousHwnd, previousExe) {
        hwnd := This._GetForegroundHwnd()
        if !hwnd
            return {hwnd: 0, exe: ""}
        if hwnd = previousHwnd && previousExe != ""
            return {hwnd: hwnd, exe: previousExe}
        try
            return {hwnd: hwnd, exe: This._GetWindowProcessName(hwnd)}
        catch TargetError {
            ; Focus can disappear, or the captured window can close during this poll.
            ; Clear the cache so the next poll retries, without aborting queue cleanup.
            return {hwnd: 0, exe: ""}
        }
        catch OSError as err {
            if err.Number != 5
                throw err
            ; Protected/elevated foreground processes can deny name lookup.
            ; Treat them as untracked; an empty exe forces a retry next poll.
            return {hwnd: hwnd, exe: ""}
        }
    }

    _GetWindowProcessName(hwnd) => WinGetProcessName("ahk_id " hwnd)

    _FindGroupWindowIndex(arr, hwnd) {
        if !hwnd
            return -1
        title := ""
        try {
            title := WinGetTitle("ahk_id " hwnd)
            if This.PreserveHotkeysOnLogout && This.ThumbWindows.HasProp(hwnd)
                title := This.ThumbWindows.%hwnd%["Window"].OldTitle
        }
        if positions := This.PositionsFor(arr)
            return title != "" && positions.folded.Has(title) ? positions.folded[title][1] : -1
        for ind, item in arr {
            if IsInteger(item) ? item = hwnd : (title != "" && item = title)
                return ind
        }
        return -1
    }

    EndActivation(reason) {
        pending := This.pendingEVEActivation
        This.pendingEVEActivation := 0
        if IsObject(pending) && pending.HasOwnProp("started")
            ProgramLog.Finish("activation." reason, pending.started)
    }

    _ObserveEVEActivation(hwnd) {
        pending := This.pendingEVEActivation
        if !IsObject(pending)
            return 0
        ; Focus on a third window means the user/OS moved elsewhere. A zero
        ; foreground HWND can occur transiently during an activation.
        if hwnd = pending.hwnd || (hwnd && hwnd != pending.source)
            || A_TickCount >= pending.expires || !WinExist("ahk_id " pending.hwnd) {
            ProgramLog.Add("Activation " (hwnd = pending.hwnd ? "focus confirmed" : "pending request cleared")
                "; target=" pending.hwnd "; foreground=" hwnd)
            This.EndActivation(hwnd = pending.hwnd ? "confirmed" : hwnd && hwnd != pending.source
                ? "external" : A_TickCount >= pending.expires ? "expired" : "closed")
            if This.usageStatistics && hwnd = pending.hwnd
                This.usageStatistics.ConfirmSwitch(This.GroupsHoldDelay, , pending.HasOwnProp("character") ? pending.character : "")
            return 0
        }
        return pending
    }

    hitThis() {
        if !This.ThisThat || This.debugMode
            return

        static counter := 0
        static hit_score := 0
        static last_tick := A_TickCount
        tick := A_TickCount
        delay := 5 * This.GroupsHoldDelay

        if tick - last_tick > delay
            hit_score := 0

        hit_score++
        counter++

        x := A_ScreenWidth
        y := A_ScreenHeight

        CoordMode "ToolTip", "Screen"
        ToolTip("Combo " hit_score "`nTotal " counter, x, y)
        SetTimer(() => ToolTip(), -(delay))

        last_tick := tick
    }


    ShortcutTargetAvailable(title) => !!WinExist(title " " This.EVEExe)
    ShortcutScopeActive() => This.Global_Hotkeys || !!WinActive(This.EVEExe)
    ShortcutModifierDown(symbol, side) {
        names := Map("^", ["LControl", "RControl"], "!", ["LAlt", "RAlt"], "+", ["LShift", "RShift"], "#", ["LWin", "RWin"])
        return (side & 1 && GetKeyState(names[symbol][1])) || (side & 2 && GetKeyState(names[symbol][2]))
    }
    ShortcutMatches(key, keyName) {
        if key = "" || keyName = ""
            return false
        binding := This.ParsedShortcut(HotkeyBindings.ForWindowSwitch(key, This.AutoWildcardWindowHotkeys))
        incoming := This.ParsedShortcut(keyName)
        if !HotkeyBindings.SameKey(binding.key, incoming.key) || binding.up != incoming.up
            return false
        if IsObject(binding.prefix) && !GetKeyState(binding.prefix.name)
            return false
        for symbol, side in binding.mods
            if (side && !This.ShortcutModifierDown(symbol, side))
                || (!side && !binding.wildcard && This.ShortcutModifierDown(symbol, 3))
                return false
        return true
    }
    ParsedShortcut(key) {
        if !This.shortcutMatchCache.Has(key) {
            if This.shortcutMatchCache.Count >= 512
                This.shortcutMatchCache.Clear()
            This.shortcutMatchCache[key] := HotkeyBindings.Parse(key)
        }
        return This.shortcutMatchCache[key]
    }
    QuickGroupTargetAvailable(hwnd) => !!WinExist("ahk_id " hwnd)
    QuickGroupShortcutAvailable(keyName) {
        if This.activationHotkeysSuspended || !This.QuickGroupEnabled || !This.QuickGroupChars.Count || !This.ShortcutScopeActive()
            || !This.ShortcutMatches(This.QuickGroupHotkey, keyName)
            return false
        for hwnd in This.QuickGroupChars
            if This.QuickGroupTargetAvailable(hwnd)
                return true
        return false
    }

    DirectShortcutAvailable(keyName, windows := 0) {
        if This.activationHotkeysSuspended || keyName = "" || !This.ShortcutScopeActive()
            return false
        ; Packs commonly reuse the same binding. Resolve modifiers once per
        ; distinct spelling, but never cache key state across physical presses.
        matches := Map()
        if windows && This.HasOwnProp("directKeys") && This.directSource = This._Hotkeys {
            for title in windows.live {
                if !This.directKeys.Has(title)
                    continue
                for key in This.directKeys[title] {
                    if !matches.Has(key)
                        matches[key] := This.ShortcutMatches(key, keyName)
                    if matches[key]
                        return true
                }
            }
            return false
        }
        for item in This._Hotkeys
            for title, key in item {
                if key = ""
                    continue
                if !matches.Has(key)
                    matches[key] := This.ShortcutMatches(key, keyName)
                if matches[key] && (windows ? windows.live.Has(title) : This.ShortcutTargetAvailable(title))
                    return true
            }
        return false
    }

    RegisterQuickGroup() {
        if !This.QuickGroupEnabled || !This.QuickGroupHotkey
            return

        HotIf (keyName) => !HotkeyCapture.Active && !This.SettingsEditingActive() && This.QuickGroupShortcutAvailable(keyName)

        try This.RegisterEVESwitchHotkey(This.QuickGroupHotkey, ObjBindMethod(This, "CycleQuickGroup"), "Quick group")
        catch ValueError as e
            MsgBox(e.Message ": --> " e.Extra " <-- in: Thumbnails Interactions - " This.LastUsedProfile " - Quick Group - Hotkey")
    }

    ; Cycle through QuickGroup
    CycleQuickGroup(*) {
        if This.IsWithinCycleHoldDelay()
            return
        if !This.QuickGroupEnabled || !This.QuickGroupChars.Count
            return

        for hwnd, title in This.QuickGroupChars {
            if !WinExist("ahk_id " hwnd) { ; Additional check for closed windows
                This.DeleteFromQuickGroup(hwnd)
            }
        }
        arr := This.GetQuickGroupWindowOrder()
        if !arr.Length
            return

        ; Derive from active window, reset to start if not found
        currentIndex := This._GetCurrentGroupIndex(arr)
        index := currentIndex = -1 ? 0 : currentIndex

        index += 1
        if index > arr.Length
            index := 1

        This.KeepPosAfterQuickGroupTrigger := !This.QuickGroupResetsPosition
        This.ResetPosAfterQuickGroupTrigger := This.QuickGroupResetsPosition

        try This.ActivateEVEWindow(arr[index])
    }

    GetQuickGroupWindowOrder() {
        if This.QuickGroupSortOrder != "Name" {
            ordered := []
            for hwnd in This.QuickGroupOrder
                if This.QuickGroupChars.Has(hwnd)
                    ordered.Push(hwnd)
            return ordered
        }

        ; Preserve the previous name order, with HWND as the tie breaker.
        sortStr := ""
        for hwnd, title in This.QuickGroupChars
            sortStr .= title "|" hwnd "`n"
        sortStr := Sort(sortStr, "D`n", (a, b, *) => (
            cmp := StrCompare(StrSplit(a, "|")[1], StrSplit(b, "|")[1], true),
            cmp != 0 ? cmp : StrSplit(a, "|")[2] - StrSplit(b, "|")[2]
        ))
        ordered := []
        for line in StrSplit(RTrim(sortStr, "`n"), "`n")
            if line != ""
                ordered.Push(Integer(StrSplit(line, "|")[2]))
        return ordered
    }

    SwitchToPrevWin(*) {
        if This.SwitchToPreviousWindow_Hotkey = "" || This.WinActivationHistory.Length < 2 || This.IsWithinCycleHoldDelay()
            return

        index := This.WinActivationHistory.Length
        if WinActive("ahk_id " This.WinActivationHistory[index]) ; Prevents stuck when arr can't update in time
            index -= 1

        try This.ActivateEVEWindow(This.WinActivationHistory[index])
    }

    CycleEveryLoggedInWin(*) {
        if This.CycleEveryLoggedIn_Hotkey = ""
            return

        hwnds := WinGetList(This.EVEExe)
        
        if !hwnds.Length
            return
        
        strTitles := ""
        for hwnd in hwnds {
            try title := WinGetTitle(hwnd)
            catch TargetError
                continue
            if title != "EVE"
                strTitles .= title "`n"
        }
        if strTitles = ""
            return
        titles := StrSplit(Trim(Sort(strTitles), "`n"), "`n")

        index := This.HotkGroups.Length
        This.HotkGroups[index] := titles

        ; Reusing existing function to do all checks
        This.Cycle_Hotkey_Groups(index, "ForwardsHotkey")
    }

    ; Cycle windows on Character selection screen
    Cycle_Login_Windows(*) {
        if This.IsWithinCycleHoldDelay()
            return

        static lastWinHwnd := 0
        LoginWins := []
        loginHWNDs := WinGetList("EVE ahk_exe exefile.exe")

        for hwnd in loginHWNDs {
            if This.ThumbWindows.HasProp(hwnd) && This.ThumbWindows.%hwnd%["Window"].OldTitle != "EVE" && This.PreserveHotkeysOnLogout
                continue

            try CreationTime := This.WindowCreationTime(hwnd, WinGetPID(hwnd))
            catch TargetError
                continue
            ; Descending creation time is ascending age. Failed lookups retain zero.
            if !This.LoginScreenCycleDirection
                CreationTime := -CreationTime

            LoginWins.Push(Map("hwnd", hwnd, "CreationTime", CreationTime))
        }
        LoginWins := This.CustomSort(LoginWins, "CreationTime") ; Sort array by creation time
        
        ; Write cleaner version of array of sorted hwnds
        arr := []
        for win in LoginWins {
            if !This.IsWinAllowed(win["hwnd"])
                continue
            arr.Push(win["hwnd"])
        }

        arrLen := arr.Length

        if !arrLen
            return
        else if arrLen = 1 {
            activated := false
            try activated := This.ActivateEVEWindow(arr[1])
            if activated
                lastWinHwnd := arr[1]
            return
        }

        if This.KeepGroupsPositions || This.KeepPosAfterQuickGroupTrigger { ; Trying to keep position if needed
            searchHwnd := lastWinHwnd
        } else if This.ResetPosAfterQuickGroupTrigger { ; Reset position if needed
            searchHwnd := 0
            This.ResetPosAfterQuickGroupTrigger := false
        } else { ; Checking from active win
            searchHwnd := WinExist("A")
        }

        index := 0
        for i, hwnd in arr {
            if searchHwnd = hwnd {
                index := i
                break
            }
        }

        index += 1
        if index > arrLen
            index := 1

        Loop arrLen {
            if This.IsWinAllowed(arr[index])
                break

            index += 1
            if index > arrLen
                index := 1
        }

        if !This.IsWinAllowed(arr[index]) ; Last check if loop leaked window there
            return

        activated := false
        try activated := This.ActivateEVEWindow(arr[index])
        if activated
            lastWinHwnd := arr[index]
    }

    ; Close Active EVE Client 
    CloseActiveEVEWin(*) {
        if !WinActive("ahk_exe exefile.exe")
            return false
        WinClose("A")
        return true
    }

    OnWinExist(Arr, keyName := "", *) {
        if This.GroupInputBlocked()
            return false
        windows := This.GroupWindows()
        return !This.DirectShortcutAvailable(keyName, windows) && This.GroupPresent(Arr, windows)
    }

    OnWinActive(Arr, keyName := "", *) {
        If (This.OnWinExist(Arr, keyName) && WinActive("Ahk_exe exefile.exe")) {
            return true
        }        
        return false
    }

    ;## Updates the Thumbnail in the GUI after Activation
    ;## Do not Update thumbnails from minimized windows or this will leed in no picture for the Thumbnail
    UpdateThumb_AfterActivation(event?, hwnd?) {
        if !IsSet(hwnd)
            return

        MinMax := -1
        try MinMax := WinGetMinMax("ahk_id " hwnd)
        if IsObject(This.pendingEVEActivation) && This.pendingEVEActivation.hwnd = hwnd
            && This._GetForegroundHwnd() = hwnd
            This._ObserveEVEActivation(hwnd)

        if (This.ThumbWindows.HasProp(hwnd)) {
            if MinMax != -1 {
                This.Update_Thumb(false, This.ThumbWindows.%hwnd%["Window"].Hwnd)
            }
        }
    }

    ;This function updates the Thumbnails and hotkeys if the user switches Charakters in the character selection screen 
    EVENameChange(hwnd, title) {
        if !This.ThumbWindows.HasProp(hwnd)
            return

        This.debugToolTipText .= "Name changed for: " title "`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)

        This.UpdateWindowGroupsOnTitleChange(hwnd, title)
        This.SetThumbnailText[hwnd] := title
        ; moves the Window to the saved positions if any stored, a bit of sleep is usfull to give the window time to move before creating the thumbnail
        if (This.ThumbnailPositions.Has(title)) {
            This.EvEWindowDestroy(hwnd, title, true)
            This.QueuePreview(hwnd, title)
        }
        else {
            This.RestoreClientPossitions(hwnd, title)
            if This.CleanTitle(title) != "" && title != "Char Screen" && WinExist(This.EVEExe " ahk_id " hwnd)
                This.ShiftThumbs(hwnd, true)
        }
        This.BorderActive := 0
        This.RegisterHotkeys(title)
    }

    UpdateWindowGroupsOnTitleChange(hwnd, title) {
        if This.QuickGroupChars.Has(hwnd) {
            if This.PreserveQuickGroupOnLogout
                This.QuickGroupChars[hwnd] := title
            else {
                This.RemoveQuickGroupWindow(hwnd)
                This.toggleColorBorder(hwnd, title, 0)
            }
        }
        if This.DisabledChars.Has(hwnd) {
            if This.PreserveDisabledOnLogout
                This.DisabledChars[hwnd] := title
            else {
                This.DisabledChars.Delete(hwnd)
                This.toggleColorBorder(hwnd, title, 0)
            }
        }
    }

    creationTimes := Map()
    WindowCreationTime(hwnd, pid) {
        entry := This.creationTimes.Get(hwnd, 0)
        if entry && entry.pid = pid
            return entry.created
        created := This.GetProcessCreationTime(pid)[3]
        if created
            This.creationTimes[hwnd] := {pid: pid, created: created}
        return created
    }

    ForgetWindowGroups(hwnd) {
        if This.creationTimes.Has(hwnd)
            This.creationTimes.Delete(hwnd)
        if This.QuickGroupChars.Has(hwnd)
            This.RemoveQuickGroupWindow(hwnd)
        if This.DisabledChars.Has(hwnd)
            This.DisabledChars.Delete(hwnd)
    }

    ; Toggle click through mode on all thumbnail windows
    Toggle_ClickThrough(*) {
        This.ClickThroughActive := !This.ClickThroughActive

        for hwnd, thumbObj in This.ThumbWindows.OwnProps() {
            This.ThumbClickThrough(thumbObj, 1)
        }

        SetTimer(This.Save_Settings_Delay_Timer, -200)

    }

    ThumbClickThrough(thumbObj, forced?) { ; Thanks to @CJKondur
        if !(This.ClickThroughActive || IsSet(forced))
            return

        WS_EX_TRANSPARENT := 0x20
        WS_EX_LAYERED := 0x80000
        GWL_EXSTYLE := -20
        try {
            thumbHwnd := thumbObj["Window"].Hwnd
            exStyle := DllCall("GetWindowLongPtr", "Ptr", thumbHwnd, "Int", GWL_EXSTYLE, "Ptr")
            if (This.ClickThroughActive) {
                exStyle := exStyle | WS_EX_TRANSPARENT | WS_EX_LAYERED
            } else {
                exStyle := exStyle & ~WS_EX_TRANSPARENT
            }
            DllCall("SetWindowLongPtr", "Ptr", thumbHwnd, "Int", GWL_EXSTYLE, "Ptr", exStyle)
        }
    }

    ; Builds a map of Thumbnails Interactions Actions to their corresponding numbers
    ; We can access needed interaction by using the wparam number
    BuildThumbnailsInteractionsMap() {
        This.DisabledFromGroupsEnabled := false
        This.QuickGroupEnabled := false
        This.KeepPosAfterQuickGroupTrigger := false
        This.ResetPosAfterQuickGroupTrigger := false
        This.ThumbnailsInteractionsMap := Map()
        This.HidedThumbs := Map()
        for action, value in This.ThumbnailsInteractions {
            combination := 0
            for k, v in value {
                if k = "lmb"
                    combination += v * 1
                else if k = "rmb"
                    combination += v * 2
                else if k = "shift"
                    combination += v * 4
                else if k = "ctrl"
                    combination += v * 8
            }
            if !combination
                continue
            if This.ThumbnailsInteractionsMap.Has(combination) {
                ToolTip "Duplicated value for Thumbnails Interactions Action: " action
                SetTimer () => ToolTip(), -3000
                continue
            }
            This.ThumbnailsInteractionsMap[combination] := action

            ; Activate flags for Thumbnails Interactions Actions
            if action = "DisableFromGroups"
                This.DisabledFromGroupsEnabled := true
            else if action = "QuickGroup" {
                This.QuickGroupEnabled := true
                This.RegisterQuickGroup()
            }
        }
    }

    ; All usable wparam combinations = 12 
    ; 1 - Left Click
    ; 2 - Right Click
    ; 3 - Left + Right Click
    ; 5 - Left Click + Shift
    ; 6 - Right Click + Shift
    ; 7 - Left + Right Click + Shift
    ; 9 - Left Click + Ctrl
    ; 10 - Right Click + Ctrl
    ; 11 - Left + Right Click + Ctrl
    ; 13 - Left Click + Shift + Ctrl
    ; 14 - Right Click + Shift + Ctrl
    ; 15 - Left + Right Click + Shift + Ctrl
    
    ; Gets Called after receiveing a mesage from the Listeners
    ; Handels Window Border, Resize, Activation 
    _OnMessage(wparam, lparam, msg, hwnd) {
        if !This.ThumbHwnd_EvEHwnd.Has(hwnd) || !This.ThumbnailsInteractionsMap.Has(wparam) ; If the hwnd is not a thumbnail or the action is not set 
            return

        action := This.ThumbnailsInteractionsMap[wparam]
        hwndEVE := This.ThumbHwnd_EvEHwnd[hwnd]
        title := This.ThumbWindows.%hwndEVE%["Window"].Title

        This.debugToolTipText .= "Thumbnail action: " action " for: " title "`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)

        try {
            if action = "ActivateThumbnail" {
                This.ActivateEveWindow(hwndEVE)
            }
            else if action = "MoveThumbnail" {
                This.Mouse_DragMove(hwnd) ; Moves one thumbnail
                This.Window_Snap(hwnd, This.ThumbWindows)
                if This.AutoSaveThumbnailPositions
                    This.Save_ThumbnailPossitions()
            }
            else if action = "ResizeThumbnail" {
                This.Mouse_ResizeThumb(hwnd) ; Resizes one thumbnail
                if This.AutoSaveThumbnailPositions
                    This.Save_ThumbnailPossitions()
            }
            else if action = "MoveAllThumbnails" {
                This.Mouse_DragMove(hwnd, 1) ; Moves all thumbnails
                This.Window_Snap(hwnd, This.ThumbWindows)
                if This.AutoSaveThumbnailPositions
                    This.Save_ThumbnailPossitions()
            }
            else if action = "ResizeAllThumbnails" {
                This.Mouse_ResizeThumb(hwnd, 1) ; Resizes all thumbnails
                if This.AutoSaveThumbnailPositions
                    This.Save_ThumbnailPossitions()
            }
            else if action = "HideThumbnail" {
                ; temp := This.Thumbnail_visibility
                ; temp[title] := 1
                ; This.Thumbnail_visibility := temp
                ; SetTimer(This.Save_Settings_Delay_Timer, -200)
                This.HidedThumbs[hwndEVE] := title
                This.ShowThumb(hwndEVE, "Hide")
            }
            else if action = "MinimizeClient" {
                if (!GetKeyState("RButton"))
                    PostMessage 0x0112, 0xF020, , , hwndEVE
            }
            else if action = "CloseClient" {
                WinClose("ahk_id " hwndEVE " ahk_exe exefile.exe")
            }
            else if action = "DisableFromGroups" && This.DisabledFromGroupsEnabled {
                if !This.DisabledChars.Has(hwndEVE)
                    This.AddToDisabled(hwndEVE, title)
                else
                    This.DeleteFromDisabled(hwndEVE)
            }
            else if action = "QuickGroup" && This.QuickGroupEnabled {
                if !This.QuickGroupChars.Has(hwndEVE)
                    This.AddToQuickGroup(hwndEVE, title)
                else
                    This.DeleteFromQuickGroup(hwndEVE)
            }
        }
        catch as err {
            ProgramLog.Error(err, "Window message handler")
            This._debugToolTipText .= "Error OnMessage Listener`n"
            SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
        }
    }

    AddToQuickGroup(hwnd, title) {
        if !This.QuickGroupEnabled || This.QuickGroupChars.Has(hwnd)
            return

        if This.DisabledChars.Has(hwnd) { ; Overrides DisabledChars -> Quickgroup
            This.DisabledChars.Delete(hwnd)
        }

        This.QuickGroupChars[hwnd] := title
        This.QuickGroupOrder.Push(hwnd)
        This.toggleColorBorder(hwnd, title, 1, This.QuickGroupColor)
    }

    DeleteFromQuickGroup(hwnd) {
        if !This.QuickGroupEnabled || !This.QuickGroupChars.Has(hwnd)
            return

        title := This.QuickGroupChars[hwnd]
        This.RemoveQuickGroupWindow(hwnd)
        This.toggleColorBorder(hwnd, title, 0)
        if WinActive("ahk_id " hwnd)
            This.BorderActive := 0
    }

    RemoveQuickGroupWindow(hwnd) {
        This.QuickGroupChars.Delete(hwnd)
        for index, member in This.QuickGroupOrder {
            if member = hwnd {
                This.QuickGroupOrder.RemoveAt(index)
                break
            }
        }
    }

    AddToDisabled(hwnd, title) {
        if !This.DisabledFromGroupsEnabled || This.DisabledChars.Has(hwnd)
            return

        if This.QuickGroupChars.Has(hwnd) { ; Overrides Quickgroup -> DisabledChars
            This.RemoveQuickGroupWindow(hwnd)
        }

        This.DisabledChars[hwnd] := title
        This.toggleColorBorder(hwnd, title, 1, This.DisableFromGroupsColor)
    }

    DeleteFromDisabled(hwnd) {
        if !This.DisabledFromGroupsEnabled || !This.DisabledChars.Has(hwnd)
            return

        title := This.DisabledChars[hwnd]
        This.DisabledChars.Delete(hwnd)
        This.toggleColorBorder(hwnd, title, 0)
        if WinActive("ahk_id " hwnd)
            This.BorderActive := 0
    }

    ; Creates a new thumbnail if a new window got created
    QueuePreview(hwnd, title) {
        if This.livePreviewsPaused
            return
        try {
            This.PreviewSourceSize(hwnd, &w, &h)
            if !This.previewQueue.items.Has(hwnd)
                ProgramLog.Add("Preview queued hwnd=" hwnd " title=" title " size=" w "x" h)
            This.previewQueue.Observe(hwnd, title, w, h)
        }
    }

    ProcessPreviewQueue(winList) {
        present := Map()
        for hwnd in winList {
            present[hwnd] := true
            if This.ThumbWindows.HasProp(hwnd) && !This.ThumbWindows.%hwnd%["Thumbnail"].THUMB_ID
                try This.QueuePreview(hwnd, WinGetTitle("ahk_id " hwnd))
        }
        for hwnd in This.previewQueue.items.Clone()
            if !present.Has(hwnd) {
                if !DllCall("IsWindow", "Ptr", hwnd)
                    This.ForgetWindowGroups(hwnd)
                This.previewQueue.Remove(hwnd)
            }
        if This.livePreviewsPaused
            return
        started := A_TickCount, generation := This.previewGeneration
        loop (This.previewQueue.slow ? 1 : This.previewQueue.items.Count) {
            ; Finish a pair even after one failure. The next regular poll
            ; reconciles closed clients before resuming a large batch.
            if A_Index > 2 && A_TickCount - started >= 16
                break
            if This.livePreviewsPaused || generation != This.previewGeneration
                break
            if !(hwnd := This.previewQueue.Next())
                break
            sample := ProgramLog.Start()
            This.ProcessQueuedPreview(hwnd)
            ProgramLog.Finish("preview.create", sample)
        }
    }

    ProcessQueuedPreview(hwnd) {
        try {
            generation := This.previewGeneration
            This.EnsureLivePreviewActive(generation)
            title := WinGetTitle("ahk_id " hwnd)
            ProgramLog.Add("Preview startup hwnd=" hwnd " title=" title " queued=" This.previewQueue.items.Count)
            ProgramLog.Flush()
            item := This.previewQueue.items[hwnd]
            if !This.ThumbWindows.HasProp(hwnd) && This.TrackClientPossitions && This.ClientPossitions[title]
                && !item.HasOwnProp("positionRestored") && !DllCall("IsIconic", "Ptr", hwnd) {
                ; Restoring placement would un-minimize the client, so minimized ones keep their state.
                This.RestoreClientPossitions(hwnd, title)
                item.positionRestored := true
                item.stableAt := A_TickCount
                if This.previewQueue.slow
                    return ; Let the resized source settle before registering with DWM.
            }
            if This.ThumbWindows.HasProp(hwnd)
                This.AttachLivePreview(This.ThumbWindows.%hwnd%, hwnd)
            else
                This.EVE_WIN_Created(hwnd, title)
            This.Update_Thumb(false, This.ThumbWindows.%hwnd%["Window"].Hwnd)
            This.EnsureLivePreviewActive(generation)
            if !This.HideThumbnailsOnLostFocus || WinActive(This.EVEExe)
                This.ShowThumb(hwnd, "Show")
            This.previewQueue.Remove(hwnd)
            ProgramLog.Add("Preview ready hwnd=" hwnd " live=" LiveThumb.OBJ_COUNTER)
        } catch PreviewInterruptedError {
            ; Pause invalidated this attempt; do not restart it or log a failure.
        } catch as err {
            This.previewQueue.Failed(hwnd)
            if This.previewQueue.items.Has(hwnd)
                ProgramLog.Add("Preview retry hwnd=" hwnd " backoff step=" This.previewQueue.items[hwnd].failures "; delay capped at 30 seconds", "WARN")
            ProgramLog.Error(err, "Preview startup deferred hwnd=" hwnd)
        }
    }

    ToggleLivePreviews(*) {
        ; Never resume into a DWM call or cleanup that has not returned yet.
        if This.livePreviewsPaused && (This.previewDwmCalls || This.releasingLivePreviews
            || (This.HasOwnProp("previewTimerBusy") && This.previewTimerBusy))
            return
        if This.livePreviewsPaused
            This.ReleasePausedLivePreviews()
        This.livePreviewsPaused := !This.livePreviewsPaused
        This.previewGeneration += 1
        This.livePreviewPauseReason := ""
        ProgramLog.Add("Live previews " (This.livePreviewsPaused ? "paused" : "resumed"))
        This.previewQueue := PreviewStartupQueue(A_TickCount, This.SlowThumbnailCreation)
        if This.livePreviewsPaused
            This.ReleasePausedLivePreviews()
        ProgramLog.Flush()
        try This.MainFrame["pausePreviewsBtn"].Text := This.livePreviewsPaused ? "Resume Live Previews" : "Pause Live Previews"
        try This.MainFrame["livePreviewsStatus"].Text := This.LivePreviewStatus()
        This.RefreshPreviewCommands()
    }

    RefreshPreviewCommands() {
        label := T(This.livePreviewsPaused ? "Resume Live Previews" : "Pause Live Previews")
        if This.HasOwnProp("trayPreviewLabel") && This.trayPreviewLabel != label {
            try This.TrayMenuObj.Rename(This.trayPreviewLabel, label)
            This.trayPreviewLabel := label
        }
        if This.HasOwnProp("settingsWorkbench") && !This.settingsWorkbench.closed {
            editor := This.settingsWorkbench
            if editor.currentSection = "diagnostics" {
                try editor.runtimePreviewButton.Text := This.livePreviewsPaused ? "Resume live previews now" : "Pause live previews now"
                try editor.runtimePreviewStatus.Text := This.LivePreviewStatus()
            }
        }
    }

    EnsureLivePreviewActive(generation) {
        if This.livePreviewsPaused || generation != This.previewGeneration
            throw PreviewInterruptedError("Live preview startup interrupted by pause")
    }

    BeginPreviewDwmCall(generation) {
        This.EnsureLivePreviewActive(generation)
        This.previewDwmCalls += 1
    }

    EndPreviewDwmCall() {
        This.previewDwmCalls -= 1
    }

    OnDwmCompositionChanged(*) {
        This.PauseLivePreviewsForDwmFailure("Windows DWM composition changed")
    }

    PauseLivePreviewsForDwmFailure(reason) {
        if !This.AutoPauseOnDwmFailure || This.livePreviewsPaused
            return
        ; Latch immediately, but never make another DWM call inside its notification.
        This.livePreviewsPaused := true
        This.previewGeneration += 1
        This.livePreviewPauseReason := reason
        This.previewQueue := PreviewStartupQueue(A_TickCount, This.SlowThumbnailCreation)
        ProgramLog.Add("Live previews automatically paused: " reason "; resume from the tray, Application / Diagnostics or the preview shortcut", "WARN")
        try This.MainFrame["pausePreviewsBtn"].Text := "Resume Live Previews"
        try This.MainFrame["livePreviewsStatus"].Text := This.LivePreviewStatus()
        This.RefreshPreviewCommands()
        This.SchedulePausedPreviewRelease()
    }

    SchedulePausedPreviewRelease() {
        if !This.HasOwnProp("pausedPreviewReleaseTimer")
            This.pausedPreviewReleaseTimer := ObjBindMethod(This, "ReleasePausedLivePreviews")
        SetTimer(This.pausedPreviewReleaseTimer, -50)
    }

    ReleasePausedLivePreviews() {
        if !This.livePreviewsPaused || This.releasingLivePreviews
            return
        if This.previewDwmCalls {
            This.SchedulePausedPreviewRelease()
            return
        }
        This.releasingLivePreviews := true
        try {
            for hwnd, thumb in This.ThumbWindows.OwnProps() {
                try thumb["Thumbnail"].Close()
                catch as err
                    ProgramLog.Error(err, "Paused preview cleanup hwnd=" hwnd)
                ; Hide windows directly so pausing never submits DWM properties.
                for key, obj in thumb
                    if key != "Thumbnail"
                        try obj.Hide()
                thumb["Window"].PreviewShown := false
            }
        } finally {
            This.releasingLivePreviews := false
        }
        ProgramLog.Flush()
    }

    LivePreviewStatus() {
        return This.livePreviewPauseReason != ""
            ? T("Automatically paused: {1}. Resume when the display is stable.", T(This.livePreviewPauseReason))
            : This.livePreviewsPaused ? T("Live previews are paused. Window-switching hotkeys remain available. Use Resume to recreate the previews.")
            : T("Live previews are running. Startup pacing is in Application / Advanced.")
    }

    CloseLivePreviews(reason, code) {
        if This.HasOwnProp("foregroundRefreshTimer")
            SetTimer(This.foregroundRefreshTimer, 0)
        This.livePreviewsPaused := true
        This.previewGeneration += 1
        if This.HasOwnProp("pausedPreviewReleaseTimer")
            SetTimer(This.pausedPreviewReleaseTimer, 0)
        for hwnd, thumb in This.ThumbWindows.OwnProps()
            try thumb["Thumbnail"].Close()
        ProgramLog.Add("Live previews released on " reason)
        ProgramLog.Flush()
    }

    EVE_WIN_Created(Win_Hwnd, Win_Title) {
        This.debugToolTipText .= "Creating thumbnail for " Win_Title "`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
        ; Saved client geometry is restored by the queue before the stability wait.
        
        ;Creates the Thumbnail and stores the EVE Hwnd in the array
        If This.ThumbWindows.HasProp(Win_Hwnd)
            return
        This.UpdateWindowGroupsOnTitleChange(Win_Hwnd, Win_Title)
        try {
        This.ThumbWindows.%Win_Hwnd% := This.Create_Thumbnail(Win_Hwnd, Win_Title)
        if This.usageStatistics {
            This.usageStatistics.characterLaunches += 1
            This.usageStatistics.Attribute("characterLaunches", Win_Title)
        }
        This.ThumbHwnd_EvEHwnd[This.ThumbWindows.%Win_Hwnd%["Window"].Hwnd] := Win_Hwnd
        This.ThumbWindows.%Win_Hwnd%["Window"].OldTitle := "EVE"

        ;if the User is in character selection screen
        if (This.ThumbWindows.%Win_Hwnd%["Window"].Title = "EVE") {
            This.SetThumbnailText[Win_Hwnd] := Win_Title
            This.ShiftThumbs(Win_Hwnd)
            return
        }  
        ;if the user loged in into a Character then move the Thumbnail to the right possition 
        else If (This.ThumbnailPositions.Has(Win_Title)) {
            This.SetThumbnailText[Win_Hwnd] := Win_Title
            rect := This.ThumbnailPositions[Win_Title]
            This.ThumbMove( rect["x"],
                            rect["y"],
                            rect["width"],
                            rect["height"],
                            This.ThumbWindows.%Win_Hwnd% )

            This.LayoutThumbnailBorders(This.ThumbWindows.%Win_Hwnd%)
            This.Update_Thumb(false, This.ThumbWindows.%Win_Hwnd%["Window"].Hwnd)
            This.ReflowOverlappingUnsavedThumbnails()
            If ((This.HideThumbnailsOnLostFocus && WinActive(This.EVEExe)) || (!This.HideThumbnailsOnLostFocus)) {
                This.ShowThumb(Win_Hwnd, "Show")
            }
        }
        else {
            This.SetThumbnailText[Win_Hwnd] := Win_Title  ; No saved position, still set the label
            if WinExist(This.EVEExe " ahk_id " Win_Hwnd)
                This.ShiftThumbs(Win_Hwnd, true)
        }

        This.ThumbClickThrough(This.ThumbWindows.%Win_Hwnd%) ; If click through active, enable for new thumbnails
        This.RegisterNonEVEHotkeys()
        This.RegisterHotkeys(Win_Title)
        } catch as err {
            This.DisposePreview(Win_Hwnd)
            throw err
        }
    }

    DisposePreview(hwnd) {
        previousCritical := A_IsCritical
        Critical
        try {
            if !This.ThumbWindows.HasProp(hwnd)
                return
            thumb := This.ThumbWindows.%hwnd%
            thumb["Thumbnail"].Close()
            if This.ThumbHwnd_EvEHwnd.Has(thumb["Window"].Hwnd)
                This.ThumbHwnd_EvEHwnd.Delete(thumb["Window"].Hwnd)
            ; Timers must stop finding this preview before any owned GUI is destroyed.
            This.ThumbWindows.DeleteProp(hwnd)
        } finally {
            Critical(previousCritical)
        }
        for key, obj in thumb
            if key != "Thumbnail"
                try obj.Destroy()
    }

    ; Both shifting options share direction, spacing, collision checks and monitor bounds.
    ReflowOverlappingUnsavedThumbnails() {
        if !This.ShiftThumbsForLoggedInCharacters || !This.ShiftThumbsCollisionCheck
            return
        previousCritical := A_IsCritical
        Critical
        try {
            for hwnd, thumb in This.ThumbWindows.Clone().OwnProps() {
                title := thumb["Window"].Title
                if This.ThumbnailPositions.Has(title) || This.CleanTitle(title) = "" || title = "Char Screen"
                    continue
                if !WinExist(This.EVEExe " ahk_id " hwnd)
                    continue
                rect := Buffer(16, 0)
                if !DllCall("GetWindowRect", "Ptr", thumb["Window"].Hwnd, "Ptr", rect)
                    continue
                x := NumGet(rect, 0, "Int"), y := NumGet(rect, 4, "Int")
                if This.CheckCollisions(x, y, NumGet(rect, 8, "Int") - x, NumGet(rect, 12, "Int") - y, thumb["Window"].Hwnd)
                    This.ShiftThumbs(hwnd, true)
            }
        } finally Critical(previousCritical)
    }

    ShiftThumbs(Win_Hwnd, loggedInCharacter := false) {
        previousCritical := A_IsCritical
        Critical
        try This.PlaceShiftedThumbnail(Win_Hwnd, loggedInCharacter)
        finally Critical(previousCritical)
    }

    PlaceShiftedThumbnail(Win_Hwnd, loggedInCharacter := false) {
        enabled := loggedInCharacter ? This.ShiftThumbsForLoggedInCharacters : This.ShiftThumbsForLoginScreen
        if !enabled
            return

        static nextPosX := "", nextPosY := ""
        step_x := This.ShiftThumbHorizontalStep
        step_y := This.ShiftThumbVerticalStep

        if step_x = 0 || !IsInteger(step_x)
            step_x := This.ThumbnailStartLocation["width"]
        if step_y = 0 || !IsInteger(step_y)
            step_y := This.ThumbnailStartLocation["height"]
        
        switch This.ShiftThumbsDirection {
            case 2, 7:
                step_y := -step_y
            case 3, 6:
                step_x := -step_x
            case 4, 8:
                step_x := -step_x
                step_y := -step_y
        }

        ; Bounds of the monitor holding the start location (may have negative coords)
        This.GetMonitorBounds(This.ThumbnailStartLocation["x"], This.ThumbnailStartLocation["y"], &monL, &monT, &monR, &monB)

        ; Clamp the start location so the first thumbnail fits fully on that monitor
        startX := Max(monL, Min(Integer(This.ThumbnailStartLocation["x"]), monR - Integer(This.ThumbnailStartLocation["width"])))
        startY := Max(monT, Min(Integer(This.ThumbnailStartLocation["y"]), monB - Integer(This.ThumbnailStartLocation["height"])))

        ; if ShiftThumbsCollisionCheck enabled checks position of all thumbnails and tries to avoid collision
        ; if we have collision check enabled we can reset nextPos so we start checking from beginning
        if This.ShiftThumbsCollisionCheck {
            obstacles := This.ThumbnailPlacementObstacles(This.ThumbWindows.%Win_Hwnd%["Window"].Hwnd)
            nextPosX := startX
            nextPosY := startY
            Collision := This.CheckCollisions(nextPosX, nextPosY, This.ThumbnailStartLocation["width"], This.ThumbnailStartLocation["height"], This.ThumbWindows.%Win_Hwnd%["Window"].Hwnd, obstacles)
        }
        ; Reset after all clients close (or all login screens close when only their shifting is enabled).
        else if This.allLoginClosed || nextPosX = "" {
            nextPosX := startX
            nextPosY := startY
            This.allLoginClosed := false
            Collision := 0
        }
        else
            Collision := 1

        while Collision {
            ; Horizontal -> Vertical
            if This.ShiftThumbsDirection <= 4 {
                nextPosX += step_x
                if nextPosX + This.ThumbnailStartLocation["width"] > monR || nextPosX < monL {
                    nextPosX := startX
                    nextPosY += step_y
                    ; if end of screen reached, return to the default position
                    if nextPosY + This.ThumbnailStartLocation["height"] > monB || nextPosY < monT {
                        ProgramLog.Add("No free thumbnail position in the configured shift grid", "WARN")
                        return false
                    }
                }
            }
            ; Vertical -> Horizontal
            else {
                nextPosY += step_y
                if nextPosY + This.ThumbnailStartLocation["height"] > monB || nextPosY < monT {
                    nextPosY := startY
                    nextPosX += step_x
                    ; if end of screen reached, return to the default position
                    if nextPosX + This.ThumbnailStartLocation["width"] > monR || nextPosX < monL {
                        ProgramLog.Add("No free thumbnail position in the configured shift grid", "WARN")
                        return false
                    }
                }
            }

            Collision := This.CheckCollisions(nextPosX, nextPosY, This.ThumbnailStartLocation["width"], This.ThumbnailStartLocation["height"], This.ThumbWindows.%Win_Hwnd%["Window"].Hwnd, IsSet(obstacles) ? obstacles : [])
        }

        This.ThumbMove( nextPosX,
                        nextPosY,
                        This.ThumbnailStartLocation["width"],
                        This.ThumbnailStartLocation["height"],
                        This.ThumbWindows.%Win_Hwnd%)

    }

    ThumbnailRecoveryMonitors() => ThumbnailRecovery.Monitors()

    RecoverOffscreenThumbnails(*) {
        monitors := This.ThumbnailRecoveryMonitors()
        recovered := 0
        previousCritical := A_IsCritical, previousHidden := A_DetectHiddenWindows
        Critical
        DetectHiddenWindows(true)
        try {
            for hwnd, thumb in This.ThumbWindows.OwnProps() {
                window := thumb["Window"]
                try WinGetPos(&x, &y, &width, &height, window.Hwnd)
                catch TargetError
                    continue
                target := ThumbnailRecovery.Position(x, y, width, height, monitors)
                if !target || (target.x = x && target.y = y)
                    continue
                ; Move all overlays by the same offset without resizing or showing them.
                windows := This.CaptureThumbnailDragWindows(hwnd, false)
                This.MoveThumbnailDragWindows(windows, target.x - x, target.y - y)
                try WinGetPos(&x, &y, &width, &height, window.Hwnd)
                catch TargetError
                    continue
                if window.Title != "" && window.Title != "EVE"
                    This.ThumbnailPositions[window.Title] := [x, y, width, height]
                recovered++
            }
            if recovered
                ProgramLog.Add("Recovered " recovered " off-screen thumbnails")
        } finally {
            DetectHiddenWindows(previousHidden)
            Critical(previousCritical)
        }
        return recovered
    }

    ; Returns the bounds of the monitor containing (x, y), or the nearest one if the point is off every monitor
    GetMonitorBounds(x, y, &left, &top, &right, &bottom) {
        x := Integer(x), y := Integer(y)
        bestDist := ""
        Loop MonitorGetCount() {
            MonitorGet(A_Index, &l, &t, &r, &b)
            dx := x < l ? l - x : (x >= r ? x - r + 1 : 0)
            dy := y < t ? t - y : (y >= b ? y - b + 1 : 0)
            dist := dx * dx + dy * dy
            if (bestDist = "" || dist < bestDist) {
                bestDist := dist
                left := l, top := t, right := r, bottom := b
            }
        }
    }

    ; Checks collisions for the new thumbnail position
    ThumbnailPlacementObstacles(ThumbHwnd) {
        obstacles := []
        for EvEHwnd, ThumbObj in This.ThumbWindows.OwnProps() {
            hwnd := ThumbObj["Window"].Hwnd
            if hwnd = ThumbHwnd
                continue
            rect := Buffer(16, 0)
            if !DllCall("GetWindowRect", "Ptr", hwnd, "Ptr", rect)
                continue
            obstacles.Push([NumGet(rect, 0, "Int"), NumGet(rect, 4, "Int"), NumGet(rect, 8, "Int"), NumGet(rect, 12, "Int")])
        }
        ; A source with a saved position can still be waiting for DWM startup.
        ; Reserve that rectangle before unsaved previews claim it.
        for hwnd in WinGetList(This.EVEExe) {
            if This.ThumbWindows.HasOwnProp(hwnd)
                continue
            try title := WinGetTitle(hwnd)
            catch TargetError
                continue
            if !This.ThumbnailPositions.Has(title)
                continue
            rect := This.ThumbnailPositions[title]
            obstacles.Push([rect["x"], rect["y"], rect["x"] + rect["width"], rect["y"] + rect["height"]])
        }
        return obstacles
    }

    CheckCollisions(x1, y1, w1, h1, ThumbHwnd, obstacles?) {
        if !This.ShiftThumbsCollisionCheck
            return false
        if !IsSet(obstacles)
            obstacles := This.ThumbnailPlacementObstacles(ThumbHwnd)
        for rect in obstacles
            if x1 < rect[3] && rect[1] < x1 + w1 && y1 < rect[4] && rect[2] < y1 + h1
                return true
        return false
    }

    ;if a EVE Window got closed this destroyes the Thumbnail and frees the memory.
    EvEWindowDestroy(hwnd?, WinTitle?, preserveGroups := false) {
        try {
            if IsSet(WinTitle)
                This.debugToolTipText .= "Destroying thumbnail for " WinTitle "`n"
            else if IsSet(hwnd)
                This.debugToolTipText .= "Destroying thumbnail for hwnd " hwnd "`n"
            else
                This.debugToolTipText .= "Destroying thumbnail for unknown window`n"

            SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)

            if (IsSet(hwnd) && This.ThumbWindows.HasProp(hwnd)) {
                This.CleanupClosedPreview(hwnd, preserveGroups)
                Return
            }
            ; A failed cleanup must not prevent other closed clients from being removed.
            for Win_Hwnd, v in This.ThumbWindows.Clone().OwnProps() {
                if (!WinExist("Ahk_Id " Win_Hwnd)) {
                    try This.CleanupClosedPreview(Win_Hwnd)
                    catch as err
                        ProgramLog.Error(err, "Closed preview cleanup hwnd=" Win_Hwnd)
                }
            }
        } finally {
            This.DestroyThumbnailsToggle := 1
        }
    }

    CleanupClosedPreview(hwnd, preserveGroups := false) {
        hwnd := Integer(hwnd) ; OwnProps yields strings; interaction/group maps use numeric HWNDs.
        title := This.ThumbWindows.%hwnd%["Window"].Title
        ; Do not redraw borders or query a closed client while removing groups.
        This.DisposePreview(hwnd)
        if !preserveGroups
            This.ForgetWindowGroups(hwnd)
        if This.HidedThumbs.Has(hwnd)
            This.HidedThumbs.Delete(hwnd)
        This.previewQueue.Remove(hwnd)
        This.BorderActive := 0
        if This.monitoringInitialized && This.monitoredChars.Has(title)
            This.stopLogMonitoring(title)
    }
    
    ActivateEVEWindow(hwnd?, title?) {   
        ; If the user clicks the Thumbnail then hwnd stores the Thumbnail Hwnd. Here the Hwnd gets changed to the contiguous EVE window hwnd
        if (IsSet(hwnd) && This.ThumbHwnd_EvEHwnd.Has(hwnd)) {
            hwnd := WinExist(This.ThumbHwnd_EvEHwnd[hwnd])
            title := WinGetTitle("Ahk_id " hwnd)
        }
        ;if the user presses the Hotkey 
        Else if (IsSet(title)) {
            hwnd := WinExist(title " Ahk_exe exefile.exe")
        }
        if !IsSet(hwnd) || !hwnd {
            This.debugToolTipText .= "ActivateEVEWindow: hwnd not found for " (title ?? "") "`n"
            SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
            return
        }
        ; called with a raw EVE hwnd: look the title up for the position checks below
        if !IsSet(title) {
            try title := WinGetTitle("Ahk_id " hwnd)
            catch
                title := ""
        }
        ; return when the user tries to bring a window to foreground which is already in foreground 
        if (WinActive("Ahk_id " hwnd)) {
            This.EndActivation("already-active")
            return true
        }

        ; A request is not proof of foreground focus. Keep only a short-lived
        ; candidate; the group lookup still uses its configured retry budget.
        This.EndActivation("superseded")
        This.pendingEVEActivation := {hwnd: hwnd, started: ProgramLog.Start(), source: This._GetForegroundHwnd(), expires: A_TickCount + 250, character: title}
        if This.usageStatistics {
            This.usageStatistics.switchesRequested += 1
            This.usageStatistics.Attribute("switchesRequested", title)
        }
        ProgramLog.Add("Activation requested; target=" hwnd "; source=" This.pendingEVEActivation.source)

        If (DllCall("IsIconic", "UInt", hwnd)) {
            if This.AlwaysMaximize || This.ClientSavedMaximized(title) {
                ; Maximize
                This.ShowWindowAsync(hwnd, 3)
            }
            else {
                ; Restore
                This.ShowWindowAsync(hwnd)          
            }
        }
        Else {    
            ; Use the virtual key to trigger the internal Hotkey.        
            This.ActivateHwnd := hwnd
            ; This key only signals our foreground handler. SendEvent's normal
            ; delay holds that handler back while the user's next key can
            ; already reach the old client. Preserve the caller's send settings.
            previousDelay := A_KeyDelay, previousDuration := A_KeyDuration
            SetKeyDelay(-1, -1)
            try SendEvent("{Blind}{" Main_Class.virtualKey "}")
            finally SetKeyDelay(previousDelay, previousDuration)
        }

        if !This.WinActivationHistory.Length || This.WinActivationHistory[This.WinActivationHistory.Length] != hwnd {
            This.WinActivationHistory.Push(hwnd)
            if This.WinActivationHistory.Length > 1000 ; Reset while retaining the active window
                This.WinActivationHistory := [hwnd]
        }

        This.hitThis()

        ;Sets the timer to minimize client if the user enable this.
        if (This.MinimizeInactiveClients) {
            This.wHwnd := hwnd
            SetTimer(This.timer, -This.MinimizeDelay)
        }
        This._ObserveEVEActivation(This._GetForegroundHwnd())
        return true ; Activation requested; foreground focus may still be pending.
    }

    ; True if client position tracking is on and the client was saved as maximized
    ClientSavedMaximized(title) {
        if !This.TrackClientPossitions || title = ""
            return false
        pos := This.ClientPossitions[title]
        return pos && pos.Get("IsMaximized", 0)
    }

    ;The function for the Internal Hotkey to bring a not minimized window in foreground 
    ActivateForgroundWindow(*) {
        ; 2 attempts for brining the window in foreground 
        try {
            if !(DllCall("SetForegroundWindow", "UInt", This.ActivateHwnd)) {
                DllCall("SetForegroundWindow", "UInt", This.ActivateHwnd)
            }

                ;If the user has selected to always maximize. this prevents wrong sized windows on heavy load.
            if (This.AlwaysMaximize || This.ClientSavedMaximized(WinGetTitle("Ahk_id " This.ActivateHwnd))) && WinGetMinMax("ahk_id " This.ActivateHwnd) = 0
                This.ShowWindowAsync(This.ActivateHwnd, 3)
        }       
        This._ObserveEVEActivation(This._GetForegroundHwnd())
        Return
    }





    ; Minimize All windows after Activting one with the exception of Titels in the DontMinimize Wintitels
    ; gets called by the timer to run async
    EVEMinimize() {
        for EveHwnd, GuiObj in This.ThumbWindows.OwnProps() {
            ThumbHwnd := GuiObj["Window"].Hwnd
            try
                WinTitle := WinGetTitle("Ahk_Id " EveHwnd)
            catch
                continue

            ; if (EveHwnd = This.wHwnd || Dont_Minimze_Enum(EveHwnd, WinTitle) || WinTitle == "EVE" || WinTitle = "")
            if (EveHwnd = This.wHwnd || Dont_Minimze_Enum(EveHwnd, WinTitle))
                continue
            else {
                ; Just to make sure its not minimizeing the active Window
                if !(EveHwnd = WinExist("A")) {
                    This.ShowWindowAsync(EveHwnd, 11)                    
                }
            }
        }
        ;to check which names are in the list that should not be minimized
        Dont_Minimze_Enum(hwnd, EVEwinTitle) {
            WinTitle := EVEwinTitle
            if !(WinTitle = "EVE") {
                for k in This.Dont_Minimize_Clients {
                    value := k
                    if value == WinTitle
                        return 1
                }
                return 0
            }
        }
    }

    ; Function t move the Thumbnails into the saved positions from the user
    ThumbMove(x := "", y := "", Width := "", Height := "", GuiObj := "") {
        if GuiObj = ""
            return
        for Names, Obj in GuiObj {
            if Names = "Thumbnail" || WinGetProcessName(Obj.Hwnd) = "exefile.exe"
                continue
            WinMove(x, y, Width, Height, Obj.Hwnd)
        }
        This.LayoutThumbnailBorders(GuiObj)
    }

    ;Saves the possitions of all Windows and stores
    ; Restore minimized clients sequentially, without blocking the tray command
    ; or holding a hotkey thread during focus and placement changes.
    Client_Possitions() {
        if This.HasOwnProp("positionJob") && This.positionJob
            return
        job := {windows: WinGetList(This.EVEExe), index: 0, profile: This.LastUsedProfile, pending: 0}
        This.positionJob := job
        This.ContinuePositions(job)
    }

    ContinuePositions(job) {
        if This.positionJob != job
            return
        if This.LastUsedProfile != job.profile {
            This.positionJob := 0
            return
        }
        if job.pending {
            item := job.pending
            if WinExist(This.EVEExe " ahk_id " item.hwnd) {
                if !item.settling && WinActive("ahk_id " item.hwnd) {
                    item.settling := true
                    SetTimer(ObjBindMethod(This, "ContinuePositions", job), -200)
                    return
                }
                if !item.settling && A_TickCount < item.deadline {
                    SetTimer(ObjBindMethod(This, "ContinuePositions", job), -25)
                    return
                }
                if item.settling
                    try This.RecordPosition(item.hwnd, item.title)
            }
            job.pending := 0
        }
        while job.index < job.windows.Length {
            hwnd := job.windows[++job.index]
            try {
                title := WinGetTitle(hwnd)
                if title = "EVE" || !WinExist(This.EVEExe " ahk_id " hwnd)
                    continue
                if DllCall("IsIconic", "Ptr", hwnd) {
                    This.ShowWindowAsync(hwnd)
                    job.pending := {hwnd: hwnd, title: title, deadline: A_TickCount + 2000, settling: false}
                    SetTimer(ObjBindMethod(This, "ContinuePositions", job), -25)
                    return
                }
                This.RecordPosition(hwnd, title)
            } catch TargetError
                continue
        }
        This.positionJob := 0
        SetTimer(This.Save_Settings_Delay_Timer, -200)
    }

    RecordPosition(hwnd, title) {
        if WinGetTitle(hwnd) != title || DllCall("IsIconic", "Ptr", hwnd)
            return
        WinGetPos(&x, &y, &width, &height, hwnd)
        This.ClientPossitions[title] := [x, y, width, height, DllCall("IsZoomed", "Ptr", hwnd) ? 1 : 0]
    }

    ;Restore the clients to the saved positions 
    RestoreClientPossitions(hwnd, title) {              
        if (This.TrackClientPossitions) {
            if ( This.TrackClientPossitions && This.ClientPossitions[title] ) {  
                if (DllCall("IsIconic", "UInt", hwnd) && This.ClientPossitions[title]["IsMaximized"] || DllCall("IsZoomed", "UInt", hwnd) && This.ClientPossitions[title]["IsMaximized"])  {
                    This.SetWindowPlacement(hwnd,This.ClientPossitions[title]["x"], This.ClientPossitions[title]["y"],
                    This.ClientPossitions[title]["width"], This.ClientPossitions[title]["height"], 9 )
                    This.ShowWindowAsync(hwnd, 3)
                    Return 
                }
                else if (DllCall("IsIconic", "UInt", hwnd) && !This.ClientPossitions[title]["IsMaximized"] || DllCall("IsZoomed", "UInt", hwnd) && !This.ClientPossitions[title]["IsMaximized"])  {
                    This.SetWindowPlacement(hwnd,This.ClientPossitions[title]["x"], This.ClientPossitions[title]["y"],
                    This.ClientPossitions[title]["width"], This.ClientPossitions[title]["height"], 9 )
                    This.ShowWindowAsync(hwnd, 4)
                    Return 
                }
                else if ( This.ClientPossitions[title]["IsMaximized"]) {
                    This.SetWindowPlacement(hwnd,This.ClientPossitions[title]["x"], This.ClientPossitions[title]["y"],
                    This.ClientPossitions[title]["width"], This.ClientPossitions[title]["height"] )
                    This.ShowWindowAsync(hwnd, 3)                    
                    Return 
                }    
                else if ( !This.ClientPossitions[title]["IsMaximized"]) {
                    This.SetWindowPlacement(hwnd,This.ClientPossitions[title]["x"], This.ClientPossitions[title]["y"],
                    This.ClientPossitions[title]["width"], This.ClientPossitions[title]["height"], 4 )
                    This.ShowWindowAsync(hwnd, 4) 
                    Return 
                }                  
            }
        }
    }

    CreateNonEVEAppsList() {
        This.NonEVEAppsList := [], seen := Map()
        apps := This.NonEVEHotkeys
        for i, _ in apps["exe"]
            if !AppIsInArray(apps["exe"][i], apps["title"][i])
                This.NonEVEAppsList.Push(Map("exe", apps["exe"][i], "title", apps["title"][i]))
        
        for _, group in This.NonEVEGroups
            for i, exe in group["exe"]
                if !AppIsInArray(exe, group["title"][i])
                    This.NonEVEAppsList.Push(Map("exe", exe, "title", group["title"][i]))

        AppIsInArray(exe, title) {
            if !seen.Has(exe)
                seen[exe] := Map()
            if seen[exe].Has(title)
                return true
            seen[exe][title] := true
            return false
        }
    }

    ; Build only for large lists in exact title mode. Preserve native selector
    ; semantics for paths, special criteria and other match modes.
    ApplicationWindows(count) {
        if count < 16 || A_TitleMatchMode != 3
            return 0
        apps := Map(), processes := Map()
        apps.CaseSense := "Off"
        for hwnd in WinGetList() {
            try {
                pid := WinGetPID(hwnd)
                if !processes.Has(pid)
                    processes[pid] := WinGetProcessName(hwnd)
                exe := processes[pid]
                if !apps.Has(exe)
                    apps[exe] := {first: hwnd, titles: Map()}
                title := WinGetTitle(hwnd)
                if !apps[exe].titles.Has(title)
                    apps[exe].titles[title] := hwnd
            } catch {
                ; A closing or protected process may not be queryable.
                continue
            }
        }
        return apps
    }

    ApplicationTarget(exe, title, apps := 0) {
        if !apps || InStr(exe, "\") || InStr(exe, "/") || InStr(title, "ahk_") || InStr(exe, "ahk_")
            return WinExist((title = "" ? "" : title " ") "ahk_exe " exe)
        if !apps.Has(exe)
            return 0
        return title = "" ? apps[exe].first : apps[exe].titles.Get(title, 0)
    }

    UpdateActiveNonEVEApps() {
        active := [], apps := This.ApplicationWindows(This.NonEVEAppsList.Length)
        for app in This.NonEVEAppsList
            if hwnd := This.ApplicationTarget(app["exe"], app["title"], apps)
                active.Push(hwnd)
        This.ActiveNonEVEApps := active
    }

    RegisterNonEVEGroups() {
        This.NonEVEGroupsL := []
        This.NonEVEGroupsInds := []
        directions := Map()
        index := 1

        This.debugToolTipText .= "Registering Non-EVE Groups`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)

        for _, group in This.NonEVEGroups {
            gr := group
            This.NonEVEGroupsL.Push(gr)
            This.NonEVEGroupsInds.Push(0)

            if gr.has("fkey") && gr["fkey"] != ""
                directions["Forward"] := gr["fkey"]
            if gr.has("bkey") && gr["bkey"] != ""
                directions["Backward"] := gr["bkey"]

            for direction in directions {
                HotIf ObjBindMethod(This, "AtLeastOneWinExist_", gr)
                try This.RegisterWindowHotkey(directions[direction], ObjBindMethod(This, "CycleNonEVEGroups", index, direction), "Non-EVE hotkey group " direction)
                catch ValueError as e
                    MsgBox(e.Message " --> " e.Extra " <-- in Non-EVE Applications - " This.LastUsedProfile " Non-EVE Hotkey Groups")
            }
            index += 1
            directions := Map()
        }
    }

    AtLeastOneWinExist_(group, *) {
        if HotkeyCapture.Active || This.SettingsEditingActive()
            return false
        apps := This.ApplicationWindows(group["exe"].Length)
        for i, exec in group["exe"]
            if This.ApplicationTarget(exec, group["title"][i], apps)
                return true
        return false
    }

    CycleNonEVEGroups(groupIndex, direction, *) {
        if This.IsWithinCycleHoldDelay()
            return
        
        group := This.NonEVEGroupsL[groupIndex]
        length := group["exe"].Length

        if This.KeepGroupsPositions || This.KeepPosAfterQuickGroupTrigger {
            ; Trust stored index always — no re-sync ever
            index := This.NonEVEGroupsInds[groupIndex]
        } else if This.ResetPosAfterQuickGroupTrigger {
            index := 0
            This.ResetPosAfterQuickGroupTrigger := false
        } else {
            try {
                exec := WinGetProcessName("A")
                title := WinGetTitle("A")
                index := IsActiveWinInGroup(exec, title, group)
            }
            catch
                index := 0
        }

        index := DirectionHandler(direction, index, length)
    
        if !length || HotkeyCapture.Active || This.SettingsEditingActive()
            return
        apps := This.ApplicationWindows(length)
        loop length {
            exe := group["exe"][index], targetTitle := group["title"][index]
            hwnd := This.ApplicationTarget(exe, targetTitle, apps)
            if hwnd && This.IsWinAllowed(hwnd) {
                ; Re-resolve the winner immediately before activation.
                if apps && This.ApplicationTarget(exe, targetTitle) != hwnd
                    return
                break
            }
            index := DirectionHandler(direction, index, length)
        }
        if !hwnd || !This.IsWinAllowed(hwnd)
            return
        try This.ActivateNonEVE(exe, targetTitle)
        catch
            return

        ; Only persist index when KeepGroupsPositions or KeepPosAfterQuickGroupTrigger is on
        if This.KeepGroupsPositions || This.KeepPosAfterQuickGroupTrigger {
            This.KeepPosAfterQuickGroupTrigger := false
            This.NonEVEGroupsInds[groupIndex] := index
        }

        ; Get new index by specified direction
        DirectionHandler(direction, index, length) {
            if (direction == "Forward") {
                index += 1
                if index > length
                    index := 1
            }
            else if (direction == "Backward") {
                index -= 1
                if (index <= 0)
                    index := length
            }
            return index
        }

        IsActiveWinInGroup(exe, title, group) {
            for i, exec in group["exe"] {
                if exec = exe && ((group["title"][i] != "" && group["title"][i] = title  || group["title"][i])== "")
                    return i
            }
            return 0
        }
    }

    RegisterNonEVEHotkeys() {
        This.debugToolTipText .= "Registering Non-EVE Hotkeys`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
        apps := This.NonEVEHotkeys
        for i, _ in apps["exe"] {
            if !apps["hotkey"].Has(i) || apps["hotkey"][i] = ""
                continue
            HotIf ObjBindMethod(This, "OnWinExist_", apps["exe"][i], apps["title"][i])
            try This.RegisterWindowHotkey(apps["hotkey"][i], ObjBindMethod(This, "ActivateNonEVE", apps["exe"][i], apps["title"][i]), "Non-EVE application")
            catch ValueError as e
                MsgBox(e.Message " --> " e.Extra " <-- in Non-EVE Applications - " This.LastUsedProfile " - Non-EVE Hotkeys")
        }
    }

    OnWinExist_(exe, title, *) {
        if HotkeyCapture.Active || This.SettingsEditingActive()
            return false
        return This.ApplicationTarget(exe, title)
    }

    ActivateNonEVE(exe, title, *) {
        This.EndActivation("non-eve")
        hwnd := This.ApplicationTarget(exe, title)
        if !hwnd || WinActive("Ahk_id " hwnd)
            return

        if (DllCall("IsIconic", "UInt", hwnd)) {
            This.ShowWindowAsync(hwnd) ; Restore
        }
        else { ; Use the virtual key to trigger the internal Hotkey.
            This.ActivateHwnd := hwnd
            SendEvent("{Blind}{" Main_Class.virtualKey "}")
        }

        This.hitThis()

        ;Sets the timer to minimize client if the user enable this.
        if This.MinimizeInactiveClients {
            This.wHwnd := hwnd
            SetTimer(This.timer, -This.MinimizeDelay)
        }
    }
    
    ;*WinApi Functions
    ;Gets the normal possition from the Windows. Not to use for Maximized Windows 
    GetWindowPlacement(hwnd) {
        DllCall("User32.dll\GetWindowPlacement", "Ptr", hwnd, "Ptr", WP := Buffer(44))
        Lo := NumGet(WP, 28, "Int")        ; X coordinate of the upper-left corner of the window in its original restored state
        To := NumGet(WP, 32, "Int")        ; Y coordinate of the upper-left corner of the window in its original restored state
        Wo := NumGet(WP, 36, "Int") - Lo   ; Width of the window in its original restored state
        Ho := NumGet(WP, 40, "Int") - To   ; Height of the window in its original restored state

        CMD := NumGet(WP, 8, "Int") ; ShowCMD
        flags := NumGet(WP, 4, "Int")  ; flags
        MinX := NumGet(WP, 12, "Int")
        MinY := NumGet(WP, 16, "Int")
        MaxX := NumGet(WP, 20, "Int")
        MaxY := NumGet(WP, 24, "Int")
        WP := ""

        return { X: Lo, Y: to, W: Wo, H: Ho , cmd: CMD, flags: flags, MinX: MinX, MinY: MinY, MaxX: MaxX, MaxY: MaxY }
    }

    ;Moves the window to the given possition immediately
    SetWindowPlacement(hwnd:="", X:="", Y:="", W:="", H:="", action := 9) {
        ;hwnd := hwnd = "" ? WinExist("A") : hwnd
        DllCall("User32.dll\GetWindowPlacement", "Ptr", hwnd, "Ptr", WP := Buffer(44))
        Lo := NumGet(WP, 28, "Int")        ; X coordinate of the upper-left corner of the window in its original restored state
        To := NumGet(WP, 32, "Int")        ; Y coordinate of the upper-left corner of the window in its original restored state
        Wo := NumGet(WP, 36, "Int") - Lo   ; Width of the window in its original restored state
        Ho := NumGet(WP, 40, "Int") - To   ; Height of the window in its original restored state
        L := X = "" ? Lo : X               ; X coordinate of the upper-left corner of the window in its new restored state
        T := Y = "" ? To : Y               ; Y coordinate of the upper-left corner of the window in its new restored state
        R := L + (W = "" ? Wo : W)         ; X coordinate of the bottom-right corner of the window in its new restored state
        B := T + (H = "" ? Ho : H)         ; Y coordinate of the bottom-right corner of the window in its new restored state

        NumPut("UInt",action,WP,8)
        NumPut("UInt",L,WP,28)
        NumPut("UInt",T,WP,32)
        NumPut("UInt",R,WP,36)
        NumPut("UInt",B,WP,40)
        
        Return DllCall("User32.dll\SetWindowPlacement", "Ptr", hwnd, "Ptr", WP)
    }


    ShowWindowAsync(hWnd, nCmdShow := 9) {
        ProgramLog.Count("window-show-command-" nCmdShow)
        result := DllCall("ShowWindowAsync", "Ptr", hWnd, "Int", nCmdShow)
        if !result
            ProgramLog.Add("ShowWindowAsync failed; hwnd=" hWnd "; command=" nCmdShow "; lastError=" A_LastError, "WARN")
        return result
    }
    GetActiveWindow() {
        Return DllCall("GetActiveWindow", "Ptr")
    }
    SetActiveWindow(hWnd) {
        Return DllCall("SetActiveWindow", "Ptr", hWnd)
    }
    SetFocus(hWnd) {
        Return DllCall("SetFocus", "Ptr", hWnd)
    }
    SetWindowPos(hWnd, x, y, w, h, hWndInsertAfter := 0, uFlags := 0x0020) {
        ; SWP_FRAMECHANGED 0x0020
        ; SWP_SHOWWINDOW 0x40
        Return DllCall("SetWindowPos", "Ptr", hWnd, "Ptr", hWndInsertAfter, "Int", x, "Int", y, "Int", w, "Int", h, "UInt", uFlags)
    }

    ;removes "EVE" from the Titel and leaves only the Character names
    CleanTitle(title) { ; More optimized than regex
        len := StrLen(title)
        if len >= 6 && SubStr(title, 1, 6) == "EVE - "
            return SubStr(title, 7)
        if title == "EVE"
            return ""
        return title
    }

    ; adds "EVE" to the titel
    AntiCleanTitle(title) {
        if title = "" || title = "EVE"
            return "EVE"
        len := StrLen(title)
        if len >= 6 && SubStr(title, 1, 6) == "EVE - "
            return title
        return "EVE - " title
    }

    ; Timer saves may be interrupted by switching or by a newer save. Work on
    ; an owned snapshot and verify it again before publishing under the lock.
    SaveDeferredSettings(*) {
        previous := A_IsCritical
        Critical(true)
        try snapshot := SettingsModel.Clone(This._JSON)
        finally Critical(previous)
        sample := ProgramLog.Start()
        serialized := JSON.Dump(snapshot, , "    ")
        ProgramLog.Finish("configuration.prepare", sample)
        This.SaveJsonToFile("", snapshot, serialized)
    }

    SaveJsonToFile(savePath := "", snapshot := 0, prepared := "") {
        canonical := savePath = "" && This.HasOwnProp("settingsBaseline")
        if savePath = ""
            savePath := A_ScriptDir "\EVE-X-Preview.json"
        lock := SettingsFileLock(A_ScriptDir)
        previousCritical := A_IsCritical
        Critical
        tempPath := savePath ".save.tmp"
        try {
            ProgramLog.Add("Saving settings; profile=" This.LastUsedProfile)
            if FileExist(tempPath)
                FileDelete(tempPath)
            sample := ProgramLog.Start()
            serializedSettings := snapshot && SettingsModel.Equal(snapshot, This._JSON, true)
                ? prepared : JSON.Dump(This._JSON, , "    ")
            ProgramLog.Finish("configuration.serialize", sample)
            sample := ProgramLog.Start()
            existed := !!FileExist(savePath)
            disk := canonical || existed ? SettingsStore.Read(savePath) : ""
            output := serializedSettings
            if canonical {
                if This.HasOwnProp("commitDisk") {
                    if !(This.commitDisk == disk)
                        throw SettingsServiceError("conflict", "The configuration changed during Apply.")
                } else if !(disk == This.settingsBaseline)
                    output := SettingsStore.Encode(SettingsStore.Reconcile(This.settingsBaseline, This._JSON, disk), disk)
                if output == serializedSettings
                    output := SettingsStore.Encode(This._JSON, disk, serializedSettings)
            }
            SettingsStore.Replace(savePath, output, disk, existed)
            if canonical
                This.settingsBaseline := serializedSettings
            ProgramLog.Finish("configuration.write", sample)
            ProgramLog.Add("Settings saved")
        } finally {
            Critical(previousCritical)
            lock.Dispose()
        }
        This.SettingsSaveCompleted(serializedSettings)
    }

    ; Thanks to SKAN
    GetProcessCreationTime(PID) {
        Local  hProcess, T1601 := 0,  ExitCode := 0
            ,  CT := 0,  XT := 0,  KT := 0,  UT := 0           ;  PROCESS_QUERY_LIMITED_INFORMATION := 0x1000

        If ! ( hProcess := DllCall("Kernel32\OpenProcess", "uint",0x1000, "uint",0, "uint",PID, "ptr") )
            Return [0, 0, 0, 0, 0]

        DllCall("Kernel32\GetSystemTimeAsFileTime", "int64p",&T1601)
        , DllCall("Kernel32\GetProcessTimes", "ptr",hProcess, "int64p",&CT, "int64p",&XT, "int64p",&KT, "int64p",&UT)
        , DllCall("Kernel32\GetExitCodeProcess", "ptr",hProcess, "ptrp",&ExitCode)
        , DllCall("Kernel32\CloseHandle", "ptr",hProcess)          

        Return [ Round((KT / 10000000) + (UT / 10000000), 7)  ;  CPU Time (in seconds)
            , Round((T1601 - CT) / 10000000, 7 )           ;  Running  time: Seconds elapsed since creation time
            , Round(CT / 10000000, 7)                      ;  Creation time: Seconds elapsed since 1-Jan-1601 (UTC)
            , Round(XT / 10000000, 7)                      ;  Exit time:     Seconds elapsed since 1-Jan-1601 (UTC)
            , ExitCode ]                                   ;  will be 259 (STILL_ACTIVE) for running process
    }

    ; Stable insertion sort keeps equal process timestamps in Z order.
    CustomSort(arr, sortBy, ascending := true) {
        for i, item in arr {
            j := i
            while j > 1 && (ascending ? arr[j-1][sortBy] > item[sortBy] : arr[j-1][sortBy] < item[sortBy]) {
                arr[j] := arr[j-1]
                j--
            }
            arr[j] := item
        }
        return arr
    }

    QuickSort(arr, comp, low := 1, high := "") {
        if (high = "")
            high := arr.Length
        if (low >= high)
            return

        mid := Floor((low + high)/2)
        pivot := arr[mid]

        i := low
        j := high

        while (i <= j)
        {
            while (comp(arr[i], pivot) < 0)
                i++
            while (comp(arr[j], pivot) > 0)
                j--
            if (i <= j)
            {
                tmp := arr[i]
                arr[i] := arr[j]
                arr[j] := tmp
                i++
                j--
            }
        }

        if (low < j)
            This.QuickSort(arr, comp, low, j)
        if (i < high)
            This.QuickSort(arr, comp, i, high)
    }

    DontCloseWIn(WinTitle, hwnd) {
        for k in This.DontCloseClients {
            if k = WinTitle
                return 1
        }
        if (WinTitle = "EVE" && This.DontCloseOnLoginScreen)
            return 1
        ; Membership belongs to a client window, even before its new title is polled.
        if This.DontCloseDisabledClients && This.DisabledChars.Has(hwnd)
            return 1
        if This.DontCloseQuickGroupClients && This.QuickGroupChars.Has(hwnd)
            return 1
        return 0
    }

    ResolveChatLogsDirectory() {
        return This.ResolveLogsDirectory(This.chatLogsDirectory, This.gameLogsDirectory, "Chatlogs")
    }

    ResolveGameLogsDirectory() {
        return This.ResolveLogsDirectory(This.gameLogsDirectory, This.chatLogsDirectory, "Gamelogs")
    }

    ResolveLogsDirectory(configured, otherConfigured, folderName) {
        if Trim(configured) != ""
            return Trim(configured)
        SplitPath(RTrim(Trim(otherConfigured), "\/"), , &logsParent)
        candidates := [A_MyDocuments "\logs\" folderName, A_MyDocuments "\EVE\logs\" folderName]
        if logsParent != ""
            candidates.InsertAt(1, logsParent "\" folderName)
        for directory in candidates {
            if DirExist(directory)
                return directory
        }
        return A_MyDocuments "\EVE\logs\" folderName
    }

    startSystemTracking() {
        if !This.systemTrackingEnabled
            return
        This.systemLogMonitor := LocalChatMonitor(This)
        This.systemMonitorMethod := ObjBindMethod(This, "monitorCharacterSystems")
        This.systemMonitorExit := ObjBindMethod(This, "stopSystemTracking")
        OnExit(This.systemMonitorExit)
        SetTimer(This.systemMonitorMethod, Max(250, This.monitoringInterval))
        This.monitorCharacterSystems()
    }

    stopSystemTracking(*) {
        if This.HasOwnProp("systemMonitorMethod")
            SetTimer(This.systemMonitorMethod, 0)
        if This.HasOwnProp("systemLogMonitor")
            This.systemLogMonitor.Close()
        if This.HasOwnProp("systemMonitorExit")
            OnExit(This.systemMonitorExit, 0)
    }

    monitorCharacterSystems() {
        active := Map(), selection := This.MonitorSelection()
        for hwnd in WinGetList(This.EVEExe) {
            try title := WinGetTitle(hwnd)
            catch
                continue
            if title = "EVE"
                continue
            if selection && !selection.Has(title)
                continue
            active[title] := hwnd
        }
        started := A_TickCount
        try This.systemLogMonitor.Poll(active)
        finally ProgramLog.SlowOperation("Local chat polling", started)
    }

    getFilesList(force := false) {
        directory := This.ResolveGameLogsDirectory()
        if !This.HasOwnProp("gameLogDiscovery") || This.gameLogDiscoveryDirectory != directory {
            This.CloseGameLogDiscovery()
            This.gameLogDiscoveryDirectory := directory
            This.gameLogDiscovery := GameLogDiscovery(directory)
            This.gameLogDiscoveryExit := ObjBindMethod(This, "CloseGameLogDiscovery")
            OnExit(This.gameLogDiscoveryExit)
        }
        return This.gameLogDiscovery.Refresh(force)
    }

    CloseGameLogDiscovery(*) {
        if This.HasOwnProp("gameLogDiscovery") {
            This.gameLogDiscovery.Close()
            This.DeleteProp("gameLogDiscovery")
        }
        if This.HasOwnProp("gameLogDiscoveryExit") {
            OnExit(This.gameLogDiscoveryExit, 0)
            This.DeleteProp("gameLogDiscoveryExit")
        }
    }

    gameLogsMonitoring() {
        ; filename has structure
        ; YYYYMMDD_XXXXXX_CCCCCCCCCC.txt where
        ; First is date like: YYYYMMDD
        ; Second is some session? ID contains 6 digits: XXXXXX
        ; Third is character ID 10 digits: CCCCCCCCCC
        ; If character didn't logged in there is structure like:
        ; YYYYMMDD_XXXXXX.txt with same first 2 line explained before

        This.monitoredChars := Map()
        This.waitingMonitoringChars := Map()
        This.shootingChars := Map()
        This.flashMethod := Map()
        This.eventMethods := Map()

        This.dpsMonitoringEnabled := This.dpsMonitoring["incomingDPSEnabled"] || This.dpsMonitoring["outgoingDPSEnabled"]
        This.eventMonitoringEnabled := This.flashBorderEnabled || This.showEventText || EventSounds.AnyEnabled(This.monitoredEvents)
        if !This.gameLogsMonitoringEnabled || (!This.eventMonitoringEnabled && !This.dpsMonitoringEnabled)
            return

        eventPatterns := Map(
            ; "underAttackByPlayer", Map("pattern", "", "needRegex", 1, "checkNPC", 1),
            ; "underAttackByNPC", Map("pattern", "", "needRegex", 0, "checkNPC", 1),
            ; "engagedWithFactionBSNPC", Map("pattern", "", "needRegex", 0, "checkNPC", 1),
            ; "engagedWithOfficerNPC", Map("pattern", "", "needRegex", 0, "checkNPC", 1),
            ; "engagedWithCapitalNPC", Map("pattern", "", "needRegex", 0, "checkNPC", 1),
            "warpDisrupted", Map("pattern", "you!", "needRegex", 0),
            "fleetInvited", Map("pattern", "wants you to join their fleet", "needRegex", 0),
            "fleetWarped", Map("pattern", "Following .+? in warp", "needRegex", 1), ; Just following don't works because "following reasons"
            "fleetRegrouped", Map("pattern", "Regrouping", "needRegex", 0),
            "decloaked", Map("pattern", "cloak deactivates", "needRegex", 0),
            "convoRequest", Map("pattern", "is inviting you to a conversation", "needRegex", 0),
            "conduited", Map("pattern", "A Conduit Field activated by", "needRegex", 0),
            "gateJumped", Map("pattern", "(Jumping from|jumping to)", "needRegex", 1),
            "crystalBroke",Map("pattern", "deactivates due to the destruction", "needRegex", 0),
            "miningStopped", Map("pattern", "pale shadow of its former glory", "needRegex", 0),
            "miningBayIsFull", Map("pattern", "has completed operations", "needRegex", 0),
            "stoppedShooting", Map("pattern", "123456789abcdefg", "needRegex", 0), ; Placeholder pattern
            "undockedFromNPCStation", Map("pattern", "Undocking from", "needRegex", 0)
        )

        This.checkFactionNPCs := false
        This.checkOfficerNPCs := false
        This.checkCapitalNPCs := false
        This.checkGeneralNPCs := false
        This.anyNPCEngagmentEnabled := false
        This.playerEngagmentEnabled := false

        This.checkedNPCs := Map()
        This.enabledMonitoredEvents := Map() ; To check only enabled events
        for event, v in This.monitoredEvents {
            if This.eventMonitoringEnabled && v["enabled"] {
                if event = "engagedWithFactionBSNPC"
                    This.checkFactionNPCs := true
                else if event = "engagedWithOfficerNPC"
                    This.checkOfficerNPCs := true
                else if event = "engagedWithCapitalNPC"
                    This.checkCapitalNPCs := true
                else if event = "underAttackByNPC" {
                    This.checkGeneralNPCs := true
                    This.anyNPCEngagmentEnabled := true
                } else if event = "underAttackByPlayer" {
                    This.checkGeneralNPCs := true
                    This.playerEngagmentEnabled := true
                } else {
                    This.enabledMonitoredEvents[event] := This.monitoredEvents[event].Clone()
                    This.enabledMonitoredEvents[event]["pattern"] := eventPatterns[event]["pattern"]
                    This.enabledMonitoredEvents[event]["needRegex"] := eventPatterns[event]["needRegex"]
                    ; This.enabledMonitoredEvents[event]["checkNPC"] := eventPatterns[event]["checkNPC"]
                }
            }
        }
        This.checkNPCs := false
        if This.checkFactionNPCs || This.checkOfficerNPCs || This.checkCapitalNPCs || This.checkGeneralNPCs
            This.checkNPCs := true
        if This.checkNPCs {
            This.generalNPCs := NPCDatabase.General()
            This.factionNPCs := NPCDatabase.Faction()
            This.officerNPCs := NPCDatabase.Officer()
            This.capitalNPCs := NPCDatabase.Capital()
        }

        if !This.enabledMonitoredEvents.Count && !This.checkNPCs && !This.dpsMonitoringEnabled
            return
        This.eventMonitoringEnabled := This.enabledMonitoredEvents.Count || This.checkNPCs

        activeCharsToMonitor := Map(), ids := Map()
        ids.CaseSense := "Off"
        for name, id in This.charsIds
            if !ids.Has(name)
                ids[name] := id
        live := Map()
        for hwnd in WinGetList(This.EVEExe)
            try live[WinGetTitle(hwnd)] := true
        if This.monitorOnlySelectedChars {
            for title in This.charsToMonitor
                if live.Has(title)
                    activeCharsToMonitor[title] := ids.Get(title, 0)
        } else {
            for title in live
                if title != "EVE"
                    activeCharsToMonitor[title] := ids.Get(title, 0)
        }

        timer := -5000 ; Dynamic timer so we don't lag the PC if there is a lot of chars
        for charName, charId in activeCharsToMonitor {
            This.waitingMonitoringChars[charName] := ObjBindMethod(This, "startLogMonitoring", charName, charId)
            SetTimer(This.waitingMonitoringChars[charName], timer) ; Wait 5s to initialize file if program started in the middle of login
            timer -= 1000 ; Adding offset for each char to avoid lags if there is a lot of them
        }

        This.debugToolTipText .= "Initialized log monitoring for " activeCharsToMonitor.count " chars."
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
        This.monitoringInitialized := 1
        This.monitorMethod := ObjBindMethod(This, "monitorAllChars")
        SetTimer(This.monitorMethod, This.monitoringInterval) ; Poll every specified by user time
    }

    getCharNameFromFile(fileName) {
        try file := FileOpen(fileName, "r", "UTF-8")
        catch
            return "" ; A log may disappear between discovery and opening it.
        if !file
            return ""
        try return This.ReadGameLogCharacter(file)
        finally file.Close()
    }

    ReadGameLogCharacter(file) {
        try {
            header := StrSplit(file.Read(4096), "`n", "`r")
            if header.Length < 4
                return ""
            listener := header[3]
            session := header[4]
            if !RegExMatch(listener, "^\s*Listener:\s*(.+?)\s*$", &name)
                || !RegExMatch(session, "i)^\s*Session Started:\s*\d{4}\.\d{2}\.\d{2} \d{2}:\d{2}:\d{2}\s*$")
                return "" ; Keep the previous reader until the new header is ready.
            return This.AntiCleanTitle(name[1])
        } catch
            return ""
    }

    GameLogFileIdentity(file) {
        info := Buffer(52, 0)
        if !DllCall("GetFileInformationByHandle", "Ptr", file.Handle, "Ptr", info)
            return ""
        return NumGet(info, 28, "UInt") ":" NumGet(info, 44, "UInt") ":" NumGet(info, 48, "UInt")
    }

    MonitorSelection(clean := false) {
        if !This.monitorOnlySelectedChars
            return 0
        selected := Map()
        selected.CaseSense := "Off"
        for name in This.charsToMonitor
            selected[clean ? This.CleanTitle(name) : name] := true
        return selected
    }

    IsGameLogCharacterSelected(charName) {
        if This.HasOwnProp("pollSelection") && This.pollSelection
            return This.pollSelection.Has(This.CleanTitle(charName))
        if !This.monitorOnlySelectedChars
            return true
        character := This.CleanTitle(charName)
        for selected in This.charsToMonitor {
            if This.CleanTitle(selected) = character
                return true
        }
        return false
    }

    startLogMonitoring(charName, charId) {
        if This.waitingMonitoringChars.Has(charName)
            This.waitingMonitoringChars.Delete(charName)
        if !This.gameLogsMonitoringEnabled || !This.IsGameLogCharacterSelected(charName)
            return

        files := This.getFilesList()
        discovery := This.gameLogDiscovery
        foundFile := "", fileCharId := ""
        if charId {
            charId := String(charId)
            if !discovery.byId.Has(charId)
                return
            foundFile := discovery.byId[charId].path
            fileCharId := charId
        } else {
            ; At most one header per character ID, never the whole session archive.
            for path in files {
                name := discovery.headers.Get(path, "")
                ; Header names arrive from the worker; no archive-header I/O here.
                if name != charName
                    continue
                foundFile := path
                SplitPath(path, &baseName)
                RegExMatch(baseName, "_(\d+)\.txt$", &match)
                fileCharId := match[1]
                break
            }
        }
        if foundFile = ""
            return

        replacing := This.monitoredChars.Has(charName)
        if replacing {
            old := This.monitoredChars[charName]
            if old["fileName"] = foundFile && old.Get("discoveryGeneration", 0) = discovery.generation
                return ; Quiet sessions keep their reader, pending line and DPS state.
        }
        try file := FileOpen(foundFile, "r", "UTF-8")
        catch
            return
        if !file
            return
        try {
            identity := This.GameLogFileIdentity(file)
            if replacing && old["fileName"] = foundFile && identity != "" && old.Get("identity", "") = identity {
                old["discoveryGeneration"] := discovery.generation
                return
            }
            if This.ReadGameLogCharacter(file) != charName
                return ; New/incomplete/mismatched headers must not replace a valid reader.
            size := file.Length
            if replacing
                file.Seek(0) ; Read the new session's first updates on the next poll.
            else
                file.Seek(0, 2) ; Skip historical combat only on initial attachment.
            reader := Map("fileName", foundFile, "file", file, "size", replacing ? 0 : size,
                "pending", "", "identity", identity, "discoveryGeneration", discovery.generation)
            if This.dpsMonitoringEnabled
                reader["dps"] := DPSMeter(This.dpsMonitoring)
            if replacing
                old["file"].Close()
            This.monitoredChars[charName] := reader
            file := 0 ; Ownership transfers only after successful validation.
            if This.charsIds.Get(charName, 0) != fileCharId {
                This.charsIds[charName] := fileCharId
                SetTimer(This.Save_Settings_Delay_Timer, -200)
            }
            This.debugToolTipText .= (replacing ? "Switched monitoring: " : "Started monitoring: ") charName "`n"
            SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
        } finally {
            if IsObject(file)
                file.Close()
        }
    }

    stopLogMonitoring(charName) {
        if !This.monitoredChars.Has(charName)
            return
        This.monitoredChars[charName]["file"].Close() ; Closing file
        This.monitoredChars.Delete(charName)
        for hwnd, thumb in This.ThumbWindows.OwnProps() {
            if thumb["Window"].Title = charName
                This.updateThumbnailDPSText("", hwnd)
        }

        This.debugToolTipText .= "Stopped monitoring: " . charName . "`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)
    }

    monitorAllChars() {
        if This.HasOwnProp("gameLogPollBusy") && This.gameLogPollBusy
            return
        This.gameLogPollBusy := true
        started := A_TickCount
        try {
            ; Refresh once, then all readers share the same latest-session index.
            This.getFilesList()
            This.pollSelection := This.MonitorSelection(true)
            live := 0
            if This.monitoredChars.Count > 1 && A_TitleMatchMode = 3 {
                live := Map()
                for hwnd in WinGetList(This.EVEExe) {
                    try {
                        title := WinGetTitle(hwnd)
                        if !live.Has(title)
                            live[title] := hwnd
                    }
                }
            }
            for charName in This.monitoredChars.Clone() {
                This.startLogMonitoring(charName, This.charsIds.Get(charName, 0))
                This.monitorChanges(charName, 0, live)
            }
        } finally {
            This.pollSelection := 0
            This.gameLogPollBusy := false
            ProgramLog.SlowOperation("Game log polling", started)
        }
    }

    monitorChanges(charName, now := 0, live := 0) {
        if !This.monitoredChars.Has(charName)
            return
        fileObj := This.monitoredChars[charName]["file"]
        hwnd := live ? live.Get(charName, 0) : WinExist(charName " " This.EVEExe)
        if !IsObject(fileObj) || !hwnd || !This.IsGameLogCharacterSelected(charName) {
            This.stopLogMonitoring(charName)
            return
        }

        reader := This.monitoredChars[charName]
        suppressDisplay := (This.HideDPSForFocused || This.HideThumbForActiveWin) && WinActive("ahk_id " hwnd)
        size := This.monitoredChars[charName]["file"].Length
        if size = This.monitoredChars[charName]["size"] && fileObj.AtEOF {
            if reader.Has("dps")
                This.RefreshCharacterDPS(reader["dps"], hwnd, now, suppressDisplay)
            return
        }
        if size < reader["size"] {
            fileObj.Seek(0)
            reader["pending"] := ""
            if reader.Has("dps")
                reader["dps"] := DPSMeter(This.dpsMonitoring)
        }
        This.monitoredChars[charName]["size"] := size

        suppressEvents := !This.eventMonitoringEnabled
        sample := ProgramLog.Start()
        This.ReadGameLogUpdates(charName, suppressEvents, now, hwnd, suppressDisplay)
        ProgramLog.Finish("combat.batch", sample)
    }

    RefreshCharacterDPS(meter, hwnd, now, suppressDisplay) {
        if !now
            now := meter.LogSecond()
        text := meter.Text(now) ; Expire quiet damage even when display is suppressed.
        This.updateThumbnailDPSText(suppressDisplay ? "" : text, hwnd, suppressDisplay ? "" : meter.damageText)
    }

    ReadGameLogUpdates(charName, suppressEvents, now := 0, hwnd := 0, suppressDisplay := false) {
        reader := This.monitoredChars[charName]
        stats := This.usageStatistics
        track := stats && !stats.allEvents
        ; After a stalled poll, retain only a bounded recent tail. Seeking is
        ; byte-based; discard the first fragment, including any split UTF-8.
        file := reader["file"]
        maxBacklog := 262144
        if file.Length - file.Pos > maxBacklog {
            file.Seek(-maxBacklog, 2)
            reader["pending"] := ""
            reader["dropFragment"] := true
            if reader.Has("dps")
                reader["dps"] := DPSMeter(This.dpsMonitoring)
        }
        lines := StrSplit(reader.Get("pending", "") file.Read(16384), "`n", "`r")
        reader["pending"] := lines.Length ? lines.Pop() : ""
        if reader.Get("dropFragment", false) && lines.Length {
            lines.RemoveAt(1)
            reader["dropFragment"] := false
        }
        if StrLen(reader["pending"]) > 8192 {
            reader["pending"] := ""
            reader["dropFragment"] := true
        }
        if reader.Has("dps") {
            if now {
                for line in lines
                    reader["dps"].AddLine(line, now)
            } else
                reader["dps"].AddBatch(lines, , track ? stats : 0, charName)
            if hwnd
                This.RefreshCharacterDPS(reader["dps"], hwnd, now, suppressDisplay)
        }
        if suppressEvents
            return

        pendingEvent := "", shootingObserved := false, observed := 0
        for line in lines {
            if line = ""
                continue

            This.monitoredChars[charName]["event"] := ""
            for e, v in This.enabledMonitoredEvents {
                if This.monitoredChars[charName]["event"] != ""
                    break
                if e = "stoppedShooting" && (RegExMatch(line, "\s(\d+):(\d+):(\d+)\s\].+?<color=0xff00ffff><b>\d+</b> <color=0x77ffffff><font size=\d+>to</font> <b><color=0xffffffff>", &m) || RegExMatch(line, "\s(\d+):(\d+):(\d+)\s\].+?Your .+? misses .+? completely", &m)) {
                    shootingObserved := true
                    This.monitoredChars[charName]["event"] := e
                }
                else if (!v["needRegex"] && InStr(line, v["pattern"])) || (v["needRegex"] && RegExMatch(line, v["pattern"])) {
                    This.monitoredChars[charName]["event"] := e
                }
            }
            This.processNPCCheck(charName, line) ; checking npcs if any event enabled

            event := reader["event"]
            if track && event != "" && event != "stoppedShooting"
                observed += 1
            if event != "" && event != "stoppedShooting" && (pendingEvent = "" || This.lastEventPriority)
                pendingEvent := event
        }
        if observed {
            stats.monitoredEvents += observed
            if stats is UsageStatistics
                stats.Attribute("monitoredEvents", charName, observed)
        }
        ; Repeated hits need one visual alert update per poll, not a border
        ; teardown/rebuild for every line. Preserve the first/last event setting.
        if shootingObserved {
            if This.shootingChars.Has(charName)
                SetTimer(This.shootingChars[charName], 0)
            This.shootingChars[charName] := ObjBindMethod(This, "handleEventActivation", charName, 1)
            SetTimer(This.shootingChars[charName], -This.shootingInterval)
        }
        if pendingEvent != "" {
            reader["event"] := pendingEvent
            This.handleEventActivation(charName)
        }
    }

    handleEventActivation(charName, shooting := 0) {
        if !This.monitoredChars.Has(charName)
            return
        try hwnd := This.EventSourceWindow(charName)
        catch
            return ; The client can close between reading its log and dispatching.
        if !hwnd
            return
        focused := This.EventSourceActive(hwnd)
        hideVisual := focused && (This.supressForFocused || This.HideThumbForActiveWin)
        muteSound := focused && This.SuppressFocusedEventSounds
        if hideVisual && muteSound && !(This.HasOwnProp("CharacterListWindow") && This.CharacterListWindow.Get("Enabled", 0) && !This.supressForFocused)
            return
        if !shooting && (This.monitoredChars[charName]["event"] = "" || This.monitoredChars[charName]["event"] = "stoppedShooting")
            return
        else if shooting {
            event := "stoppedShooting"
            if This.shootingChars.Has(charName)
                This.shootingChars.Delete(charName)
        }
        else
            event := This.monitoredChars[charName]["event"]

        exists := This.eventMethods.Has(charName)
        if !This.lastEventPriority && exists 
            return
        else if This.lastEventPriority && exists ; Clearing last event 
            This.endEvent(charName, hwnd)

        This.debugToolTipText .= "handleEventActivation: event " event " triggered for: " charName "`n"
        if This.usageStatistics {
            This.usageStatistics.alertsTriggered += 1
            This.usageStatistics.Attribute("alertsTriggered", charName)
        }
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)

        if !muteSound
            This.PlayEventSound(charName, event)
        if This.HasOwnProp("CharacterListWindow")
            This.CharacterListWindow.EventStart(event, hwnd)
        if !hideVisual && !This.HideThumbnails && This.flashBorderEnabled { ; Flashing border if enabled
            try {
                This.flashMethod[charName] := Map()
                This.flashMethod[charName]["isOn"] := false
                This.flashMethod[charName]["event"] := event
                This.flashMethod[charName]["flashMethod"] := ObjBindMethod(This, "flashBorder", charName)
                This.flashBorder(charName)
                SetTimer(This.flashMethod[charName]["flashMethod"], This.flashBorderInterval)
            }
        }
        if !hideVisual && !This.HideThumbnails && This.showEventText {
            This.updateThumbnailEventText(This.monitoredEventsTexts[event], hwnd)
        }
        This.eventMethods[charName] := ObjBindMethod(This, "endEvent", charName, hwnd)
        SetTimer(This.eventMethods[charName], -This.eventDisplayDuration)
    }

    PlayEventSound(charName, event, now := 0) {
        path := This.monitoredEvents[event].Get("sound", "")
        if path = ""
            return
        volume := EventSounds.EffectiveVolume(This._JSON, path, This.monitoredEvents[event])
        if !volume
            return
        This.PlayEventSoundFile(path, volume, event, now)
    }

    CreateEventSoundMixer() => EventSoundMixer(This._JSON)

    PlayEventSoundFile(path, volume := 100, event := "", now := 0) {
        if !This.HasOwnProp("eventSoundMixer")
            This.eventSoundMixer := This.CreateEventSoundMixer()
        This.eventSoundMixer.Configure(This._JSON)
        if !This.eventSoundMixer.Play(path, volume, event, now) && This.eventSoundMixer.lastError != "" {
            if !This.HasOwnProp("eventSoundErrorAt") || A_TickCount - This.eventSoundErrorAt >= 60000 {
                This.eventSoundErrorAt := A_TickCount
                ProgramLog.Add("Event sound unavailable: " path "; " This.eventSoundMixer.lastError)
            }
        }
    }

    endEvent(charName, hwnd) {
        if This.HasOwnProp("CharacterListWindow")
            This.CharacterListWindow.EventEnd(hwnd)
        if !This.eventMethods.Has(charName)
            return
        SetTimer(This.eventMethods[charName], 0)
        This.eventMethods.Delete(charName)
        This.HideEventBorder(hwnd)

        This.debugToolTipText .= "endEvent: event ended for: " charName "`n"
        SetTimer(This.debugToolTipMethod, This.debugToolTipDelay)

        if This.flashMethod.Has(charName) {
            flashRef := This.flashMethod[charName]["flashMethod"]
            This.flashMethod.Delete(charName)
            SetTimer(flashRef, 0)
            thumb := This.getThumb(hwnd)
            if thumb && This.SeparateEventBorder(thumb) && This.EventSourceActive(hwnd)
                This.activateBorder(hwnd, charName)
            else
                This.clearBorder(hwnd, charName)
            ; This.ThumbWindows.%hwnd%["Border"].Show("Hide")

            if This.LastActiveThumbHwnd = hwnd
                This.BorderActive := 0

            if This.DisabledFromGroupsEnabled && This.DisabledChars.Has(hwnd)
                This.toggleColorBorder(hwnd, charName, 1, This.DisableFromGroupsColor)
            if This.QuickGroupEnabled && this.QuickGroupChars.Has(hwnd)
                This.toggleColorBorder(hwnd, charName, 1, This.QuickGroupColor)
        }
        This.updateThumbnailEventText("", hwnd)
    }

    GetAnonymousThumbnailName(character) {
        profile := This.FieldProfile("AnonymizeThumbnails", This.ProfileThumbnailsVisuals)
        if !This.HasOwnProp("anonymousThumbnailNames") || This.anonymousThumbnailProfile != profile {
            This.anonymousThumbnailProfile := profile
            This.anonymousThumbnailNames := Map()
            This.anonymousThumbnailNames.CaseSense := "Off"
        }
        if This.anonymousThumbnailNames.Has(character)
            return This.anonymousThumbnailNames[character]
        used := Map(), candidates := [], seen := Map()
        used.CaseSense := "Off", seen.CaseSense := "Off"
        for source, alias in This.anonymousThumbnailNames
            used[alias] := true
        for alias in StrSplit(This.AnonymousNames, "`n", "`r") {
            alias := Trim(alias)
            if alias != "" && !used.Has(alias) && !seen.Has(alias) {
                candidates.Push(alias)
                seen[alias] := true
            }
        }
        alias := candidates.Length ? candidates[Random(1, candidates.Length)] : "Pilot " Random(1000, 9999)
        while used.Has(alias)
            alias := "Pilot " Random(1000, 9999)
        This.anonymousThumbnailNames[character] := alias
        return alias
    }

    RefreshAnonymousThumbnailNames(reshuffle := false) {
        previousCritical := A_IsCritical
        Critical
        try {
            if reshuffle && This.HasOwnProp("anonymousThumbnailNames")
                This.DeleteProp("anonymousThumbnailNames")
            for hwnd, thumb in This.ThumbWindows.OwnProps()
                This.updateThumbnailText(thumb["Window"].Title, hwnd)
        } finally {
            Critical(previousCritical)
        }
    }

    ToggleAnonymizeThumbnails(*) {
        This.AnonymizeThumbnails := !This.AnonymizeThumbnails
        This.RefreshAnonymousThumbnailNames()
        This.TrayMenu()
        SetTimer(This.Save_Settings_Delay_Timer, -200)
    }

    ToggleLockThumbnailPositions(*) {
        This.LockThumbnailPositions := !This.LockThumbnailPositions
        This.TrayMenu()
        SetTimer(This.Save_Settings_Delay_Timer, -200)
    }

    UpdateThumbnailFocusLoss(foregroundHwnd, tick := A_TickCount) {
        if This.ThumbWindows.HasOwnProp(foregroundHwnd) {
            This.unfocusedBorderSince := -1
            This.ReconcileActiveThumbnailBorders(foregroundHwnd)
            return
        }
        if This.unfocusedBorderSince < 0
            This.unfocusedBorderSince := tick
        if !This.ShowClientHighlightBorder || tick - This.unfocusedBorderSince >= This.UnfocusedBorderClearDelay
            This.ClearActiveThumbnailBorder()
    }

    ClearActiveThumbnailBorder() {
        This.ReconcileActiveThumbnailBorders(0)
        This.BorderActive := 0
        This.lastActiveThumbHwnd := 0
    }

    ReconcileActiveThumbnailBorders(foregroundHwnd) {
        previousCritical := A_IsCritical
        Critical
        try {
            for hwnd, thumb in This.ThumbWindows.OwnProps() {
                if IsNumber(hwnd)
                    hwnd := Integer(hwnd)
                if hwnd = foregroundHwnd || !thumb.Has("Border")
                    continue
                border := thumb["Border"]
                cached := (This.HasOwnProp("BorderActive") && This.BorderActive = hwnd)
                    || (This.HasOwnProp("lastActiveThumbHwnd") && This.lastActiveThumbHwnd = hwnd)
                if cached || (border.HasOwnProp("ActiveHighlight") && border.ActiveHighlight)
                    This.clearBorder(hwnd, thumb["Window"].Title)
            }
            if This.HasOwnProp("BorderActive") && This.BorderActive != foregroundHwnd
                This.BorderActive := 0
            if This.HasOwnProp("lastActiveThumbHwnd") && This.lastActiveThumbHwnd != foregroundHwnd
                This.lastActiveThumbHwnd := 0
        } finally {
            Critical(previousCritical)
        }
    }

    GetThumbnailDisplayText(title, identity := "") {
        ; Only replace the character line; game-log event text stays intact.
        lineEnd := InStr(title, "`n")
        character := This.CleanTitle(lineEnd ? RTrim(SubStr(title, 1, lineEnd - 1), "`r") : title)
        suffix := lineEnd ? SubStr(title, lineEnd) : ""
        if This.AnonymizeThumbnails
            return This.GetAnonymousThumbnailName(character != "" && character != "Char Screen" ? character : "window:" identity) suffix
        replacements := This.CustomThumbnailNames
        names := StrSplit(replacements["Names"], "`n", "`r")
        for index, source in StrSplit(replacements["Characters"], "`n", "`r") {
            source := This.CleanTitle(Trim(source))
            if source != "" && source = character && index <= names.Length && names[index] != ""
                return names[index] suffix
        }
        return character suffix
    }

    updateThumbnailText(title, hwnd) {
        previousCritical := A_IsCritical
        Critical
        try {
            if !This.ThumbWindows.HasProp(hwnd)
                return
            overlay := This.ThumbWindows.%hwnd%["TextOverlay"]
            overlay["OverlayText"].Text := This.GetThumbnailDisplayText(title, hwnd)
            This.RefreshThumbnailTextLayout(overlay)
        } finally {
            Critical(previousCritical)
        }
    }

    processNPCCheck(charName, line) {
        if !This.checkNPCs || (This.monitoredChars[charName]["event"] != "" && This.monitoredChars[charName]["event"] != "stoppedShooting")
            return

        missedYou := false
        energyText := "energy neutralized"
        neutralizedAt := InStr(line, energyText)
        if !neutralizedAt {
            ; Nosferatu logs describe capacitor flow: to = loss, from = gain.
            if InStr(line, "energy drained from")
                return
            energyText := "energy drained to"
            neutralizedAt := InStr(line, energyText)
        }
        if neutralizedAt {
            ; Incoming capacitor loss has a red GJ amount; outgoing uses 0xff7fffff.
            if !RegExMatch(SubStr(line, 1, neutralizedAt - 1), "i)<color=(0x[0-9a-f]{8})>\s*<b>[+-]?[\d., ]+\s+GJ</b>", &amount)
                || amount[1] != "0xffe57f7f"
                return
            ; Detect with a substring; remove markup only to identify the source.
            sourceMarkup := SubStr(line, neutralizedAt + StrLen(energyText))
            source := Trim(RegExReplace(sourceMarkup, "<[^>]*>", ""))
            if source = ""
                return
            moduleAt := InStr(source, " - ")
            target := moduleAt ? Trim(SubStr(source, 1, moduleAt - 1)) : source
            ; Neut logs contain both hull and pilot/entity names. Match the
            ; actual entity name, retaining corporation/alliance tags for players.
            if !InStr(target, "[") && RegExMatch(sourceMarkup, "i)<color=0xFF40FF40><b>([^<]+)</b>", &entity)
                target := entity[1]
            fromOrTo := "from"
        } else if RegExMatch(line, "<b>\d+</b>.*?>(from|to)<.*?<b><[^>]*>([^<]+)</b>", &m) { ; Getting from or to damage is dealt and target
            fromOrTo := m[1]
            target := m[2]
        } else if RegExMatch(line, "i)\bCombat\s+\d+(?:[.,]\d+)?\s+(from|to)\s+(.+?)\s+-\s+", &m) {
            fromOrTo := m[1]
            target := m[2]
        } else if RegExMatch(RegExReplace(line, "<[^>]*>", ""), "i)\(combat\)\s+(.+?) misses you completely", &m) { ; Missed you
            missedYou := true
            fromOrTo := "from"
            target := m[1]
        } else if RegExMatch(RegExReplace(line, "<[^>]*>", ""), "Your .+? misses (.+?) completely", &m) { ; You missed target
            fromOrTo := "to"
            target := m[1]
        } else
            return

        kind := This.ClassifyTarget(target)
        event := ""

        if neutralizedAt {
            event := kind = "player" ? "underAttackByPlayer" : "underAttackByNPC"
            enabled := kind = "player" ? This.playerEngagmentEnabled : This.anyNPCEngagmentEnabled
            if enabled && This.monitoredEvents[event].Get("includeNeutralization", 0)
                This.monitoredChars[charName]["event"] := event
            return
        }

        switch kind {
            case "player":
                if This.playerEngagmentEnabled && fromOrTo = "from"
                    && (!missedYou || This.monitoredEvents["underAttackByPlayer"].Get("includeMisses", 1))
                    && !(This.monitoredEvents["underAttackByPlayer"].Get("ignoreSmartbombDamage", 1) && InStr(line, "Smartbomb"))
                    event := "underAttackByPlayer"

            case "npc":
                if This.anyNPCEngagmentEnabled && fromOrTo = "from"
                    && (!missedYou || This.monitoredEvents["underAttackByNPC"].Get("includeMisses", 1))
                    event := "underAttackByNPC"

            case "faction":
                if This.checkFactionNPCs
                    event := "engagedWithFactionBSNPC"

            case "officer":
                if This.checkOfficerNPCs
                    event := "engagedWithOfficerNPC"

            case "capital":
                if This.checkCapitalNPCs
                    event := "engagedWithCapitalNPC"

            default:
                return
        }

        if event = ""
            return

        This.monitoredChars[charName]["event"] := event
    }

    isExact(set, target) {
        return set.Has(target)
    }

    isGeneralNPC(target) {
        return This.generalNPCs.Has(target)
    }
    
    ClassifyTarget(target) {
        target := Trim(target)
        ; Tagged players stay players; some actual NPC names start with [AIR].
        if InStr(target, "[") && !This.generalNPCs.Has(target)
            return "player"

        if This.checkFactionNPCs && This.isExact(This.factionNPCs, target)
            return "faction"
    
        if This.checkOfficerNPCs && This.isExact(This.officerNPCs, target)
            return "officer"
    
        if This.checkCapitalNPCs && This.isExact(This.capitalNPCs, target)
            return "capital"
    
        if This.checkGeneralNPCs && This.isGeneralNPC(target)
            return "npc"

        return "player"
    }

    ; Debug tooltip method called from timers
    debugToolTip(message := "") {
        if message != ""
            This.debugToolTipText .= message "`n"
        if !This.debugToolTipText
            return

        if This.DebugMode {
            x := A_ScreenWidth
            y := A_ScreenHeight
    
            CoordMode "ToolTip", "Screen"
            ToolTip(This.debugToolTipText, x, y)
            SetTimer(() => ToolTip(), -5000)
        }

        This.debugToolTipText := ""
    }

    StrJoin(delimiter, arr) {
        result := ""
        for k, v in arr
            result .= k . delimiter
        return SubStr(result, 1, -StrLen(delimiter)) ; Remove last delimiter
    }
}

