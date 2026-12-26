#Requires AutoHotkey v2.0
global __EVE_X_PREVIEW_TESTING__ := true
#Include "..\Main.ahk"

; Run via Measure-Performance.ps1 in an isolated copy with synthetic windows.
OnError((err, *) => (FileAppend(err.Message " " err.File ":" err.Line " " err.Stack, "**"), ExitApp(2)))
SetTitleMatchMode 3
DetectHiddenWindows true
FileEncoding("UTF-8")
ListLines false
root := A_ScriptDir "\perf-" A_TickCount
DirCreate(root)
SetWorkingDir(root)
SettingsBackup.Root := root "\backups"
if A_Args.Length
    MeasureLoad("local", FileRead(A_Args[1], "UTF-8"))
for size in [20,50,100,200] {
    config := JSON.Load(default_JSON)
    profile := config["_Profiles"]["Default"]
    titles := [], keys := [], windows := []
    loop size {
        title := "EVE - Perf " A_Index
        titles.Push(title)
        keys.Push(Map(title, "F14"))
        if A_Index > size - 10
            windows.Push(Gui(, title))
    }
    profile["Hotkeys Settings"]["CharacterHotkeys"] := keys
    profile["Hotkey Groups"] := Map("Pack", Map("Characters", titles, "ForwardsHotkey", "F13", "BackwardsHotkey", "", "FirstCharHotkey", ""))
    loop 5
        config["_Profiles"]["Pack" A_Index] := profile
    MeasureLoad("group-" size, JSON.Dump(config))
    app := PerfRuntime(config, titles)
    for preserve in [0,1] {
        app.PreserveHotkeysOnLogout := preserve
        for scenario in ["entry", "cycle"] {
            samples := ""
            app.foreground := 0
            loop 31 {
                app.selected := 0
                start := PerfNow()
                if app.CharacterGroupCycleAvailable(titles, "*F13")
                    app.Cycle_Hotkey_Groups(1, "ForwardsHotkey")
                elapsed := PerfNow() - start
                expected := scenario = "entry" ? 1 : Mod(A_Index - 1, windows.Length) + 1
                if app.selected != windows[expected].Hwnd
                    throw Error("Incorrect target " app.selected)
                if scenario = "cycle"
                    app.foreground := app.selected
                if A_Index > 1
                    samples .= elapsed "`n"
            }
            values := StrSplit(Sort(RTrim(samples, "`n"), "N"), "`n")
            FileAppend(Format("{} {} preserve={} median={:.3f} p95={:.3f} ms", scenario, size, preserve,
                (values[15] + values[16]) / 2, values[29]) "`n", "*")
        }
    }
    for window in windows
        window.Destroy()
}
ExitApp()
PerfNow() {
    DllCall("QueryPerformanceFrequency", "Int64*", &freq := 0)
    DllCall("QueryPerformanceCounter", "Int64*", &ticks := 0)
    return ticks * 1000 / freq
}
MeasureLoad(label, data) {
    stream := FileOpen("EVE-X-Preview.json","w","UTF-8")
    stream.Write(data)
    stream.Close()
    state := Load_JSONUnlocked(false)
    times := ""
    loop 5 {
        start := PerfNow()
        state := Load_JSONUnlocked(false)
        times .= (PerfNow() - start) "`n"
    }
    if label = "local" || label = "group-200" {
        timings := ""
        loop 3 {
            bridge := SettingsBridge({ _JSON: state }, "runtime", A_WorkingDir, false)
            started := PerfNow()
            for method in ["metadata", "begin", "validate"] {
                request := Map("id", SettingsBridge.NewId(), "version", 1, "method", method,
                    "arguments", Map("clientPid", ProcessExist()), "session", method = "validate" ? bridge.session.id : "")
                response := bridge.Handle(request)
                if response.Has("error")
                    throw Error(response["error"]["message"])
                JSON.Dump(SettingsContract.JsonFlags(response))
            }
            timings .= (PerfNow() - started) "`n"
            bridge.Dispose()
        }
        FileAppend(Format("editor service {} median={:.2f} ms", label, StrSplit(Sort(RTrim(timings,"`n"),"N"),"`n")[2]) "`n","*")
    }
    FileAppend(Format("load {} profiles={} median={:.2f} ms", label, state["_Profiles"].Count, StrSplit(Sort(RTrim(times,"`n"),"N"),"`n")[3]) "`n","*")
}
class PerfRuntime extends Main_Class {
    __New(config, titles) {
        this._JSON := config
        this.ProfileOverride()
        this.KeepGroupsPositions := false
        this.HotkGroups := [titles]
        this.HotkGroupsInds := [0]
        this.DisabledChars := Map()
        this.QuickGroupChars := Map()
        this.KeepPosAfterQuickGroupTrigger := false
        this.ResetPosAfterQuickGroupTrigger := false
    }
    ShortcutScopeActive() => true
    SettingsEditingActive() => false
    IsWithinCycleHoldDelay() => false
    _GetForegroundHwnd() => this.foreground
    ActivateEVEWindow(hwnd, *) => this.selected := hwnd
}
