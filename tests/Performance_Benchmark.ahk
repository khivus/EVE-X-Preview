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
for spec in [[10,1,5],[50,3,20],[200,7,100],[1009,7,28],[5000,15,500],[10000,30,1000]] {
    size := spec[1]
    config := JSON.Load(default_JSON)
    profile := config["_Profiles"]["Default"]
    titles := [], keys := [], windows := []
    loop size {
        title := "EVE - Perf " A_Index
        titles.Push(title)
        if A_Index <= spec[3]
            keys.Push(Map(title, "F14"))
        if A_Index > size - 10
            windows.Push(Gui(, title))
    }
    profile["Hotkeys Settings"]["CharacterHotkeys"] := keys
    profile["Hotkey Groups"] := Map("Pack", Map("Characters", titles, "ForwardsHotkey", "F13", "BackwardsHotkey", "", "FirstCharHotkey", ""))
    loop spec[2]-1
        config["_Profiles"]["Pack" A_Index] := JSON.Load(default_JSON)["_Profiles"]["Default"]
    MeasureLoad("group-" size, JSON.Dump(config))
    app := PerfRuntime(config, titles)
    started := PerfNow()
    if HasMethod(app,"IndexDirectShortcuts")
        app.IndexDirectShortcuts()
    if HasMethod(app,"IndexCharacterGroup")
        app.IndexCharacterGroup(titles)
    FileAppend(Format("index {} {:.2f} ms", size, PerfNow()-started) "`n","*")
    if size = 200 {
        group := Map("exe", [], "title", [])
        loop 250 {
            group["exe"].Push("AbsentApplication" A_Index ".exe")
            group["title"].Push("")
        }
        SplitPath(A_AhkPath, &processName)
        group["exe"].Push(processName)
        group["title"].Push(windows[1].Title)
        app.NonEVEGroupsL := [group]
        app.NonEVEGroupsInds := [0]
        start := PerfNow()
        loop 10 {
            app.selected := 0
            app.CycleNonEVEGroups(1,"Forward")
            if !app.selected
                throw Error("No matching application")
        }
        FileAppend(Format("non-EVE 250 mean={:.2f} ms", (PerfNow()-start)/10) "`n","*")
    }
    for preserve in [0,1] {
        app.PreserveHotkeysOnLogout := preserve
        for scenario in ["entry", "cycle", "reverse"] {
            samples := ""
            app.foreground := 0
            loop 31 {
                app.selected := 0
                start := PerfNow()
                if app.CharacterGroupCycleAvailable(titles, "*F13")
                    app.Cycle_Hotkey_Groups(1, scenario = "reverse" ? "BackwardsHotkey" : "ForwardsHotkey")
                elapsed := PerfNow() - start
                expected := scenario = "entry" ? 1 : Mod(A_Index - 1, windows.Length) + 1
                if scenario = "reverse"
                    expected := windows.Length + 1 - expected
                if app.selected != windows[expected].Hwnd
                    throw Error("Incorrect target " app.selected)
                if scenario != "entry"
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
        if label = "local" && SettingsBridge.HasOwnProp("TransferLimit")
            MeasureEditorChanges(state)
        timings := ""
        loop 3 {
            bridge := SettingsBridge({ _JSON: state }, "runtime", A_WorkingDir, false)
            started := PerfNow()
            for method in ["metadata", "begin", "validate"] {
                request := Map("id", SettingsBridge.NewId(), "version", 1, "method", method,
                    "arguments", Map("clientPid", ProcessExist()), "session", method = "validate" ? bridge.session.id : "")
                if HasMethod(bridge, "HandleWire") {
                    body := bridge.HandleWire(request)
                    if !InStr(body, '"ok":true')
                        throw Error("Settings request failed: " method)
                } else {
                    response := bridge.Handle(request)
                    if response.Has("error")
                        throw Error(response["error"]["message"])
                    JSON.Dump(SettingsContract.JsonFlags(response))
                }
            }
            timings .= (PerfNow() - started) "`n"
            if label = "local" && A_Index = 1 {
                for method in ["status", "snapshot"] {
                    started := PerfNow()
                    request := Map("id", SettingsBridge.NewId(), "version", 1, "method", method,
                        "arguments", Map(), "session", bridge.session.id)
                    body := HasMethod(bridge, "HandleWire") ? bridge.HandleWire(request) : JSON.Dump(SettingsContract.JsonFlags(bridge.Handle(request)))
                    if InStr(body, '"ok":true') {
                        bytes := StrPut(body, "UTF-8")
                        FileAppend(Format("{} {:.2f} ms {} bytes",method,PerfNow()-started,bytes) "`n","*")
                    }
                }
                model := bridge.session.model
                for name, group in model.Groups("characters") {
                    if group["Characters"].Length < 100
                        continue
                    rows := model.Rows("group-members",name)
                    rows[1][1] := "Benchmark synthetic change"
                    bridge.session.Rows("group-members",name,rows)
                    started := PerfNow()
                    validation := bridge.session.Validate()
                    validated := PerfNow()
                    model.Conflicts(state)
                    compared := PerfNow()
                    merged := model.Merge(state)
                    if merged["_Profiles"][model.profile]["Hotkey Groups"][name]["Characters"][1] != "EVE - Benchmark synthetic change"
                        throw Error("Merge lost the test edit")
                    FileAppend(Format("dirty validate={:.2f} conflicts={:.2f} merge={:.2f} ms", validated-started,compared-validated,PerfNow()-compared) "`n","*")
                    break
                }
            }
            bridge.Dispose()
        }
        FileAppend(Format("editor service {} median={:.2f} ms", label, StrSplit(Sort(RTrim(timings,"`n"),"N"),"`n")[2]) "`n","*")
    }
    FileAppend(Format("load {} profiles={} median={:.2f} ms", label, state["_Profiles"].Count, StrSplit(Sort(RTrim(times,"`n"),"N"),"`n")[3]) "`n","*")
}
MeasureEditorChanges(state) {
    for role in ["runtime", "engine"] {
        bridge := SettingsBridge({_JSON: state}, role, A_WorkingDir, false)
        bridge.session := SettingsSession(bridge.owner, 0, role = "runtime")
        bridge.session.compact := role = "engine"
        model := bridge.session.model
        for name, group in model.Groups("characters") {
            if group["Characters"].Length < 500
                continue
            times := "", bytes := 0
            loop 7 {
                rows := model.Rows("group-members", name)
                rows[450][1] := "Synthetic Pilot Change " A_Index
                args := Map("kind", "group-members", "group", name, "rows", rows)
                if role = "engine" {
                    args["rows"] := [rows[450]]
                    args["start"] := 449, args["length"] := rows.Length, args["remove"] := 1
                    args["profile"] := model.profile, args["revision"] := bridge.revision
                }
                request := Map("id", SettingsBridge.NewId(), "version", 1, "method", role = "engine" ? "stage" : "rows",
                    "arguments", args, "session", bridge.session.id)
                start := PerfNow()
                body := bridge.HandleWire(request)
                times .= (PerfNow()-start) "`n"
                if !InStr(body, '"ok":true') || model.Rows("group-members", name)[450][1] != rows[450][1]
                    throw Error("Member update failed")
                bytes += StrPut(body, "UTF-8")
            }
            FileAppend(Format("edit {} {} rows median={:.2f} ms mean response={} bytes", role, rows.Length,
                StrSplit(Sort(RTrim(times,"`n"),"N"),"`n")[4], Round(bytes/7)) "`n", "*")
            break
        }
        bridge.Dispose()
    }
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
    ActivateNonEVE(exe, title, *) => this.selected := WinExist(title " ahk_exe " exe)
    ActivateEVEWindow(hwnd, *) => this.selected := hwnd
}
