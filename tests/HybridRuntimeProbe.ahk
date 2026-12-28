#Requires AutoHotkey v2.0
#NoTrayIcon
global __EVE_X_PREVIEW_TESTING__ := true
#Include "../Main.ahk"
#SingleInstance Off
; Executed only in a disposable copy staged by Build-Release.
if !RegExMatch(A_ScriptDir, "i)\\[a-f0-9]{32}\\runtime\\tests$") || !FileExist(A_ScriptDir "\probe.marker")
    ExitApp(2)
Persistent
SetWorkingDir(A_ScriptDir)
FileEncoding("UTF-8")
OnError((err, *) => (FileAppend(err.Message " " err.Stack, "probe-error.txt"), ExitApp(2)))
SetTimer((*) => ExitApp(3), -90000)
global probeOwner := HybridRuntimeOwner()
FileAppend("ready", "ready.txt")

class HybridRuntimeOwner extends Main_Class {
    __New() {
        this._JSON := JSON.Load(default_JSON)
        this._JSON["_Profiles"]["Default"]["Hotkey Groups"]["4 Stress 3"] := Map(
            "Characters", [], "ForwardsHotkey", "^!+F3", "BackwardsHotkey", "^!+F4", "FirstCharHotkey", "")
        ; Force a legitimate initial transfer over the old 4 MiB boundary.
        this._JSON["LargeUnknownField"] := Format("{:01500000}", 1)
        this.settingsBaseline := JSON.Dump(this._JSON)
        FileAppend(this.settingsBaseline, "EVE-X-Preview.json")
        this.settingsBridge := HybridRuntimeBridge(this)
    }
}

class HybridRuntimeBridge extends SettingsBridge {
    failOnce := true
    Dispatch(method, args) {
        if method = "apply" {
            this.owner._JSON["_Profiles"]["Default"]["Thumbnail Positions"]["EVE - During Edit"] := Map("x", 42)
            FileAppend("1", "commit-count.txt")
        }
        return super.Dispatch(method, args)
    }
    WriteResponse(id, response) {
        if this.restartPending && this.failOnce {
            this.failOnce := false
            throw Error("Simulated lost Apply acknowledgement")
        }
        super.WriteResponse(id, response)
    }
    restartPending := false
    RestartRuntime() {
        FileAppend("done", "restart.txt")
        ExitApp()
    }
}
