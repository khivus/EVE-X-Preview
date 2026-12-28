#Requires AutoHotkey v2.0
#NoTrayIcon
global __EVE_X_PREVIEW_TESTING__ := true
#Include "../Main.ahk"
try {
    metadata := SettingsContract.Export(true)
    defaults := SettingsModel(JSON.Load(default_JSON)).config
    for entry in metadata["fields"] {
        field := SettingsSchema.Fields[entry["id"]]
        entry["default"] := SettingsModel.At(field.global ? defaults : defaults["_Profiles"]["Default"], field.path)
    }
    for id, field in SettingsSchema.Fields {
        value := field.global ? defaults : defaults["_Profiles"]["Default"]
        for key in field.path {
            if !(value is Map) || !value.Has(key)
                throw Error("Missing default: " id "/" key)
            value := value[key]
        }
        if !field.label || (field.dependency != "" && !SettingsSchema.Fields.Has(field.dependency))
            throw Error("Missing label or dependency: " id)
        if field.kind != "font" && field.kind != "directory"
            try SettingsValue.Parse(field, value)
            catch as err
                throw Error(id ": " err.Message)
    }
    for table in metadata["tables"] {
        if table["kind"] = "group-members" {
            table["path"] := ["_Profiles", "{profile}", "Hotkey Groups", "{group}", "Characters"]
            table["prefix"] := SettingsTables.FullName("")
        }
    }
    for entry in metadata["events"]
        entry["fields"] := SettingsContract.Wire(SettingsSession.EventFields(entry["id"]))
    metadata["engineVersion"] := 2
    metadata["version"] := ReleaseVersion
    metadata["catalogs"] := JSON.Load(FileRead(A_ScriptDir "\..\res\locales.json", "UTF-8"))
    if !metadata["catalogs"].Has("ru") || !metadata["fields"].Length || metadata["fonts"].Length
        throw Error("Missing catalog or invalid portable schema.")
    stream := FileOpen(A_Args[1], "w", "UTF-8-RAW")
    stream.Write(JSON.Dump(SettingsContract.JsonFlags(metadata)))
    stream.Close()
    ExitApp(0)
} catch as err {
    FileAppend(err.Message " " err.Stack, "**")
    ExitApp(1)
}
