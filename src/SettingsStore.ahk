; Installation mutex must be held from Read through Replace.
class SettingsStore {
    static Read(path) {
        if !FileExist(path)
            throw SettingsServiceError("conflict", "The configuration was removed. Restore it before saving.")
        return FileRead(path, "UTF-8")
    }

    ; Keep the last version produced by this process separate from other
    ; writers' changes. Unrelated external fields must survive later autosaves.
    static Reconcile(baseline, memory, disk) {
        if baseline == disk
            return memory
        before := JSON.Load(baseline), external := JSON.Load(disk)
        if !(external is Map) || !external.Has("_Profiles") || !(external["_Profiles"] is Map)
            throw SettingsServiceError("conflict", "The configuration on disk is invalid.")
        conflicts := []
        SettingsModel.FindConflicts(before, external, memory, "", conflicts, true)
        if conflicts.Length
            throw SettingsServiceError("conflict", "The same settings changed in memory and on disk.", conflicts)
        merged := SettingsModel.MergeChanged(before, external, memory, true)
        if !merged["_Profiles"].Has("Default") || !merged["_Profiles"].Has(merged["LastUsedProfile"])
            throw SettingsServiceError("conflict", "The selected profile was removed on disk.")
        return merged
    }

    static Replace(path, text, previous, existed := true) {
        if existed && previous == text
            return
        temp := path ".save.tmp"
        file := FileOpen(temp, "w", "UTF-8")
        if !file
            throw OSError()
        try {
            try {
                file.Write(text)
                if !DllCall("FlushFileBuffers", "Ptr", file.Handle)
                    throw OSError()
            } finally file.Close()
            if !(FileRead(temp, "UTF-8") == text)
                throw Error("The temporary configuration could not be verified.")
            if existed ? !(this.Read(path) == previous) : FileExist(path)
                throw SettingsServiceError("conflict", "The configuration changed while saving. Try again.")
            FileMove(temp, path, true)
        } finally {
            if FileExist(temp)
                try FileDelete(temp)
        }
    }
}
