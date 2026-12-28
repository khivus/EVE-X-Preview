using System.Text.Json.Nodes;
using EveX.Settings.State;

namespace EveX.Settings.Bridge;

// Exercise the same bundled host, sender window and file protocol as the UI.
// Always use a fresh installation to avoid touching any user's settings.
internal static class EngineProbe
{
    private static JsonObject RoundTripFixture()
    {
        var strings = new JsonArray("001", "0", "1", "true", "null", "", "^!+F12", "👩‍🚀AB", "ЖFF", "e\u0301", @"\u002BF3");
        for (var i = 1; i <= 31; i++) strings.Add(((char)i).ToString());
        for (var i = 0; i < 16; i++)
        {
            var tail = new string('\\', i);
            strings.Add(@"\\host\share\" + tail);
            strings.Add(tail + "\"quoted\"" + tail);
        }
        return new()
        {
            [""] = strings, ["+/\"ЖAB\\"] = new JsonArray(true, false, null, new JsonObject { ["active"] = true }),
            ["numbers"] = new JsonArray(1e-7, 1.0000000000000002, 0.30000000000000004, long.MaxValue),
            ["empty"] = new JsonArray(new JsonArray(), new JsonObject())
        };
    }

    public static async Task RunAsync(string directory, bool online)
    {
        if (online && (!File.Exists(Path.Combine(directory, "probe.marker")) ||
            !System.Text.RegularExpressions.Regex.IsMatch(directory, @"(?i)\\[a-f0-9]{32}\\runtime\\tests$")))
            throw new InvalidDataException("Invalid isolated runtime fixture");
        var root = online ? directory : Directory.CreateDirectory(Path.Combine(directory, "engine-" + Guid.NewGuid().ToString("N"))).FullName;
        var transport = new HybridTransport(root, EmbeddedSchema.Read()!);
        await using var editor = new EditorSession(transport);
        await editor.ConnectAsync();
        if (editor.Role != (online ? "runtime" : "offline") || editor.Metadata!.Fields.Count() != editor.Snapshot.Object("values").Count ||
            editor.Metadata.Fields.Any(field => !editor.Snapshot.Object("values").ContainsKey(field.Text("id"))))
            throw new InvalidDataException("Editor and settings engine disagree on field definitions.");
        var id = "ThumbnailTextSize";
        var original = editor.Snapshot.Object("values").Object(id).Int("value");
        var next = original == 17 ? 18 : 17;
        editor.Stage("Default|appearance|size", "Size", "set", new() { ["id"] = id, ["value"] = next });
        await editor.AcceptPendingAsync();
        if (!editor.Dirty || editor.ChangeCount != 1) throw new InvalidDataException("Missing staged change.");
        if (!online)
        {
            var checkpoint = new DraftCheckpoint(transport.Identity);
            var key = "Default|appearance|size";
            editor.Stage(key, "Size", "set", new() { ["id"] = id, ["value"] = "unfinished" });
            DraftCheckpoint.State? state = null;
            for (var i=0; i<50 && state?.Pending.Length != 1; i++)
            {
                await Task.Delay(100);
                state = await checkpoint.ReadAsync();
            }
            if (state?.Pending.Length != 1 || state.Pending[0].Arguments.Text("value") != "unfinished" ||
                state.Draft["config"]!["_Profiles"]!["Default"]!["Thumbnails Visuals"]!.Int(id) != next)
                throw new InvalidDataException("The recovery checkpoint lost accepted or unfinished input.");
            var unchanged = await File.ReadAllBytesAsync(Path.Combine(root, "EVE-X-Preview.json"));
            try { await editor.ApplyAsync(); throw new InvalidDataException("Applied unfinished input."); }
            catch (BridgeException e) when (e.Code == "pending-edit") { }
            var rejected = await File.ReadAllBytesAsync(Path.Combine(root, "EVE-X-Preview.json"));
            if (!unchanged.SequenceEqual(rejected))
                throw new InvalidDataException("A rejected edit changed the file.");
            await editor.DiscardPendingAsync(key);
        }
        await editor.ReplayAsync(false);
        if (editor.Dirty) throw new InvalidDataException("Undo failed.");
        await editor.ReplayAsync(true);
        if (!online)
        {
            foreach (var profile in new[] { "Fleet", "Fleet|Tab" })
                await editor.MutateAsync("profile", new() { ["action"]="add", ["name"]=profile,
                    ["copyCurrent"]=true, ["inheritance"]=new JsonObject { ["appearance"]=false } });
            const string key = "Fleet|Tab|appearance|size";
            editor.Stage(key, "Size", "set", new() { ["id"]=id, ["value"]=20 });
            if (editor.GetPending(key)?.Section() != "appearance")
                throw new InvalidDataException("Misidentified pending edit section.");
            await editor.MutateAsync("select-profile", new() { ["name"]="Default" });
            await editor.AcceptPendingAsync();
            if (editor.Profile != "Default") throw new InvalidDataException("Pending edit changed the selected profile.");
        }
        if (online)
        {
            var group = await editor.ReadAsync("rows", new() { ["kind"]="group-members", ["group"]="4 Stress 3" });
            if (group.Array("groupShortcuts")[0]!["value"]!.GetValue<string>() != "^!+F3")
                throw new InvalidDataException("The engine changed the original shortcut.");
            await editor.MutateAsync("group", new() { ["kind"]="characters", ["action"]="shortcut",
                ["name"]="4 Stress 3", ["key"]="ForwardsHotkey", ["value"]="" });
        }
        await editor.MutateAsync("group", new() { ["kind"]="characters", ["action"]="add", ["name"]="Fleet Ω" });
        var rows = new JsonArray();
        for (int i = 0; i < 5000; i++) rows.Add(new JsonArray(JsonValue.Create("Pilot " + i)));
        await editor.MutateAsync("rows", new() { ["kind"]="group-members", ["group"]="Fleet Ω", ["rows"]=rows });
        rows[2500] = new JsonArray(JsonValue.Create("Edited Pilot"));
        await editor.MutateAsync("rows", new() { ["kind"]="group-members", ["group"]="Fleet Ω", ["rows"]=rows.DeepClone() });
        await editor.ReplayAsync(false);
        await editor.ReplayAsync(true);
        await editor.ConnectAsync();
        var data = await editor.ReadAsync("rows", new() { ["kind"]="group-members", ["group"]="Fleet Ω" });
        if (data.Array("rows").Count != rows.Count || data.Array("rows")[2500]![0]!.GetValue<string>() != "Edited Pilot" || !editor.Dirty)
            throw new InvalidDataException("Recovery failed.");
        var path = Path.Combine(root, "EVE-X-Preview.json");
        var disk = JsonNode.Parse(await File.ReadAllTextAsync(path))!.AsObject();
        disk["UnknownFixture"] = RoundTripFixture();
        await File.WriteAllTextAsync(path, disk.ToJsonString());
        if (online)
        {
            try { await editor.ApplyAsync(); throw new InvalidDataException("Expected a lost acknowledgement."); }
            catch (BridgeException) when (transport.HasUncertainApply) { }
            var response = await transport.RecoverApplyAsync();
            if (!response.Bool("applied") || !response.Bool("restartRequired"))
                throw new InvalidDataException("Missing acknowledgement on retry.");
            await Task.Delay(500);
        }
        else if (await editor.ApplyAsync() || editor.Dirty || await new DraftCheckpoint(transport.Identity).ReadAsync() is not null)
            throw new InvalidDataException("Offline Apply or recovery cleanup failed.");
        var saved = JsonNode.Parse(await File.ReadAllTextAsync(path))!.AsObject();
        if (online)
        {
            var group = saved["_Profiles"]!["Default"]!["Hotkey Groups"]!["4 Stress 3"]!;
            if (group["ForwardsHotkey"]!.GetValue<string>() != "" || group["BackwardsHotkey"]!.GetValue<string>() != "^!+F4")
                throw new InvalidDataException("Apply failed to isolate the shortcut edit.");
        }
        if (online && saved["_Profiles"]!["Default"]!["Thumbnail Positions"]!["EVE - During Edit"]!["x"]!.GetValue<int>() != 42)
            throw new InvalidDataException("Lost live geometry.");
        if (!JsonNode.DeepEquals(saved["UnknownFixture"], RoundTripFixture()) || editor.Snapshot.Object("values").Object(id).Int("value") != next ||
            saved["_Profiles"]!["Default"]!["Hotkey Groups"]!["Fleet Ω"]!["Characters"]!.AsArray().Count != 5000)
            throw new InvalidDataException("Committed configuration lost edits.");
        if (!online)
        {
            var profiles = saved["_Profiles"]!;
            if (profiles["Fleet"]!["Thumbnails Visuals"]!.Int(id) != next ||
                profiles["Fleet|Tab"]!["Thumbnails Visuals"]!.Int(id) != 20)
                throw new InvalidDataException("A pending edit was saved to the wrong profile.");
            // Force the persisted extension data through another full engine recovery and save.
            await editor.ConnectAsync();
            rows[2500] = new JsonArray(JsonValue.Create("EDITED PILOT"));
            await editor.MutateAsync("rows", new() { ["kind"]="group-members", ["group"]="Fleet Ω", ["rows"]=rows.DeepClone() });
            if (!editor.Dirty) throw new InvalidDataException("A case-only edit was ignored.");
            await editor.ReplayAsync(false);
            await editor.ReplayAsync(true);
            await editor.ConnectAsync();
            await editor.ApplyAsync();
            var members = saved["_Profiles"]!["Default"]!["Hotkey Groups"]!["Fleet Ω"]!["Characters"]!.AsArray();
            members[2500] = members[2500]!.GetValue<string>().Replace("Edited Pilot", "EDITED PILOT", StringComparison.Ordinal);
            var reopened = JsonNode.Parse(await File.ReadAllTextAsync(path));
            if (!JsonNode.DeepEquals(saved, reopened))
                throw new InvalidDataException("A second Apply changed unrelated configuration data.");
        }
    }
}
