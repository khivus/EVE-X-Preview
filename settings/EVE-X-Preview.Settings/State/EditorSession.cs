using System.Text.Json.Nodes;
using EveX.Settings.Bridge;

namespace EveX.Settings.State;

public sealed record PendingEdit(string Key, string Profile, string Label, string Method, JsonObject Arguments, string? Error = null)
{
    internal string Section()
    {
        var offset = Key.StartsWith(Profile + "|", StringComparison.Ordinal) ? Profile.Length + 1 : Key.IndexOf('|') + 1;
        var end = Key.IndexOf('|', offset);
        return end < 0 ? "" : Key[offset..end];
    }
}

// The client owns interactive edits and history. AHK normalizes accepted values and commits them.
public sealed class EditorSession(IBridgeTransport transport) : IAsyncDisposable
{
    private readonly SemaphoreSlim operations = new(1, 1);
    private readonly Dictionary<string, PendingEdit> pending = new(StringComparer.Ordinal);
    private JsonNode? recovery;
    internal DraftHistory History { get; } = new();
    private bool replaying;
    private long generation;
    private readonly DraftCheckpoint? checkpoint = transport is HybridTransport h ? new(h.Identity) : null;
    private bool loadedRecovery;
    private void Preserve()
    {
        if (checkpoint is null || !Connected || transport.HasUncertainApply) return;
        checkpoint.Failed = message => { Error = "Draft recovery is unavailable. " + message; Changed?.Invoke(); };
        checkpoint.Schedule(() => (Dirty, recovery, pending.Values.Select(edit => edit with { Arguments = edit.Arguments.Copy() }).ToArray()));
    }
    public bool Recovered { get; private set; }
    public async Task ReplayAsync(bool forward)
    {
        await operations.WaitAsync();
        try
        {
            replaying = true;
            if (transport is HybridTransport { Enabled: true } &&
                History.CompactEdit(Snapshot.Object("draft"), Profile, Metadata!, forward) is { } edit)
            {
                await SendMutationAsync(edit.ContainsKey("id") ? "set" : "rows", edit);
                History.Confirm(forward);
                return;
            }
            var state = History.Replay(Snapshot.Object("draft"), forward);
            if (!state.Object("config").Object("_Profiles").ContainsKey(state.Text("profile")))
                state["profile"] = state.Object("config").Text("LastUsedProfile");
            await SendMutationAsync("restore-draft", new() { ["draft"] = state });
            History.Confirm(forward);
        }
        catch (Exception error) { HandleError(error); throw; }
        finally { replaying = false; operations.Release(); Changed?.Invoke(); }
    }
    private bool appliedAwaitingReconnect;
    private DateTime restartBegan;
    private int runtimePid;
    private int restartingPid;
    private int modalCount;
    private bool skipRecoveryAfterConfirmedApply;
    public Metadata? Metadata { get; private set; }
    public JsonObject Snapshot { get; private set; } = new();
    public JsonObject Validation { get; private set; } = new();
    public bool Connected { get; private set; }
    public bool AwaitingRestart => appliedAwaitingReconnect;
    public string Role { get; private set; } = "";
    public string SessionId => Snapshot.Text("session");
    public string Profile => Snapshot.Text("profile", "Default");
    public bool Dirty => Snapshot.Bool("dirty") || HasLocalProtectedWork;
    public int ChangeCount => Snapshot.Int("changeCount") + pending.Values.Count(edit => !PendingAlreadyCounted(edit));
    public bool HasActiveModal => modalCount != 0;
    private bool HasLocalProtectedWork => pending.Count != 0 || modalCount != 0;
    public IReadOnlyCollection<PendingEdit> Pending => pending.Values;
    public event Action? Changed;
    public string? Error { get; private set; }

    public async Task ReconnectAsync(Func<int,Task>? beforeAttempt=null, CancellationToken cancellation=default)
    {
        for(var attempt=1;attempt<=5;attempt++) {
            if(beforeAttempt is not null)await beforeAttempt(attempt);
            try {await ConnectAsync(cancellation);await ValidateAsync();return;}
            catch(Exception error) when(attempt<5 && (error is IOException || error is BridgeException bridge && bridge.IsDisconnected)) {
                await Task.Delay(TimeSpan.FromSeconds(attempt),cancellation);
            }
        }
    }

    public async Task ConnectAsync(CancellationToken cancellation = default)
    {
        await operations.WaitAsync(cancellation);
        try
        {
            var selectedProfile = Snapshot.Text("profile");
            if (transport.HasUncertainApply)
            {
                var outcome = await transport.RecoverApplyAsync(cancellation);
                if (outcome is null) throw new BridgeException("uncertain-apply", "The previous save outcome is still unconfirmed. Your draft is retained without replaying it. Reconnect retries the saved acknowledgement.");
                if (!outcome.Bool("applied")) throw new BridgeException("save-failed", "The retained save response did not confirm a successful Apply. Your draft is retained.");
                if (outcome["snapshot"] is JsonObject appliedSnapshot) Accept(appliedSnapshot);
                History.Clear();
                await ClearCheckpointAsync();
                Recovered = false;
                skipRecoveryAfterConfirmedApply = true;
                appliedAwaitingReconnect = outcome.Bool("restartRequired");
                restartBegan = DateTime.UtcNow; restartingPid = runtimePid;
            }
            if (appliedAwaitingReconnect && !transport.RuntimeAvailable && DateTime.UtcNow - restartBegan < TimeSpan.FromSeconds(12))
                throw new BridgeException("not-ready", "Waiting for EVE-X-Preview to restart after the confirmed save.");
            var hello = await WaitForReadyHostAsync(cancellation);
            if (appliedAwaitingReconnect && (hello.Text("role") != "runtime" || hello.Int("pid") == restartingPid))
                throw new BridgeException("not-ready", "Waiting for the previous EVE-X-Preview process to finish restarting. Your editor state is retained.");
            Role = hello.Text("role");
            supportsStatus = hello.Int("supportsStatus") == 1;
            compactClientState = hello.Int("compactClientState") == 1;
            if (Role == "runtime") runtimePid = hello.Int("pid");
            var contract = await transport.SendAsync("metadata", "", cancellation: cancellation);
            if (contract.Int("bridgeVersion") != 1 || contract.Int("schemaVersion") != 1)
                throw new BridgeException("incompatible", "The shared settings metadata is incompatible with this editor.");
            Metadata = new Metadata(contract);
            if (!loadedRecovery && checkpoint is not null && transport is HybridTransport { Enabled: true })
            {
                var saved = await checkpoint.ReadAsync();
                if (saved is not null)
                {
                    recovery = saved.Draft;
                    var profiles = saved.Draft.Object("config").Object("_Profiles");
                    foreach (var edit in saved.Pending)
                        pending[edit.Key] = edit with { Profile = EditProfile(edit.Key, edit.Profile, profiles) };
                    Recovered = true;
                }
                loadedRecovery = true;
            }
            var begin = new JsonObject { ["clientPid"] = Environment.ProcessId };
            if (recovery is not null && !appliedAwaitingReconnect && !skipRecoveryAfterConfirmedApply) begin["recovery"] = recovery.DeepClone();
            Accept(await transport.SendAsync("begin", "", begin, cancellation));
            if (selectedProfile != "" && selectedProfile != Profile && Snapshot.Array("profiles").Any(p => p.Text("name") == selectedProfile))
                Accept(await transport.SendAsync("select-profile", SessionId, new JsonObject { ["name"] = selectedProfile }, cancellation));
            appliedAwaitingReconnect = false;
            skipRecoveryAfterConfirmedApply = false;
            Connected = true; Error = null;
            Validation = new();
            await SyncClientStateAsync(cancellation);
        }
        catch (Exception error) { Connected = false; Error = error.Message; throw; }
        finally { operations.Release(); Changed?.Invoke(); }
    }

    private bool PendingAlreadyCounted(PendingEdit edit)
    {
        var draft = Snapshot.Object("draft");
        if (draft["baseline"] is null) return false;
        JsonNode? baseline = draft["baseline"];
        JsonNode? current = draft["config"];
        string[] path;
        if (edit.Method == "set" && Metadata?.Field(edit.Arguments.Text("id")) is { } field)
            path = (field.Bool("global") ? Array.Empty<string>() : new[] { "_Profiles", edit.Profile }).Concat(field.Array("path").Select(JsonExtensions.Display)).ToArray();
        else if (edit.Method == "event")
            path = ["_Profiles", edit.Profile, "Game Logs Monitoring", "monitoredEvents", edit.Arguments.Text("id"), edit.Arguments.Object("values").First().Key];
        else return false;
        foreach (var key in path) { baseline = (baseline as JsonObject)?[key]; current = (current as JsonObject)?[key]; }
        return !JsonNode.DeepEquals(baseline, current);
    }

    private async Task<JsonObject> WaitForReadyHostAsync(CancellationToken cancellation)
    {
        var startup=System.Diagnostics.Stopwatch.StartNew();
        while(true) {
            try {
                await transport.EnsureAvailableAsync(cancellation);
                var hello=await transport.SendAsync("hello","",cancellation:cancellation);
                Protocol.VerifyHello(hello);return hello;
            }
            catch(BridgeException error) when((error.Code is "not-ready" or "timeout" or "disconnected") && startup.Elapsed<TimeSpan.FromSeconds(25)) {
                await Task.Delay(200,cancellation);
            }
        }
    }

    public PendingEdit? GetPending(string key) => pending.GetValueOrDefault(key);
    // Profiles may contain the key delimiter. Older checkpoints stored just the first component.
    private static string EditProfile(string key, string fallback, JsonObject profiles)
    {
        if (key.StartsWith("global|", StringComparison.Ordinal)) return fallback;
        var match = "";
        foreach (var (name, _) in profiles)
            if (name.Length > match.Length && key.StartsWith(name + "|", StringComparison.Ordinal)) match = name;
        return match.Length == 0 ? fallback : match;
    }
    public void Stage(string key, string label, string method, JsonObject arguments)
    {
        var origin = key.StartsWith(Profile + "|", StringComparison.Ordinal) ? Profile
            : EditProfile(key, Profile, Snapshot.Object("draft").Object("config").Object("_Profiles"));
        var issue = method == "set" ? LocalValidation.Check(Metadata?.Field(arguments.Text("id")), arguments["value"]) : null;
        pending[key] = new PendingEdit(key, origin, label, method, arguments.Bool("editing") ? arguments : arguments.Copy(), issue);
        generation++;
        Preserve();
        Changed?.Invoke();
    }
    public void AppendPendingRows(string key, string label, string kind, string group, JsonArray canonicalRows, JsonArray additions)
    {
        var rows = (JsonArray)(GetPending(key)?.Arguments["rows"] as JsonArray ?? canonicalRows).DeepClone();
        foreach (var addition in additions) rows.Add(addition?.DeepClone());
        Stage(key, label, "rows", new() { ["kind"] = kind, ["group"] = group, ["rows"] = rows });
    }
    public async Task SetModalAsync(bool active)
    {
        modalCount = Math.Max(0, modalCount + (active ? 1 : -1));
        await ProtectPendingAsync(); Changed?.Invoke();
    }
    public async Task DiscardPendingAsync(string key)
    {
        pending.Remove(key); generation++; Preserve(); await ProtectPendingAsync(); Changed?.Invoke();
    }
    public async Task ProtectPendingAsync()
    {
        if (!Connected) return;
        await operations.WaitAsync();
        try { await SyncClientStateAsync(); }
        catch (Exception error) { HandleError(error); }
        finally { operations.Release(); Changed?.Invoke(); }
    }
    public async Task AcceptPendingAsync(string? key = null)
    {
        await operations.WaitAsync();
        var selectedProfile = Profile;
        try {
            foreach(var edit in pending.Values.Where(edit=>key is null || edit.Key==key).ToArray()) {
                try {
                    if(Profile!=edit.Profile)await SendMutationAsync("select-profile",new(){["name"]=edit.Profile});
                    var arguments = edit.Arguments;
                    if (arguments.Bool("editing"))
                    {
                        arguments = arguments.Copy();
                        arguments.Remove("editing");
                        var rows = arguments.Array("rows");
                        if (rows.Count > 0 && rows[^1] is JsonArray last && last.All(v => JsonExtensions.Display(v) == ""))
                            rows.RemoveAt(rows.Count-1);
                    }
                    await SendMutationAsync(edit.Method, arguments);
                    if (ReferenceEquals(pending.GetValueOrDefault(edit.Key), edit)) pending.Remove(edit.Key);
                } catch(Exception error) {
                    if (ReferenceEquals(pending.GetValueOrDefault(edit.Key), edit)) pending[edit.Key]=edit with {Error=error.Message};
                    throw;
                }
            }
            await SyncClientStateAsync();
        } catch(Exception error) {HandleError(error);throw;}
        finally {
            try {
                if(Connected && Profile!=selectedProfile)await SendMutationAsync("select-profile",new(){["name"]=selectedProfile});
            } catch(Exception error) {HandleError(error);throw;}
            finally {operations.Release();Changed?.Invoke();}
        }
    }
    public async Task<JsonObject> MutateAsync(string method, JsonObject arguments)
    {
        await operations.WaitAsync();
        try {return await SendMutationAsync(method,arguments);}
        catch(Exception error) {HandleError(error);throw;}
        finally {operations.Release();Changed?.Invoke();}
    }
    private async Task<JsonObject> SendMutationAsync(string method, JsonObject arguments)
    {
        if (method == "profile" && arguments.Text("action") is "rename" or "delete" && pending.Values.Any(edit => edit.Profile == Profile))
            throw new BridgeException("pending-edit", "Correct or undo invalid fields for this profile before renaming or removing it.");
        if (method == "group" && arguments.Text("action") is "rename" or "delete" && pending.Values.Any(edit => edit.Profile == Profile && (edit.Arguments.Text("group") == arguments.Text("name") || (edit.Method == "group" && edit.Arguments.Text("name") == arguments.Text("name")))))
            throw new BridgeException("pending-edit", "Correct or undo invalid group member and shortcut fields before renaming or removing this group.");
        if (method == "sound" && arguments.Text("action") == "remove" && pending.Values.Any(edit => edit.Method == "sound" && edit.Arguments.Text("path").Equals(arguments.Text("path"), StringComparison.OrdinalIgnoreCase)))
            throw new BridgeException("pending-edit", "Correct or undo this sound's invalid gain before removing its library reference.");
        RequireConnection();
        if (HasLocalProtectedWork) await SyncClientStateAsync();
        if (transport is HybridTransport { Enabled: true } && (method == "set" ||
            method == "rows" && arguments.Text("kind") == "group-members" && arguments["rows"] is JsonArray))
        {
            var request = method == "rows" && !arguments.ContainsKey("start") ? MemberPatch(arguments) : arguments.Copy();
            var response = await transport.SendAsync("stage", SessionId, request);
            var path = response.Array("path").Select(JsonExtensions.Display).ToArray();
            var target = Snapshot.Object("draft").Object("config");
            foreach (var key in path[..^1])
            {
                target[key] ??= new JsonObject();
                target = target[key]!.AsObject();
            }
            var value = response["value"];
            if (response["start"] is not null)
            {
                var array = target.Array(path[^1]);
                var start = response.Int("start");
                var removed = new JsonArray();
                for (int i=0; i<response.Int("remove"); i++)
                {
                    removed.Add(array[start]?.DeepClone());
                    array.RemoveAt(start);
                }
                if (!replaying) History.RecordRows(path, start, removed, value!.AsArray(), arguments.Text("group"));
                foreach (var item in value!.AsArray()) array.Insert(start++, item?.DeepClone());
            }
            else
            {
                if (!replaying) History.RecordValue(path, target[path[^1]], value, target.ContainsKey(path[^1]),
                    method == "set" ? arguments.Text("id") : null);
                target[path[^1]] = value?.DeepClone();
            }
            if (method == "set")
            {
                var id = arguments.Text("id");
                var values = Snapshot.Object("values");
                values.Object(id)["value"] = Metadata!.Field(id).Text("kind") == "bool" ? JsonValue.Create(JsonExtensions.IsTrue(value)) : value?.DeepClone();
                foreach (var field in Metadata.Fields.Where(f => f.Text("dependency") == id))
                {
                    var dependent = values.Object(field.Text("id"));
                    dependent["enabled"] = !dependent.Bool("inherited") && JsonExtensions.IsTrue(value);
                }
            }
            Snapshot["changeCount"] = response.Int("changeCount");
            Snapshot["dirty"] = response.Bool("dirty");
            generation++; Preserve(); Error = null;
            return Snapshot;
        }
        var before = Snapshot.Object("draft");
        var result=await transport.SendAsync(method,SessionId,arguments.Copy());
        if(result["session"] is not null)Accept(result);
        else if(result["snapshot"] is JsonObject snapshot)Accept(snapshot);
        if (method is not ("apply" or "discard" or "restore-draft" or "snapshot" or "end" or "select-profile") &&
            !ReferenceEquals(before, Snapshot.Object("draft"))) History.Record(before, Snapshot.Object("draft"));
        generation++;
        if (method is "apply" or "discard") { History.Clear(); await ClearCheckpointAsync(); Recovered = false; }
        else if (method != "end") Preserve();
        Error=null;return result;
    }
    private JsonObject MemberPatch(JsonObject arguments)
    {
        var table = Metadata!.Tables.First(t => t.Text("kind") == "group-members");
        JsonNode? node = Snapshot.Object("draft")["config"];
        foreach (var part in table.Array("path").Select(JsonExtensions.Display))
            node = node?[part switch { "{profile}" => Profile, "{group}" => arguments.Text("group"), _ => part }];
        if (node is not JsonArray original) return arguments.Copy();
        var rows = arguments.Array("rows");
        int n = Math.Min(original.Count, rows.Count), start = 0, tail = 0;
        bool Same(int oldIndex, int newIndex) => rows[newIndex] is JsonArray { Count: 1 } row &&
            JsonExtensions.Display(original[oldIndex]) == table.Text("prefix") + JsonExtensions.Display(row[0]);
        while (start < n && Same(start,start)) start++;
        while (tail < n - start && Same(original.Count-1-tail,rows.Count-1-tail)) tail++;
        return new() { ["kind"]="group-members", ["group"]=arguments.Text("group"), ["start"]=start,
            ["remove"]=original.Count-start-tail, ["length"]=original.Count,
            ["rows"]=new JsonArray(rows.Skip(start).Take(rows.Count-start-tail).Select(r=>r?.DeepClone()).ToArray()) };
    }
    private Task ClearCheckpointAsync() => checkpoint?.ClearAsync() ?? Task.CompletedTask;
    private bool compactClientState;
    private async Task SyncClientStateAsync(CancellationToken cancellation = default)
    {
        var args = new JsonObject { ["dirty"] = HasLocalProtectedWork };
        if (compactClientState) args["compact"] = true;
        var result = await transport.SendAsync("client-state", SessionId, args, cancellation);
        if (!compactClientState) { Accept(result); return; }
        // The command changes only this flag. Keep the v1 recovery encoding numeric.
        var dirty = result.Bool("clientDirty");
        Snapshot["dirty"] = result.Bool("dirty");
        Snapshot["clientDirty"] = dirty;
        if (Snapshot["draft"] is JsonObject draft) draft["clientDirty"] = dirty ? 1 : 0;
        if (recovery is JsonObject retained) retained["clientDirty"] = dirty ? 1 : 0;
        Preserve();
    }

    private bool supportsStatus;
    public Task<JsonObject> CheckConnectionAsync() => ReadAsync(supportsStatus ? "status" : "snapshot");

    public async Task<JsonObject> ReadAsync(string method, JsonObject? arguments = null)
    {
        await operations.WaitAsync();
        try { RequireConnection(); return await transport.SendAsync(method, SessionId, arguments?.Copy()); }
        catch (Exception error) { HandleError(error); throw; }
        finally { operations.Release(); Changed?.Invoke(); }
    }
    public async Task<JsonObject> ValidateAsync()
    {
        var requested = generation;
        var result = await ReadAsync("validate");
        if (requested == generation) { Validation = result; Changed?.Invoke(); }
        return result;
    }
    public async Task<bool> ApplyAsync()
    {
        if (pending.Count != 0) throw new BridgeException("pending-edit", "Correct the highlighted fields before applying. Their values are retained on their original pages.");
        var validation = await ValidateAsync();
        if (!validation.Bool("canApply")) throw new BridgeException("validation", "Resolve the validation issues or conflicting edits shown below before applying.", validation);
        var result = await MutateAsync("apply", new JsonObject());
        if (!result.Bool("applied")) throw new BridgeException("save-failed", "The application did not confirm that the settings were saved. Your draft is retained.");
        if (result["snapshot"] is JsonObject snapshot) Accept(snapshot);
        var restart = result.Bool("restartRequired");
        appliedAwaitingReconnect = restart;
        if (restart) { restartBegan = DateTime.UtcNow; restartingPid = runtimePid; }
        if (restart) { Connected = false; Snapshot["dirty"] = false; }
        else { await MutateAsync("snapshot", new JsonObject()); await ProtectPendingAsync(); }
        Changed?.Invoke(); return restart;
    }
    public async Task DiscardAsync()
    {
        await MutateAsync("discard", new JsonObject());
        pending.Clear();
        await ProtectPendingAsync();
        await ValidateAsync();Changed?.Invoke();
    }
    public async Task EndAsync(bool discard)
    {
        if (!discard && Dirty) throw new BridgeException("unsaved", "Apply or explicitly discard the settings draft before closing.");
        if (Connected) await MutateAsync("end", new JsonObject { ["discard"] = discard });
        Connected = false;
        if (discard || !Dirty) await ClearCheckpointAsync();
    }
    private void Accept(JsonObject snapshot)
    {
        Snapshot = snapshot.Copy();
        if (snapshot["draft"] is not null) recovery = Snapshot["draft"];
        if (transport is HybridTransport hybrid) hybrid.Document = Snapshot;
    }
    private void RequireConnection() { if (!Connected) throw new BridgeException("disconnected", "The settings service is disconnected. Reconnect to continue; your draft and unfinished edits are retained."); }
    private void HandleError(Exception error)
    {
        Error = error.Message;
        if (error is BridgeException { IsDisconnected: true } || error is IOException) Connected = false;
    }
    public async ValueTask DisposeAsync()
    {
        try { if (Connected && !Dirty) await EndAsync(false); } catch (Exception) { }
        transport.Dispose(); operations.Dispose();
    }
}
