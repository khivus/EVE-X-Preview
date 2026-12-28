using System.Text.Json.Nodes;

namespace EveX.Settings.Bridge;

// One client owns both connections. The runtime holds the editing lease and is
// the sole online writer. The engine owns parsing, migrations and validation.
internal sealed class HybridTransport(string installation, JsonObject schema) : IBridgeTransport
{
    private readonly BridgeTransport runtime = new(installation);
    private readonly BridgeTransport engine = new(installation, engine: true) { Extended = true };
    private bool online, legacy;
    private string lease = "";
    private int revision;
    private JsonObject? hello;
    private bool? protectedState;
    internal JsonObject? Document { get; set; }
    internal bool Enabled => !legacy;
    internal string Identity { get; } = InstallationIdentity.Hash(installation);
    public bool RuntimeAvailable => runtime.RuntimeAvailable;
    public bool HasUncertainApply => runtime.HasUncertainApply || engine.HasUncertainApply;
    public Task<JsonObject?> RecoverApplyAsync(CancellationToken cancellation = default) =>
        (runtime.HasUncertainApply ? runtime : engine).RecoverApplyAsync(cancellation);

    public async Task EnsureAvailableAsync(CancellationToken cancellation = default)
    {
        online = RuntimeAvailable;
        legacy = false;
        protectedState = null;
        hello = null;
        if (online)
        {
            await runtime.EnsureAvailableAsync(cancellation);
            hello = await runtime.SendAsync("hello", "", cancellation: cancellation);
            Protocol.VerifyHello(hello);
            legacy = hello.Int("engineVersion") != 2 || hello.Text("release") != schema.Text("version");
            runtime.Extended = !legacy;
            if (legacy) return;
        }
        await engine.EnsureAvailableAsync(cancellation);
        var info = await engine.SendAsync("hello", "", cancellation: cancellation);
        Protocol.VerifyHello(info);
        if (info.Text("role") != "engine" || info.Int("engineVersion") != 2 || info.Text("release") != schema.Text("version"))
            throw new BridgeException("incompatible", "The embedded settings engine does not match the editor.");
        if (!online) { info["role"] = "offline"; hello = info; }
    }

    private async Task ProtectAsync(bool dirty, CancellationToken token)
    {
        if (!online || protectedState == dirty) return;
        await runtime.SendAsync("client-state", lease, new() { ["dirty"] = dirty, ["compact"] = true }, token);
        protectedState = dirty;
    }

    public async Task<JsonObject> SendAsync(string method, string session, JsonObject? arguments = null, CancellationToken cancellation = default)
    {
        if (legacy) return await runtime.SendAsync(method, session, arguments, cancellation);
        if (method == "hello") return hello!;
        if (online != RuntimeAvailable)
            throw new BridgeException("runtime-started", "The runtime changed. Reconnecting with the retained draft.");
        var args = arguments ?? new JsonObject();
        if (method == "metadata")
        {
            var result = schema.Copy();
            var dynamicData = await (online ? runtime : engine).SendAsync("environment", "", cancellation: cancellation);
            result["translations"] = dynamicData["translations"]?.DeepClone();
            result["fonts"] = dynamicData["fonts"]?.DeepClone();
            return result;
        }
        if (method == "begin")
        {
            revision = 0;
            if (online)
            {
                var current = await runtime.SendAsync("begin", "", new() { ["clientPid"] = Environment.ProcessId, ["engineLease"] = true }, cancellation);
                lease = current.Text("session");
                if (args["recovery"] is null) args["recovery"] = current["draft"]!.DeepClone();
            }
        }
        else if (method == "status" && online)
            await runtime.SendAsync("status", lease, cancellation: cancellation);
        else if (method == "end" && online)
            await runtime.SendAsync("end", lease, new() { ["discard"] = true }, cancellation);
        else if (method == "discard" && online)
        {
            var fresh = await runtime.SendAsync("discard", lease, cancellation: cancellation);
            lease = fresh.Text("session");
            protectedState = false;
            method = "restore-draft";
            args = new() { ["draft"] = fresh["draft"]!.DeepClone() };
        }
        else if (method == "apply" && online)
        {
            var validation = await engine.SendAsync("validate", session, cancellation: cancellation);
            if (!validation.Bool("canApply")) throw new BridgeException("validation", "Correct the draft before applying.", validation);
            return await runtime.SendAsync("apply", lease, new() { ["engineDraft"] = Document!["draft"]!.DeepClone() }, cancellation);
        }
        else if (method == "command" && online)
        {
            var name = args.Text("name");
            if (name is "session-statistics" or "statistics-scan-start" or "statistics-scan-stop" or "running-windows"
                or "show-log" or "export-diagnostics" or "live-preview-status" or "toggle-live-previews" or "recover-offscreen-thumbnails"
                or "check-updates" or "update-status" or "download-settings" or "install-stable" or "install-prerelease" or "changelog")
                return await runtime.SendAsync(method, lease, args, cancellation);
            if (name is "capture-client-placement" or "reset-thumbnail-sizes" or "detected-sources")
            {
                args["draft"] = Document!["draft"]!.DeepClone();
                var live = await runtime.SendAsync("runtime-command", lease, args, cancellation);
                if (live["draft"] is null) return live;
                method = "restore-draft";
                args = new() { ["draft"] = live["draft"]!.DeepClone() };
            }
        }
        if (method == "validate") method = "validate-section";
        if (method == "stage")
        {
            args["revision"] = revision;
            args["profile"] = Document!.Text("profile");
        }
        var response = await engine.SendAsync(method, session, args, cancellation);
        if (method == "stage") revision = response.Int("revision");
        if (method == "validate-section" && response.Int("revision") != revision)
            throw new BridgeException("stale-session", "The draft changed during validation.");
        if (response["runtime"] is not null) response["runtime"] = online;
        if (response["dirty"] is not null) await ProtectAsync(response.Bool("dirty"), cancellation);
        return response;
    }

    public void Dispose() { runtime.Dispose(); engine.Dispose(); }
}
