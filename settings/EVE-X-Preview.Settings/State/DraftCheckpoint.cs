using System.Text.Json;
using System.Text.Json.Nodes;
using EveX.Settings.Bridge;

namespace EveX.Settings.State;

internal sealed class DraftCheckpoint(string identity)
{
    internal sealed record State(int Version, string Installation, JsonObject Draft, PendingEdit[] Pending);
    private readonly string file = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "EVE-X-Preview", "Drafts", identity + ".json");
    private readonly SemaphoreSlim writes = new(1, 1);
    private CancellationTokenSource? delay;
    internal async Task<State?> ReadAsync()
    {
        if (!File.Exists(file)) return null;
        await using var stream = File.OpenRead(file);
        if (stream.Length > Protocol.TransferLimit * 2L) throw new InvalidDataException("The recovery draft exceeds its size limit.");
        var state = await JsonSerializer.DeserializeAsync<State>(stream);
        if (state is null || state.Version != 2 || state.Installation != identity || state.Draft.Text("installation") != identity)
            throw new InvalidDataException("The recovery draft is incompatible with this installation.");
        return state;
    }

    internal async void Schedule(Func<(bool dirty, JsonNode? draft, PendingEdit[] pending)> capture)
    {
        delay?.Cancel();
        using var timer = new CancellationTokenSource();
        delay = timer;
        try
        {
            await Task.Delay(350, timer.Token);
            var (dirty, draft, pending) = capture();
            var state = dirty && draft is JsonObject doc ? new State(2, identity, doc.Copy(), pending) : null;
            await writes.WaitAsync(timer.Token);
            try
            {
                if (state is null) File.Delete(file);
                else await Task.Run(() => Save(state), timer.Token);
            }
            finally { writes.Release(); }
        }
        catch (OperationCanceledException) { }
        catch (Exception e) { Failed?.Invoke(e.Message); }
        finally { if (ReferenceEquals(timer, delay)) delay = null; }
    }

    internal Action<string>? Failed;
    private void Save(State state)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(file)!);
        var temp = file + ".tmp";
        try
        {
            using (var stream = File.Create(temp))
            {
                JsonSerializer.Serialize(stream, state);
                if (stream.Length > Protocol.TransferLimit * 2L) throw new InvalidDataException("Recovery draft too large.");
                stream.Flush(true);
            }
            File.Move(temp, file, true);
        }
        finally { File.Delete(temp); }
    }
    internal async Task ClearAsync()
    {
        delay?.Cancel();
        await writes.WaitAsync();
        try { File.Delete(file); }
        finally { writes.Release(); }
    }
}
