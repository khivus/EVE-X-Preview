using System.Text.Json.Nodes;
using EveX.Settings.Bridge;

namespace EveX.Settings.State;

// Store only the affected leaves. A paste, reorder or profile operation is
// one reversible transaction even when it changes several storage paths.
internal sealed class DraftHistory
{
    private sealed record Delta(string[] Path, JsonNode? Old, JsonNode? New, bool Had, bool Has, int Start = -1,
        string? Field = null, string? Group = null);
    private readonly Stack<List<Delta>> undo = new(), redo = new();
    public int Count => undo.Count;
    public bool CanRedo => redo.Count != 0;
    public void Clear() { undo.Clear(); redo.Clear(); }
    public void Record(JsonObject before, JsonObject after)
    {
        if (before["config"] is null || after["config"] is null || JsonNode.DeepEquals(before["config"], after["config"])) return;
        var changes = new List<Delta>();
        foreach (var key in new[] { "config", "profile", "profileOrigins", "undo" })
            Diff([key], before[key], after[key], changes);
        Push(changes);
    }
    public void RecordRows(string[] path, int start, JsonArray removed, JsonArray inserted, string group)
    {
        if (!JsonNode.DeepEquals(removed, inserted))
            Push([new Delta(["config", ..path], removed, inserted.DeepClone(), true, true, start, Group: group)]);
    }
    public void RecordValue(string[] path, JsonNode? before, JsonNode? after, bool existed, string? field)
    {
        var changes = new List<Delta>();
        if (existed && field != null && !JsonNode.DeepEquals(before, after))
            changes.Add(new(["config", ..path], before?.DeepClone(), after?.DeepClone(), true, true, Field: field));
        else if (existed) Diff(["config", ..path], before, after, changes);
        else changes.Add(new(["config", ..path], null, after?.DeepClone(), false, true));
        Push(changes);
    }

    public JsonObject? CompactEdit(JsonObject current, string profile, Metadata metadata, bool forward)
    {
        var transaction = (forward ? redo : undo).Peek();
        if (transaction.Count != 1) return null;
        var d = transaction[0];
        if (d.Path.Length > 2 && d.Path[1] == "_Profiles" && d.Path[2] != profile) return null;
        var next = forward ? d.New : d.Old;
        if (d.Field is not null) return new() { ["id"] = d.Field, ["value"] = next?.DeepClone() };
        if (d.Group is null) return null;
        JsonNode? node = current;
        foreach (var key in d.Path) node = node?[key];
        if (node is not JsonArray members) return null;
        var prefix = metadata.Tables.First(t => t.Text("kind") == "group-members").Text("prefix");
        var rows = new JsonArray();
        foreach (var item in next!.AsArray())
        {
            var name = JsonExtensions.Display(item);
            if (!name.StartsWith(prefix, StringComparison.Ordinal)) return null;
            rows.Add(new JsonArray(JsonValue.Create(name[prefix.Length..])));
        }
        return new() { ["kind"]="group-members", ["group"]=d.Group, ["rows"]=rows, ["start"]=d.Start,
            ["remove"]=(forward ? d.Old : d.New)!.AsArray().Count, ["length"]=members.Count };
    }
    private void Push(List<Delta> changes)
    {
        if (changes.Count == 0) return;
        undo.Push(changes); redo.Clear();
    }
    private static void Diff(string[] path, JsonNode? a, JsonNode? b, List<Delta> changes)
    {
        if (JsonNode.DeepEquals(a, b)) return;
        if (a is JsonObject left && b is JsonObject right)
        {
            foreach (var key in left.Select(x => x.Key).Union(right.Select(x => x.Key)))
                if (left.ContainsKey(key) && right.ContainsKey(key)) Diff([..path, key], left[key], right[key], changes);
                else changes.Add(new([..path,key], left[key]?.DeepClone(), right[key]?.DeepClone(), left.ContainsKey(key), right.ContainsKey(key)));
            return;
        }
        if (a is JsonArray oldRows && b is JsonArray rows)
        {
            int start = 0, tail = 0, n = Math.Min(rows.Count, oldRows.Count);
            while (start < n && JsonNode.DeepEquals(rows[start], oldRows[start])) start++;
            while (tail < n-start && JsonNode.DeepEquals(rows[rows.Count-tail-1], oldRows[oldRows.Count-tail-1])) tail++;
            JsonArray Slice(JsonArray array) => new(array.Skip(start).Take(array.Count-start-tail).Select(v => v?.DeepClone()).ToArray());
            changes.Add(new(path, Slice(oldRows), Slice(rows), true, true, start));
        }
        else changes.Add(new(path, a?.DeepClone(), b?.DeepClone(), true, true));
    }
    public JsonObject Replay(JsonObject current, bool forward)
    {
        var result = current.Copy();
        foreach (var change in (forward ? redo : undo).Peek())
        {
            JsonNode node = result;
            foreach (var part in change.Path[..^1]) node = node[part]!;
            var key = change.Path[^1];
            var next = forward ? change.New : change.Old;
            if (change.Start >= 0)
            {
                var rows = node[key]!.AsArray();
                var remove = (forward ? change.Old : change.New)!.AsArray().Count;
                for (var i=0; i<remove; i++) rows.RemoveAt(change.Start);
                var index = change.Start;
                foreach (var row in next!.AsArray()) rows.Insert(index++, row?.DeepClone());
            }
            else if (forward ? change.Has : change.Had) node[key] = next?.DeepClone();
            else node.AsObject().Remove(key);
        }
        return result;
    }
    public void Confirm(bool forward) => (forward ? undo : redo).Push((forward ? redo : undo).Pop());
}
