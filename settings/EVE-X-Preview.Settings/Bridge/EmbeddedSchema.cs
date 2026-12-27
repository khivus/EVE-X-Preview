using System.Text.Json.Nodes;

namespace EveX.Settings.Bridge;

internal static class EmbeddedSchema
{
    internal static JsonObject? Read()
    {
        using var stream = typeof(EmbeddedSchema).Assembly.GetManifestResourceStream("EveX.Settings.Schema.json");
        if (stream is null) return null;
        var value = JsonNode.Parse(stream)!.AsObject();
        if (value.Int("engineVersion") != 2 || value.Int("schemaVersion") != 1 ||
            value.Array("fields").Count == 0 || value.Array("fonts").Count != 0)
            throw new InvalidDataException("Invalid settings schema");
        return value;
    }
}
