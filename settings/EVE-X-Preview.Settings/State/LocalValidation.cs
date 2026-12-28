using System.Globalization;
using System.Text.Json.Nodes;
using EveX.Settings.Bridge;

namespace EveX.Settings.State;

internal static class LocalValidation
{
    internal static string? Check(JsonObject? field, JsonNode? value)
    {
        if (field is null) return null;
        var text = JsonExtensions.Display(value).Trim();
        var kind = field.Text("kind");
        if (kind is "integer" or "number" or "slider")
        {
            var style = NumberStyles.AllowLeadingSign | (kind == "number" ? NumberStyles.AllowDecimalPoint : NumberStyles.None);
            if (!decimal.TryParse(text, style, CultureInfo.InvariantCulture, out var number))
                return kind == "number" ? "Enter a number." : "Enter a whole number.";
            if (number < (decimal)field.Number("min") || number > (decimal)field.Number("max"))
                return $"Enter a value from {field.Text("min")} to {field.Text("max")}.";
        }
        if (kind == "choice" && !field.Array("choices").Any(c => c.Text("value") == text))
            return "Select one of the available options.";
        return null;
    }
}
