using System;
using System.Collections.Generic;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace LLDOCX.Formatting
{
    public sealed class FormatFileException : Exception
    {
        public FormatFileException(string message, Exception inner = null) : base(message, inner) { }
    }

    public static class FormatSerializer
    {
        static readonly JsonSerializerOptions Options = CreateOptions();

        static JsonSerializerOptions CreateOptions()
        {
            var o = new JsonSerializerOptions
            {
                PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                WriteIndented = true,
                DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
                ReadCommentHandling = JsonCommentHandling.Skip,
                AllowTrailingCommas = true,
                PropertyNameCaseInsensitive = true,
            };
            o.Converters.Add(new JsonStringEnumConverter(null, false));
            return o;
        }

        public static string ToJson(DocumentFormat format)
        {
            return JsonSerializer.Serialize(format, Options);
        }

        /// <summary>Reads a format file. Throws FormatFileException with a user-readable reason.</summary>
        public static DocumentFormat FromJson(string json)
        {
            if (string.IsNullOrWhiteSpace(json)) throw new FormatFileException("The file is empty.");
            int schemaVersion = CheckSchemaVersion(json);
            DocumentFormat f;
            try
            {
                f = JsonSerializer.Deserialize<DocumentFormat>(json, Options);
            }
            catch (JsonException ex)
            {
                string where = ex.LineNumber.HasValue ? " (problem near line " + (ex.LineNumber.Value + 1) + ")" : "";
                throw new FormatFileException("The file is not a valid format" + where + ".", ex);
            }
            if (f == null) throw new FormatFileException("The file is empty.");
            f.SchemaVersion = schemaVersion;
            if (f.SchemaVersion > DocumentFormat.CurrentSchemaVersion)
                throw new FormatFileException("It was made by a newer version of LL-Docx.");
            if (f.SchemaVersion < 1) throw new FormatFileException("It has no schema version.");
            Guid id;
            if (!Guid.TryParse(f.Id, out id)) throw new FormatFileException("It has no valid ID.");
            f.Id = id.ToString("D");
            if (string.IsNullOrWhiteSpace(f.Name)) throw new FormatFileException("It has no name.");
            Normalize(f);
            return f;
        }

        /// <summary>Returns the file's schema version (1 when the key is missing). Throws if it is unreadable or unsupported.</summary>
        static int CheckSchemaVersion(string json)
        {
            try
            {
                using (var doc = JsonDocument.Parse(json, new JsonDocumentOptions
                    { CommentHandling = JsonCommentHandling.Skip, AllowTrailingCommas = true }))
                {
                    var root = doc.RootElement;
                    if (root.ValueKind == JsonValueKind.Null) throw new FormatFileException("The file is empty.");
                    if (root.ValueKind != JsonValueKind.Object) throw new FormatFileException("The file is not a valid format.");
                    int version = 1;
                    foreach (var p in root.EnumerateObject())
                    {
                        if (!string.Equals(p.Name, "schemaVersion", StringComparison.OrdinalIgnoreCase)) continue;
                        if (p.Value.ValueKind != JsonValueKind.Number || !p.Value.TryGetInt32(out version))
                            throw new FormatFileException("It has no schema version.");
                        break;
                    }
                    if (version < 1) throw new FormatFileException("It has no schema version.");
                    if (version > DocumentFormat.CurrentSchemaVersion)
                        throw new FormatFileException("It was made by a newer version of LL-Docx.");
                    return version;
                }
            }
            catch (JsonException ex)
            {
                string where = ex.LineNumber.HasValue ? " (problem near line " + (ex.LineNumber.Value + 1) + ")" : "";
                throw new FormatFileException("The file is not a valid format" + where + ".", ex);
            }
        }

        /// <summary>A deep, independent copy. Keeps Source and FilePath.</summary>
        public static DocumentFormat Clone(DocumentFormat format)
        {
            var copy = JsonSerializer.Deserialize<DocumentFormat>(ToJson(format), Options);
            Normalize(copy);
            copy.Source = format.Source;
            copy.FilePath = format.FilePath;
            return copy;
        }

        static void Normalize(DocumentFormat f)
        {
            if (f.Page == null) f.Page = new PageSettings();
            if (f.Page.Header == null) f.Page.Header = new HeaderFooterArea();
            if (f.Page.Footer == null) f.Page.Footer = new HeaderFooterArea();
            if (f.Page.FirstPageHeader == null) f.Page.FirstPageHeader = new HeaderFooterArea();
            if (f.Page.FirstPageFooter == null) f.Page.FirstPageFooter = new HeaderFooterArea();
            if (f.Roles == null) f.Roles = new Dictionary<FormatRole, RoleSettings>();
        }
    }
}
