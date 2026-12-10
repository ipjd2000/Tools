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
            };
            o.Converters.Add(new JsonStringEnumConverter());
            return o;
        }

        public static string ToJson(DocumentFormat format)
        {
            return JsonSerializer.Serialize(format, Options);
        }

        /// <summary>Reads a format file. Throws FormatFileException with a user-readable reason.</summary>
        public static DocumentFormat FromJson(string json)
        {
            DocumentFormat f;
            try
            {
                f = JsonSerializer.Deserialize<DocumentFormat>(json, Options);
            }
            catch (JsonException ex)
            {
                throw new FormatFileException("The file is not a valid format: " + ex.Message, ex);
            }
            if (f == null) throw new FormatFileException("The file is empty.");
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
