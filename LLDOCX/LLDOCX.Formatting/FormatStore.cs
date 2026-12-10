using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace LLDOCX.Formatting
{
    public sealed class FormatLoadProblem
    {
        public FormatLoadProblem(string filePath, string reason) { FilePath = filePath; Reason = reason; }
        public string FilePath { get; private set; }
        public string Reason { get; private set; }
    }

    public sealed class FormatLoadResult
    {
        public List<DocumentFormat> Formats { get; } = new List<DocumentFormat>();
        public List<FormatLoadProblem> Problems { get; } = new List<FormatLoadProblem>();
    }

    /// <summary>Organization formats (read-only) and the user's own formats, one JSON file each.</summary>
    public sealed class FormatStore
    {
        static readonly Encoding Utf8NoBom = new UTF8Encoding(false);

        public FormatStore(string organizationFolder, string personalFolder)
        {
            OrganizationFolder = organizationFolder;
            PersonalFolder = personalFolder;
        }

        public string OrganizationFolder { get; private set; }
        public string PersonalFolder { get; private set; }

        public FormatLoadResult LoadAll()
        {
            var result = new FormatLoadResult();
            var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (Directory.Exists(OrganizationFolder))
                result.Formats.AddRange(LoadFolder(OrganizationFolder, FormatSource.Organization, ids, result.Problems));
            else
                result.Problems.Add(new FormatLoadProblem(OrganizationFolder, "The organization formats folder is missing. Reinstall LL-Docx."));

            if (Directory.Exists(PersonalFolder))
                result.Formats.AddRange(LoadFolder(PersonalFolder, FormatSource.Personal, ids, result.Problems));
            return result;
        }

        static List<DocumentFormat> LoadFolder(string folder, FormatSource source, HashSet<string> ids, List<FormatLoadProblem> problems)
        {
            var loaded = new List<DocumentFormat>();
            IEnumerable<string> files;
            try
            {
                files = Directory.GetFiles(folder)
                    .Where(p => string.Equals(Path.GetExtension(p), ".json", StringComparison.OrdinalIgnoreCase))
                    .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
                    .ToList();
            }
            catch (IOException ex) { problems.Add(new FormatLoadProblem(folder, "The folder can't be read: " + ex.Message)); return loaded; }
            catch (UnauthorizedAccessException ex) { problems.Add(new FormatLoadProblem(folder, "The folder can't be read: " + ex.Message)); return loaded; }
            foreach (var path in files)
            {
                DocumentFormat f;
                try
                {
                    f = FormatSerializer.FromJson(File.ReadAllText(path, Encoding.UTF8));
                }
                catch (FormatFileException ex) { problems.Add(new FormatLoadProblem(path, ex.Message)); continue; }
                catch (IOException ex) { problems.Add(new FormatLoadProblem(path, "It can't be read: " + ex.Message)); continue; }
                catch (UnauthorizedAccessException ex) { problems.Add(new FormatLoadProblem(path, "It can't be read: " + ex.Message)); continue; }

                if (!ids.Add(f.Id))
                {
                    problems.Add(new FormatLoadProblem(path, "Another format with the same ID was already loaded."));
                    continue;
                }
                f.Source = source;
                f.FilePath = path;
                loaded.Add(f);
            }
            return loaded.OrderBy(f => f.Name, StringComparer.OrdinalIgnoreCase).ToList();
        }

        public DocumentFormat CreateNew()
        {
            return new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = "", Source = FormatSource.Personal };
        }

        public DocumentFormat Copy(DocumentFormat source, IEnumerable<DocumentFormat> existing)
        {
            var copy = FormatSerializer.Clone(source);
            copy.Id = Guid.NewGuid().ToString("D");
            copy.Source = FormatSource.Personal;
            copy.FilePath = null;

            var names = new HashSet<string>((existing ?? Enumerable.Empty<DocumentFormat>()).Select(f => (f.Name ?? "").Trim()),
                StringComparer.OrdinalIgnoreCase);
            string baseName = "Copy of " + (source.Name ?? "").Trim();
            string name = baseName;
            for (int n = 2; names.Contains(name); n++) name = baseName + " (" + n + ")";
            copy.Name = name;
            return copy;
        }

        public void Save(DocumentFormat format)
        {
            if (format.Source == FormatSource.Organization)
                throw new InvalidOperationException("Organization formats can't be changed.");
            Directory.CreateDirectory(PersonalFolder);
            string path = PersonalPathFor(format);
            string temp = path + ".tmp";
            File.WriteAllText(temp, FormatSerializer.ToJson(format), Utf8NoBom);
            if (File.Exists(path)) File.Replace(temp, path, null);
            else File.Move(temp, path);
            format.FilePath = path;
        }

        public void Delete(DocumentFormat format)
        {
            if (format.Source == FormatSource.Organization)
                throw new InvalidOperationException("Organization formats can't be deleted.");
            string path = PersonalPathFor(format);
            if (File.Exists(path)) File.Delete(path);
        }

        /// <summary>The file a personal format is saved to: the file it was loaded from if that is in the personal folder, otherwise &lt;id&gt;.json.</summary>
        string PersonalPathFor(DocumentFormat format)
        {
            if (!string.IsNullOrEmpty(format.FilePath) && IsInPersonalFolder(format.FilePath))
                return format.FilePath;
            return Path.Combine(PersonalFolder, format.Id + ".json");
        }

        bool IsInPersonalFolder(string filePath)
        {
            char[] separators = { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar };
            string directory = Path.GetDirectoryName(Path.GetFullPath(filePath)).TrimEnd(separators);
            string folder = Path.GetFullPath(PersonalFolder).TrimEnd(separators);
            return string.Equals(directory, folder, StringComparison.OrdinalIgnoreCase);
        }
    }
}
