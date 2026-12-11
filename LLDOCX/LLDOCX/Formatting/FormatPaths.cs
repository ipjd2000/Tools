using System;
using System.IO;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    static class FormatPaths
    {
        /// <summary>The Formats folder beside the installed add-in. CodeBase, not Location: VSTO may shadow-copy the DLL.</summary>
        public static string OrganizationFolder
        {
            get
            {
                string dll = new Uri(typeof(FormatPaths).Assembly.CodeBase).LocalPath;
                return Path.Combine(Path.GetDirectoryName(dll), "Formats");
            }
        }

        public static string PersonalFolder
        {
            get
            {
                return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "LL-Docx", "Formats");
            }
        }

        public static FormatStore CreateStore()
        {
            return new FormatStore(OrganizationFolder, PersonalFolder);
        }
    }
}
