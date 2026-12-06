using System;
using System.Collections.Generic;
using System.IO;

namespace CaiOfficeTool
{
    internal sealed class ShortcutCopyResult
    {
        public int CopiedCount { get; set; }
        public IList<string> MissingApps { get; set; }

        public ShortcutCopyResult()
        {
            MissingApps = new List<string>();
        }
    }

    internal static class ShortcutHelper
    {
        /// <summary>
        /// Checks whether a shortcut file name corresponds to the requested Office app
        /// (for example "Word" matches "Word.lnk" or "Word 2016.lnk", not "WordPad.lnk").
        /// </summary>
        public static bool IsShortcutForApp(string fileNameWithoutExtension, string appName)
        {
            if (string.IsNullOrEmpty(fileNameWithoutExtension) || string.IsNullOrEmpty(appName))
            {
                return false;
            }

            if (string.Equals(fileNameWithoutExtension, appName, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return fileNameWithoutExtension.StartsWith(appName + " ", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Copies Start Menu shortcuts for the specified Office apps onto the Desktop.
        /// </summary>
        public static ShortcutCopyResult CopyShortcutsToDesktop(IEnumerable<string> selectedApps)
        {
            var result = new ShortcutCopyResult();
            var searchRoots = new List<string>
            {
                Environment.GetFolderPath(Environment.SpecialFolder.CommonPrograms),
                Environment.GetFolderPath(Environment.SpecialFolder.Programs)
            };

            string desktopDir = Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory);
            if (string.IsNullOrEmpty(desktopDir) || !Directory.Exists(desktopDir))
            {
                desktopDir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            }

            var allLinks = CollectLinks(searchRoots);

            foreach (string app in selectedApps)
            {
                bool foundForApp = false;
                foreach (string linkPath in allLinks)
                {
                    string nameNoExt = Path.GetFileNameWithoutExtension(linkPath);
                    if (!IsShortcutForApp(nameNoExt, app)) continue;

                    string target = Path.Combine(desktopDir, Path.GetFileName(linkPath));
                    File.Copy(linkPath, target, true);
                    result.CopiedCount++;
                    foundForApp = true;
                }

                if (!foundForApp)
                {
                    result.MissingApps.Add(app);
                }
            }

            return result;
        }

        private static List<string> CollectLinks(IEnumerable<string> roots)
        {
            var links = new List<string>();
            foreach (string root in roots)
            {
                if (string.IsNullOrEmpty(root) || !Directory.Exists(root)) continue;
                try
                {
                    links.AddRange(Directory.GetFiles(root, "*.lnk", SearchOption.AllDirectories));
                }
                catch
                {
                    // Skip inaccessible folders under Start Menu.
                }
            }
            return links;
        }
    }
}
