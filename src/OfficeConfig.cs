using System;
using System.Collections.Generic;
using System.Xml.Linq;
using Microsoft.Win32;

namespace CaiOfficeTool
{
    internal enum OfficeVersion
    {
        Office2019,
        Office2021,
        Office2024,
        Office365
    }

    internal sealed class OfficeInstallOptions
    {
        public OfficeVersion Version { get; set; }
        public bool Is64Bit { get; set; }
        public string Language { get; set; }
        public IList<string> SelectedApps { get; set; }
        public bool IncludeProject { get; set; }
        public bool IncludeVisio { get; set; }

        public OfficeInstallOptions()
        {
            Version = OfficeVersion.Office2024;
            Is64Bit = true;
            Language = "en-us";
            SelectedApps = new List<string>();
        }
    }

    internal static class OfficeConfig
    {
        public static readonly string[] AllApps =
        {
            "Word", "Excel", "PowerPoint", "Outlook", "Access", "Publisher", "OneNote"
        };

        public static readonly string[] DefaultApps =
        {
            "Word", "Excel", "PowerPoint", "Access"
        };

        public static readonly string[] Languages =
        {
            "en-us", "en-gb", "vi-vn", "fr-fr", "de-de", "ja-jp"
        };

        private static readonly Dictionary<OfficeVersion, string> SuiteProductIds =
            new Dictionary<OfficeVersion, string>
            {
                { OfficeVersion.Office2019, "ProPlus2019Retail" },
                { OfficeVersion.Office2021, "ProPlus2021Retail" },
                { OfficeVersion.Office2024, "ProPlus2024Retail" },
                { OfficeVersion.Office365,  "O365ProPlusRetail" }
            };

        private static readonly Dictionary<OfficeVersion, string> ProjectProductIds =
            new Dictionary<OfficeVersion, string>
            {
                { OfficeVersion.Office2019, "ProjectPro2019Retail" },
                { OfficeVersion.Office2021, "ProjectPro2021Retail" },
                { OfficeVersion.Office2024, "ProjectPro2024Retail" },
                { OfficeVersion.Office365,  "ProjectProRetail" }
            };

        private static readonly Dictionary<OfficeVersion, string> VisioProductIds =
            new Dictionary<OfficeVersion, string>
            {
                { OfficeVersion.Office2019, "VisioPro2019Retail" },
                { OfficeVersion.Office2021, "VisioPro2021Retail" },
                { OfficeVersion.Office2024, "VisioPro2024Retail" },
                { OfficeVersion.Office365,  "VisioProRetail" }
            };

        public static string GetSuiteProductId(OfficeVersion version)
        {
            return SuiteProductIds[version];
        }

        public static string GetProjectProductId(OfficeVersion version)
        {
            return ProjectProductIds[version];
        }

        public static string GetVisioProductId(OfficeVersion version)
        {
            return VisioProductIds[version];
        }

        /// <summary>
        /// Builds a valid Office Deployment Tool configuration XML document.
        /// </summary>
        public static string BuildConfigXml(OfficeInstallOptions options)
        {
            if (options == null) throw new ArgumentNullException("options");

            string lang = string.IsNullOrWhiteSpace(options.Language)
                ? "en-us"
                : options.Language.Trim();
            var selectedSet = new HashSet<string>(
                options.SelectedApps ?? new List<string>(),
                StringComparer.OrdinalIgnoreCase);

            bool hasAnySuiteApp = false;
            foreach (string app in AllApps)
            {
                if (selectedSet.Contains(app))
                {
                    hasAnySuiteApp = true;
                    break;
                }
            }

            if (!hasAnySuiteApp && !options.IncludeProject && !options.IncludeVisio)
            {
                throw new InvalidOperationException("Vui lòng chọn ít nhất một ứng dụng Office, Project hoặc Visio.");
            }

            var addElement = new XElement("Add",
                new XAttribute("OfficeClientEdition", options.Is64Bit ? "64" : "32"),
                new XAttribute("Channel", "Current"));

            if (hasAnySuiteApp)
            {
                var suiteProduct = new XElement("Product",
                    new XAttribute("ID", GetSuiteProductId(options.Version)),
                    new XElement("Language", new XAttribute("ID", lang)));

                foreach (string app in AllApps)
                {
                    if (!selectedSet.Contains(app))
                    {
                        suiteProduct.Add(new XElement("ExcludeApp", new XAttribute("ID", app)));
                    }
                }

                addElement.Add(suiteProduct);
            }

            if (options.IncludeProject)
            {
                addElement.Add(new XElement("Product",
                    new XAttribute("ID", GetProjectProductId(options.Version)),
                    new XElement("Language", new XAttribute("ID", lang))));
            }

            if (options.IncludeVisio)
            {
                addElement.Add(new XElement("Product",
                    new XAttribute("ID", GetVisioProductId(options.Version)),
                    new XElement("Language", new XAttribute("ID", lang))));
            }

            var doc = new XDocument(
                new XDeclaration("1.0", "UTF-8", null),
                new XElement("Configuration",
                    addElement,
                    new XElement("Display",
                        new XAttribute("Level", "Full"),
                        new XAttribute("AcceptEULA", "TRUE"))));

            return doc.Declaration + Environment.NewLine + doc;
        }

        /// <summary>
        /// Checks whether the current OS is Windows 10 or Windows 11.
        /// </summary>
        public static bool IsSupportedWindows(out string osDescription)
        {
            int major = Environment.OSVersion.Version.Major;
            int build = Environment.OSVersion.Version.Build;

            try
            {
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion"))
                {
                    if (key != null)
                    {
                        object majObj = key.GetValue("CurrentMajorVersionNumber");
                        if (majObj != null) int.TryParse(majObj.ToString(), out major);

                        object bldObj = key.GetValue("CurrentBuildNumber");
                        if (bldObj != null) int.TryParse(bldObj.ToString(), out build);
                    }
                }
            }
            catch
            {
                // Fall back to Environment.OSVersion values.
            }

            string name = major >= 10 ? (build >= 22000 ? "Windows 11" : "Windows 10") : Environment.OSVersion.VersionString;
            osDescription = string.Format("{0} (Build {1})", name, build);
            return major >= 10 && build >= 10240;
        }
    }
}
