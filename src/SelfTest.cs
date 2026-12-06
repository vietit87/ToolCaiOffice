using System;
using System.Collections.Generic;
using System.IO;
using System.Xml.Linq;

namespace CaiOfficeTool
{
    internal static class SelfTest
    {
        public static int RunAll()
        {
            try
            {
                TestDefaultConfigXml();
                TestProjectAndVisioOnlyXml();
                TestAllVersionsProductIds();
                TestEmptySelectionThrows();
                TestShortcutMatching();
                TestWindowsSupportCheck();
                TestExecutableValidation();
                Console.WriteLine("ALL SELF-TESTS PASSED.");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("SELF-TEST FAILED: " + ex);
                return 1;
            }
        }

        private static void Assert(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException("Assertion failed: " + message);
        }

        private static void TestDefaultConfigXml()
        {
            var opts = new OfficeInstallOptions
            {
                Version = OfficeVersion.Office2024,
                Is64Bit = true,
                Language = "vi-vn",
                SelectedApps = new List<string> { "Word", "Excel", "PowerPoint", "Access" }
            };

            string xml = OfficeConfig.BuildConfigXml(opts);
            XDocument doc = XDocument.Parse(xml);
            XElement add = doc.Root.Element("Add");
            Assert(add != null, "Missing <Add>");
            Assert((string)add.Attribute("OfficeClientEdition") == "64", "Expected 64-bit");
            Assert((string)add.Attribute("Channel") == "Current", "Expected Current channel");

            XElement product = add.Element("Product");
            Assert((string)product.Attribute("ID") == "ProPlus2024Retail", "Expected ProPlus2024Retail");
            Assert((string)product.Element("Language").Attribute("ID") == "vi-vn", "Expected vi-vn");

            var excluded = new HashSet<string>();
            foreach (XElement ex in product.Elements("ExcludeApp"))
            {
                excluded.Add((string)ex.Attribute("ID"));
            }
            Assert(excluded.Count == 3, "Expected 3 excluded apps");
            Assert(excluded.Contains("Outlook") && excluded.Contains("Publisher") && excluded.Contains("OneNote"),
                "Unexpected excluded app list");

            XElement display = doc.Root.Element("Display");
            Assert(display != null && (string)display.Attribute("AcceptEULA") == "TRUE", "Expected AcceptEULA=TRUE");
        }

        private static void TestProjectAndVisioOnlyXml()
        {
            var opts = new OfficeInstallOptions
            {
                Version = OfficeVersion.Office365,
                Is64Bit = false,
                Language = "en-us",
                SelectedApps = new List<string>(),
                IncludeProject = true,
                IncludeVisio = true
            };

            string xml = OfficeConfig.BuildConfigXml(opts);
            XDocument doc = XDocument.Parse(xml);
            XElement add = doc.Root.Element("Add");
            Assert((string)add.Attribute("OfficeClientEdition") == "32", "Expected 32-bit");

            var productIds = new List<string>();
            foreach (XElement prod in add.Elements("Product"))
            {
                productIds.Add((string)prod.Attribute("ID"));
            }
            Assert(productIds.Count == 2, "Expected only Project and Visio products");
            Assert(productIds.Contains("ProjectProRetail") && productIds.Contains("VisioProRetail"),
                "Expected O365 Project/Visio Product IDs");
        }

        private static void TestAllVersionsProductIds()
        {
            Assert(OfficeConfig.GetSuiteProductId(OfficeVersion.Office2019) == "ProPlus2019Retail", "2019 suite");
            Assert(OfficeConfig.GetSuiteProductId(OfficeVersion.Office2021) == "ProPlus2021Retail", "2021 suite");
            Assert(OfficeConfig.GetSuiteProductId(OfficeVersion.Office2024) == "ProPlus2024Retail", "2024 suite");
            Assert(OfficeConfig.GetSuiteProductId(OfficeVersion.Office365) == "O365ProPlusRetail", "365 suite");
        }

        private static void TestEmptySelectionThrows()
        {
            bool threw = false;
            try
            {
                OfficeConfig.BuildConfigXml(new OfficeInstallOptions());
            }
            catch (InvalidOperationException)
            {
                threw = true;
            }
            Assert(threw, "Expected exception when no apps/products selected");
        }

        private static void TestShortcutMatching()
        {
            Assert(ShortcutHelper.IsShortcutForApp("Word", "Word"), "Exact match");
            Assert(ShortcutHelper.IsShortcutForApp("Word 2016", "Word"), "Versioned match");
            Assert(!ShortcutHelper.IsShortcutForApp("WordPad", "Word"), "Must not match WordPad");
            Assert(ShortcutHelper.IsShortcutForApp("PowerPoint", "PowerPoint"), "PowerPoint match");
        }

        private static void TestWindowsSupportCheck()
        {
            string desc;
            bool ok = OfficeConfig.IsSupportedWindows(out desc);
            Assert(!string.IsNullOrEmpty(desc), "OS description should not be empty");
            Assert(ok, "Expected Windows 10/11 host to be supported: " + desc);
        }

        private static void TestExecutableValidation()
        {
            string temp = Path.GetTempFileName();
            try
            {
                File.WriteAllBytes(temp, new byte[] { (byte)'M', (byte)'Z', 0x90, 0x00 });
                Assert(!Downloader.IsValidExecutable(temp, 100), "Too small should fail");
                Assert(Downloader.IsValidExecutable(temp, 4), "Valid MZ header should pass");

                File.WriteAllText(temp, "<html>not an exe</html>");
                Assert(!Downloader.IsValidExecutable(temp, 4), "HTML file should fail MZ check");
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
        }
    }
}
