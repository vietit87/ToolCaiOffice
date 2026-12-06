using System;
using System.Reflection;
using System.Windows.Forms;

[assembly: AssemblyTitle("ToolCaiOffice")]
[assembly: AssemblyDescription("Tool cài đặt Office Online cho Windows 10 và Windows 11")]
[assembly: AssemblyProduct("ToolCaiOffice")]
[assembly: AssemblyCompany("Lê Quốc Việt")]
[assembly: AssemblyCopyright("Copyright © 2025-2026 Lê Quốc Việt")]
[assembly: AssemblyVersion("2.0.0.0")]
[assembly: AssemblyFileVersion("2.0.0.0")]

namespace CaiOfficeTool
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args != null && Array.IndexOf(args, "--self-test") >= 0)
            {
                return SelfTest.RunAll();
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string osDescription;
            if (!OfficeConfig.IsSupportedWindows(out osDescription))
            {
                MessageBox.Show(
                    "Công cụ này chỉ hỗ trợ cài Office Online trên Windows 10 và Windows 11.\n" +
                    "Hệ điều hành hiện tại: " + osDescription + "\n\n" +
                    "Vui lòng tự tải và cài bản Office phù hợp với Windows của bạn.",
                    "Không hỗ trợ",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return 1;
            }

            Application.Run(new MainForm());
            return 0;
        }
    }
}
