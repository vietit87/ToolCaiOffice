using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace CaiOfficeTool
{
    internal sealed class DeployResult
    {
        public int ExitCode { get; set; }
        public string Message { get; set; }
        public bool Succeeded
        {
            get { return ExitCode == 0 || ExitCode == 1641 || ExitCode == 3010; }
        }
    }

    internal static class OfficeDeployer
    {
        private const long MinOdtSizeBytes = 200 * 1024;
        private const long MinSetupSizeBytes = 100 * 1024;

        /// <summary>
        /// Ensures ODT setup.exe is ready, writes config.xml, and immediately runs setup.exe /configure.
        /// </summary>
        public static async Task<DeployResult> InstallAsync(
            string workingDir,
            OfficeInstallOptions options,
            Action<string, int?> reportStatus,
            CancellationToken cancellationToken)
        {
            string xmlContent = OfficeConfig.BuildConfigXml(options);
            string setupPath = Path.Combine(workingDir, "setup.exe");

            if (!Downloader.IsValidExecutable(setupPath, MinSetupSizeBytes))
            {
                await PrepareSetupExeAsync(workingDir, setupPath, reportStatus, cancellationToken).ConfigureAwait(false);
            }
            else
            {
                reportStatus("Đang sử dụng setup.exe có sẵn...", null);
            }

            string configPath = Path.Combine(workingDir, "config.xml");
            try
            {
                reportStatus("Đang tạo config.xml...", null);
                File.WriteAllText(configPath, xmlContent, new UTF8Encoding(false));

                reportStatus("Đang chạy trình cài đặt Microsoft Office...", null);
                string args = string.Format("/configure \"{0}\"", configPath);
                int exitCode = await RunProcessAsync(setupPath, args, workingDir, cancellationToken).ConfigureAwait(false);

                string message;
                if (exitCode == 0)
                {
                    message = "Hoàn tất cài đặt Office!";
                }
                else if (exitCode == 1641 || exitCode == 3010)
                {
                    message = "Cài đặt hoàn tất. Cần khởi động lại máy để hoàn thành.";
                }
                else
                {
                    message = string.Format("Cài đặt kết thúc với mã: {0}", exitCode);
                }

                return new DeployResult { ExitCode = exitCode, Message = message };
            }
            finally
            {
                try { if (File.Exists(configPath)) File.Delete(configPath); } catch { }
            }
        }

        private static async Task PrepareSetupExeAsync(
            string workingDir,
            string destinationSetupPath,
            Action<string, int?> reportStatus,
            CancellationToken cancellationToken)
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "CaiOffice_ODT_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);

            try
            {
                reportStatus("Đang tìm liên kết Office Deployment Tool mới nhất...", null);
                string odtUrl = await Downloader.ResolveOdtUrlAsync(cancellationToken).ConfigureAwait(false);
                string odtExePath = Path.Combine(tempDir, "odt.exe");

                var progress = new Progress<DownloadProgressInfo>(p =>
                {
                    int? pct = p.Percentage;
                    string status = pct.HasValue
                        ? string.Format("Đang tải Office Deployment Tool... {0}%", pct.Value)
                        : string.Format("Đang tải Office Deployment Tool... ({0:N0} KB)", p.BytesReceived / 1024);
                    reportStatus(status, pct);
                });

                bool needFallback = false;
                try
                {
                    await Downloader.DownloadExecutableAsync(odtUrl, odtExePath, MinOdtSizeBytes, progress, cancellationToken).ConfigureAwait(false);
                }
                catch (Exception)
                {
                    if (cancellationToken.IsCancellationRequested ||
                        string.Equals(odtUrl, Downloader.FallbackOdtUrl, StringComparison.OrdinalIgnoreCase))
                    {
                        throw;
                    }
                    needFallback = true;
                }

                if (needFallback)
                {
                    reportStatus("Đang thử liên kết dự phòng...", null);
                    await Downloader.DownloadExecutableAsync(Downloader.FallbackOdtUrl, odtExePath, MinOdtSizeBytes, progress, cancellationToken).ConfigureAwait(false);
                }

                reportStatus("Đang giải nén Office Deployment Tool...", null);
                string extractedSetup = Path.Combine(tempDir, "setup.exe");

                await ExtractOdtAsync(odtExePath, tempDir, cancellationToken).ConfigureAwait(false);

                if (!Downloader.IsValidExecutable(extractedSetup, MinSetupSizeBytes))
                {
                    throw new InvalidOperationException("Không thể giải nén setup.exe từ Office Deployment Tool.");
                }

                Directory.CreateDirectory(workingDir);
                File.Copy(extractedSetup, destinationSetupPath, true);
            }
            finally
            {
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }

        private static async Task ExtractOdtAsync(string odtExePath, string outputDir, CancellationToken cancellationToken)
        {
            string[] argVariants =
            {
                string.Format("/extract:\"{0}\" /quiet", outputDir),
                string.Format("/extract:\"{0}\" /passive", outputDir)
            };

            string extractedSetup = Path.Combine(outputDir, "setup.exe");
            foreach (string args in argVariants)
            {
                await RunProcessAsync(odtExePath, args, outputDir, cancellationToken).ConfigureAwait(false);
                if (Downloader.IsValidExecutable(extractedSetup, MinSetupSizeBytes))
                {
                    return;
                }
            }
        }

        private static Task<int> RunProcessAsync(
            string fileName,
            string arguments,
            string workingDirectory,
            CancellationToken cancellationToken)
        {
            return Task.Run(() =>
            {
                var psi = new ProcessStartInfo
                {
                    FileName = fileName,
                    Arguments = arguments,
                    WorkingDirectory = workingDirectory,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                using (var proc = Process.Start(psi))
                {
                    if (proc == null)
                    {
                        throw new InvalidOperationException("Không thể khởi chạy tiến trình: " + Path.GetFileName(fileName));
                    }

                    using (cancellationToken.Register(() =>
                    {
                        try { if (!proc.HasExited) proc.Kill(); } catch { }
                    }))
                    {
                        proc.WaitForExit();
                    }

                    return proc.ExitCode;
                }
            }, cancellationToken);
        }
    }
}
