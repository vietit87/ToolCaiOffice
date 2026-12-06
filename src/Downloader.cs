using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace CaiOfficeTool
{
    internal sealed class DownloadProgressInfo
    {
        public long BytesReceived { get; set; }
        public long? TotalBytes { get; set; }

        public int? Percentage
        {
            get
            {
                if (!TotalBytes.HasValue || TotalBytes.Value <= 0) return null;
                int pct = (int)((BytesReceived * 100L) / TotalBytes.Value);
                return Math.Max(0, Math.Min(100, pct));
            }
        }
    }

    internal static class Downloader
    {
        public const string OdtDetailsPageUrl = "https://www.microsoft.com/en-us/download/details.aspx?id=49117";
        public const string FallbackOdtUrl = "https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_19231-20072.exe";
        public const string HiBitUninstallerUrl = "https://github.com/vietit87/Chuc_Nang/raw/refs/heads/main/HiBitUninstaller.exe";

        private static readonly Regex OdtUrlRegex = new Regex(
            @"https://download\.microsoft\.com/download/[^""'\s<>]+officedeploymenttool[^""'\s<>]*\.exe",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly HttpClient Client = CreateClient();

        private static HttpClient CreateClient()
        {
            try
            {
                // Ensure TLS 1.2+ on Windows 10/11 .NET Framework 4.x
                ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072 | SecurityProtocolType.Tls12;
            }
            catch
            {
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            }

            var handler = new HttpClientHandler
            {
                AllowAutoRedirect = true
            };

            var client = new HttpClient(handler)
            {
                Timeout = TimeSpan.FromMinutes(3)
            };
            client.DefaultRequestHeaders.UserAgent.ParseAdd("CaiOfficeTool/2.0");
            return client;
        }

        /// <summary>
        /// Attempts to resolve the latest ODT executable URL from Microsoft Download Center,
        /// falling back to a known direct URL if unavailable.
        /// </summary>
        public static async Task<string> ResolveOdtUrlAsync(CancellationToken cancellationToken)
        {
            try
            {
                using (var cts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken))
                {
                    cts.CancelAfter(TimeSpan.FromSeconds(10));
                    string html = await Client.GetStringAsync(OdtDetailsPageUrl).ConfigureAwait(false);
                    cts.Token.ThrowIfCancellationRequested();

                    Match match = OdtUrlRegex.Match(html);
                    if (match.Success)
                    {
                        return match.Value;
                    }
                }
            }
            catch
            {
                // Fall back to known ODT URL below.
            }

            return FallbackOdtUrl;
        }

        /// <summary>
        /// Downloads an executable file atomically and validates its PE header and minimum size.
        /// </summary>
        public static async Task DownloadExecutableAsync(
            string url,
            string destinationPath,
            long minimumBytes,
            IProgress<DownloadProgressInfo> progress,
            CancellationToken cancellationToken)
        {
            string dir = Path.GetDirectoryName(destinationPath);
            if (!string.IsNullOrEmpty(dir))
            {
                Directory.CreateDirectory(dir);
            }

            string tempPath = destinationPath + ".tmp";
            if (File.Exists(tempPath)) File.Delete(tempPath);

            try
            {
                using (HttpResponseMessage response = await Client
                    .GetAsync(url, HttpCompletionOption.ResponseHeadersRead, cancellationToken)
                    .ConfigureAwait(false))
                {
                    response.EnsureSuccessStatusCode();
                    long? total = response.Content.Headers.ContentLength;

                    using (Stream source = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                    using (var dest = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None, 65536, true))
                    {
                        byte[] buffer = new byte[65536];
                        long totalRead = 0;
                        int read;
                        while ((read = await source.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false)) > 0)
                        {
                            await dest.WriteAsync(buffer, 0, read, cancellationToken).ConfigureAwait(false);
                            totalRead += read;
                            if (progress != null)
                            {
                                progress.Report(new DownloadProgressInfo
                                {
                                    BytesReceived = totalRead,
                                    TotalBytes = total
                                });
                            }
                        }
                    }
                }

                if (!IsValidExecutable(tempPath, minimumBytes))
                {
                    throw new InvalidDataException("Tệp tải về không hợp lệ hoặc bị hỏng.");
                }

                if (File.Exists(destinationPath)) File.Delete(destinationPath);
                File.Move(tempPath, destinationPath);
            }
            catch
            {
                try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
                throw;
            }
        }

        /// <summary>
        /// Checks that a file exists, meets minimum size, and starts with the MZ PE header.
        /// </summary>
        public static bool IsValidExecutable(string filePath, long minimumBytes)
        {
            var info = new FileInfo(filePath);
            if (!info.Exists || info.Length < minimumBytes) return false;

            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (fs.Length < 2) return false;
                int b0 = fs.ReadByte();
                int b1 = fs.ReadByte();
                return b0 == 'M' && b1 == 'Z';
            }
        }
    }
}
