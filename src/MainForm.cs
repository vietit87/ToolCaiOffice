using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace CaiOfficeTool
{
    internal sealed class MainForm : Form
    {
        private readonly RadioButton _opt2019;
        private readonly RadioButton _opt2021;
        private readonly RadioButton _opt2024;
        private readonly RadioButton _opt365;
        private readonly RadioButton _opt64;
        private readonly RadioButton _opt32;
        private readonly CheckBox[] _appChecks;
        private readonly CheckBox _chkProject;
        private readonly CheckBox _chkVisio;
        private readonly ComboBox _cmbLanguage;
        private readonly Button _btnSelectAll;
        private readonly Button _btnInstall;
        private readonly Button _btnShortcuts;
        private readonly Button _btnRemove;
        private readonly ProgressBar _progressBar;
        private readonly Label _lblStatus;

        private CancellationTokenSource _cts;
        private bool _isBusy;

        public MainForm()
        {
            Text = "Cài đặt Office Online cho Win 10 & Win 11 v2.0";
            Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
            BackColor = Color.FromArgb(247, 249, 252);
            ForeColor = Color.FromArgb(30, 41, 59);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(540, 446);

            var lblAuthor = new Label
            {
                Text = "Phát triển bởi Lê Quốc Việt",
                Location = new Point(20, 12),
                Size = new Size(500, 22),
                Font = new Font("Segoe UI", 9.5F, FontStyle.Italic),
                ForeColor = Color.FromArgb(185, 28, 28)
            };
            Controls.Add(lblAuthor);

            // Phiên bản Office
            var grpVersion = CreateGroup("Phiên bản Office", 20, 38, 500, 56);
            _opt2019 = AddRadio(grpVersion, "2019", 22, 23, 80, false);
            _opt2021 = AddRadio(grpVersion, "2021", 132, 23, 80, false);
            _opt2024 = AddRadio(grpVersion, "2024", 242, 23, 80, true);
            _opt365  = AddRadio(grpVersion, "365", 352, 23, 80, false);
            Controls.Add(grpVersion);

            // Kiến trúc
            var grpArch = CreateGroup("Kiến trúc", 20, 102, 500, 52);
            _opt64 = AddRadio(grpArch, "64 bit", 22, 22, 110, true);
            _opt32 = AddRadio(grpArch, "32 bit", 180, 22, 110, false);
            Controls.Add(grpArch);

            // Ứng dụng
            var grpApps = CreateGroup("Ứng dụng", 20, 162, 500, 114);
            _appChecks = new CheckBox[OfficeConfig.AllApps.Length];
            int col1X = 22, col2X = 260, rowY = 22;
            for (int i = 0; i < OfficeConfig.AllApps.Length; i++)
            {
                string app = OfficeConfig.AllApps[i];
                bool isDefault = Array.IndexOf(OfficeConfig.DefaultApps, app) >= 0;
                int x = (i % 2 == 0) ? col1X : col2X;
                var chk = new CheckBox
                {
                    Text = app,
                    Location = new Point(x, rowY),
                    Size = new Size(190, 22),
                    Checked = isDefault,
                    AutoSize = false
                };
                chk.CheckedChanged += delegate { UpdateSelectAllText(); };
                grpApps.Controls.Add(chk);
                _appChecks[i] = chk;

                if (i % 2 == 1) rowY += 22;
            }
            Controls.Add(grpApps);

            // Sản phẩm riêng
            var grpExtra = CreateGroup("Sản phẩm riêng", 20, 284, 244, 54);
            _chkProject = new CheckBox { Text = "Project", Location = new Point(22, 23), Size = new Size(95, 22) };
            _chkVisio = new CheckBox { Text = "Visio", Location = new Point(132, 23), Size = new Size(95, 22) };
            grpExtra.Controls.Add(_chkProject);
            grpExtra.Controls.Add(_chkVisio);
            Controls.Add(grpExtra);

            // Ngôn ngữ
            var grpLang = CreateGroup("Ngôn ngữ", 276, 284, 244, 54);
            _cmbLanguage = new ComboBox
            {
                Location = new Point(20, 21),
                Size = new Size(204, 24),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cmbLanguage.Items.AddRange(OfficeConfig.Languages);
            _cmbLanguage.SelectedItem = "en-us";
            grpLang.Controls.Add(_cmbLanguage);
            Controls.Add(grpLang);

            // Nút chức năng
            _btnSelectAll = CreateButton("Chọn tất cả", 20, 350, 116, 34, Color.FromArgb(226, 232, 240), Color.FromArgb(30, 41, 59));
            _btnInstall   = CreateButton("▶ Cài đặt", 146, 350, 122, 34, Color.FromArgb(234, 88, 12), Color.White);
            _btnInstall.Font = new Font("Segoe UI", 9.5F, FontStyle.Bold);
            _btnShortcuts = CreateButton("Tạo shortcut", 278, 350, 118, 34, Color.FromArgb(226, 232, 240), Color.FromArgb(30, 41, 59));
            _btnRemove    = CreateButton("Gỡ Office", 406, 350, 114, 34, Color.FromArgb(254, 226, 226), Color.FromArgb(153, 27, 27));

            _btnSelectAll.Click += OnSelectAllClick;
            _btnInstall.Click += OnInstallClick;
            _btnShortcuts.Click += OnShortcutsClick;
            _btnRemove.Click += OnRemoveClick;

            Controls.Add(_btnSelectAll);
            Controls.Add(_btnInstall);
            Controls.Add(_btnShortcuts);
            Controls.Add(_btnRemove);

            // Thanh tiến trình & trạng thái
            _progressBar = new ProgressBar
            {
                Location = new Point(20, 394),
                Size = new Size(500, 10),
                Visible = false
            };
            Controls.Add(_progressBar);

            _lblStatus = new Label
            {
                Location = new Point(20, 410),
                Size = new Size(500, 26),
                Font = new Font("Segoe UI", 9F, FontStyle.Italic),
                ForeColor = Color.FromArgb(15, 118, 110),
                Text = "Sẵn sàng."
            };
            Controls.Add(_lblStatus);

            UpdateSelectAllText();
            FormClosing += OnMainFormClosing;
        }

        private static GroupBox CreateGroup(string title, int x, int y, int w, int h)
        {
            return new GroupBox
            {
                Text = title,
                Location = new Point(x, y),
                Size = new Size(w, h),
                ForeColor = Color.FromArgb(51, 65, 85)
            };
        }

        private static RadioButton AddRadio(Control parent, string text, int x, int y, int w, bool isChecked)
        {
            var rb = new RadioButton
            {
                Text = text,
                Location = new Point(x, y),
                Size = new Size(w, 22),
                Checked = isChecked
            };
            parent.Controls.Add(rb);
            return rb;
        }

        private static Button CreateButton(string text, int x, int y, int w, int h, Color backColor, Color foreColor)
        {
            var btn = new Button
            {
                Text = text,
                Location = new Point(x, y),
                Size = new Size(w, h),
                FlatStyle = FlatStyle.Flat,
                BackColor = backColor,
                ForeColor = foreColor,
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        private void UpdateSelectAllText()
        {
            bool allChecked = _appChecks.All(c => c.Checked);
            _btnSelectAll.Text = allChecked ? "Bỏ chọn hết" : "Chọn tất cả";
        }

        private void OnSelectAllClick(object sender, EventArgs e)
        {
            bool checkAll = !_appChecks.All(c => c.Checked);
            foreach (CheckBox chk in _appChecks)
            {
                chk.Checked = checkAll;
            }
            UpdateSelectAllText();
        }

        private OfficeInstallOptions GatherOptions()
        {
            OfficeVersion version = OfficeVersion.Office2024;
            if (_opt2019.Checked) version = OfficeVersion.Office2019;
            else if (_opt2021.Checked) version = OfficeVersion.Office2021;
            else if (_opt365.Checked) version = OfficeVersion.Office365;

            var apps = _appChecks.Where(c => c.Checked).Select(c => c.Text).ToList();

            return new OfficeInstallOptions
            {
                Version = version,
                Is64Bit = _opt64.Checked,
                Language = _cmbLanguage.SelectedItem != null ? _cmbLanguage.SelectedItem.ToString() : "en-us",
                SelectedApps = apps,
                IncludeProject = _chkProject.Checked,
                IncludeVisio = _chkVisio.Checked
            };
        }

        private async void OnInstallClick(object sender, EventArgs e)
        {
            if (_isBusy) return;

            OfficeInstallOptions options = GatherOptions();
            try
            {
                OfficeConfig.BuildConfigXml(options);
            }
            catch (InvalidOperationException ex)
            {
                MessageBox.Show(this, ex.Message, "Chưa chọn ứng dụng", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetBusy(true);
            _cts = new CancellationTokenSource();

            try
            {
                string appDir = AppDomain.CurrentDomain.BaseDirectory;
                DeployResult result = await OfficeDeployer.InstallAsync(
                    appDir,
                    options,
                    ReportProgress,
                    _cts.Token);

                if (result.Succeeded)
                {
                    SetStatus(result.Message, Color.FromArgb(21, 128, 61));
                }
                else
                {
                    SetStatus(result.Message, Color.FromArgb(185, 28, 28));
                }
            }
            catch (OperationCanceledException)
            {
                SetStatus("Đã hủy thao tác cài đặt.", Color.FromArgb(180, 83, 9));
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi: " + ex.Message, Color.FromArgb(185, 28, 28));
                MessageBox.Show(this, ex.Message, "Lỗi cài đặt Office", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (_cts != null)
                {
                    _cts.Dispose();
                    _cts = null;
                }
                SetBusy(false);
            }
        }

        private void OnShortcutsClick(object sender, EventArgs e)
        {
            var selected = _appChecks.Where(c => c.Checked).Select(c => c.Text).ToList();
            if (_chkProject.Checked) selected.Add("Project");
            if (_chkVisio.Checked) selected.Add("Visio");

            if (selected.Count == 0)
            {
                SetStatus("Chưa chọn ứng dụng nào để tạo shortcut.", Color.FromArgb(180, 83, 9));
                return;
            }

            try
            {
                ShortcutCopyResult res = ShortcutHelper.CopyShortcutsToDesktop(selected);
                if (res.CopiedCount > 0 && res.MissingApps.Count == 0)
                {
                    SetStatus(string.Format("Đã tạo {0} shortcut trên Desktop.", res.CopiedCount), Color.FromArgb(21, 128, 61));
                }
                else if (res.CopiedCount > 0)
                {
                    SetStatus(string.Format("Đã tạo {0} shortcut. Chưa thấy: {1}.",
                        res.CopiedCount, string.Join(", ", res.MissingApps)), Color.FromArgb(15, 118, 110));
                }
                else
                {
                    SetStatus("Không tìm thấy shortcut Office trong Start Menu (hãy cài Office trước).", Color.FromArgb(180, 83, 9));
                }
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi tạo shortcut: " + ex.Message, Color.FromArgb(185, 28, 28));
            }
        }

        private async void OnRemoveClick(object sender, EventArgs e)
        {
            if (_isBusy) return;

            SetBusy(true);
            _cts = new CancellationTokenSource();

            try
            {
                string hibitPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "HiBitUninstaller.exe");
                if (!Downloader.IsValidExecutable(hibitPath, 200 * 1024))
                {
                    var progress = new Progress<DownloadProgressInfo>(p =>
                    {
                        int? pct = p.Percentage;
                        string msg = pct.HasValue
                            ? string.Format("Đang tải HiBitUninstaller... {0}%", pct.Value)
                            : string.Format("Đang tải HiBitUninstaller... ({0:N0} KB)", p.BytesReceived / 1024);
                        ReportProgress(msg, pct);
                    });

                    ReportProgress("Đang tải HiBitUninstaller...", null);
                    await Downloader.DownloadExecutableAsync(
                        Downloader.HiBitUninstallerUrl,
                        hibitPath,
                        200 * 1024,
                        progress,
                        _cts.Token);
                }

                Process.Start(new ProcessStartInfo
                {
                    FileName = hibitPath,
                    UseShellExecute = true
                });
                SetStatus("Đã mở HiBitUninstaller để gỡ Office.", Color.FromArgb(21, 128, 61));
            }
            catch (OperationCanceledException)
            {
                SetStatus("Đã hủy tải HiBitUninstaller.", Color.FromArgb(180, 83, 9));
            }
            catch (Exception ex)
            {
                SetStatus("Không thể chạy HiBitUninstaller: " + ex.Message, Color.FromArgb(185, 28, 28));
                MessageBox.Show(this, ex.Message, "Lỗi gỡ Office", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (_cts != null)
                {
                    _cts.Dispose();
                    _cts = null;
                }
                SetBusy(false);
            }
        }

        private void ReportProgress(string statusText, int? percentage)
        {
            if (InvokeRequired)
            {
                BeginInvoke((Action<string, int?>)ReportProgress, statusText, percentage);
                return;
            }

            SetStatus(statusText, Color.FromArgb(15, 118, 110));
            _progressBar.Visible = true;
            if (percentage.HasValue)
            {
                _progressBar.Style = ProgressBarStyle.Continuous;
                _progressBar.Value = Math.Max(0, Math.Min(100, percentage.Value));
            }
            else
            {
                _progressBar.Style = ProgressBarStyle.Marquee;
            }
        }

        private void SetStatus(string text, Color color)
        {
            _lblStatus.Text = text;
            _lblStatus.ForeColor = color;
        }

        private void SetBusy(bool busy)
        {
            _isBusy = busy;
            _btnInstall.Enabled = !busy;
            _btnRemove.Enabled = !busy;
            _btnSelectAll.Enabled = !busy;
            _btnShortcuts.Enabled = !busy;
            _opt2019.Enabled = !busy;
            _opt2021.Enabled = !busy;
            _opt2024.Enabled = !busy;
            _opt365.Enabled = !busy;
            _opt64.Enabled = !busy;
            _opt32.Enabled = !busy;
            _chkProject.Enabled = !busy;
            _chkVisio.Enabled = !busy;
            _cmbLanguage.Enabled = !busy;
            foreach (CheckBox chk in _appChecks)
            {
                chk.Enabled = !busy;
            }

            if (!busy)
            {
                _progressBar.Visible = false;
                _progressBar.Style = ProgressBarStyle.Continuous;
                _progressBar.Value = 0;
            }
        }

        private void OnMainFormClosing(object sender, FormClosingEventArgs e)
        {
            if (!_isBusy) return;

            DialogResult ans = MessageBox.Show(
                this,
                "Quá trình cài đặt hoặc tải xuống đang chạy. Bạn có chắc muốn dừng và thoát?",
                "Xác nhận thoát",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (ans == DialogResult.No)
            {
                e.Cancel = true;
                return;
            }

            if (_cts != null)
            {
                _cts.Cancel();
            }
        }
    }
}
