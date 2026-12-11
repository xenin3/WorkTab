using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("openOfficeTab Setup")]
[assembly: AssemblyDescription("Tab dokumen bergaya Office Tab modern untuk Word, Excel & PowerPoint")]
[assembly: AssemblyCompany("Firman")]
[assembly: AssemblyProduct("openOfficeTab")]
[assembly: AssemblyVersion("0.3.1.0")]
[assembly: AssemblyFileVersion("0.3.1.0")]

namespace OpenOfficeTabCustomSetup
{
    internal static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        private static void Main()
        {
            try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm());
        }
    }

    internal sealed class SetupForm : Form
    {
        private readonly CheckBox chkWord;
        private readonly CheckBox chkExcel;
        private readonly CheckBox chkPpt;
        private readonly ComboBox cmbArch;
        private readonly Label lblDetected;
        private readonly Label lblStatus;
        private readonly Button btnInstall;
        private readonly Button btnUninstall;
        private readonly string detectedArch;

        public SetupForm()
        {
            Text = "openOfficeTab v0.3.1 — Pemasang";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(460, 380);
            BackColor = Color.FromArgb(248, 249, 250);
            Font = new Font("Segoe UI", 9.5f);

            detectedArch = DetectOfficeArchitecture();

            var header = new Panel
            {
                Dock = DockStyle.Top,
                Height = 98,
                BackColor = Color.White,
                Padding = new Padding(20, 14, 20, 10)
            };
            var lblTitle = new Label
            {
                Text = "openOfficeTab",
                Font = new Font("Segoe UI", 12.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 24, 24),
                AutoSize = true,
                Location = new Point(20, 12)
            };
            var lblSub = new Label
            {
                Text = "Tab dokumen bergaya Office Tab modern untuk Word, Excel & PowerPoint",
                Font = new Font("Segoe UI", 8.8f),
                ForeColor = Color.FromArgb(95, 99, 104),
                AutoSize = true,
                Location = new Point(21, 40)
            };
            var lblMeta = new Label
            {
                Text = "Dibuat oleh: Firman   |   Versi: v0.3.1",
                Font = new Font("Segoe UI", 8.8f, FontStyle.Bold),
                ForeColor = Color.FromArgb(16, 124, 65),
                AutoSize = true,
                Location = new Point(21, 64)
            };
            var sepTop = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 1,
                BackColor = Color.FromArgb(224, 226, 228)
            };
            header.Controls.Add(lblTitle);
            header.Controls.Add(lblSub);
            header.Controls.Add(lblMeta);
            header.Controls.Add(sepTop);
            Controls.Add(header);

            var lblApps = new Label
            {
                Text = "Aktifkan tab dokumen pada aplikasi:",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(36, 36, 36),
                AutoSize = true,
                Location = new Point(22, 114)
            };
            Controls.Add(lblApps);

            chkWord = new CheckBox { Text = "Microsoft Word", Checked = true, AutoSize = true, Location = new Point(24, 140) };
            chkExcel = new CheckBox { Text = "Microsoft Excel", Checked = true, AutoSize = true, Location = new Point(165, 140) };
            chkPpt = new CheckBox { Text = "PowerPoint", Checked = true, AutoSize = true, Location = new Point(308, 140) };
            Controls.Add(chkWord);
            Controls.Add(chkExcel);
            Controls.Add(chkPpt);

            var lblArchTitle = new Label
            {
                Text = "Arsitektur Microsoft Office:",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(36, 36, 36),
                AutoSize = true,
                Location = new Point(22, 178)
            };
            Controls.Add(lblArchTitle);

            cmbArch = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(24, 204),
                Width = 220
            };
            cmbArch.Items.Add("Otomatis (" + detectedArch + ")");
            cmbArch.Items.Add("64-bit (x64)");
            cmbArch.Items.Add("32-bit (x86)");
            cmbArch.SelectedIndex = 0;
            Controls.Add(cmbArch);

            lblDetected = new Label
            {
                Text = "Instalasi per-user (tanpa hak Admin).",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(95, 99, 104),
                AutoSize = true,
                Location = new Point(24, 236)
            };
            Controls.Add(lblDetected);

            lblStatus = new Label
            {
                Text = "Simpan dokumen dan tutup Word, Excel & PowerPoint sebelum memasang.",
                Font = new Font("Segoe UI", 8.8f),
                ForeColor = Color.FromArgb(60, 64, 67),
                Location = new Point(22, 266),
                Size = new Size(416, 42)
            };
            Controls.Add(lblStatus);

            btnInstall = new Button
            {
                Text = "Pasang / Perbarui",
                Location = new Point(22, 320),
                Size = new Size(200, 38),
                BackColor = Color.FromArgb(16, 124, 65),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnInstall.FlatAppearance.BorderSize = 0;
            btnInstall.Click += OnInstallClick;
            Controls.Add(btnInstall);

            btnUninstall = new Button
            {
                Text = "Hapus Instalasi",
                Location = new Point(238, 320),
                Size = new Size(200, 38),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(60, 64, 67),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5f),
                Cursor = Cursors.Hand
            };
            btnUninstall.FlatAppearance.BorderColor = Color.FromArgb(204, 208, 212);
            btnUninstall.Click += OnUninstallClick;
            Controls.Add(btnUninstall);
        }

        private string SelectedArchitecture()
        {
            if (cmbArch.SelectedIndex == 1) return "x64";
            if (cmbArch.SelectedIndex == 2) return "x86";
            return detectedArch;
        }

        private static string DetectOfficeArchitecture()
        {
            try
            {
                foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (var key = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"))
                    {
                        var platform = key != null ? key.GetValue("Platform") as string : null;
                        if (!string.IsNullOrEmpty(platform))
                        {
                            if (platform.Equals("x86", StringComparison.OrdinalIgnoreCase)) return "x86";
                            if (platform.Equals("x64", StringComparison.OrdinalIgnoreCase)) return "x64";
                        }
                    }
                }
            }
            catch { }

            try
            {
                var pf64 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
                var pf86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
                if (File.Exists(Path.Combine(pf64, @"Microsoft Office\root\Office16\WINWORD.EXE")) ||
                    File.Exists(Path.Combine(pf64, @"Microsoft Office\root\Office16\EXCEL.EXE")))
                    return "x64";
                if (File.Exists(Path.Combine(pf86, @"Microsoft Office\root\Office16\WINWORD.EXE")) ||
                    File.Exists(Path.Combine(pf86, @"Microsoft Office\root\Office16\EXCEL.EXE")))
                    return "x86";
            }
            catch { }

            return Environment.Is64BitOperatingSystem ? "x64" : "x86";
        }

        private static List<string> RunningOfficeApps()
        {
            var list = new List<string>();
            foreach (var name in new[] { "WINWORD", "EXCEL", "POWERPNT" })
            {
                if (Process.GetProcessesByName(name).Length > 0)
                    list.Add(name == "WINWORD" ? "Word" : name == "EXCEL" ? "Excel" : "PowerPoint");
            }
            return list;
        }

        private static string RegSvrPath(string arch)
        {
            var winDir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            return Path.Combine(winDir, arch == "x64" ? @"System32\regsvr32.exe" : @"SysWOW64\regsvr32.exe");
        }

        private static int RunRegSvr(string arch, string args)
        {
            var psi = new ProcessStartInfo
            {
                FileName = RegSvrPath(arch),
                Arguments = args,
                UseShellExecute = false,
                CreateNoWindow = true,
                WindowStyle = ProcessWindowStyle.Hidden
            };
            using (var proc = Process.Start(psi))
            {
                proc.WaitForExit();
                return proc.ExitCode;
            }
        }

        private void OnInstallClick(object sender, EventArgs e)
        {
            var running = RunningOfficeApps();
            if (running.Count > 0)
            {
                MessageBox.Show(
                    "Aplikasi Office berikut masih terbuka: " + string.Join(", ", running) + ".\n\nSimpan pekerjaan Anda dan tutup semua jendela Office terlebih dahulu, lalu coba lagi.",
                    "Tutup Office Terlebih Dahulu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            if (!chkWord.Checked && !chkExcel.Checked && !chkPpt.Checked)
            {
                MessageBox.Show("Pilih minimal satu aplikasi Office (Word, Excel, atau PowerPoint).", "Pilih Aplikasi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                btnInstall.Enabled = false;
                btnUninstall.Enabled = false;
                lblStatus.Text = "Sedang memasang openOfficeTab...";
                Application.DoEvents();

                var arch = SelectedArchitecture();
                var resName = arch == "x64" ? "openOfficetab.x64.dll.gz" : "openOfficetab.x86.dll.gz";
                var localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var targetDir = Path.Combine(localApp, @"openOfficetab\bin\v0.3.1\" + arch);
                Directory.CreateDirectory(targetDir);
                var dllPath = Path.Combine(targetDir, "openOfficetab.dll");

                using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resName))
                {
                    if (stream == null) throw new InvalidOperationException("Resource DLL tidak ditemukan di dalam installer: " + resName);
                    using (var gz = new GZipStream(stream, CompressionMode.Decompress))
                    using (var fs = new FileStream(dllPath, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        gz.CopyTo(fs);
                    }
                }

                var code = RunRegSvr(arch, "/s /n /i:user \"" + dllPath + "\"");
                if (code != 0) throw new InvalidOperationException("Registrasi COM (regsvr32) gagal dengan kode keluar: " + code);

                SetLoadBehavior("Word", chkWord.Checked ? 3 : 0);
                SetLoadBehavior("Excel", chkExcel.Checked ? 3 : 0);
                SetLoadBehavior("PowerPoint", chkPpt.Checked ? 3 : 0);

                lblStatus.ForeColor = Color.FromArgb(16, 124, 65);
                lblStatus.Text = "Berhasil dipasang (" + arch + ")! Silakan buka Word, Excel, atau PowerPoint.";
                MessageBox.Show(
                    "openOfficeTab v0.3.1 (" + arch + ") berhasil dipasang!\n\nLokasi: " + dllPath + "\n\nSilakan buka kembali Word, Excel, atau PowerPoint Anda.",
                    "Instalasi Berhasil",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                lblStatus.ForeColor = Color.FromArgb(180, 35, 24);
                lblStatus.Text = "Gagal memasang: " + ex.Message;
                MessageBox.Show("Terjadi kesalahan saat memasang:\n\n" + ex.Message, "Gagal Memasang", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnInstall.Enabled = true;
                btnUninstall.Enabled = true;
            }
        }

        private void OnUninstallClick(object sender, EventArgs e)
        {
            var running = RunningOfficeApps();
            if (running.Count > 0)
            {
                MessageBox.Show(
                    "Aplikasi Office berikut masih terbuka: " + string.Join(", ", running) + ".\n\nTutup semua jendela Office terlebih dahulu sebelum menghapus instalasi.",
                    "Tutup Office Terlebih Dahulu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            try
            {
                btnInstall.Enabled = false;
                btnUninstall.Enabled = false;
                lblStatus.Text = "Sedang menghapus instalasi...";
                Application.DoEvents();

                var localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                foreach (var sub in new[] { @"openOfficetab\bin\v0.3.1", @"openOfficetab\bin\custom-officetab" })
                {
                    var rootDir = Path.Combine(localApp, sub);
                    foreach (var arch in new[] { "x64", "x86" })
                    {
                        var dllPath = Path.Combine(rootDir, arch, "openOfficetab.dll");
                        if (File.Exists(dllPath))
                        {
                            try { RunRegSvr(arch, "/s /u /n /i:user \"" + dllPath + "\""); } catch { }
                        }
                    }
                    if (Directory.Exists(rootDir))
                    {
                        try { Directory.Delete(rootDir, true); } catch { }
                    }
                }

                foreach (var app in new[] { "Word", "Excel", "PowerPoint" })
                {
                    try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Office\" + app + @"\Addins\openOfficetab.Connect", false); } catch { }
                }

                lblStatus.ForeColor = Color.FromArgb(60, 64, 67);
                lblStatus.Text = "Instalasi openOfficeTab telah dihapus.";
                MessageBox.Show("openOfficeTab berhasil dihapus dari Word, Excel, dan PowerPoint.", "Hapus Instalasi Berhasil", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                lblStatus.ForeColor = Color.FromArgb(180, 35, 24);
                lblStatus.Text = "Gagal menghapus: " + ex.Message;
                MessageBox.Show("Terjadi kesalahan saat menghapus:\n\n" + ex.Message, "Gagal Menghapus", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnInstall.Enabled = true;
                btnUninstall.Enabled = true;
            }
        }

        private static void SetLoadBehavior(string app, int value)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Office\" + app + @"\Addins\openOfficetab.Connect"))
            {
                if (key != null) key.SetValue("LoadBehavior", value, RegistryValueKind.DWord);
            }
        }
    }
}
