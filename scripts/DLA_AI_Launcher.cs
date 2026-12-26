using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace DLAAILauncher
{
    internal static class Program
    {
        private const string BaseDir = @"E:\Al Local";
        private static string _port = "8080";
        private static string _host = "0.0.0.0";
        private static Process _serverProcess;
        private static NotifyIcon _trayIcon;
        private static Form _splashForm;
        private static Label _splashStatus;
        private static SynchronizationContext _uiCtx;

        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            LoadEnvConfig();

            bool createdNew;
            using (Mutex mutex = new Mutex(true, "Local\\DLA_AI_Desktop_Launcher_Mutex", out createdNew))
            {
                if (!createdNew)
                {
                    // Da chay san trong khay he thong -> chi mo cua so ung dung
                    OpenDesktopApp();
                    return;
                }

                if (!Directory.Exists(BaseDir))
                {
                    MessageBox.Show(
                        "Không tìm thấy thư mục hệ thống tại:\n" + BaseDir,
                        "DLA AI",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return;
                }

                Application.Run(new TrayAppContext());
            }
        }

        private static Dictionary<string, string> LoadEnvConfig()
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string envPath = Path.Combine(BaseDir, ".env");
            if (File.Exists(envPath))
            {
                foreach (string rawLine in File.ReadAllLines(envPath, Encoding.UTF8))
                {
                    string line = rawLine.Trim();
                    if (string.IsNullOrEmpty(line) || line.StartsWith("#")) continue;
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string k = line.Substring(0, eq).Trim();
                    string v = line.Substring(eq + 1).Trim();
                    dict[k] = v;
                }
            }
            if (dict.ContainsKey("PORT") && !string.IsNullOrEmpty(dict["PORT"])) _port = dict["PORT"];
            if (dict.ContainsKey("HOST") && !string.IsNullOrEmpty(dict["HOST"])) _host = dict["HOST"];
            return dict;
        }

        private static string LocalUrl() { return "http://localhost:" + _port; }

        private static string GetLanUrl()
        {
            try
            {
                foreach (var ip in Dns.GetHostEntry(Dns.GetHostName()).AddressList)
                {
                    if (ip.AddressFamily == AddressFamily.InterNetwork && !IPAddress.IsLoopback(ip))
                    {
                        string s = ip.ToString();
                        if (!s.StartsWith("169.254."))
                            return "http://" + s + ":" + _port;
                    }
                }
            }
            catch { }
            return LocalUrl();
        }

        private static bool CheckHttpOk(string url, int timeoutMs)
        {
            try
            {
                var req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "GET";
                req.Timeout = timeoutMs;
                req.ReadWriteTimeout = timeoutMs;
                using (var resp = (HttpWebResponse)req.GetResponse())
                {
                    return (int)resp.StatusCode >= 200 && (int)resp.StatusCode < 400;
                }
            }
            catch
            {
                return false;
            }
        }

        private static void EnsureOllamaRunning()
        {
            if (CheckHttpOk("http://127.0.0.1:11434/api/tags", 1500)) return;

            UpdateSplash("Đang khởi động dịch vụ mô hình AI (Ollama)...");
            try
            {
                string ollamaExe = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    @"Programs\Ollama\ollama.exe"
                );
                if (!File.Exists(ollamaExe)) ollamaExe = "ollama";

                var psi = new ProcessStartInfo
                {
                    FileName = ollamaExe,
                    Arguments = "serve",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    WindowStyle = ProcessWindowStyle.Hidden
                };
                Process.Start(psi);

                for (int i = 0; i < 20; i++)
                {
                    if (CheckHttpOk("http://127.0.0.1:11434/api/tags", 1000)) break;
                    Thread.Sleep(500);
                }
            }
            catch { }
        }

        private static bool EnsurePortalRunning()
        {
            string healthUrl = "http://127.0.0.1:" + _port + "/health";
            if (CheckHttpOk(healthUrl, 1500)) return true;

            UpdateSplash("Đang khởi động Cổng DLA AI (vui lòng chờ 5–15 giây)...");
            string openWebUiExe = Path.Combine(BaseDir, @"venv\Scripts\open-webui.exe");
            if (!File.Exists(openWebUiExe))
            {
                MessageBox.Show(
                    "Không tìm thấy Open WebUI tại:\n" + openWebUiExe,
                    "DLA AI",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }

            string logPath = Path.Combine(BaseDir, @"data\dla-ai-server.log");
            Directory.CreateDirectory(Path.GetDirectoryName(logPath));

            var envMap = LoadEnvConfig();
            var psi = new ProcessStartInfo
            {
                FileName = openWebUiExe,
                Arguments = "serve --host " + _host + " --port " + _port,
                WorkingDirectory = BaseDir,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8
            };
            foreach (var kv in envMap)
            {
                psi.EnvironmentVariables[kv.Key] = kv.Value;
            }

            try
            {
                var logWriter = new StreamWriter(logPath, false, Encoding.UTF8) { AutoFlush = true };
                _serverProcess = new Process { StartInfo = psi, EnableRaisingEvents = true };
                _serverProcess.OutputDataReceived += (s, e) => { if (e.Data != null) { try { logWriter.WriteLine(e.Data); } catch { } } };
                _serverProcess.ErrorDataReceived += (s, e) => { if (e.Data != null) { try { logWriter.WriteLine(e.Data); } catch { } } };
                _serverProcess.Start();
                _serverProcess.BeginOutputReadLine();
                _serverProcess.BeginErrorReadLine();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi khởi động Cổng DLA AI:\n" + ex.Message, "DLA AI", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }

            // Cho server san sang (toi da 120 giay)
            for (int i = 0; i < 120; i++)
            {
                if (CheckHttpOk(healthUrl, 1200)) return true;
                if (_serverProcess != null && _serverProcess.HasExited)
                {
                    MessageBox.Show(
                        "Cổng DLA AI dừng đột ngột khi khởi động.\nVui lòng kiểm tra tệp nhật ký:\n" + logPath,
                        "DLA AI",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return false;
                }
                Thread.Sleep(1000);
            }

            MessageBox.Show("Quá thời gian chờ Cổng DLA AI khởi động.", "DLA AI", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        private static void OpenDesktopApp()
        {
            string url = LocalUrl();
            string[] candidates = new[]
            {
                @"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Google\Chrome\Application\chrome.exe",
                @"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
            };

            foreach (string browser in candidates)
            {
                if (File.Exists(browser))
                {
                    try
                    {
                        Process.Start(new ProcessStartInfo
                        {
                            FileName = browser,
                            Arguments = "--app=\"" + url + "\" --window-size=1360,860",
                            UseShellExecute = false
                        });
                        return;
                    }
                    catch { }
                }
            }

            // Fallback mo trinh duyet mac dinh
            try { Process.Start(new ProcessStartInfo { FileName = url, UseShellExecute = true }); } catch { }
        }

        private static void OpenInBrowser()
        {
            try { Process.Start(new ProcessStartInfo { FileName = LocalUrl(), UseShellExecute = true }); } catch { }
        }

        private static void OpenTemplatesFolder()
        {
            string folder = Path.Combine(BaseDir, "kho-du-lieu");
            if (Directory.Exists(folder))
                Process.Start("explorer.exe", "\"" + folder + "\"");
        }

        private static void OpenExportsFolder()
        {
            string folder = Path.Combine(BaseDir, "van-ban-da-soan");
            Directory.CreateDirectory(folder);
            Process.Start("explorer.exe", "\"" + folder + "\"");
        }

        private static void RunTrainTemplates()
        {
            string bat = Path.Combine(BaseDir, "train-bieu-mau.bat");
            if (File.Exists(bat))
            {
                Process.Start(new ProcessStartInfo
                {
                    FileName = bat,
                    WorkingDirectory = BaseDir,
                    UseShellExecute = true
                });
            }
        }

        private static void StopServer()
        {
            try
            {
                if (_serverProcess != null && !_serverProcess.HasExited)
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = "taskkill.exe",
                        Arguments = "/F /T /PID " + _serverProcess.Id,
                        UseShellExecute = false,
                        CreateNoWindow = true
                    }).WaitForExit(4000);
                }
                else
                {
                    // Neu server dang chay tu tien trinh open-webui.exe khac
                    foreach (var p in Process.GetProcessesByName("open-webui"))
                    {
                        try
                        {
                            Process.Start(new ProcessStartInfo
                            {
                                FileName = "taskkill.exe",
                                Arguments = "/F /T /PID " + p.Id,
                                UseShellExecute = false,
                                CreateNoWindow = true
                            }).WaitForExit(3000);
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }

        private static Icon LoadAppIcon()
        {
            string icoPath = Path.Combine(BaseDir, @"data\dla-logo.ico");
            if (File.Exists(icoPath))
            {
                try { return new Icon(icoPath); } catch { }
            }
            return Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        }

        private static void ShowSplash()
        {
            _splashForm = new Form
            {
                Text = "DLA AI",
                FormBorderStyle = FormBorderStyle.None,
                StartPosition = FormStartPosition.CenterScreen,
                Size = new Size(420, 170),
                BackColor = Color.White,
                TopMost = true,
                ShowInTaskbar = false
            };

            var borderPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(18),
                BorderStyle = BorderStyle.FixedSingle
            };

            string pngPath = Path.Combine(BaseDir, @"data\dla-logo.png");
            if (File.Exists(pngPath))
            {
                try
                {
                    var pic = new PictureBox
                    {
                        Image = Image.FromFile(pngPath),
                        SizeMode = PictureBoxSizeMode.Zoom,
                        Size = new Size(72, 72),
                        Location = new Point(22, 46)
                    };
                    borderPanel.Controls.Add(pic);
                }
                catch { }
            }

            var lblTitle = new Label
            {
                Text = "CỔNG DLA AI",
                Font = new Font("Segoe UI", 15, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 95, 168),
                Location = new Point(112, 34),
                AutoSize = true
            };
            var lblSub = new Label
            {
                Text = "Trường ĐH Kinh tế Công nghiệp Long An",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(90, 95, 105),
                Location = new Point(114, 66),
                AutoSize = true
            };
            _splashStatus = new Label
            {
                Text = "Đang kiểm tra hệ thống...",
                Font = new Font("Segoe UI", 9, FontStyle.Italic),
                ForeColor = Color.FromArgb(60, 60, 60),
                Location = new Point(114, 96),
                Size = new Size(285, 22)
            };
            var bar = new ProgressBar
            {
                Style = ProgressBarStyle.Marquee,
                MarqueeAnimationSpeed = 25,
                Location = new Point(114, 124),
                Size = new Size(275, 12)
            };

            borderPanel.Controls.Add(lblTitle);
            borderPanel.Controls.Add(lblSub);
            borderPanel.Controls.Add(_splashStatus);
            borderPanel.Controls.Add(bar);
            _splashForm.Controls.Add(borderPanel);
            _splashForm.Show();
            _splashForm.Refresh();
        }

        private static void UpdateSplash(string text)
        {
            if (_uiCtx == null) return;
            _uiCtx.Post(_ =>
            {
                if (_splashStatus != null && !_splashStatus.IsDisposed)
                    _splashStatus.Text = text;
            }, null);
        }

        private static void CloseSplash()
        {
            if (_uiCtx == null) return;
            _uiCtx.Post(_ =>
            {
                if (_splashForm != null && !_splashForm.IsDisposed)
                {
                    _splashForm.Close();
                    _splashForm.Dispose();
                    _splashForm = null;
                }
            }, null);
        }

        private class TrayAppContext : ApplicationContext
        {
            public TrayAppContext()
            {
                _uiCtx = SynchronizationContext.Current ?? new WindowsFormsSynchronizationContext();

                var menu = new ContextMenuStrip();
                var mOpen = new ToolStripMenuItem("Mở ứng dụng DLA AI");
                mOpen.Font = new Font(mOpen.Font, FontStyle.Bold);
                mOpen.Click += (s, e) => OpenDesktopApp();

                var mBrowser = new ToolStripMenuItem("Mở trên trình duyệt web");
                mBrowser.Click += (s, e) => OpenInBrowser();

                var mExports = new ToolStripMenuItem("Mở thư mục Văn bản đã xuất (Word)");
                mExports.Click += (s, e) => OpenExportsFolder();

                var mFolder = new ToolStripMenuItem("Mở thư mục Biểu mẫu (kho-du-lieu)");
                mFolder.Click += (s, e) => OpenTemplatesFolder();

                var mTrain = new ToolStripMenuItem("Huấn luyện lại Biểu mẫu & Quy định");
                mTrain.Click += (s, e) => RunTrainTemplates();

                var mLan = new ToolStripMenuItem("Sao chép địa chỉ LAN (" + GetLanUrl() + ")");
                mLan.Click += (s, e) =>
                {
                    string lan = GetLanUrl();
                    Clipboard.SetText(lan);
                    _trayIcon.ShowBalloonTip(3000, "DLA AI", "Đã sao chép địa chỉ mạng nội bộ:\n" + lan, ToolTipIcon.Info);
                };

                var mLog = new ToolStripMenuItem("Xem nhật ký hệ thống");
                mLog.Click += (s, e) =>
                {
                    string logPath = Path.Combine(BaseDir, @"data\dla-ai-server.log");
                    if (File.Exists(logPath))
                        Process.Start("notepad.exe", "\"" + logPath + "\"");
                    else
                        MessageBox.Show("Chưa có tệp nhật ký (Cổng DLA AI đang dùng tiến trình đã chạy sẵn).", "DLA AI");
                };

                var mExit = new ToolStripMenuItem("Thoát && Dừng Cổng DLA AI");
                mExit.Click += (s, e) =>
                {
                    var ans = MessageBox.Show(
                        "Bạn có muốn dừng Cổng DLA AI và thoát khỏi khay hệ thống không?",
                        "DLA AI",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question
                    );
                    if (ans == DialogResult.Yes)
                    {
                        _trayIcon.Visible = false;
                        StopServer();
                        ExitThread();
                    }
                };

                menu.Items.Add(mOpen);
                menu.Items.Add(mBrowser);
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add(mExports);
                menu.Items.Add(mFolder);
                menu.Items.Add(mTrain);
                menu.Items.Add(mLan);
                menu.Items.Add(mLog);
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add(mExit);

                _trayIcon = new NotifyIcon
                {
                    Icon = LoadAppIcon(),
                    Text = "DLA AI - Trợ lý Quản lý & Văn bản",
                    ContextMenuStrip = menu,
                    Visible = true
                };
                _trayIcon.DoubleClick += (s, e) => OpenDesktopApp();

                // Neu cong chua chay thi hien splash va khoi dong nen
                bool alreadyUp = CheckHttpOk("http://127.0.0.1:" + _port + "/health", 1000);
                if (!alreadyUp) ShowSplash();

                ThreadPool.QueueUserWorkItem(_ =>
                {
                    EnsureOllamaRunning();
                    bool ok = EnsurePortalRunning();
                    CloseSplash();
                    if (ok)
                    {
                        _uiCtx.Post(__ =>
                        {
                            OpenDesktopApp();
                            _trayIcon.ShowBalloonTip(
                                3500,
                                "DLA AI đã sẵn sàng",
                                "Truy cập: " + LocalUrl() + " | LAN: " + GetLanUrl(),
                                ToolTipIcon.Info
                            );
                        }, null);
                    }
                    else
                    {
                        _uiCtx.Post(__ =>
                        {
                            _trayIcon.Visible = false;
                            ExitThread();
                        }, null);
                    }
                });
            }
        }
    }
}
