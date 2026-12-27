using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace AupaAlumniDesktop
{
    static class Program
    {
        private const string SingleInstanceMutexName = "Local\\Veerabagu.AUPAAlumni.SingleInstance";

        [STAThread]
        static void Main()
        {
            bool createdNew;
            using (var mutex = new Mutex(true, SingleInstanceMutexName, out createdNew))
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new MainForm());
            }
        }
    }

    public class MainForm : Form
    {
        private const string HomeUrl = "https://aupa-alumni.pages.dev/";
        private const string AllowedHost = "aupa-alumni.pages.dev";
        private readonly string _userDataFolder;
        private readonly string _boundsFile;

        private Panel _toolbar;
        private Button _btnBack;
        private Button _btnForward;
        private Button _btnRefresh;
        private Button _btnHome;
        private Button _btnZoomOut;
        private Button _btnZoomIn;
        private Button _btnCopy;
        private Button _btnOpenExt;
        private Button _btnPrint;
        private Button _btnFullScreen;
        private Label _lblStatus;
        private ProgressBar _progress;
        private WebView2 _webView;
        private Panel _offlinePanel;

        private bool _isFullScreen = false;
        private FormBorderStyle _prevBorderStyle;
        private FormWindowState _prevWindowState;
        private Rectangle _prevBounds;

        public MainForm()
        {
            string appData = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "AUPAAlumni"
            );
            _userDataFolder = Path.Combine(appData, "WebView2");
            _boundsFile = Path.Combine(appData, "window-state.txt");
            Directory.CreateDirectory(_userDataFolder);

            Text = "AUPA CEG Alumni — Dept. of Physics, CEG Anna University";
            BackColor = Color.FromArgb(15, 23, 42);
            MinimumSize = new Size(800, 560);
            Size = new Size(1280, 820);
            StartPosition = FormStartPosition.CenterScreen;
            KeyPreview = true;

            try
            {
                Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch { }

            RestoreWindowBounds();
            BuildUi();

            Load += async (s, e) => await InitializeWebViewAsync();
            FormClosing += (s, e) => SaveWindowBounds();
            KeyDown += OnMainKeyDown;
        }

        private void BuildUi()
        {
            _toolbar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 42,
                BackColor = Color.FromArgb(15, 23, 42),
                Padding = new Padding(8, 5, 8, 5)
            };

            var leftFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Left,
                AutoSize = true,
                WrapContents = false,
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };

            _btnBack = MakeToolButton("◀", "Back (Alt+Left)", (s, e) => { if (_webView != null && _webView.CoreWebView2 != null && _webView.CanGoBack) _webView.GoBack(); });
            _btnForward = MakeToolButton("▶", "Forward (Alt+Right)", (s, e) => { if (_webView != null && _webView.CoreWebView2 != null && _webView.CanGoForward) _webView.GoForward(); });
            _btnRefresh = MakeToolButton("↻", "Refresh (F5 / Ctrl+R)", (s, e) => ReloadPage());
            _btnHome = MakeToolButton("🏠 Home", "AUPA Portal Home (Ctrl+H)", (s, e) => NavigateHome(), 78);

            leftFlow.Controls.AddRange(new Control[] { _btnBack, _btnForward, _btnRefresh, _btnHome });

            var rightFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                AutoSize = true,
                WrapContents = false,
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };

            _btnZoomOut = MakeToolButton("−", "Zoom Out (Ctrl+-)", (s, e) => AdjustZoom(-0.1));
            _btnZoomIn = MakeToolButton("+", "Zoom In (Ctrl+=)", (s, e) => AdjustZoom(0.1));
            _btnCopy = MakeToolButton("Copy Link", "Copy current portal link", (s, e) => CopyCurrentUrl(), 82);
            _btnPrint = MakeToolButton("Print", "Print current view (Ctrl+P)", (s, e) => PrintPage(), 58);
            _btnOpenExt = MakeToolButton("Browser ↗", "Open in default web browser", (s, e) => OpenExternal(GetCurrentUrl()), 86);
            _btnFullScreen = MakeToolButton("⛶", "Toggle Full Screen (F11)", (s, e) => ToggleFullScreen());

            rightFlow.Controls.AddRange(new Control[] { _btnZoomOut, _btnZoomIn, _btnCopy, _btnPrint, _btnOpenExt, _btnFullScreen });

            _lblStatus = new Label
            {
                Dock = DockStyle.Fill,
                ForeColor = Color.FromArgb(203, 213, 225),
                Font = new Font("Segoe UI", 9.0f, FontStyle.Regular),
                TextAlign = ContentAlignment.MiddleCenter,
                Text = "AUPA CEG Alumni • Loading..."
            };

            _toolbar.Controls.Add(_lblStatus);
            _toolbar.Controls.Add(leftFlow);
            _toolbar.Controls.Add(rightFlow);

            _progress = new ProgressBar
            {
                Dock = DockStyle.Top,
                Height = 3,
                Style = ProgressBarStyle.Marquee,
                MarqueeAnimationSpeed = 24,
                Visible = true
            };

            _webView = new WebView2
            {
                Dock = DockStyle.Fill,
                DefaultBackgroundColor = Color.White
            };

            _offlinePanel = BuildOfflinePanel();

            Controls.Add(_webView);
            Controls.Add(_offlinePanel);
            Controls.Add(_progress);
            Controls.Add(_toolbar);

            UpdateNavButtons();
        }

        private Button MakeToolButton(string text, string tooltip, EventHandler onClick, int width = 34)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = 30,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(30, 41, 59),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.0f, FontStyle.Regular),
                Margin = new Padding(0, 0, 5, 0),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.BorderColor = Color.FromArgb(51, 65, 85);
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(51, 65, 85);
            btn.Click += onClick;
            var tip = new ToolTip();
            tip.SetToolTip(btn, tooltip);
            return btn;
        }

        private Panel BuildOfflinePanel()
        {
            var panel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(248, 250, 252),
                Visible = false
            };

            var card = new Panel
            {
                Width = 480,
                Height = 230,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            var title = new Label
            {
                Text = "You're currently offline",
                Font = new Font("Segoe UI", 16.0f, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                AutoSize = false,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(24, 30, 432, 40)
            };

            var msg = new Label
            {
                Text = "AUPA CEG Alumni could not reach https://aupa-alumni.pages.dev/.\nPlease check your internet connection and click Retry.",
                Font = new Font("Segoe UI", 10.0f, FontStyle.Regular),
                ForeColor = Color.FromArgb(71, 85, 105),
                AutoSize = false,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(24, 78, 432, 60)
            };

            var retryBtn = new Button
            {
                Text = "Retry Connection",
                Width = 170,
                Height = 38,
                Left = 155,
                Top = 156,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(30, 58, 138),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            retryBtn.FlatAppearance.BorderSize = 0;
            retryBtn.Click += (s, e) =>
            {
                _offlinePanel.Visible = false;
                _webView.Visible = true;
                NavigateHome();
            };

            card.Controls.Add(title);
            card.Controls.Add(msg);
            card.Controls.Add(retryBtn);
            panel.Controls.Add(card);

            panel.Resize += (s, e) =>
            {
                card.Left = Math.Max(16, (panel.ClientSize.Width - card.Width) / 2);
                card.Top = Math.Max(16, (panel.ClientSize.Height - card.Height) / 2);
            };
            return panel;
        }

        private async Task InitializeWebViewAsync()
        {
            try
            {
                var env = await CoreWebView2Environment.CreateAsync(null, _userDataFolder);
                await _webView.EnsureCoreWebView2Async(env);

                var settings = _webView.CoreWebView2.Settings;
                settings.AreDefaultContextMenusEnabled = true;
                settings.IsStatusBarEnabled = false;
                settings.IsZoomControlEnabled = true;
                settings.IsBuiltInErrorPageEnabled = true;

                _webView.CoreWebView2.NavigationStarting += (s, e) =>
                {
                    if (ShouldOpenExternally(e.Uri))
                    {
                        e.Cancel = true;
                        OpenExternal(e.Uri);
                        return;
                    }
                    _progress.Visible = true;
                    _offlinePanel.Visible = false;
                    _webView.Visible = true;
                    UpdateNavButtons();
                };

                _webView.CoreWebView2.NavigationCompleted += (s, e) =>
                {
                    _progress.Visible = false;
                    UpdateNavButtons();
                    if (e.IsSuccess)
                    {
                        _lblStatus.Text = string.IsNullOrWhiteSpace(_webView.CoreWebView2.DocumentTitle)
                            ? "AUPA CEG Alumni"
                            : _webView.CoreWebView2.DocumentTitle;
                    }
                    else if (e.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled)
                    {
                        _lblStatus.Text = "Offline — Check Connection";
                        _webView.Visible = false;
                        _offlinePanel.Visible = true;
                    }
                };

                _webView.CoreWebView2.NewWindowRequested += (s, e) =>
                {
                    e.Handled = true;
                    if (!string.IsNullOrWhiteSpace(e.Uri))
                    {
                        if (ShouldOpenExternally(e.Uri))
                        {
                            OpenExternal(e.Uri);
                        }
                        else
                        {
                            _webView.CoreWebView2.Navigate(e.Uri);
                        }
                    }
                };

                _webView.CoreWebView2.HistoryChanged += (s, e) => UpdateNavButtons();
                _webView.CoreWebView2.DocumentTitleChanged += (s, e) =>
                {
                    if (!string.IsNullOrWhiteSpace(_webView.CoreWebView2.DocumentTitle))
                    {
                        _lblStatus.Text = _webView.CoreWebView2.DocumentTitle;
                    }
                };

                _webView.CoreWebView2.Navigate(HomeUrl);
            }
            catch (WebView2RuntimeNotFoundException)
            {
                _progress.Visible = false;
                var res = MessageBox.Show(
                    "Microsoft Edge WebView2 Runtime is required to run AUPA CEG Alumni.\n\nWould you like to open the official Microsoft download page now?",
                    "WebView2 Runtime Required",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Information
                );
                if (res == DialogResult.Yes)
                {
                    OpenExternal("https://developer.microsoft.com/en-us/microsoft-edge/webview2/");
                }
            }
            catch (Exception ex)
            {
                _progress.Visible = false;
                _lblStatus.Text = "Unable to initialize portal view";
                MessageBox.Show(
                    "Unable to start AUPA CEG Alumni window:\n" + ex.Message,
                    "AUPA CEG Alumni",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
            }
        }

        private bool ShouldOpenExternally(string uriStr)
        {
            if (string.IsNullOrWhiteSpace(uriStr)) return false;
            Uri uri;
            if (!Uri.TryCreate(uriStr, UriKind.Absolute, out uri)) return false;
            string scheme = uri.Scheme.ToLowerInvariant();
            if (scheme == "mailto" || scheme == "tel" || scheme == "sms" || scheme == "whatsapp") return true;
            if (scheme == "about" || scheme == "data" || scheme == "blob") return false;
            if (scheme == "http" || scheme == "https")
            {
                string host = uri.Host.ToLowerInvariant();
                if (host == AllowedHost || host.EndsWith("." + AllowedHost)) return false;
                // Keep auth/docs popups external so user gets their full browser & password manager
                return true;
            }
            return true;
        }

        private string GetCurrentUrl()
        {
            try
            {
                if (_webView != null && _webView.Source != null)
                {
                    return _webView.Source.AbsoluteUri;
                }
            }
            catch { }
            return HomeUrl;
        }

        private void NavigateHome()
        {
            if (_webView != null && _webView.CoreWebView2 != null)
            {
                _webView.CoreWebView2.Navigate(HomeUrl);
            }
        }

        private void ReloadPage()
        {
            if (_webView != null && _webView.CoreWebView2 != null)
            {
                _offlinePanel.Visible = false;
                _webView.Visible = true;
                _webView.Reload();
            }
        }

        private void AdjustZoom(double delta)
        {
            try
            {
                if (_webView != null && _webView.CoreWebView2 != null)
                {
                    double next = _webView.ZoomFactor + delta;
                    if (next < 0.6) next = 0.6;
                    if (next > 2.0) next = 2.0;
                    _webView.ZoomFactor = next;
                }
            }
            catch { }
        }

        private void CopyCurrentUrl()
        {
            try
            {
                string url = GetCurrentUrl();
                Clipboard.SetText(url);
                _lblStatus.Text = "Copied link: " + url;
            }
            catch { }
        }

        private void PrintPage()
        {
            try
            {
                if (_webView != null && _webView.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.ShowPrintUI();
                }
            }
            catch { }
        }

        private void OpenExternal(string url)
        {
            try
            {
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
            }
            catch { }
        }

        private void ToggleFullScreen()
        {
            if (!_isFullScreen)
            {
                _prevBorderStyle = FormBorderStyle;
                _prevWindowState = WindowState;
                _prevBounds = Bounds;
                FormBorderStyle = FormBorderStyle.None;
                WindowState = FormWindowState.Maximized;
                _toolbar.Visible = false;
                _isFullScreen = true;
            }
            else
            {
                _toolbar.Visible = true;
                FormBorderStyle = _prevBorderStyle;
                WindowState = _prevWindowState;
                if (_prevWindowState == FormWindowState.Normal)
                {
                    Bounds = _prevBounds;
                }
                _isFullScreen = false;
            }
        }

        private void UpdateNavButtons()
        {
            try
            {
                bool ready = (_webView != null && _webView.CoreWebView2 != null);
                _btnBack.Enabled = ready && _webView.CanGoBack;
                _btnForward.Enabled = ready && _webView.CanGoForward;
            }
            catch { }
        }

        private void OnMainKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F11)
            {
                ToggleFullScreen();
                e.Handled = true;
            }
            else if (e.KeyCode == Keys.F5 || (e.Control && e.KeyCode == Keys.R))
            {
                ReloadPage();
                e.Handled = true;
            }
            else if (e.Control && e.KeyCode == Keys.H)
            {
                NavigateHome();
                e.Handled = true;
            }
            else if (e.Control && e.KeyCode == Keys.P)
            {
                PrintPage();
                e.Handled = true;
            }
            else if (e.Control && e.KeyCode == Keys.D0)
            {
                if (_webView != null) _webView.ZoomFactor = 1.0;
                e.Handled = true;
            }
            else if (e.Control && (e.KeyCode == Keys.Oemplus || e.KeyCode == Keys.Add))
            {
                AdjustZoom(0.1);
                e.Handled = true;
            }
            else if (e.Control && (e.KeyCode == Keys.OemMinus || e.KeyCode == Keys.Subtract))
            {
                AdjustZoom(-0.1);
                e.Handled = true;
            }
            else if (e.Alt && e.KeyCode == Keys.Left && _webView != null && _webView.CanGoBack)
            {
                _webView.GoBack();
                e.Handled = true;
            }
            else if (e.Alt && e.KeyCode == Keys.Right && _webView != null && _webView.CanGoForward)
            {
                _webView.GoForward();
                e.Handled = true;
            }
        }

        private void RestoreWindowBounds()
        {
            try
            {
                if (!File.Exists(_boundsFile)) return;
                string[] parts = File.ReadAllText(_boundsFile).Trim().Split(',');
                if (parts.Length == 5)
                {
                    int x = int.Parse(parts[0]);
                    int y = int.Parse(parts[1]);
                    int w = int.Parse(parts[2]);
                    int h = int.Parse(parts[3]);
                    int max = int.Parse(parts[4]);
                    if (w >= 800 && h >= 560)
                    {
                        Rectangle r = new Rectangle(x, y, w, h);
                        foreach (var scr in Screen.AllScreens)
                        {
                            if (scr.WorkingArea.IntersectsWith(r))
                            {
                                StartPosition = FormStartPosition.Manual;
                                Bounds = r;
                                if (max == 1) WindowState = FormWindowState.Maximized;
                                break;
                            }
                        }
                    }
                }
            }
            catch { }
        }

        private void SaveWindowBounds()
        {
            try
            {
                Rectangle b = (WindowState == FormWindowState.Normal) ? Bounds : RestoreBounds;
                int max = (WindowState == FormWindowState.Maximized) ? 1 : 0;
                File.WriteAllText(_boundsFile, string.Format("{0},{1},{2},{3},{4}", b.X, b.Y, b.Width, b.Height, max));
            }
            catch { }
        }
    }
}
