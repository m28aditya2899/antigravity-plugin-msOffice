using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Net.Security;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Microsoft.Win32;

namespace AntigravityOfficeCom
{
    [ComVisible(true)]
    [Guid("A7B4E2D1-8F3C-4C9A-9D5E-1F2A3B4C5D02")]
    [ProgId("AntigravityOffice.TaskPaneHost")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class TaskPaneHost : UserControl
    {
        private WebView2 webView;
        private Label loadingLabel;
        private object applicationObj;
        private string hostApp = "word";
        private string installRoot = "";
        private int bridgePort = 3791;
        private bool initialized;
        private bool webViewReady;
        private string lastSelectionSignature;
        private System.Windows.Forms.Timer selectionTimer;
        private readonly JavaScriptSerializer json = new JavaScriptSerializer();

        public TaskPaneHost()
        {
            BackColor = Color.FromArgb(11, 15, 26);
            ForeColor = Color.FromArgb(241, 245, 249);
            Dock = DockStyle.Fill;

            loadingLabel = new Label();
            loadingLabel.UseMnemonic = false;
            loadingLabel.Text = "Loading Antigravity...";
            loadingLabel.Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
            loadingLabel.ForeColor = Color.FromArgb(148, 163, 184);
            loadingLabel.BackColor = Color.Transparent;
            loadingLabel.TextAlign = ContentAlignment.MiddleCenter;
            loadingLabel.Dock = DockStyle.Fill;
            Controls.Add(loadingLabel);
        }

        public void InitializeHost(object application, string hostAppName, string rootPath, int port)
        {
            applicationObj = application;
            hostApp = string.IsNullOrEmpty(hostAppName) ? "word" : hostAppName;
            installRoot = rootPath ?? "";
            bridgePort = port > 0 ? port : 3791;

            if (initialized)
            {
                return;
            }
            initialized = true;

            json.MaxJsonLength = 32 * 1024 * 1024;
            BeginInitWebView();
        }

        private void BeginInitWebView()
        {
            try
            {
                string dllDir = Path.GetDirectoryName(typeof(TaskPaneHost).Assembly.Location);
                if (!string.IsNullOrEmpty(dllDir))
                {
                    string arch = IntPtr.Size == 8 ? "win-x64" : "win-x86";
                    string loaderDir = Path.Combine(dllDir, "runtimes", arch, "native");
                    if (File.Exists(Path.Combine(loaderDir, "WebView2Loader.dll")))
                    {
                        CoreWebView2Environment.SetLoaderDllFolderPath(loaderDir);
                    }
                }

                string userDataFolder = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "AntigravityOffice",
                    "webview2",
                    hostApp);
                Directory.CreateDirectory(userDataFolder);

                webView = new WebView2();
                webView.Dock = DockStyle.Fill;
                webView.DefaultBackgroundColor = Color.FromArgb(11, 15, 26);
                Controls.Add(webView);
                webView.BringToFront();

                TaskScheduler uiScheduler = TaskScheduler.FromCurrentSynchronizationContext();
                CoreWebView2Environment.CreateAsync(null, userDataFolder, null).ContinueWith(
                    delegate(Task<CoreWebView2Environment> envTask)
                    {
                        if (IsDisposed || webView == null || webView.IsDisposed)
                        {
                            return;
                        }
                        if (envTask.IsFaulted || envTask.Result == null)
                        {
                            string msg = envTask.Exception != null ? envTask.Exception.GetBaseException().Message : "WebView2 environment error.";
                            ShowErrorLabel("WebView2 runtime required (" + msg + ")");
                            return;
                        }

                        webView.EnsureCoreWebView2Async(envTask.Result).ContinueWith(
                            delegate(Task initTask)
                            {
                                if (IsDisposed || webView == null || webView.IsDisposed)
                                {
                                    return;
                                }
                                if (initTask.IsFaulted || webView.CoreWebView2 == null)
                                {
                                    string msg = initTask.Exception != null ? initTask.Exception.GetBaseException().Message : "CoreWebView2 init failed.";
                                    ShowErrorLabel("Unable to start WebView2: " + msg);
                                    return;
                                }
                                OnCoreWebView2Ready(uiScheduler);
                            },
                            uiScheduler);
                    },
                    uiScheduler);
            }
            catch (Exception ex)
            {
                ShowErrorLabel("Unable to initialize Antigravity panel: " + ex.Message);
            }
        }

        private void OnCoreWebView2Ready(TaskScheduler uiScheduler)
        {
            CoreWebView2 core = webView.CoreWebView2;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.AreDefaultContextMenusEnabled = true;

            core.ServerCertificateErrorDetected += OnServerCertificateErrorDetected;
            core.WebMessageReceived += OnWebMessageReceived;
            core.NavigationCompleted += OnNavigationCompleted;

            bool isDark = DetectOfficeDarkTheme();
            string bootstrapScript =
                "window.__ANTIGRAVITY_COM_HOST__ = {" +
                " hostApp: " + json.Serialize(hostApp) + "," +
                " isDarkTheme: " + (isDark ? "true" : "false") + "," +
                " version: \"1.1.0\"" +
                " };";

            core.AddScriptToExecuteOnDocumentCreatedAsync(bootstrapScript);

            selectionTimer = new System.Windows.Forms.Timer();
            selectionTimer.Interval = 1500;
            selectionTimer.Tick += OnSelectionPollTick;
            selectionTimer.Start();

            EnsureEngineAndNavigate(uiScheduler);
        }

        private void EnsureEngineAndNavigate(TaskScheduler uiScheduler)
        {
            ShowErrorLabel("Connecting to Antigravity engine...");
            Task.Factory.StartNew(delegate
            {
                return EnsureEngineRunning();
            }).ContinueWith(
                delegate(Task<bool> checkTask)
                {
                    if (IsDisposed || webView == null || webView.IsDisposed || webView.CoreWebView2 == null)
                    {
                        return;
                    }
                    bool ok = !checkTask.IsFaulted && checkTask.Result;
                    if (ok)
                    {
                        webViewReady = true;
                        if (loadingLabel != null)
                        {
                            loadingLabel.Visible = false;
                        }
                        string url = string.Format(
                            "https://127.0.0.1:{0}/taskpane/?com=1&host={1}",
                            bridgePort,
                            Uri.EscapeDataString(hostApp));
                        webView.CoreWebView2.Navigate(url);
                    }
                    else
                    {
                        webViewReady = true;
                        RenderOfflineFallback();
                    }
                },
                uiScheduler);
        }

        private bool EnsureEngineRunning()
        {
            if (IsBridgeHealthy())
            {
                return true;
            }

            if (!string.IsNullOrEmpty(installRoot))
            {
                string trayExe = Path.Combine(installRoot, "apps", "tray-win", "AntigravityOffice.exe");
                if (File.Exists(trayExe))
                {
                    try
                    {
                        Process[] running = Process.GetProcessesByName("AntigravityOffice");
                        if (running.Length == 0)
                        {
                            ProcessStartInfo psi = new ProcessStartInfo();
                            psi.FileName = trayExe;
                            psi.Arguments = string.Format("--root \"{0}\" --port {1} --minimized", installRoot, bridgePort);
                            psi.WorkingDirectory = installRoot;
                            psi.UseShellExecute = false;
                            psi.CreateNoWindow = true;
                            Process.Start(psi);
                        }
                    }
                    catch
                    {
                    }
                }
            }

            for (int i = 0; i < 16; i++)
            {
                Thread.Sleep(500);
                if (IsBridgeHealthy())
                {
                    return true;
                }
            }
            return false;
        }

        private bool IsBridgeHealthy()
        {
            try
            {
                ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072;
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(
                    string.Format("https://127.0.0.1:{0}/health", bridgePort));
                req.Timeout = 1200;
                req.ServerCertificateValidationCallback = delegate(
                    object sender,
                    X509Certificate cert,
                    X509Chain chain,
                    SslPolicyErrors errors)
                {
                    return true;
                };
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                {
                    return resp.StatusCode == HttpStatusCode.OK;
                }
            }
            catch
            {
                return false;
            }
        }

        private void OnServerCertificateErrorDetected(object sender, CoreWebView2ServerCertificateErrorDetectedEventArgs e)
        {
            string url = e.RequestUri ?? "";
            if (url.StartsWith(string.Format("https://127.0.0.1:{0}", bridgePort), StringComparison.OrdinalIgnoreCase) ||
                url.StartsWith(string.Format("https://localhost:{0}", bridgePort), StringComparison.OrdinalIgnoreCase))
            {
                e.Action = CoreWebView2ServerCertificateErrorAction.AlwaysAllow;
            }
        }

        private void OnNavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            if (!e.IsSuccess && webView != null && webView.CoreWebView2 != null)
            {
                RenderOfflineFallback();
            }
            else if (loadingLabel != null)
            {
                loadingLabel.Visible = false;
            }
        }

        private void RenderOfflineFallback()
        {
            if (webView == null || webView.CoreWebView2 == null)
            {
                return;
            }
            if (loadingLabel != null)
            {
                loadingLabel.Visible = false;
            }
            string html =
                "<!doctype html><html><head><meta charset=\"utf-8\">" +
                "<style>body{margin:0;background:#0b0f1a;color:#e2e8f0;font-family:'Segoe UI',sans-serif;" +
                "display:flex;align-items:center;justify-content:center;min-height:100vh;padding:24px;box-sizing:border-box}" +
                ".card{max-width:340px;background:#111827;border:1px solid #1e293b;border-radius:14px;padding:22px;text-align:center}" +
                "h2{margin:0 0 8px;font-size:16px;color:#f8fafc}p{margin:0 0 18px;font-size:13px;line-height:1.5;color:#94a3b8}" +
                "button{background:#2563eb;color:#fff;border:none;border-radius:10px;padding:10px 18px;font-size:13px;font-weight:600;cursor:pointer}" +
                "button:hover{background:#1d4ed8}</style></head><body>" +
                "<div class=\"card\"><h2>Antigravity Engine Not Running</h2>" +
                "<p>Click below to start the background service and reload Antigravity for Office.</p>" +
                "<button onclick=\"window.chrome.webview.postMessage(JSON.stringify({id:'retry',method:'host.ensureEngineAndReload'}))\">Start and Retry</button>" +
                "</div></body></html>";
            webView.CoreWebView2.NavigateToString(html);
        }

        private void OnWebMessageReceived(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            string id = null;
            try
            {
                string raw = null;
                try
                {
                    raw = e.TryGetWebMessageAsString();
                }
                catch
                {
                    raw = e.WebMessageAsJson;
                }
                if (string.IsNullOrEmpty(raw))
                {
                    raw = e.WebMessageAsJson;
                }
                if (string.IsNullOrEmpty(raw))
                {
                    return;
                }

                Dictionary<string, object> msg = json.Deserialize<Dictionary<string, object>>(raw);
                if (msg == null)
                {
                    return;
                }

                object idObj;
                if (msg.TryGetValue("id", out idObj) && idObj != null)
                {
                    id = idObj.ToString();
                }

                object methodObj;
                string method = msg.TryGetValue("method", out methodObj) && methodObj != null
                    ? methodObj.ToString()
                    : "";

                if (method == "host.ensureEngineAndReload")
                {
                    TaskScheduler uiScheduler = TaskScheduler.FromCurrentSynchronizationContext();
                    EnsureEngineAndNavigate(uiScheduler);
                    return;
                }

                Dictionary<string, object> paramsDict = null;
                object paramsObj;
                if (msg.TryGetValue("params", out paramsObj) && paramsObj is Dictionary<string, object>)
                {
                    paramsDict = (Dictionary<string, object>)paramsObj;
                }

                object result = OfficeAutomationEngine.Execute(applicationObj, hostApp, method, paramsDict);
                PostRpcResponse(id, true, result, null);
            }
            catch (Exception ex)
            {
                PostRpcResponse(id, false, null, ex.Message);
            }
        }

        private void PostRpcResponse(string id, bool ok, object result, string error)
        {
            if (webView == null || webView.CoreWebView2 == null)
            {
                return;
            }
            Dictionary<string, object> payload = new Dictionary<string, object>();
            payload["type"] = "rpc.response";
            payload["id"] = id ?? "";
            payload["ok"] = ok;
            if (ok)
            {
                payload["result"] = result;
            }
            else
            {
                payload["error"] = error ?? "Unknown Office automation error.";
            }
            webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(payload));
        }

        private void OnSelectionPollTick(object sender, EventArgs e)
        {
            if (!Visible || !webViewReady || webView == null || webView.CoreWebView2 == null)
            {
                return;
            }
            try
            {
                string sig = OfficeAutomationEngine.GetSelectionSignature(applicationObj, hostApp);
                if (!string.IsNullOrEmpty(sig) && sig != lastSelectionSignature)
                {
                    bool hadPrev = lastSelectionSignature != null;
                    lastSelectionSignature = sig;
                    if (hadPrev)
                    {
                        Dictionary<string, object> ev = new Dictionary<string, object>();
                        ev["type"] = "event";
                        ev["event"] = "selectionChanged";
                        ev["signature"] = sig;
                        webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(ev));
                    }
                }
            }
            catch
            {
            }
        }

        private void ShowErrorLabel(string text)
        {
            if (loadingLabel != null)
            {
                loadingLabel.Text = text;
                loadingLabel.Visible = true;
                loadingLabel.BringToFront();
            }
        }

        private static bool DetectOfficeDarkTheme()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey("Software\\Microsoft\\Office\\16.0\\Common"))
                {
                    if (key != null)
                    {
                        object val = key.GetValue("UI Theme");
                        if (val != null)
                        {
                            int themeId;
                            if (int.TryParse(val.ToString(), out themeId))
                            {
                                // 4 = Black, 3 = Dark Gray
                                return themeId == 4 || themeId == 3;
                            }
                        }
                    }
                }
            }
            catch
            {
            }
            return false;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try
                {
                    if (selectionTimer != null)
                    {
                        selectionTimer.Stop();
                        selectionTimer.Dispose();
                        selectionTimer = null;
                    }
                }
                catch
                {
                }
                try
                {
                    if (webView != null)
                    {
                        webView.Dispose();
                        webView = null;
                    }
                }
                catch
                {
                }
            }
            base.Dispose(disposing);
        }
    }
}
