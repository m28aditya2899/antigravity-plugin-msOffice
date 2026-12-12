using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;

namespace AntigravityOfficeCom
{
    [ComVisible(true)]
    [Guid("A7B4E2D1-8F3C-4C9A-9D5E-1F2A3B4C5D01")]
    [ProgId("AntigravityOffice.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        private static readonly object ResolveLock = new object();
        private static bool resolverRegistered;

        private sealed class PaneEntry
        {
            public object WindowObj;
            public _CustomTaskPane Pane;
            public TaskPaneHost HostControl;
        }

        private readonly List<PaneEntry> panes = new List<PaneEntry>();
        private object applicationObj;
        private ICTPFactory ctpFactory;
        private string hostApp = "word";

        static Connect()
        {
            EnsureAssemblyResolver();
        }

        public Connect()
        {
            EnsureAssemblyResolver();
        }

        private static void EnsureAssemblyResolver()
        {
            lock (ResolveLock)
            {
                if (resolverRegistered)
                {
                    return;
                }
                AppDomain.CurrentDomain.AssemblyResolve += OnAssemblyResolve;
                resolverRegistered = true;
            }
        }

        private static Assembly OnAssemblyResolve(object sender, ResolveEventArgs args)
        {
            try
            {
                string simpleName = new AssemblyName(args.Name).Name;
                if (string.IsNullOrEmpty(simpleName))
                {
                    return null;
                }
                string baseDir = Path.GetDirectoryName(typeof(Connect).Assembly.Location);
                if (string.IsNullOrEmpty(baseDir))
                {
                    return null;
                }
                string candidate = Path.Combine(baseDir, simpleName + ".dll");
                if (File.Exists(candidate))
                {
                    return Assembly.LoadFrom(candidate);
                }
            }
            catch
            {
            }
            return null;
        }

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            EnsureAssemblyResolver();
            applicationObj = Application;
            hostApp = DetectHostApp(Application);
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            CleanupAllPanes();
            applicationObj = null;
            ctpFactory = null;
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        public void OnStartupComplete(ref Array custom)
        {
        }

        public void OnBeginShutdown(ref Array custom)
        {
            CleanupAllPanes();
        }

        public string GetCustomUI(string RibbonID)
        {
            return
                "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
                "  <ribbon>" +
                "    <tabs>" +
                "      <tab idMso=\"TabHome\">" +
                "        <group id=\"AntigravityOfficeGroup\" label=\"Antigravity\">" +
                "          <button id=\"AntigravityToggleBtn\"" +
                "                  label=\"Antigravity\"" +
                "                  size=\"large\"" +
                "                  supertip=\"Open Google Antigravity AI assistant using your official Google subscription.\"" +
                "                  getImage=\"GetAntigravityIcon\"" +
                "                  onAction=\"OnToggleAntigravityPane\" />" +
                "        </group>" +
                "      </tab>" +
                "    </tabs>" +
                "  </ribbon>" +
                "</customUI>";
        }

        public object GetAntigravityIcon(object control)
        {
            try
            {
                using (Stream s = typeof(Connect).Assembly.GetManifestResourceStream("antigravity-icon-64.png"))
                {
                    if (s != null)
                    {
                        using (Image src = Image.FromStream(s))
                        using (Bitmap scaled = new Bitmap(32, 32, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                        {
                            using (Graphics g = Graphics.FromImage(scaled))
                            {
                                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                                g.SmoothingMode = SmoothingMode.HighQuality;
                                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                                g.DrawImage(src, new Rectangle(0, 0, 32, 32));
                            }
                            return RibbonIconConverter.BitmapToIPictureDisp(scaled);
                        }
                    }
                }
            }
            catch
            {
            }
            return null;
        }

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            ctpFactory = CTPFactoryInst;
        }

        public void OnToggleAntigravityPane(object control)
        {
            if (ctpFactory == null)
            {
                return;
            }

            PruneStalePanes();

            object parentWindow = ResolveParentWindow(control);
            PaneEntry existing = FindPaneForWindow(parentWindow);
            if (existing != null)
            {
                try
                {
                    existing.Pane.Visible = !existing.Pane.Visible;
                    return;
                }
                catch
                {
                    RemovePaneEntry(existing);
                }
            }

            try
            {
                object parentArg = parentWindow != null ? parentWindow : Type.Missing;
                _CustomTaskPane pane = ctpFactory.CreateCTP(
                    "AntigravityOffice.TaskPaneHost",
                    "Antigravity",
                    parentArg);

                try
                {
                    // msoCTPDockPositionRight = 2
                    pane.DockPosition = 2;
                }
                catch
                {
                }

                try
                {
                    pane.Width = 420;
                }
                catch
                {
                }

                TaskPaneHost hostCtrl = null;
                try
                {
                    hostCtrl = pane.ContentControl as TaskPaneHost;
                }
                catch
                {
                }

                if (hostCtrl != null)
                {
                    hostCtrl.InitializeHost(applicationObj, hostApp, ResolveInstallRoot(), 3791);
                }

                pane.Visible = true;

                PaneEntry entry = new PaneEntry();
                entry.WindowObj = parentWindow;
                entry.Pane = pane;
                entry.HostControl = hostCtrl;
                panes.Add(entry);
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    "Unable to open Antigravity panel: " + ex.Message,
                    "Antigravity for Office",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);
            }
        }

        private object ResolveParentWindow(object control)
        {
            if (control != null)
            {
                try
                {
                    IRibbonControl rc = control as IRibbonControl;
                    if (rc != null && rc.Context != null)
                    {
                        return rc.Context;
                    }
                }
                catch
                {
                }

                try
                {
                    object ctx = control.GetType().InvokeMember(
                        "Context",
                        BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance,
                        null,
                        control,
                        null);
                    if (ctx != null)
                    {
                        return ctx;
                    }
                }
                catch
                {
                }
            }

            if (applicationObj != null)
            {
                try
                {
                    return applicationObj.GetType().InvokeMember(
                        "ActiveWindow",
                        BindingFlags.GetProperty,
                        null,
                        applicationObj,
                        null);
                }
                catch
                {
                }
            }
            return null;
        }

        private PaneEntry FindPaneForWindow(object windowObj)
        {
            for (int i = 0; i < panes.Count; i++)
            {
                PaneEntry entry = panes[i];
                if (entry == null || entry.Pane == null)
                {
                    continue;
                }
                try
                {
                    if (windowObj == null)
                    {
                        return entry;
                    }
                    object paneWin = null;
                    try
                    {
                        paneWin = entry.Pane.Window;
                    }
                    catch
                    {
                        paneWin = entry.WindowObj;
                    }
                    if (object.ReferenceEquals(paneWin, windowObj) || object.ReferenceEquals(entry.WindowObj, windowObj))
                    {
                        return entry;
                    }
                    if (paneWin != null && Marshal.IsComObject(paneWin) && Marshal.IsComObject(windowObj))
                    {
                        IntPtr a = Marshal.GetIUnknownForObject(paneWin);
                        IntPtr b = Marshal.GetIUnknownForObject(windowObj);
                        try
                        {
                            if (a == b)
                            {
                                return entry;
                            }
                        }
                        finally
                        {
                            Marshal.Release(a);
                            Marshal.Release(b);
                        }
                    }
                }
                catch
                {
                }
            }
            return null;
        }

        private void PruneStalePanes()
        {
            for (int i = panes.Count - 1; i >= 0; i--)
            {
                PaneEntry entry = panes[i];
                if (entry == null || entry.Pane == null)
                {
                    panes.RemoveAt(i);
                    continue;
                }
                try
                {
                    string unusedTitle = entry.Pane.Title;
                }
                catch
                {
                    RemovePaneEntry(entry);
                }
            }
        }

        private void RemovePaneEntry(PaneEntry entry)
        {
            panes.Remove(entry);
            try
            {
                if (entry.HostControl != null)
                {
                    entry.HostControl.Dispose();
                }
            }
            catch
            {
            }
            try
            {
                if (entry.Pane != null)
                {
                    if (Marshal.IsComObject(entry.Pane))
                    {
                        Marshal.ReleaseComObject(entry.Pane);
                    }
                }
            }
            catch
            {
            }
        }

        private void CleanupAllPanes()
        {
            for (int i = panes.Count - 1; i >= 0; i--)
            {
                PaneEntry entry = panes[i];
                panes.RemoveAt(i);
                try
                {
                    if (entry.HostControl != null)
                    {
                        entry.HostControl.Dispose();
                    }
                }
                catch
                {
                }
                try
                {
                    if (entry.Pane != null)
                    {
                        entry.Pane.Delete();
                        if (Marshal.IsComObject(entry.Pane))
                        {
                            Marshal.ReleaseComObject(entry.Pane);
                        }
                    }
                }
                catch
                {
                }
            }
        }

        private static string DetectHostApp(object application)
        {
            if (application == null)
            {
                return "word";
            }
            try
            {
                object nameObj = application.GetType().InvokeMember(
                    "Name",
                    BindingFlags.GetProperty,
                    null,
                    application,
                    null);
                string name = nameObj != null ? nameObj.ToString() : "";
                if (name.IndexOf("Excel", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return "excel";
                }
                if (name.IndexOf("PowerPoint", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return "powerpoint";
                }
                if (name.IndexOf("Word", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return "word";
                }
            }
            catch
            {
            }

            try
            {
                string exeName = Path.GetFileNameWithoutExtension(ProcessPathFallback());
                if (exeName.Equals("EXCEL", StringComparison.OrdinalIgnoreCase)) return "excel";
                if (exeName.Equals("POWERPNT", StringComparison.OrdinalIgnoreCase)) return "powerpoint";
            }
            catch
            {
            }
            return "word";
        }

        private static string ProcessPathFallback()
        {
            return System.Diagnostics.Process.GetCurrentProcess().ProcessName;
        }

        private static string ResolveInstallRoot()
        {
            string dllDir = Path.GetDirectoryName(typeof(Connect).Assembly.Location);
            if (string.IsNullOrEmpty(dllDir))
            {
                return "";
            }
            DirectoryInfo dir = new DirectoryInfo(dllDir);
            while (dir != null)
            {
                string trayExe = Path.Combine(dir.FullName, "apps", "tray-win", "AntigravityOffice.exe");
                if (File.Exists(trayExe))
                {
                    return dir.FullName;
                }
                dir = dir.Parent;
            }
            DirectoryInfo twoUp = Directory.GetParent(dllDir);
            if (twoUp != null && twoUp.Parent != null)
            {
                return twoUp.Parent.FullName;
            }
            return dllDir;
        }
    }
}
