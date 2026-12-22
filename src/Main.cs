using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("SSPicTool 5.0")]
[assembly: System.Reflection.AssemblyProduct("SSPicTool")]
[assembly: System.Reflection.AssemblyCompany("SSPicTool")]
[assembly: System.Reflection.AssemblyVersion("5.0.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("5.0.0.0")]
[assembly: System.Reflection.AssemblyInformationalVersion("5.0")]

namespace PicHover
{
    static class Native
    {
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
        [DllImport("user32.dll")] public static extern bool GetCursorPos(out POINT pt);
        [DllImport("user32.dll")] public static extern int GetSystemMetrics(int nIndex);
        [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
        [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr hWnd, int nIndex);
        [DllImport("user32.dll")] public static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
        public delegate bool EnumProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr l);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
        [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(POINT p);
        [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint flags);
        [DllImport("user32.dll")] public static extern IntPtr GetParent(IntPtr h);
        [DllImport("oleacc.dll")] public static extern int AccessibleObjectFromWindow(IntPtr hwnd, int dwObjectID, ref Guid riid, [MarshalAs(UnmanagedType.IDispatch)] out object ppvObject);
        [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT rc);
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT { public int Left, Top, Right, Bottom; }
        [DllImport("user32.dll")] public static extern bool SetLayeredWindowAttributes(IntPtr hwnd, uint crKey, byte bAlpha, uint dwFlags);
        public const uint LWA_ALPHA = 0x2;

        public const int GWL_EXSTYLE = -20;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_TOPMOST = 0x00000008;
        public const int WS_EX_NOACTIVATE = 0x08000000;
        public const int WS_EX_TRANSPARENT = 0x00000020;
        public const int WS_EX_LAYERED = 0x00080000;
        public static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        public const uint SWP_NOACTIVATE = 0x0010;
        public const uint SWP_SHOWWINDOW = 0x0040;
        public const uint SWP_NOSIZE = 0x0001;
        public const int SM_CXSCREEN = 0;
        public const int SM_CYSCREEN = 1;

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT { public int X; public int Y; }
    }

    static class Settings
    {
        public const int DefaultMaxWidth = 200;   // 默认最大显示宽度（像素）
        public const int MinMaxWidth = 20;
        public const int MaxMaxWidth = 10000;

        static string AppDataFile()
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "图片查找工具", "settings.txt");
        }
        static string ExeFile()
        {
            return Path.Combine(ExeDir(), "图片查找工具_settings.txt");
        }
        public static string ExeDir()
        {
            return Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location);
        }

        // 读取所有设置行（AppData 优先，其次程序目录旁的备用文件）
        static List<string> ReadLines()
        {
            var all = new List<string>();
            foreach (var f in new[] { AppDataFile(), ExeFile() })
            {
                try
                {
                    if (!File.Exists(f)) continue;
                    all.AddRange(File.ReadAllLines(f, Encoding.UTF8));
                    if (all.Count > 0) break;
                }
                catch { }
            }
            return all;
        }

        static string ReadPicDirRaw()
        {
            foreach (var line in ReadLines())
            {
                string t = line.Trim();
                if (t.StartsWith("MaxWidth=", StringComparison.OrdinalIgnoreCase)) continue;
                if (t.StartsWith("PicDir=")) t = t.Substring(7).Trim();
                else if (t.IndexOf('=') >= 0) continue;   // 其他未知设置行
                if (t.Length > 0 && Directory.Exists(t)) return t;
            }
            return null;
        }

        public static string LoadPicDir()
        {
            string d = ReadPicDirRaw();
            return d ?? Path.Combine(ExeDir(), "pic");
        }

        // 最大显示宽度：没有或无效时用默认 200
        public static int LoadMaxWidth()
        {
            foreach (var line in ReadLines())
            {
                string t = line.Trim();
                if (!t.StartsWith("MaxWidth=", StringComparison.OrdinalIgnoreCase)) continue;
                int v;
                if (int.TryParse(t.Substring(9).Trim(), out v) && v >= MinMaxWidth && v <= MaxMaxWidth) return v;
            }
            return DefaultMaxWidth;
        }

        // 同时保存图库目录、最大显示宽度和语言，互不覆盖
        static void Save(string picDir, int maxWidth, AppLanguage lang)
        {
            string text = "";
            if (!string.IsNullOrEmpty(picDir)) text += "PicDir=" + picDir.Trim() + "\r\n";
            text += "MaxWidth=" + maxWidth.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\r\n";
            text += "Language=" + (lang == AppLanguage.English ? "en" : "zh") + "\r\n";
            try
            {
                string f = AppDataFile();
                Directory.CreateDirectory(Path.GetDirectoryName(f));
                File.WriteAllText(f, text, new UTF8Encoding(true));
                return;
            }
            catch { }
            try { File.WriteAllText(ExeFile(), text, new UTF8Encoding(true)); } catch { }
        }

        public static void SavePicDir(string dir)
        {
            if (string.IsNullOrEmpty(dir)) return;
            Save(dir, LoadMaxWidth(), Lang.Current);
        }

        public static void SaveMaxWidth(int w)
        {
            string dir = ReadPicDirRaw();
            if (dir == null)
            {
                // 原来没有保存过目录：把当前实际使用的默认图库也一并记下
                string def = Path.Combine(ExeDir(), "pic");
                if (Directory.Exists(def)) dir = def;
            }
            Save(dir, w, Lang.Current);
        }

        public static AppLanguage LoadLanguage()
        {
            foreach (var line in ReadLines())
            {
                string t = line.Trim();
                if (!t.StartsWith("Language=", StringComparison.OrdinalIgnoreCase)) continue;
                string v = t.Substring(9).Trim();
                if (string.Equals(v, "en", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(v, "english", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(v, "eng", StringComparison.OrdinalIgnoreCase))
                    return AppLanguage.English;
                return AppLanguage.Chinese;
            }
            return AppLanguage.Chinese;
        }

        public static void SaveLanguage(AppLanguage lang)
        {
            Save(ReadPicDirRaw(), LoadMaxWidth(), lang);
        }
    }

    class PicIndex
    {
        Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        string dir;
        DateTime lastScan = DateTime.MinValue;

        public string Dir { get { return dir; } }

        public void SetDir(string d)
        {
            dir = d;
            Rescan(true);
        }

        public void Rescan(bool force)
        {
            if (!force && (DateTime.Now - lastScan).TotalSeconds < 5) return;
            lastScan = DateTime.Now;
            map.Clear();
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) return;
            try
            {
                foreach (var f in Directory.EnumerateFiles(dir))
                {
                    string ext = Path.GetExtension(f);
                    if (ext == null) continue;
                    ext = ext.ToLowerInvariant();
                    if (ext != ".jpg" && ext != ".jpeg" && ext != ".png" && ext != ".bmp" && ext != ".gif" && ext != ".webp") continue;
                    string code = Path.GetFileNameWithoutExtension(f).Trim();
                    if (code.Length == 0) continue;
                    if (!map.ContainsKey(code)) map[code] = f;
                }
            }
            catch { }
        }

        public string Find(string code)
        {
            if (string.IsNullOrEmpty(code)) return null;
            Rescan(false);
            string t = code.Replace('\u3000', ' ').Replace('\u00A0', ' ').Trim();
            if (t.Length == 0) return null;
            string path;
            if (map.TryGetValue(t, out path)) return path;
            return null;
        }
    }

    class PopupForm : Form
    {
        Image img;
        int drawW, drawH;        // 实际绘制尺寸（原图放不进屏幕时小于原图）
        const int Border = 1;   // 四周 1 像素边框
        public int MaxWidth = Settings.DefaultMaxWidth;   // 图片最大显示宽度（像素）

        public PopupForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.White;
            AutoScaleMode = AutoScaleMode.None;   // 不做任何缩放
            DoubleBuffered = true;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            Size = new Size(200, 200);
        }

        protected override bool ShowWithoutActivation { get { return true; } }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= Native.WS_EX_TOOLWINDOW | Native.WS_EX_NOACTIVATE | Native.WS_EX_TOPMOST | Native.WS_EX_LAYERED;
                return cp;
            }
        }

        // 按原图像素 1:1 绘制，不放大、不缩小，也不受图片 DPI 信息影响
        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(Color.White);
            if (img != null)
            {
                int dw = drawW > 0 ? drawW : img.Width, dh = drawH > 0 ? drawH : img.Height;
                if (dw == img.Width && dh == img.Height)
                {
                    // 原图大小：1:1 绘制，不放大、不缩小，也不受图片 DPI 信息影响
                    g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.NearestNeighbor;
                    g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.Half;
                }
                else
                {
                    // 只有原图放不进屏幕时才缩小，缩小用平滑缩放
                    g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                }
                using (var ia = new ImageAttributes())
                {
                    ia.SetWrapMode(System.Drawing.Drawing2D.WrapMode.TileFlipXY);
                    g.DrawImage(img, new Rectangle(Border, Border, dw, dh), 0, 0, img.Width, img.Height, GraphicsUnit.Pixel, ia);
                }
            }
            using (var pen = new Pen(Color.FromArgb(120, 120, 120)))
                g.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
        }

        /// <summary>
        /// 显示图片：按原图大小，左边缘放在鼠标右侧，并且在所悬停单元格右边缘的右侧（cellRight 为屏幕像素，未知时传 int.MinValue）。
        /// </summary>
        public void ShowImage(Image image, int mouseX, int mouseY, int cellLeft, int cellRight, int cellBottom)
        {
            if (image == null) { HideQuiet(); return; }
            int dw = Math.Max(1, image.Width), dh = Math.Max(1, image.Height);
            Screen scr = Screen.FromPoint(new Point(mouseX, mouseY));
            Rectangle wa = scr.WorkingArea;
            // 显示宽度最多为用户设置的最大宽度（默认 200 像素，按比例缩放，不放大小图）；
            // 若按此宽度缩放后高度仍超过工作区高度，再按比例缩小到高度放得下。
            int maxW = Math.Max(1, MaxWidth);
            int maxH = Math.Max(1, wa.Height - Border * 2);
            double sc = 1.0;
            if (dw > maxW) sc = (double)maxW / dw;
            if (dh * sc > maxH) sc = (double)maxH / dh;
            if (sc < 1.0)
            {
                dw = Math.Max(1, Math.Min(maxW, (int)Math.Round(dw * sc)));
                dh = Math.Max(1, Math.Min(maxH, (int)Math.Round(dh * sc)));
            }
            Size want = new Size(dw + Border * 2, dh + Border * 2);
            bool changed = !object.ReferenceEquals(img, image) || dw != drawW || dh != drawH;
            img = image;
            drawW = dw;
            drawH = dh;
            if (Size != want) { Size = want; changed = true; }

            int anchorRight = mouseX + 24;
            if (cellRight != int.MinValue && cellRight + 12 > anchorRight) anchorRight = cellRight + 12;
            int x = anchorRight;
            int y = mouseY + 16;
            if (x + Width > wa.Right - 4)
            {
                // 右边放不下：放到单元格左侧（不遮住单元格）
                int leftEdge = (cellLeft != int.MinValue) ? cellLeft : mouseX;
                int xl = Math.Min(leftEdge - 12, mouseX - 24) - Width;
                if (xl >= wa.Left + 4) x = xl;
                else
                {
                    // 两侧都放不下：放到单元格下方
                    x = Math.Max(wa.Left + 4, Math.Min(mouseX + 24, wa.Right - Width - 4));
                    y = (cellBottom != int.MinValue ? cellBottom + 8 : mouseY + 24);
                }
            }
            if (x < wa.Left) x = wa.Left;
            if (y + Height > wa.Bottom - 4) y = wa.Bottom - Height - 4;
            if (y < wa.Top + 4) y = wa.Top + 4;
            // 弹出窗口接近工作区高度时，保证整体仍在工作区内（不压到任务栏）
            if (y + Height > wa.Bottom) y = wa.Bottom - Height;
            if (y < wa.Top) y = wa.Top;
            Location = new Point(x, y);
            if (!Visible)
            {
                Native.SetWindowPos(Handle, Native.HWND_TOPMOST, x, y, Width, Height, Native.SWP_NOACTIVATE | Native.SWP_SHOWWINDOW);
                Visible = true;
                Invalidate();
            }
            else
            {
                Native.SetWindowPos(Handle, Native.HWND_TOPMOST, x, y, Width, Height, Native.SWP_NOACTIVATE);
                if (changed) Invalidate();
            }
        }

        public void HideQuiet()
        {
            if (Visible) Visible = false;
            img = null;
        }

        public void MakeClickThrough()
        {
            try
            {
                int ex = Native.GetWindowLong(Handle, Native.GWL_EXSTYLE);
                Native.SetWindowLong(Handle, Native.GWL_EXSTYLE, ex | Native.WS_EX_TRANSPARENT | Native.WS_EX_LAYERED | Native.WS_EX_NOACTIVATE | Native.WS_EX_TOOLWINDOW);
                Native.SetLayeredWindowAttributes(Handle, 0, 255, Native.LWA_ALPHA);
            }
            catch { }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try { Native.SetLayeredWindowAttributes(Handle, 0, 255, Native.LWA_ALPHA); } catch { }
        }
    }

    class TrayApp : ApplicationContext
    {
        NotifyIcon tray;
        PopupForm popup;
        System.Windows.Forms.Timer timer;
        PicIndex pics = new PicIndex();
        bool paused;
        string lastCode;
        Image lastImage;
        string lastImagePath;
        object sheetApp;
        string sheetProgId;
        DateTime lastAppTry = DateTime.MinValue;
        Mutex single;

        static void Dlog(string m)
        {
            try
            {
                string f = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "图片查找工具", "hover_debug.txt");
                Directory.CreateDirectory(Path.GetDirectoryName(f));
                File.AppendAllText(f, DateTime.Now.ToString("HH:mm:ss.fff") + " " + m + Environment.NewLine, Encoding.UTF8);
            }
            catch { }
        }

        public TrayApp()
        {
            bool created;
            single = new Mutex(true, "Local\\SSPicTool_SingleInstance", out created);
            if (!created)
            {
                // 已经在运行：提示“程序已经运行”，然后退出，不弹出“插入图片到表格”窗口
                Application.EnableVisualStyles();
                using (var d = new AlreadyRunningDialog()) d.ShowDialog();
                Environment.Exit(0);
                return;
            }

            Lang.Current = Settings.LoadLanguage();

            pics.SetDir(Settings.LoadPicDir());
            popup = new PopupForm();
            popup.MaxWidth = Settings.LoadMaxWidth();
            popup.MakeClickThrough();

            tray = new NotifyIcon();
            try { tray.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            catch { tray.Icon = SystemIcons.Application; }
            tray.Text = Lang.TrayTip;
            tray.Visible = true;
            tray.ContextMenuStrip = BuildMenu();
            Lang.Changed += OnLanguageChanged;

            timer = new System.Windows.Forms.Timer();
            timer.Interval = 200;
            timer.Tick += (s, e) => Tick();
            timer.Start();

            ShowBalloon(Lang.BalloonStartedTitle, Lang.BalloonStartedText);
        }

        void OnLanguageChanged()
        {
            try
            {
                tray.Text = paused ? Lang.TrayTipPaused : Lang.TrayTip;
                if (tray.ContextMenuStrip != null)
                {
                    var old = tray.ContextMenuStrip;
                    tray.ContextMenuStrip = BuildMenu();
                    old.Dispose();
                }
                if (insertForm != null && !insertForm.IsDisposed)
                    insertForm.ApplyLanguage();
            }
            catch { }
        }

        InsertForm insertForm;

        void ShowInsertForm()
        {
            try
            {
                HidePopup();
                if (insertForm == null || insertForm.IsDisposed)
                {
                    insertForm = new InsertForm();
                    insertForm.CurrentGallery = () => pics.Dir;
                    insertForm.GalleryChanged = d =>
                    {
                        if (string.IsNullOrEmpty(d) || !Directory.Exists(d)) return;
                        if (!string.Equals(d, pics.Dir, StringComparison.OrdinalIgnoreCase)) { pics.SetDir(d); ClearImageCache(); }
                    };
                }
                else insertForm.RefreshGallery();
                if (!insertForm.Visible)
                {
                    insertForm.ResetResult();
                    insertForm.Show();
                }
                if (insertForm.WindowState == FormWindowState.Minimized) insertForm.WindowState = FormWindowState.Normal;
                insertForm.Activate();
                insertForm.BringToFront();
            }
            catch (Exception ex) { MessageBox.Show(Lang.OpenWindowFailed(ex.Message), Lang.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }

        ContextMenuStrip BuildMenu()
        {
            var m = new ContextMenuStrip();
            var ins = new ToolStripMenuItem(Lang.MenuInsert);
            ins.Font = new Font(m.Font, FontStyle.Bold);
            ins.Click += (s, e) => ShowInsertForm();
            m.Items.Add(ins);
            m.Items.Add(new ToolStripSeparator());
            var pause = new ToolStripMenuItem(paused ? Lang.MenuResume : Lang.MenuPause);
            pause.Click += (s, e) => TogglePause();
            m.Items.Add(pause);
            m.Opening += (s, e) => { pause.Text = paused ? Lang.MenuResume : Lang.MenuPause; };

            var folder = new ToolStripMenuItem(Lang.MenuFolder);
            folder.Click += (s, e) => ChooseFolder();
            m.Items.Add(folder);

            var maxw = new ToolStripMenuItem(Lang.MenuMaxWidth);
            maxw.Click += (s, e) => SetMaxWidth();
            m.Items.Add(maxw);
            m.Opening += (s, e) => { maxw.Text = Lang.MenuMaxWidthCurrent(popup.MaxWidth); };

            var info = new ToolStripMenuItem(Lang.MenuGallery(ShortPath(pics.Dir)));
            info.Enabled = false;
            m.Items.Add(info);
            m.Opening += (s, e) => { info.Text = Lang.MenuGallery(ShortPath(pics.Dir)); };

            m.Items.Add(new ToolStripSeparator());
            var langMenu = new ToolStripMenuItem(Lang.MenuLanguage);
            var langZh = new ToolStripMenuItem(Lang.MenuLangZh);
            var langEn = new ToolStripMenuItem(Lang.MenuLangEn);
            langZh.Checked = Lang.Current == AppLanguage.Chinese;
            langEn.Checked = Lang.Current == AppLanguage.English;
            langZh.Click += (s, e) => Lang.Set(AppLanguage.Chinese);
            langEn.Click += (s, e) => Lang.Set(AppLanguage.English);
            langMenu.DropDownItems.Add(langZh);
            langMenu.DropDownItems.Add(langEn);
            m.Items.Add(langMenu);

            m.Items.Add(new ToolStripSeparator());
            var exit = new ToolStripMenuItem(Lang.MenuExit);
            exit.Click += (s, e) => ExitApp();
            m.Items.Add(exit);
            return m;
        }

        static string ShortPath(string p)
        {
            if (string.IsNullOrEmpty(p)) return Lang.PathUnset;
            if (p.Length <= 40) return p;
            return "…" + p.Substring(p.Length - 37);
        }

        void ShowBalloon(string title, string text)
        {
            try { tray.BalloonTipTitle = title; tray.BalloonTipText = text; tray.ShowBalloonTip(3000); } catch { }
        }

        void TogglePause()
        {
            paused = !paused;
            if (paused) { HidePopup(); tray.Text = Lang.TrayTipPaused; }
            else { tray.Text = Lang.TrayTip; }
        }

        void ChooseFolder()
        {
            using (var d = new FolderBrowserDialog { Description = Lang.FolderDialogDesc })
            {
                if (Directory.Exists(pics.Dir)) d.SelectedPath = pics.Dir;
                if (d.ShowDialog() == DialogResult.OK)
                {
                    pics.SetDir(d.SelectedPath);
                    Settings.SavePicDir(d.SelectedPath);
                    ClearImageCache();
                    if (insertForm != null && !insertForm.IsDisposed) insertForm.RefreshGallery();
                    ShowBalloon(Lang.BalloonGalleryTitle, d.SelectedPath);
                }
            }
        }

        void SetMaxWidth()
        {
            HidePopup();
            using (var d = new MaxWidthDialog(popup.MaxWidth))
            {
                if (d.ShowDialog() == DialogResult.OK)
                {
                    popup.MaxWidth = d.Value;
                    Settings.SaveMaxWidth(d.Value);
                    ClearImageCache();
                    ShowBalloon(Lang.BalloonMaxWidthTitle, Lang.BalloonMaxWidthText(d.Value));
                }
            }
        }

        void ExitApp()
        {
            timer.Stop();
            HidePopup();
            ClearImageCache();
            ReleaseSheet();
            tray.Visible = false;
            tray.Dispose();
            try { if (insertForm != null && !insertForm.IsDisposed) insertForm.Dispose(); } catch { }
            try { single.ReleaseMutex(); } catch { }
            ExitThread();
        }

        void HidePopup()
        {
            lastCode = null;
            try { popup.HideQuiet(); } catch { }
        }

        void ClearImageCache()
        {
            if (lastImage != null) { try { lastImage.Dispose(); } catch { } lastImage = null; }
            lastImagePath = null;
            lastCode = null;
        }

        void Tick()
        {
            try
            {
                if (paused) { HidePopup(); return; }
                if (!IsSheetForeground()) { HidePopup(); return; }

                Native.POINT pt;
                if (!Native.GetCursorPos(out pt)) { HidePopup(); return; }

                string text = GetCellTextAt(pt.X, pt.Y);
                if (string.IsNullOrEmpty(text))
                {
                    HidePopup();
                    return;
                }

                string path = pics.Find(text);
                if (path == null && !string.IsNullOrEmpty(altCellText))
                {
                    string p2 = pics.Find(altCellText);
                    if (p2 != null) { path = p2; text = altCellText; }
                }
                if (path == null)
                {
                    HidePopup();
                    return;
                }

                if (!string.Equals(lastCode, text, StringComparison.OrdinalIgnoreCase) || lastImage == null || !string.Equals(lastImagePath, path, StringComparison.OrdinalIgnoreCase))
                {
                    Image img = LoadImage(path);
                    if (img == null) { HidePopup(); return; }
                    if (lastImage != null && !object.ReferenceEquals(lastImage, img)) { try { lastImage.Dispose(); } catch { } }
                    lastImage = img;
                    lastImagePath = path;
                    lastCode = text;
                }
                popup.ShowImage(lastImage, pt.X, pt.Y, cellScrLeft, cellScrRight, cellScrBottom);
            }
            catch
            {
                HidePopup();
                ReleaseSheet();
            }
        }

        static Image LoadImage(string path)
        {
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var tmp = Image.FromStream(fs, false, false))
                {
                    return new Bitmap(tmp);
                }
            }
            catch { return null; }
        }

        // 前台程序类型："excel"、"wps" 或 null
        string fgKind;
        uint fgPid;
        IntPtr sheetHwnd = IntPtr.Zero;   // 鼠标下的工作表窗口（EXCEL7）

        static string ProcNameOf(IntPtr h, out uint pid)
        {
            pid = 0;
            if (h == IntPtr.Zero) return "";
            Native.GetWindowThreadProcessId(h, out pid);
            if (pid == 0) return "";
            try { using (var p = Process.GetProcessById((int)pid)) return (p.ProcessName ?? "").ToLowerInvariant(); }
            catch { return ""; }
        }

        static bool HasSheetChild(IntPtr root)
        {
            bool found = false;
            try
            {
                Native.EnumChildWindows(root, delegate(IntPtr c, IntPtr l)
                {
                    string cn = Cls(c);
                    if (cn == "EXCEL7" || cn == "XLDESK") { found = true; return false; }
                    return true;
                }, IntPtr.Zero);
            }
            catch { }
            return found;
        }

        bool IsSheetForeground()
        {
            fgKind = null;
            fgPid = 0;
            try
            {
                IntPtr fg = Native.GetForegroundWindow();
                if (fg == IntPtr.Zero) return false;
                uint pid;
                string n = ProcNameOf(fg, out pid);
                fgPid = pid;
                // Excel 进程名为 EXCEL；WPS 表格主进程常见为 et，前台窗口有时属于 wps 壳进程。
                if (n == "excel" || n.StartsWith("excel.")) { fgKind = "excel"; return true; }
                if (n == "et") { fgKind = "wps"; return true; }
                if (n == "wps" || n == "wpscloudsvr" || n == "wpsoffice")
                {
                    fgKind = "wps";
                    return EnsureSheet();
                }
                // 进程名不认识时，按窗口类名判断：Excel / WPS 表格的主窗口类名为 XLMAIN，内部有 EXCEL7 工作表窗口
                IntPtr root = Native.GetAncestor(fg, 2);
                if (root == IntPtr.Zero) root = fg;
                string rc = Cls(root);
                if (rc == "XLMAIN" || rc == "EXCEL7" || HasSheetChild(root))
                {
                    fgKind = (n.Contains("wps") || n == "et") ? "wps" : "excel";
                    return true;
                }
                return false;
            }
            catch { return false; }
        }

        static object GetActiveObject(string progId)
        {
            var mi = typeof(Marshal).GetMethod("GetActiveObject", new[] { typeof(string) });
            if (mi != null)
            {
                try { return mi.Invoke(null, new object[] { progId }); }
                catch (System.Reflection.TargetInvocationException ex)
                {
                    if (ex.InnerException != null) throw ex.InnerException;
                    throw;
                }
            }
            return null;
        }

        static string Cls(IntPtr h)
        {
            var sb = new StringBuilder(128);
            GetClassNameSafe(h, sb);
            return sb.ToString();
        }
        static void GetClassNameSafe(IntPtr h, StringBuilder sb) { try { Native.GetClassName(h, sb, sb.Capacity); } catch { } }

        // 找到窗口 h 所在的工作表窗口（类名 EXCEL7，WPS 表格与 Excel 相同）
        static IntPtr FindSheetHwnd(IntPtr h)
        {
            if (h == IntPtr.Zero) return IntPtr.Zero;
            if (Cls(h) == "EXCEL7") return h;
            // 向上找父窗口中的 EXCEL7
            IntPtr up = h;
            for (int i = 0; i < 8 && up != IntPtr.Zero; i++)
            {
                up = Native.GetParent(up);
                if (up != IntPtr.Zero && Cls(up) == "EXCEL7") return up;
            }
            IntPtr root = Native.GetAncestor(h, 2); // GA_ROOT
            if (root == IntPtr.Zero) root = h;
            IntPtr target = IntPtr.Zero;
            Native.EnumChildWindows(root, delegate(IntPtr c, IntPtr l)
            {
                if (Cls(c) == "EXCEL7" && Native.IsWindowVisible(c)) { target = c; return false; }
                return true;
            }, IntPtr.Zero);
            if (target == IntPtr.Zero)
            {
                Native.EnumChildWindows(root, delegate(IntPtr c, IntPtr l)
                {
                    if (Cls(c) == "EXCEL7") { target = c; return false; }
                    return true;
                }, IntPtr.Zero);
            }
            return target;
        }

        // 通过工作表窗口拿到它的 Window 对象（原生对象模型）
        static object NativeWindowOf(IntPtr sheet)
        {
            if (sheet == IntPtr.Zero) return null;
            try
            {
                Guid iid = new Guid("00020400-0000-0000-C000-000000000046");
                object win;
                int hr = Native.AccessibleObjectFromWindow(sheet, -16, ref iid, out win);
                if (hr != 0 || win == null) return null;
                return win;
            }
            catch { return null; }
        }

        static object AppOf(object win)
        {
            if (win == null) return null;
            try { return win.GetType().InvokeMember("Application", System.Reflection.BindingFlags.GetProperty, null, win, null); }
            catch { return null; }
        }

        static void Rel(object o)
        {
            if (o == null) return;
            try { if (Marshal.IsComObject(o)) Marshal.ReleaseComObject(o); } catch { }
        }

        static bool AppUsable(object app)
        {
            if (app == null) return false;
            try { return Convert.ToInt32(((dynamic)app).Workbooks.Count) > 0; } catch { return false; }
        }

        // 该表格程序对象所属进程的名称
        static string AppProcName(object app)
        {
            try
            {
                long h = Convert.ToInt64(((dynamic)app).Hwnd);
                uint pid;
                return ProcNameOf(new IntPtr(h), out pid);
            }
            catch { return ""; }
        }

        // 前台是 Excel 时，不能使用 WPS 的实例；前台是 WPS 时，也不能使用 Excel 的实例
        bool AppMatchesForeground(object app)
        {
            string pn = AppProcName(app);
            if (pn.Length == 0) return true;
            bool appIsExcel = pn == "excel" || pn.StartsWith("excel.");
            if (fgKind == "excel") return appIsExcel;
            if (fgKind == "wps") return !appIsExcel;
            return true;
        }

        bool EnsureSheet()
        {
            sheetHwnd = IntPtr.Zero;
            // 优先：鼠标所在的表格窗口（能区分多个实例；隐藏的残留实例不会被误用）
            Native.POINT pt;
            if (Native.GetCursorPos(out pt))
            {
                IntPtr under = Native.WindowFromPoint(pt);
                IntPtr sheet = FindSheetHwnd(under);
                object win = NativeWindowOf(sheet);
                object app = AppOf(win);
                Rel(win);
                if (app != null && AppUsable(app) && AppMatchesForeground(app))
                {
                    sheetHwnd = sheet;
                    if (sheetApp == null || !SameCom(sheetApp, app)) { ReleaseSheet(); sheetApp = app; sheetProgId = "window"; }
                    else if (!object.ReferenceEquals(sheetApp, app)) Rel(app);
                    return true;
                }
                Rel(app);
            }
            if (sheetApp != null && sheetProgId == "window")
            {
                bool ok = false;
                try { var _ = ((dynamic)sheetApp).Hwnd; ok = AppMatchesForeground(sheetApp); } catch { }
                if (ok) return true;
                ReleaseSheet();
            }
            if (sheetApp != null)
            {
                bool ok = false;
                try { var _ = ((dynamic)sheetApp).Hwnd; ok = AppUsable(sheetApp) && AppMatchesForeground(sheetApp); } catch { }
                if (ok) return true;
                ReleaseSheet();
            }
            if ((DateTime.Now - lastAppTry).TotalSeconds < 2) return sheetApp != null;
            lastAppTry = DateTime.Now;
            // 前台是 Excel 时只找 Excel；前台是 WPS 时先找 WPS
            string[] progs = fgKind == "excel"
                ? new[] { "Excel.Application" }
                : fgKind == "wps"
                    ? new[] { "KET.Application", "Ket.Application" }
                    : new[] { "KET.Application", "Ket.Application", "Excel.Application" };
            foreach (var prog in progs)
            {
                try
                {
                    object obj = GetActiveObject(prog);
                    if (obj != null && AppUsable(obj) && AppMatchesForeground(obj))
                    {
                        sheetApp = obj;
                        sheetProgId = prog;
                        return true;
                    }
                    Rel(obj);
                }
                catch { }
            }
            return false;
        }

        static bool SameCom(object a, object b)
        {
            IntPtr pa = IntPtr.Zero, pb = IntPtr.Zero;
            try
            {
                pa = Marshal.GetIUnknownForObject(a);
                pb = Marshal.GetIUnknownForObject(b);
                return pa == pb;
            }
            catch { return false; }
            finally
            {
                if (pa != IntPtr.Zero) Marshal.Release(pa);
                if (pb != IntPtr.Zero) Marshal.Release(pb);
            }
        }

        void ReleaseSheet()
        {
            if (sheetApp != null)
            {
                Rel(sheetApp);
                sheetApp = null;
                sheetProgId = null;
            }
            sheetHwnd = IntPtr.Zero;
        }

        int cellScrLeft = int.MinValue, cellScrRight = int.MinValue, cellScrBottom = int.MinValue;
        string altCellText;

        static double D(object o) { return Convert.ToDouble(o, System.Globalization.CultureInfo.InvariantCulture); }

        static bool IsBusyError(Exception ex)
        {
            for (Exception e = ex; e != null; e = e.InnerException)
            {
                var ce = e as COMException;
                if (ce != null)
                {
                    uint hr = unchecked((uint)ce.ErrorCode);
                    // RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER, VBA_E_IGNORE (Excel 忙), RPC_E_CANTCALLOUT_ININPUTSYNCCALL
                    if (hr == 0x80010001 || hr == 0x8001010A || hr == 0x800AC472 || hr == 0x8001010D) return true;
                }
            }
            return false;
        }

        // Excel 忙时会拒绝 COM 调用；稍等后重试，而不是直接当作没有单元格
        string GetCellTextAt(int x, int y)
        {
            for (int attempt = 0; ; attempt++)
            {
                bool busy;
                string r = GetCellTextOnce(x, y, out busy);
                if (!busy || attempt >= 4) return r;
                Thread.Sleep(40);
            }
        }

        static string CellString(object v)
        {
            if (v == null || v is DBNull) return "";
            if (v is double)
            {
                double d = (double)v;
                if (d == Math.Floor(d) && Math.Abs(d) < 1e15) return d.ToString("0", System.Globalization.CultureInfo.InvariantCulture);
                return d.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            if (v is decimal) return ((decimal)v).ToString(System.Globalization.CultureInfo.InvariantCulture);
            return Convert.ToString(v, System.Globalization.CultureInfo.CurrentCulture);
        }

        static bool AllHashes(string t)
        {
            if (string.IsNullOrEmpty(t)) return false;
            foreach (char c in t) if (c != '#') return false;
            return true;
        }

        string GetCellTextOnce(int x, int y, out bool busy)
        {
            busy = false;
            altCellText = null;
            cellScrLeft = cellScrRight = cellScrBottom = int.MinValue;
            if (!EnsureSheet()) return null;
            object nativeWin = null;
            dynamic rng = null;
            try
            {
                // 优先使用鼠标下那个工作表窗口自身的 Window 对象；拿不到时再用 Application.ActiveWindow
                dynamic win = null;
                if (sheetHwnd != IntPtr.Zero)
                {
                    nativeWin = NativeWindowOf(sheetHwnd);
                    if (nativeWin != null)
                    {
                        try { var probe = ((dynamic)nativeWin).Hwnd; win = nativeWin; } catch { win = null; }
                    }
                }
                if (win == null)
                {
                    try { win = ((dynamic)sheetApp).ActiveWindow; } catch (Exception ex) { busy = IsBusyError(ex); return null; }
                }
                if (win == null) return null;

                object hit = null;
                try { hit = win.RangeFromPoint(x, y); }
                catch (Exception ex) { busy = IsBusyError(ex); return null; }
                if (hit == null) return null;

                // Excel 的 RangeFromPoint 在鼠标位于图片、图形、批注、图表上时返回 Shape 而不是单元格，此时取图形左上角所在的单元格
                rng = hit;
                bool isRange = false;
                try { var a = rng.Address(false, false); isRange = true; } catch (Exception ex) { if (IsBusyError(ex)) { busy = true; Rel(hit); return null; } }
                if (!isRange)
                {
                    object cell = null;
                    try { cell = ((dynamic)hit).TopLeftCell; } catch { }
                    if (cell == null) { try { cell = ((dynamic)hit).Parent.TopLeftCell; } catch { } }  // 批注 Comment
                    Rel(hit);
                    if (cell == null) return null;
                    rng = cell;
                }

                try
                {
                    // 单元格在屏幕上的左右边缘（磅 -> 屏幕像素）
                    dynamic area = rng;
                    try { area = rng.MergeArea; } catch { }
                    double l = D(area.Left), t = D(area.Top), cw = D(area.Width), ch = D(area.Height);
                    cellScrLeft = Convert.ToInt32(win.PointsToScreenPixelsX((int)Math.Round(l)));
                    cellScrRight = Convert.ToInt32(win.PointsToScreenPixelsX((int)Math.Round(l + cw)));
                    cellScrBottom = Convert.ToInt32(win.PointsToScreenPixelsY((int)Math.Round(t + ch)));
                }
                catch { cellScrLeft = cellScrRight = cellScrBottom = int.MinValue; }

                // 合并单元格时取左上角内容
                dynamic src = rng;
                try
                {
                    dynamic ma = rng.MergeArea;
                    if (ma != null) src = ma.Cells[1, 1];
                }
                catch { src = rng; }

                string text = null;
                try { text = CellString(src.Text); }
                catch (Exception ex) { if (IsBusyError(ex)) { busy = true; return null; } }
                string val = null;
                try { val = CellString(src.Value2); }
                catch (Exception ex) { if (IsBusyError(ex)) { busy = true; return null; } }

                // Excel 列宽不够时 .Text 显示为 ####；此时改用单元格的实际值
                if (string.IsNullOrEmpty(text) || AllHashes(text)) text = val;
                if (!string.IsNullOrEmpty(val) && !string.Equals(val, text, StringComparison.Ordinal)) altCellText = val;
                if (string.IsNullOrEmpty(text)) text = val;
                return text;
            }
            catch (Exception ex)
            {
                busy = IsBusyError(ex);
                return null;
            }
            finally
            {
                Rel(rng);
                Rel(nativeWin);
            }
        }
    }


    // Excel 忙（编辑单元格、弹出对话框、正在计算等）时会拒绝外部 COM 调用，这里让 COM 自动稍后重试
    class ComRetry : IOleMessageFilter
    {
        [DllImport("ole32.dll")]
        static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);

        public static void Register()
        {
            IOleMessageFilter old;
            CoRegisterMessageFilter(new ComRetry(), out old);
        }

        int IOleMessageFilter.HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo) { return 0; }

        int IOleMessageFilter.RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType)
        {
            // 2 = SERVERCALL_RETRYLATER；最多重试约 1 秒
            if (dwRejectType == 2 && dwTickCount < 1000) return 80;
            return -1;
        }

        int IOleMessageFilter.MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType) { return 2; }
    }

    [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IOleMessageFilter
    {
        [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
        [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
        [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
    }

    // 设置“图片最大显示宽度”的小对话框
    class MaxWidthDialog : Form
    {
        TextBox box;
        public int Value;

        public MaxWidthDialog(int current)
        {
            Value = current;
            Text = Lang.MaxWidthTitle;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.None;   // 自己按实际字体和 DPI 排版
            Font = new Font("Microsoft YaHei UI", 9f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            // 按当前屏幕 DPI 缩放边距（程序是 DPI 感知的，字体磅值会随 DPI 变大，固定像素布局会重叠）
            float dpi = 96f;
            try { using (var g = CreateGraphics()) dpi = g.DpiX; } catch { }
            float k = dpi / 96f;
            Func<int, int> S = v => (int)Math.Round(v * k);
            int m = S(18), gap = S(10);

            var lbl = new Label { Text = Lang.MaxWidthLabel, AutoSize = true };
            box = new TextBox { Text = current.ToString(), MaxLength = 6 };
            var hint = new Label
            {
                Text = Lang.MaxWidthHint,
                AutoSize = true,
                ForeColor = Color.DimGray
            };
            var ok = new Button { Text = Lang.BtnOk, DialogResult = DialogResult.None };
            var cancel = new Button { Text = Lang.BtnCancel, DialogResult = DialogResult.Cancel };
            ok.Click += OnOk;
            Controls.Add(lbl);
            Controls.Add(box);
            Controls.Add(hint);
            Controls.Add(ok);
            Controls.Add(cancel);

            // 用实际字体测量各控件
            Size ls = lbl.PreferredSize;
            Size hs = hint.PreferredSize;
            int boxW = Math.Max(S(110), box.PreferredSize.Width + S(40));
            int boxH = box.PreferredSize.Height;
            Size okp = ok.PreferredSize, cnp = cancel.PreferredSize;
            int btnW = Math.Max(S(88), Math.Max(okp.Width, cnp.Width) + S(16));
            int btnH = Math.Max(S(28), Math.Max(okp.Height, cnp.Height) + S(4));

            int rowH = Math.Max(ls.Height, boxH);
            int contentW = Math.Max(ls.Width + gap + boxW, hs.Width);
            contentW = Math.Max(contentW, btnW * 2 + S(8));
            int clientW = m + contentW + m;

            lbl.Location = new Point(m, m + (rowH - ls.Height) / 2);
            box.SetBounds(m + ls.Width + gap, m + (rowH - boxH) / 2, boxW, boxH);
            int hintY = m + rowH + S(12);
            hint.Location = new Point(m, hintY);
            int btnY = hintY + hs.Height + S(14);
            cancel.SetBounds(clientW - m - btnW, btnY, btnW, btnH);
            ok.SetBounds(cancel.Left - S(8) - btnW, btnY, btnW, btnH);
            ClientSize = new Size(clientW, btnY + btnH + S(12));

            AcceptButton = ok;
            CancelButton = cancel;
            Shown += (s, e) => { box.SelectAll(); box.Focus(); };
        }

        void OnOk(object sender, EventArgs e)
        {
            int v;
            string t = (box.Text ?? "").Trim();
            if (!int.TryParse(t, out v) || v < Settings.MinMaxWidth || v > Settings.MaxMaxWidth)
            {
                MessageBox.Show(this, Lang.MaxWidthInvalid, Lang.MaxWidthMsgTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                box.SelectAll();
                box.Focus();
                return;
            }
            Value = v;
            DialogResult = DialogResult.OK;
            Close();
        }
    }

    // 第二次启动时显示的提示框：按 DPI 和文字大小排版，置顶显示在最前面
    class AlreadyRunningDialog : Form
    {
        public AlreadyRunningDialog()
        {
            // 始终中英双语，与当前界面语言无关
            Text = Lang.AlreadyRunningTitle;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = true;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.None;
            Font = new Font("Microsoft YaHei UI", 10f);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            float dpi = 96f;
            try { using (var g = CreateGraphics()) dpi = g.DpiX; } catch { }
            float k = dpi / 96f;
            Func<int, int> S = v => (int)Math.Round(v * k);
            int m = S(22);

            var icon = new PictureBox { Size = new Size(S(32), S(32)), SizeMode = PictureBoxSizeMode.Zoom };
            try { icon.Image = SystemIcons.Information.ToBitmap(); } catch { }
            var lbl = new Label { Text = Lang.AlreadyRunningBody, AutoSize = true };
            var ok = new Button { Text = "确定 / OK", DialogResult = DialogResult.OK };
            Controls.Add(icon);
            Controls.Add(lbl);
            Controls.Add(ok);

            Size ls = lbl.PreferredSize;
            int rowH = Math.Max(ls.Height, S(32));
            int btnW = Math.Max(S(100), ok.PreferredSize.Width + S(16));
            int btnH = Math.Max(S(30), ok.PreferredSize.Height + S(6));
            int contentW = Math.Max(S(32) + S(12) + ls.Width, btnW);
            int clientW = m + contentW + m;
            icon.Location = new Point(m, m + (rowH - S(32)) / 2);
            lbl.Location = new Point(m + S(32) + S(12), m + (rowH - ls.Height) / 2);
            int btnY = m + rowH + S(18);
            ok.SetBounds(clientW - m - btnW, btnY, btnW, btnH);
            ClientSize = new Size(clientW, btnY + btnH + S(16));
            AcceptButton = ok;
            CancelButton = ok;
            Shown += (s, e) => { Activate(); BringToFront(); ok.Focus(); };
        }
    }

    static class Program
    {
        static int CliInsert(string[] args)
        {
            var log = new System.Text.StringBuilder();
            string file = System.IO.Path.GetFullPath(args[1]);
            try
            {
                var o = new PicLookup.Options { File = file, PicDir = Settings.LoadPicDir() };
                string sheetName = null, col = null; int header = 0;
                for (int i = 2; i < args.Length - 1; i++)
                {
                    if (args[i] == "/工作表") sheetName = args[++i];
                    else if (args[i] == "/列") col = args[++i];
                    else if (args[i] == "/标题行") header = int.Parse(args[++i]);
                    else if (args[i] == "/图片文件夹") o.PicDir = args[++i];
                }
                var wb = new PicLookup.Workbook(file);
                PicLookup.SheetInfo sh = wb.Sheets[0];
                if (sheetName != null) foreach (var x in wb.Sheets) if (x.Name == sheetName) sh = x;
                o.SheetPart = sh.Part; o.SheetName = sh.Name;
                var pics = new PicLookup.PicIndex(o.PicDir);
                var det = PicLookup.Detect.Run(new PicLookup.SheetData(wb.P, sh.Part), pics);
                o.HeaderRow = header > 0 ? header : det.HeaderRow;
                o.CodeCol = col != null ? (System.Text.RegularExpressions.Regex.IsMatch(col, "^[A-Za-z]+$") ? PicLookup.U.ColToNum(col) : int.Parse(col)) : det.CodeCol;
                log.AppendLine("工作表=" + sh.Name + " 标题行=" + o.HeaderRow + " 货号列=" + PicLookup.U.NumToCol(o.CodeCol));
                log.Append(PicLookup.Engine.MakeImages(o).Summary());
                File.WriteAllText(Path.Combine(Path.GetDirectoryName(file), "图片查找工具_结果.txt"), log.ToString(), new UTF8Encoding(true));
                return 0;
            }
            catch (Exception ex)
            {
                try { File.WriteAllText(Path.Combine(Path.GetDirectoryName(file), "图片查找工具_结果.txt"), log + ex.ToString(), new UTF8Encoding(true)); } catch { }
                return 1;
            }
        }

        [STAThread]
        static void Main(string[] args)
        {
            // 测试用命令行：/图片 表格.xlsx [/图片文件夹 路径] [/工作表 名称] [/列 A] [/标题行 n]，结果写入表格旁的 图片查找工具_结果.txt
            if (args.Length >= 2 && args[0] == "/图片")
            {
                Environment.Exit(CliInsert(args));
                return;
            }
            // 让本程序使用真实屏幕像素，与鼠标坐标、WPS 的屏幕坐标一致（高分屏缩放下也不会错位）
            try { Native.SetProcessDPIAware(); } catch { }
            try { ComRetry.Register(); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new TrayApp());
        }
    }
}
