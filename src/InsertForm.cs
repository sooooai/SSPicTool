using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using PicLookup;

namespace PicHover
{
    // “插入图片到表格”主窗口：只做方式一（在货号列后面插入一列“图片”并放入图片），生成新文件，不改原表格
    class InsertForm : Form
    {
        TextBox txtFile = new TextBox();
        ComboBox cmbSheet = new ComboBox(), cmbCol = new ComboBox();
        NumericUpDown numHeader = new NumericUpDown();
        Button btnFile, btnRun, btnOpen;
        StatusLabel lblStatus = new StatusLabel();
        Label lblHint = new Label();
        Workbook wb;
        PicLookup.PicIndex pics;
        bool loading;
        string lastOutput;
        string gallery = "";
        public Action<string> GalleryChanged;   // 通知悬浮预览使用新的图库目录
        public Func<string> CurrentGallery;     // 读取悬浮预览当前图库目录
        Label lblFile, lblSheet, lblCol, lblHeader;
        float dpiScale = 1f;

        static readonly Color Accent = Color.FromArgb(31, 111, 235);
        static readonly Color AccentDown = Color.FromArgb(22, 88, 196);

        public InsertForm()
        {
            Text = Lang.InsertTitle;
            Font = new Font("Microsoft YaHei UI", 9.5f);
            AutoScaleMode = AutoScaleMode.None;   // 程序是 DPI 感知的，自己按 DPI 和文字大小排版
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            float dpi = 96f;
            try { using (var g = CreateGraphics()) dpi = g.DpiX; } catch { }
            float k = dpi / 96f;
            dpiScale = k;
            Func<int, int> S = v => (int)Math.Round(v * k);

            var lay = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, Padding = new Padding(S(16), S(10), S(16), S(12)), BackColor = Color.White };
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            Controls.Add(lay);
            layPanel = lay;

            int row = 0;
            Func<string, Label> mkLabel = t => new Label { Text = t, AutoSize = true, Anchor = AnchorStyles.Right, TextAlign = ContentAlignment.MiddleRight, Margin = new Padding(0, S(3), S(8), S(3)), ForeColor = Color.FromArgb(55, 65, 81) };
            Action<Button> styleBtn = b =>
            {
                b.AutoSize = true;
                b.AutoSizeMode = AutoSizeMode.GrowAndShrink;
                b.Padding = new Padding(S(10), S(2), S(10), S(2));
                b.Margin = new Padding(S(6), S(2), 0, S(2));
                b.ForeColor = Color.FromArgb(31, 41, 55);
                b.Cursor = Cursors.Hand;
                b.FlatStyle = FlatStyle.Flat;
                b.FlatAppearance.BorderColor = Color.FromArgb(200, 208, 218);
                b.BackColor = Color.FromArgb(248, 249, 251);
                b.UseVisualStyleBackColor = false;
                b.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            };

            btnFile = new Button { Text = Lang.BtnChooseFile };
            styleBtn(btnFile);
            btnFile.Click += (s, e) => ChooseFile();

            Action<string, Control, Control, Action<Label>> addRow = (label, mid, right, keep) =>
            {
                lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                var lb = mkLabel(label);
                if (keep != null) keep(lb);
                lay.Controls.Add(lb, 0, row);
                mid.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                mid.Margin = new Padding(0, S(3), 0, S(3));
                lay.Controls.Add(mid, 1, row);
                if (right != null) lay.Controls.Add(right, 2, row); else lay.SetColumnSpan(mid, 2);
                row++;
            };

            txtFile.ReadOnly = true; txtFile.BackColor = Color.White; txtFile.TextChanged += (s, e) => ShowPathStart();
            addRow(Lang.LabelFile, txtFile, btnFile, lb => lblFile = lb);

            cmbSheet.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbSheet.SelectedIndexChanged += (s, e) => { if (!loading) DetectCurrent(); };
            addRow(Lang.LabelSheet, cmbSheet, null, lb => lblSheet = lb);

            cmbCol.DropDownStyle = ComboBoxStyle.DropDownList;
            addRow(Lang.LabelCodeCol, cmbCol, null, lb => lblCol = lb);

            numHeader.Minimum = 1; numHeader.Maximum = 10000; numHeader.Value = 1;
            numHeader.ValueChanged += (s, e) => HeaderChanged();
            var hp = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Margin = new Padding(0, S(1), 0, S(1)) };
            numHeader.Width = S(80);
            numHeader.Margin = new Padding(0, S(3), S(10), S(3));
            lblHint.AutoSize = true; lblHint.Margin = new Padding(0, S(7), 0, 0); lblHint.ForeColor = Color.Gray;
            hp.Controls.Add(numHeader);
            hp.Controls.Add(lblHint);
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lblHeader = mkLabel(Lang.LabelHeaderRow);
            lay.Controls.Add(lblHeader, 0, row);
            lay.Controls.Add(hp, 1, row); lay.SetColumnSpan(hp, 2);
            row++;

            // 主按钮
            btnRun = new Button { Text = Lang.BtnRun, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
            btnRun.Padding = new Padding(S(18), S(5), S(18), S(5));
            btnRun.FlatStyle = FlatStyle.Flat;
            btnRun.FlatAppearance.BorderSize = 0;
            btnRun.BackColor = Accent;
            btnRun.ForeColor = Color.White;
            btnRun.Font = new Font("Microsoft YaHei UI", 10.5f, FontStyle.Bold);
            btnRun.UseVisualStyleBackColor = false;
            btnRun.Cursor = Cursors.Hand;
            btnRun.FlatAppearance.MouseOverBackColor = Color.FromArgb(45, 125, 245);
            btnRun.FlatAppearance.MouseDownBackColor = AccentDown;
            btnRun.Margin = new Padding(0, S(10), S(12), S(6));
            btnRun.Click += (s, e) => RunInsert();

            btnOpen = new Button { Text = Lang.BtnOpenFolder, Visible = false };
            styleBtn(btnOpen);
            btnOpen.Margin = new Padding(0, S(10), 0, S(6));
            btnOpen.Click += (s, e) => { try { if (lastOutput != null) System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + lastOutput + "\""); } catch { } };

            // 按钮行：主按钮在整行水平居中，完成后出现的“打开文件夹”按钮放在它右侧（不影响主按钮居中）
            var bp = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 3, RowCount = 1, Margin = new Padding(0, S(2), 0, S(0)) };
            bp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            bp.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            bp.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            btnRun.Anchor = AnchorStyles.None;
            btnRun.Margin = new Padding(0, S(3), 0, S(3));
            bp.Controls.Add(btnRun, 1, 0);
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.Controls.Add(bp, 0, row); lay.SetColumnSpan(bp, 3);
            row++;

            // “打开新文件所在文件夹”单独一行，居中，只在插入成功后显示
            var op = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 3, RowCount = 1, Margin = new Padding(0) };
            op.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            op.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            op.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            op.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            btnOpen.AutoSize = true;
            btnOpen.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            btnOpen.Anchor = AnchorStyles.None;
            btnOpen.Margin = new Padding(0, S(2), 0, S(2));
            op.Controls.Add(btnOpen, 1, 0);
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.Controls.Add(op, 0, row); lay.SetColumnSpan(op, 3);
            row++;

            // 状态：按钮下方，平时不显示，处理后显示结果；占满整行宽度，太长时自动换行
            lblStatus.Dock = DockStyle.Top;
            lblStatus.Margin = new Padding(0, S(4), 0, 0);
            lblStatus.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            lblStatus.Visible = false;
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.Controls.Add(lblStatus, 0, row); lay.SetColumnSpan(lblStatus, 3);
            row++;

            RefreshGallery();

            AllowDrop = true;
            DragEnter += (s, e) => { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy; };
            DragDrop += (s, e) => { var fs = e.Data.GetData(DataFormats.FileDrop) as string[]; if (fs != null && fs.Length > 0) LoadFile(fs[0]); };

            // 窗口大小：按内容宽度和屏幕大小（英文标签更长，预留宽度）
            // 窗口高度按内容自动确定，不会在下方留下大片空白
            int w = S(Lang.IsEnglish ? 560 : 480);
            var wa = Screen.PrimaryScreen.WorkingArea;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            lay.Dock = DockStyle.Top;
            lay.AutoSize = true;
            lay.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Width = Math.Min(w, wa.Width - S(40));
            MinimumSize = new Size(Math.Min(S(460), wa.Width - S(40)), 0);
            // 按内容高度收紧窗口
            ClientSize = new Size(Math.Min(w, wa.Width - S(40)), lay.PreferredSize.Height);
            Shown += (s, e) => FitWindow();
            lay.SizeChanged += (s, e) =>
            {
                int mw = lay.ClientSize.Width - lay.Padding.Horizontal;
                if (mw > S(100) && lblStatus.MaximumSize.Width != mw) lblStatus.MaximumSize = new Size(mw, 0);
                FitWindow();
            };

            // 关闭窗口只是隐藏，悬浮预览继续在托盘运行
            FormClosing += (s, e) =>
            {
                if (e.CloseReason == CloseReason.UserClosing)
                {
                    e.Cancel = true;
                    ResetResult();
                    Hide();
                }
            };
        }

        string fullPath = "";

        public void ApplyLanguage()
        {
            Text = Lang.InsertTitle;
            if (lblFile != null) lblFile.Text = Lang.LabelFile;
            if (lblSheet != null) lblSheet.Text = Lang.LabelSheet;
            if (lblCol != null) lblCol.Text = Lang.LabelCodeCol;
            if (lblHeader != null) lblHeader.Text = Lang.LabelHeaderRow;
            if (btnFile != null) btnFile.Text = Lang.BtnChooseFile;
            if (btnRun != null) btnRun.Text = Lang.BtnRun;
            if (btnOpen != null) btnOpen.Text = Lang.BtnOpenFolder;
            RelayoutForLanguage();
            if (wb != null) DetectCurrent();
            FitWindow();
        }

        void RelayoutForLanguage()
        {
            try
            {
                Func<int, int> S = v => (int)Math.Round(v * dpiScale);
                int w = S(Lang.IsEnglish ? 560 : 480);
                var wa = Screen.PrimaryScreen.WorkingArea;
                int cw = Math.Min(w, wa.Width - S(40));
                MinimumSize = new Size(Math.Min(S(460), wa.Width - S(40)), 0);
                if (ClientSize.Width != cw)
                    ClientSize = new Size(cw, ClientSize.Height);
            }
            catch { }
        }

        // 路径太长时，文本框默认停在末尾，开头会从半个字符处被截掉；改为从开头显示
        void ShowPathStart()
        {
            try { txtFile.SelectionStart = 0; txtFile.SelectionLength = 0; txtFile.ScrollToCaret(); } catch { }
        }

        void SetStatus(string text, Color color)
        {
            lblStatus.SetPlain(text, color);
            FitWindow();
        }

        // 关闭窗口后再打开时，清掉上次的完成记录和“打开新文件所在文件夹”
        public void ResetResult()
        {
            loading = true;
            wb = null;
            txtFile.Text = "";
            cmbSheet.Items.Clear();
            cmbSheet.SelectedIndex = -1;
            cmbCol.Items.Clear();
            cmbCol.SelectedIndex = -1;
            numHeader.Value = 1;
            lblHint.Text = "";
            loading = false;
            lastOutput = null;
            btnOpen.Visible = false;
            lblStatus.SetPlain("", Color.FromArgb(45, 55, 72));
            FitWindow();
        }

                TableLayoutPanel layPanel;

        // 结果文字变化或换行后，窗口高度跟着内容调整
        void FitWindow()
        {
            try
            {
                if (layPanel == null) return;
                int h = layPanel.PreferredSize.Height;
                if (ClientSize.Height != h) ClientSize = new Size(ClientSize.Width, h);
            }
            catch { }
        }

        // 与悬浮预览共用同一个记住的图库目录
        public void RefreshGallery()
        {
            string d = CurrentGallery != null ? CurrentGallery() : Settings.LoadPicDir();
            d = d ?? "";
            bool changed = !string.Equals(d, gallery, StringComparison.OrdinalIgnoreCase);
            gallery = d;
            LoadPics();
            if (changed && wb != null) DetectCurrent();
        }

        void LoadPics()
        {
            try { pics = new PicLookup.PicIndex(gallery.Trim()); }
            catch { pics = null; }
        }

        void ChooseFile()
        {
            using (var d = new OpenFileDialog { Title = Lang.OpenFileTitle, Filter = Lang.OpenFileFilter })
            {
                string cur = txtFile.Text;
                if (!string.IsNullOrEmpty(cur) && Directory.Exists(Path.GetDirectoryName(cur))) d.InitialDirectory = Path.GetDirectoryName(cur);
                else d.InitialDirectory = Settings.ExeDir();
                if (d.ShowDialog(this) == DialogResult.OK) LoadFile(d.FileName);
            }
        }

        public void LoadFile(string file)
        {
            try
            {
                string ext = Path.GetExtension(file).ToLowerInvariant();
                if (ext != ".xlsx")
                {
                    MessageBox.Show(this, Lang.MsgNeedXlsx, Lang.MsgTip, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                wb = new Workbook(file);
                txtFile.Text = file; ShowPathStart();
                loading = true;
                cmbSheet.Items.Clear();
                foreach (var s in wb.Sheets) cmbSheet.Items.Add(s);
                loading = false;
                int bestSheet = 0;
                for (int i = 0; i < wb.Sheets.Count; i++)
                {
                    try
                    {
                        var dd = Detect.Run(new SheetData(wb.P, wb.Sheets[i].Part), null);
                        if (dd.Found) { bestSheet = i; break; }
                    }
                    catch { }
                }
                loading = true;
                if (cmbSheet.Items.Count > 0) cmbSheet.SelectedIndex = bestSheet;
                loading = false;
                DetectCurrent();
            }
            catch (Exception ex)
            {
                wb = null;
                MessageBox.Show(this, Lang.MsgOpenFailed(ex.Message), Lang.MsgError, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        SheetInfo CurrentSheet { get { return cmbSheet.SelectedItem as SheetInfo; } }

        void DetectCurrent()
        {
            var s = CurrentSheet;
            if (s == null || wb == null) return;
            try
            {
                var sd = new SheetData(wb.P, s.Part);
                var det = Detect.Run(sd, pics);
                numHeader.Value = Math.Max(1, Math.Min(numHeader.Maximum, det.HeaderRow));
                FillColumns(sd, det.HeaderRow, det.CodeCol);
                lblHint.Text = det.Found ? Lang.HintAuto : Lang.HintManual;
            }
            catch (Exception ex) { SetStatus(Lang.StatusReadSheetFailed(ex.Message), Color.Firebrick); }
        }

        void FillColumns(SheetData sd, int headerRow, int select)
        {
            cmbCol.Items.Clear();
            int max = Math.Max(sd.MaxCol, select);
            for (int c = 1; c <= max; c++)
            {
                string h = U.Norm(sd.Text(headerRow, c));
                var samples = new List<string>();
                for (int r = headerRow + 1; r <= sd.MaxRow && samples.Count < 3; r++)
                {
                    string t = U.Norm(sd.Text(r, c));
                    if (t.Length > 0) samples.Add(t.Length > 18 ? t.Substring(0, 18) + "…" : t);
                }
                string samplesJoined = samples.Count > 0 ? string.Join(Lang.IsEnglish ? ", " : "，", samples) : "";
                bool empty = h.Length == 0 && samples.Count == 0;
                cmbCol.Items.Add(Lang.ColLabel(U.NumToCol(c), h, samplesJoined, empty));
            }
            if (select >= 1 && select <= max) cmbCol.SelectedIndex = select - 1;
        }

        void HeaderChanged()
        {
            var s = CurrentSheet;
            if (s == null || wb == null || loading) return;
            try
            {
                int keep = cmbCol.SelectedIndex + 1;
                FillColumns(new SheetData(wb.P, s.Part), (int)numHeader.Value, keep > 0 ? keep : 1);
            }
            catch { }
        }

        void RunInsert()
        {
            try
            {
                if (wb == null || CurrentSheet == null) throw new Exception(Lang.ErrNeedWorkbook);
                if (cmbCol.SelectedIndex < 0) throw new Exception(Lang.ErrNeedCodeCol);
                RefreshGallery();
                if (pics == null) throw new Exception(Lang.ErrNoGallery(gallery));
                var o = new Options
                {
                    File = txtFile.Text,
                    SheetPart = CurrentSheet.Part,
                    SheetName = CurrentSheet.Name,
                    HeaderRow = (int)numHeader.Value,
                    CodeCol = cmbCol.SelectedIndex + 1,
                    PicDir = gallery.Trim()
                };
                Cursor = Cursors.WaitCursor;
                btnRun.Enabled = false;
                SetStatus(Lang.StatusWorking, Color.FromArgb(45, 55, 72));
                Application.DoEvents();
                var res = Engine.MakeImages(o);
                lastOutput = res.Output;
                btnOpen.Visible = true;
                int missing = res.Total - res.Matched;
                Color ok = Color.FromArgb(22, 130, 70);
                var parts = new List<StatusLabel.Part>();
                parts.Add(new StatusLabel.Part(Lang.StatusDonePrefix(res.Total, res.Matched), ok));
                parts.Add(new StatusLabel.Part(missing.ToString(), missing > 0 ? Color.Red : ok));
                parts.Add(new StatusLabel.Part(Lang.StatusDoneSuffix(Path.GetFileName(res.Output)), ok));
                lblStatus.SetParts(parts);
                FitWindow();
            }
            catch (IOException ex)
            {
                string m1 = Lang.MsgIoFailed(ex.Message);
                SetStatus(Lang.StatusFailed(ex.Message), Color.Firebrick);
                MessageBox.Show(this, m1, Lang.MsgError, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                SetStatus(Lang.StatusIncomplete(ex.Message.Replace("\r\n", " ")), Color.Firebrick);
                MessageBox.Show(this, ex.Message, Lang.MsgTip, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            finally
            {
                Cursor = Cursors.Default;
                btnRun.Enabled = true;
            }
        }
    }

    // 状态文字：可以给其中一段单独上色，并自动换行、居中
    class StatusLabel : Control
    {
        public class Part
        {
            public string Text;
            public Color Color;
            public Part(string text, Color color) { Text = text ?? ""; Color = color; }
        }

        List<Part> parts = new List<Part>();

        public StatusLabel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            TabStop = false;
        }

        public void SetPlain(string text, Color color)
        {
            var list = new List<Part>();
            if (!string.IsNullOrEmpty(text)) list.Add(new Part(text, color));
            SetParts(list);
        }

        public void SetParts(List<Part> list)
        {
            parts = list ?? new List<Part>();
            bool any = false;
            foreach (var p in parts) if (!string.IsNullOrEmpty(p.Text)) { any = true; break; }
            Visible = any;
            UpdateHeight();
            Invalidate();
        }

        int LineHeight()
        {
            return Math.Max(1, Font.Height + 2);
        }

        List<List<Part>> Wrap(int width)
        {
            var lines = new List<List<Part>>();
            var line = new List<Part>();
            int used = 0;
            int limit = Math.Max(20, width);
            foreach (var part in parts)
            {
                string raw = part.Text ?? "";
                string[] chunks = raw.Split('\n');
                for (int ci = 0; ci < chunks.Length; ci++)
                {
                if (ci > 0)
                {
                    lines.Add(line);
                    line = new List<Part>();
                    used = 0;
                }
                string t = chunks[ci];
                int i = 0;
                while (i < t.Length)
                {
                    int take = 0;
                    int lastFit = 0;
                    while (i + take < t.Length)
                    {
                        take++;
                        string piece = t.Substring(i, take);
                        int w = TextRenderer.MeasureText(piece, Font, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width;
                        if (used + w > limit && (used > 0 || lastFit > 0))
                        {
                            take = lastFit;
                            break;
                        }
                        lastFit = take;
                        if (i + take >= t.Length) break;
                    }
                    if (take <= 0)
                    {
                        if (used > 0)
                        {
                            lines.Add(line);
                            line = new List<Part>();
                            used = 0;
                            continue;
                        }
                        take = 1;
                    }
                    string seg = t.Substring(i, take);
                    line.Add(new Part(seg, part.Color));
                    used += TextRenderer.MeasureText(seg, Font, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width;
                    i += take;
                    if (i < t.Length)
                    {
                        lines.Add(line);
                        line = new List<Part>();
                        used = 0;
                    }
                }
                }
            }
            if (line.Count > 0) lines.Add(line);
            return lines;
        }

        void UpdateHeight()
        {
            int width = Width > 20 ? Width : 400;
            var lines = Wrap(width);
            int h = Math.Max(LineHeight(), lines.Count * LineHeight());
            if (!Visible) h = 0;
            if (Height != h) Height = h;
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateHeight();
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            UpdateHeight();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (parts.Count == 0) return;
            var lines = Wrap(Width);
            int y = 0;
            int lh = LineHeight();
            foreach (var line in lines)
            {
                int total = 0;
                var widths = new List<int>();
                foreach (var seg in line)
                {
                    int w = TextRenderer.MeasureText(seg.Text, Font, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width;
                    widths.Add(w);
                    total += w;
                }
                int x = Math.Max(0, (Width - total) / 2);
                for (int i = 0; i < line.Count; i++)
                {
                    TextRenderer.DrawText(e.Graphics, line[i].Text, Font, new Point(x, y), line[i].Color, TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
                    x += widths[i];
                }
                y += lh;
            }
        }
    }
}
