
// 图片查找工具 - 按货号在表格中插入图片 / 把货号变成图片链接
// 仅依赖 Windows 自带的 .NET Framework 4.x，使用系统自带 csc.exe 编译。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;
// 来自 图片查找工具_v2.0，只保留方式一（在货号列后面插入图片）
using PicHover;

namespace PicLookup
{
    static class U
    {
        public const string NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        public const string RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        public const string REL = "http://schemas.openxmlformats.org/package/2006/relationships";
        public const string CT = "http://schemas.openxmlformats.org/package/2006/content-types";

        public static int ColToNum(string col)
        {
            int n = 0;
            foreach (char c in col.ToUpperInvariant()) n = n * 26 + (c - 'A' + 1);
            return n;
        }
        public static string NumToCol(int n)
        {
            string s = "";
            while (n > 0) { n--; s = (char)('A' + n % 26) + s; n /= 26; }
            return s;
        }
        static readonly Regex CellRx = new Regex(@"^\$?([A-Za-z]{1,3})\$?(\d+)$");
        public static bool ParseRef(string r, out int col, out int row)
        {
            col = 0; row = 0;
            var m = CellRx.Match(r ?? "");
            if (!m.Success) return false;
            col = ColToNum(m.Groups[1].Value);
            row = int.Parse(m.Groups[2].Value);
            return true;
        }
        public static string ExeDir()
        {
            return Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location);
        }
        public static string Norm(string s)
        {
            if (s == null) return "";
            return s.Replace('\u3000', ' ').Replace('\u00A0', ' ').Trim();
        }
        public static IEnumerable<XmlElement> Kids(XmlNode n)
        {
            return n.ChildNodes.OfType<XmlElement>();
        }
    }

    // xlsx 本质是 zip 包
    class Pkg
    {
        public Dictionary<string, byte[]> Parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        List<string> order = new List<string>();

        public static Pkg Load(string path)
        {
            var p = new Pkg();
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var z = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                foreach (var e in z.Entries)
                {
                    if (e.FullName.EndsWith("/")) continue;
                    using (var s = e.Open())
                    using (var ms = new MemoryStream())
                    {
                        s.CopyTo(ms);
                        string name = e.FullName.Replace('\\', '/');
                        p.Parts[name] = ms.ToArray();
                        p.order.Add(name);
                    }
                }
            }
            return p;
        }
        public bool Has(string name) { return Parts.ContainsKey(name); }
        public byte[] Get(string name) { byte[] b; return Parts.TryGetValue(name, out b) ? b : null; }
        public void Set(string name, byte[] data)
        {
            if (!Parts.ContainsKey(name)) order.Add(name);
            Parts[name] = data;
        }
        public IEnumerable<string> Names { get { return order.Where(n => Parts.ContainsKey(n)).ToList(); } }

        public XmlDocument Xml(string name)
        {
            var d = new XmlDocument();
            d.PreserveWhitespace = true;
            using (var ms = new MemoryStream(Get(name))) d.Load(ms);
            return d;
        }
        public void SetXml(string name, XmlDocument d)
        {
            using (var ms = new MemoryStream())
            {
                var st = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
                using (var w = XmlWriter.Create(ms, st)) d.Save(w);
                Set(name, ms.ToArray());
            }
        }
        public void Save(string path)
        {
            string tmp = path + ".tmp";
            using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write))
            using (var z = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                foreach (var n in Names)
                {
                    var e = z.CreateEntry(n, CompressionLevel.Optimal);
                    using (var s = e.Open()) s.Write(Parts[n], 0, Parts[n].Length);
                }
            }
            if (File.Exists(path)) File.Delete(path);
            File.Move(tmp, path);
        }

        public static string RelsNameFor(string part)
        {
            int i = part.LastIndexOf('/');
            string dir = i < 0 ? "" : part.Substring(0, i + 1);
            string file = i < 0 ? part : part.Substring(i + 1);
            return dir + "_rels/" + file + ".rels";
        }
        public XmlDocument Rels(string part, bool create)
        {
            string rn = RelsNameFor(part);
            if (Has(rn)) return Xml(rn);
            if (!create) return null;
            var d = new XmlDocument();
            d.PreserveWhitespace = true;
            d.LoadXml("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Relationships xmlns=\"" + U.REL + "\"></Relationships>");
            return d;
        }
        public static string NewRid(XmlDocument rels)
        {
            int max = 0;
            foreach (XmlElement r in U.Kids(rels.DocumentElement))
            {
                var id = r.GetAttribute("Id");
                int v;
                if (id.StartsWith("rId") && int.TryParse(id.Substring(3), out v) && v > max) max = v;
            }
            // 也避免与非数字 id 冲突
            var ids = new HashSet<string>(U.Kids(rels.DocumentElement).Select(r => r.GetAttribute("Id")));
            string nid;
            do { nid = "rId" + (++max); } while (ids.Contains(nid));
            return nid;
        }
        public static string AddRel(XmlDocument rels, string type, string target, bool external)
        {
            string id = NewRid(rels);
            var e = rels.CreateElement("Relationship", U.REL);
            e.SetAttribute("Id", id);
            e.SetAttribute("Type", type);
            e.SetAttribute("Target", target);
            if (external) e.SetAttribute("TargetMode", "External");
            rels.DocumentElement.AppendChild(e);
            return id;
        }
        public static string ResolveTarget(string basePart, string target)
        {
            if (target.StartsWith("/")) return target.Substring(1);
            int i = basePart.LastIndexOf('/');
            string dir = i < 0 ? "" : basePart.Substring(0, i + 1);
            var segs = (dir + target).Split('/');
            var outSegs = new List<string>();
            foreach (var s in segs)
            {
                if (s == "." || s == "") continue;
                if (s == "..") { if (outSegs.Count > 0) outSegs.RemoveAt(outSegs.Count - 1); continue; }
                outSegs.Add(s);
            }
            return string.Join("/", outSegs);
        }
        public static string RelativeTarget(string fromPart, string toPart)
        {
            int i = fromPart.LastIndexOf('/');
            var from = (i < 0 ? "" : fromPart.Substring(0, i)).Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries).ToList();
            var to = toPart.Split('/').ToList();
            int k = 0;
            while (k < from.Count && k < to.Count - 1 && from[k] == to[k]) k++;
            var res = new List<string>();
            for (int j = k; j < from.Count; j++) res.Add("..");
            for (int j = k; j < to.Count; j++) res.Add(to[j]);
            return string.Join("/", res);
        }
        public void EnsureDefaultContentType(string ext, string type)
        {
            var d = Xml("[Content_Types].xml");
            foreach (XmlElement e in U.Kids(d.DocumentElement))
                if (e.LocalName == "Default" && string.Equals(e.GetAttribute("Extension"), ext, StringComparison.OrdinalIgnoreCase)) return;
            var n = d.CreateElement("Default", U.CT);
            n.SetAttribute("Extension", ext);
            n.SetAttribute("ContentType", type);
            var firstOverride = U.Kids(d.DocumentElement).FirstOrDefault(x => x.LocalName == "Override");
            if (firstOverride != null) d.DocumentElement.InsertBefore(n, firstOverride); else d.DocumentElement.AppendChild(n);
            SetXml("[Content_Types].xml", d);
        }
        public void EnsureOverrideContentType(string part, string type)
        {
            var d = Xml("[Content_Types].xml");
            foreach (XmlElement e in U.Kids(d.DocumentElement))
                if (e.LocalName == "Override" && string.Equals(e.GetAttribute("PartName").TrimStart('/'), part, StringComparison.OrdinalIgnoreCase)) return;
            var n = d.CreateElement("Override", U.CT);
            n.SetAttribute("PartName", "/" + part);
            n.SetAttribute("ContentType", type);
            d.DocumentElement.AppendChild(n);
            SetXml("[Content_Types].xml", d);
        }
        public string UniqueMediaName(string ext)
        {
            int i = 1;
            while (true)
            {
                string n = "xl/media/piclookup" + i + "." + ext;
                if (!Has(n)) return n;
                i++;
            }
        }
    }

    class SheetInfo
    {
        public string Name; public string Part; public string State;
        public override string ToString() { return Name + (State == "hidden" || State == "veryHidden" ? Lang.SheetHiddenSuffix : ""); }
    }

    class SheetData
    {
        public List<string> Shared = new List<string>();
        public XmlDocument Doc;
        public XmlElement SheetDataEl;
        public Dictionary<int, XmlElement> Rows = new Dictionary<int, XmlElement>();
        public int MaxRow = 0, MaxCol = 0;

        public SheetData(Pkg p, string part)
        {
            if (p.Has("xl/sharedStrings.xml"))
            {
                var sd = p.Xml("xl/sharedStrings.xml");
                foreach (XmlElement si in U.Kids(sd.DocumentElement))
                    if (si.LocalName == "si") Shared.Add(SiText(si));
            }
            Doc = p.Xml(part);
            SheetDataEl = U.Kids(Doc.DocumentElement).FirstOrDefault(x => x.LocalName == "sheetData");
            if (SheetDataEl == null) return;
            int auto = 0;
            foreach (XmlElement r in U.Kids(SheetDataEl))
            {
                if (r.LocalName != "row") continue;
                auto++;
                int rn; if (!int.TryParse(r.GetAttribute("r"), out rn)) rn = auto;
                Rows[rn] = r;
                if (rn > MaxRow) MaxRow = rn;
                int ac = 0;
                foreach (XmlElement c in U.Kids(r))
                {
                    if (c.LocalName != "c") continue;
                    ac++;
                    int cc, rr;
                    if (U.ParseRef(c.GetAttribute("r"), out cc, out rr)) ac = cc;
                    if (ac > MaxCol) MaxCol = ac;
                }
            }
        }
        public static string SiText(XmlElement si)
        {
            var sb = new StringBuilder();
            foreach (XmlNode n in si.ChildNodes)
            {
                if (n.LocalName == "t") sb.Append(n.InnerText);
                else if (n.LocalName == "r")
                    foreach (XmlNode t in n.ChildNodes) if (t.LocalName == "t") sb.Append(t.InnerText);
            }
            return sb.ToString();
        }
        public XmlElement RowEl(int row) { XmlElement r; return Rows.TryGetValue(row, out r) ? r : null; }
        public XmlElement Cell(int row, int col)
        {
            XmlElement r;
            if (!Rows.TryGetValue(row, out r)) return null;
            int ac = 0;
            foreach (XmlElement c in U.Kids(r))
            {
                if (c.LocalName != "c") continue;
                ac++;
                int cc, rr;
                if (U.ParseRef(c.GetAttribute("r"), out cc, out rr)) ac = cc;
                if (ac == col) return c;
            }
            return null;
        }
        public string CellText(XmlElement c)
        {
            if (c == null) return "";
            string t = c.GetAttribute("t");
            if (t == "s")
            {
                var v = U.Kids(c).FirstOrDefault(x => x.LocalName == "v");
                int i; if (v != null && int.TryParse(v.InnerText, out i) && i >= 0 && i < Shared.Count) return Shared[i];
                return "";
            }
            if (t == "inlineStr")
            {
                var isEl = U.Kids(c).FirstOrDefault(x => x.LocalName == "is");
                return isEl == null ? "" : SiText(isEl);
            }
            var vv = U.Kids(c).FirstOrDefault(x => x.LocalName == "v");
            if (vv == null) return "";
            string s = vv.InnerText;
            if (t == "str" || t == "e" || t == "b" || t == "d") return s;
            double d;
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
            {
                if (Math.Abs(d - Math.Round(d)) < 1e-9 && Math.Abs(d) < 1e15) return ((long)Math.Round(d)).ToString(CultureInfo.InvariantCulture);
                return d.ToString("0.##########", CultureInfo.InvariantCulture);
            }
            return s;
        }
        public string Text(int row, int col) { return CellText(Cell(row, col)); }
    }

    class Workbook
    {
        public Pkg P;
        public List<SheetInfo> Sheets = new List<SheetInfo>();
        public Workbook(string path)
        {
            P = Pkg.Load(path);
            if (!P.Has("xl/workbook.xml")) throw new Exception(Lang.ErrInvalidXlsx);
            var wb = P.Xml("xl/workbook.xml");
            var rels = P.Rels("xl/workbook.xml", false);
            var map = new Dictionary<string, string>();
            if (rels != null)
                foreach (XmlElement r in U.Kids(rels.DocumentElement))
                    map[r.GetAttribute("Id")] = Pkg.ResolveTarget("xl/workbook.xml", r.GetAttribute("Target"));
            foreach (XmlElement s in wb.GetElementsByTagName("sheet").OfType<XmlElement>())
            {
                string rid = s.GetAttribute("id", U.RNS);
                string part;
                if (!map.TryGetValue(rid, out part)) continue;
                Sheets.Add(new SheetInfo { Name = s.GetAttribute("name"), Part = part, State = s.GetAttribute("state") });
            }
        }
    }

    class PicIndex
    {
        public Dictionary<string, string> Map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public int Count = 0;
        static readonly string[] Exts = { ".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff" };
        public PicIndex(string dir)
        {
            if (!Directory.Exists(dir)) throw new Exception(Lang.ErrPicDirMissing(dir));
            var files = Directory.GetFiles(dir).Where(f => Exts.Contains(Path.GetExtension(f).ToLowerInvariant()))
                .OrderBy(f => Array.IndexOf(Exts, Path.GetExtension(f).ToLowerInvariant())).ToList();
            foreach (var f in files)
            {
                string key = U.Norm(Path.GetFileNameWithoutExtension(f));
                if (key.Length == 0) continue;
                if (!Map.ContainsKey(key)) { Map[key] = f; Count++; }
            }
        }
        public string Find(string code)
        {
            code = U.Norm(code);
            if (code.Length == 0) return null;
            string f;
            if (Map.TryGetValue(code, out f)) return f;
            var sb = new StringBuilder();
            var bad = Path.GetInvalidFileNameChars();
            foreach (char c in code) sb.Append(bad.Contains(c) ? '_' : c);
            if (Map.TryGetValue(sb.ToString(), out f)) return f;
            return null;
        }
    }

    class Detect
    {
        public int HeaderRow = 1;
        public int CodeCol = 1;
        public bool Found = false;
        static readonly string[] Exact = { "货号", "商品编码", "商品货号", "编码", "款号", "商品编号", "编号", "货品编码", "货品编号", "sku", "型号", "产品编码", "产品货号" };
        public static Detect Run(SheetData sd, PicIndex pics)
        {
            var d = new Detect();
            int maxR = Math.Min(sd.MaxRow, 30);
            for (int pass = 0; pass < 2 && !d.Found; pass++)
                for (int r = 1; r <= maxR && !d.Found; r++)
                    for (int c = 1; c <= sd.MaxCol; c++)
                    {
                        string t = U.Norm(sd.Text(r, c)).Replace(" ", "");
                        if (t.Length == 0) continue;
                        bool hit = pass == 0 ? Exact.Any(e => string.Equals(e, t, StringComparison.OrdinalIgnoreCase))
                                             : (t.Contains("货号") || t.Contains("编码") || t.IndexOf("sku", StringComparison.OrdinalIgnoreCase) >= 0);
                        if (hit) { d.HeaderRow = r; d.CodeCol = c; d.Found = true; break; }
                    }
            if (!d.Found && pics != null)
            {
                int best = 0;
                for (int c = 1; c <= sd.MaxCol; c++)
                {
                    int hits = 0, first = 0;
                    for (int r = 1; r <= sd.MaxRow; r++)
                        if (pics.Find(sd.Text(r, c)) != null) { hits++; if (first == 0) first = r; }
                    if (hits > best) { best = hits; d.CodeCol = c; d.HeaderRow = Math.Max(1, first - 1); d.Found = true; }
                }
            }
            return d;
        }
    }

    class Options
    {
        public string File;
        public string SheetPart;
        public string SheetName;
        public int HeaderRow;
        public int CodeCol;
        public string PicDir;
        public int ThumbPx = 240;
        public double RowPt = 80;
    }

    class Result
    {
        public string Output;
        public int Total, Matched;
        public List<string> Missing = new List<string>();
        public List<string> Notes = new List<string>();
        public string Summary()
        {
            var sb = new StringBuilder();
            sb.AppendLine(Lang.SummaryDone(Total, Matched));
            sb.AppendLine(Lang.SummaryOutput(Output));
            if (Missing.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine(Lang.SummaryMissingHeader);
                foreach (var m in Missing.Take(300)) sb.AppendLine("  " + m);
                if (Missing.Count > 300) sb.AppendLine(Lang.SummaryMissingTruncated);
            }
            if (Notes.Count > 0) sb.AppendLine();
            foreach (var n in Notes) sb.AppendLine(n);
            return sb.ToString();
        }
    }

    static class XmlIns
    {
        public static readonly string[] SheetOrder = { "sheetPr","dimension","sheetViews","sheetFormatPr","cols","sheetData","sheetCalcPr","sheetProtection","protectedRanges","scenarios","autoFilter","sortState","dataConsolidate","customSheetViews","mergeCells","phoneticPr","conditionalFormatting","dataValidations","hyperlinks","printOptions","pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks","customProperties","cellWatches","ignoredErrors","smartTags","drawing","legacyDrawing","legacyDrawingHF","drawingHF","picture","oleObjects","controls","webPublishItems","tableParts","extLst" };
        public static void InsertOrdered(XmlElement root, XmlElement el)
        {
            int idx = Array.IndexOf(SheetOrder, el.LocalName);
            XmlNode before = null;
            foreach (XmlElement c in U.Kids(root))
            {
                int ci = Array.IndexOf(SheetOrder, c.LocalName);
                if (ci < 0) ci = 999;
                if (ci > idx) { before = c; break; }
            }
            if (before != null) root.InsertBefore(el, before); else root.AppendChild(el);
        }
    }

    static class Engine
    {
        // 插入列后计算链里的单元格位置已过时，删除它，Excel/WPS 打开时会自动重建
        static void DropCalcChain(Pkg p)
        {
            string cc = p.Names.FirstOrDefault(n => n.EndsWith("calcChain.xml", StringComparison.OrdinalIgnoreCase));
            if (cc == null) return;
            p.Parts.Remove(cc);
            var rels = p.Rels("xl/workbook.xml", false);
            if (rels != null)
            {
                foreach (var r in U.Kids(rels.DocumentElement).Where(x => x.GetAttribute("Type").EndsWith("/calcChain")).ToList()) rels.DocumentElement.RemoveChild(r);
                p.SetXml(Pkg.RelsNameFor("xl/workbook.xml"), rels);
            }
            var ct = p.Xml("[Content_Types].xml");
            foreach (var e in U.Kids(ct.DocumentElement).Where(x => x.LocalName == "Override" && x.GetAttribute("PartName").EndsWith("calcChain.xml", StringComparison.OrdinalIgnoreCase)).ToList()) ct.DocumentElement.RemoveChild(e);
            p.SetXml("[Content_Types].xml", ct);
        }

        public static string OutputPath(string file, string suffix)
        {
            string dir = Path.GetDirectoryName(Path.GetFullPath(file));
            string name = Path.GetFileNameWithoutExtension(file);
            string p = Path.Combine(dir, name + suffix + ".xlsx");
            int i = 2;
            while (File.Exists(p)) p = Path.Combine(dir, name + suffix + "(" + (i++) + ").xlsx");
            return p;
        }

        static List<KeyValuePair<int, string>> ReadCodes(SheetData sd, Options o)
        {
            var list = new List<KeyValuePair<int, string>>();
            for (int r = o.HeaderRow + 1; r <= sd.MaxRow; r++)
            {
                string t = U.Norm(sd.Text(r, o.CodeCol));
                if (t.Length == 0) continue;
                list.Add(new KeyValuePair<int, string>(r, t));
            }
            return list;
        }

        // ============ 方式一：在货号列后面插入一列并放入图片 ============

        // 公式中的单元格引用
        static readonly Regex RefRx = new Regex(
            @"(?<![A-Za-z0-9_\.\\\]])" +
            @"(?:(?<sheet>'(?:[^']|'')+'|[A-Za-z_\u0080-\uFFFF][A-Za-z0-9_\.\u0080-\uFFFF]*)!)?" +
            @"(?:(?<c1>\$?)(?<col1>[A-Za-z]{1,3})(?<r1>\$?)(?<row1>[0-9]+)" +
            @"|(?<c1>\$?)(?<col1>[A-Za-z]{1,3}):(?<c2>\$?)(?<col2>[A-Za-z]{1,3})(?![A-Za-z0-9_\.\(])" +
            @"|(?<r1>\$?)(?<row1>[0-9]+):(?<r2>\$?)(?<row2>[0-9]+))",
            RegexOptions.Compiled);

        static string ShiftFormula(string f, string formulaSheet, string targetSheet, int K)
        {
            if (string.IsNullOrEmpty(f)) return f;
            // 按字符串字面量 "..." 分段，只处理非字符串部分
            var sb = new StringBuilder();
            int i = 0;
            while (i < f.Length)
            {
                if (f[i] == '"')
                {
                    int j = i + 1;
                    while (j < f.Length) { if (f[j] == '"') { if (j + 1 < f.Length && f[j + 1] == '"') { j += 2; continue; } break; } j++; }
                    int end = Math.Min(f.Length, j + 1);
                    sb.Append(f, i, end - i);
                    i = end;
                }
                else
                {
                    int j = f.IndexOf('"', i);
                    if (j < 0) j = f.Length;
                    sb.Append(ShiftSegment(f.Substring(i, j - i), formulaSheet, targetSheet, K));
                    i = j;
                }
            }
            return sb.ToString();
        }

        static string ShiftSegment(string seg, string formulaSheet, string targetSheet, int K)
        {
            return RefRx.Replace(seg, m =>
            {
                string sheet;
                if (m.Groups["sheet"].Success)
                {
                    sheet = m.Groups["sheet"].Value;
                    if (sheet.StartsWith("'")) sheet = sheet.Substring(1, sheet.Length - 2).Replace("''", "'");
                    if (sheet.IndexOf(':') >= 0) return m.Value; // 三维引用，不处理
                }
                else sheet = formulaSheet;
                if (!string.Equals(sheet, targetSheet, StringComparison.OrdinalIgnoreCase)) return m.Value;
                string prefix = m.Groups["sheet"].Success ? m.Groups["sheet"].Value + "!" : "";
                if (m.Groups["col1"].Success && m.Groups["row1"].Success)
                {
                    int c = U.ColToNum(m.Groups["col1"].Value);
                    if (c >= K) c++;
                    return prefix + m.Groups["c1"].Value + U.NumToCol(c) + m.Groups["r1"].Value + m.Groups["row1"].Value;
                }
                if (m.Groups["col1"].Success && m.Groups["col2"].Success)
                {
                    int c1 = U.ColToNum(m.Groups["col1"].Value), c2 = U.ColToNum(m.Groups["col2"].Value);
                    if (c1 >= K) c1++;
                    if (c2 >= K - 1) c2++;
                    return prefix + m.Groups["c1"].Value + U.NumToCol(c1) + ":" + m.Groups["c2"].Value + U.NumToCol(c2);
                }
                return m.Value; // 整行引用不受影响
            });
        }

        // 移动单元格引用（A1 或 A1:B2 或 多个以空格分隔）
        static string ShiftRefList(string refs, int K, bool isRange)
        {
            if (string.IsNullOrEmpty(refs)) return refs;
            var parts = refs.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < parts.Length; i++) parts[i] = ShiftRangeRef(parts[i], K);
            return string.Join(" ", parts);
        }
        static string ShiftRangeRef(string r, int K)
        {
            var halves = r.Split(':');
            if (halves.Length == 1)
            {
                int c, row;
                if (!U.ParseRef(halves[0], out c, out row)) return ShiftColOnly(r, K, false);
                if (c >= K) c++;
                return Prefix(halves[0], c) + row;
            }
            int c1, r1, c2, r2;
            bool a = U.ParseRef(halves[0], out c1, out r1), b = U.ParseRef(halves[1], out c2, out r2);
            if (a && b)
            {
                if (c1 >= K) c1++;
                if (c2 >= K - 1) c2++;
                return Prefix(halves[0], c1) + r1 + ":" + Prefix(halves[1], c2) + r2;
            }
            // 整列 A:C
            return ShiftColOnly(halves[0], K, false) + ":" + ShiftColOnly(halves[1], K, true);
        }
        static string Prefix(string orig, int col)
        {
            return (orig.StartsWith("$") ? "$" : "") + U.NumToCol(col);
        }
        static string ShiftColOnly(string s, int K, bool end)
        {
            var m = Regex.Match(s, @"^(\$?)([A-Za-z]{1,3})$");
            if (!m.Success) return s;
            int c = U.ColToNum(m.Groups[2].Value);
            if (end ? c >= K - 1 : c >= K) c++;
            return m.Groups[1].Value + U.NumToCol(c);
        }

        static void ShiftSheetColumns(XmlDocument doc, int K, bool isTarget, string thisSheet, string targetSheet)
        {
            var root = doc.DocumentElement;
            // 单元格、行、公式
            foreach (XmlElement row in doc.GetElementsByTagName("row").OfType<XmlElement>().ToList())
            {
                if (isTarget)
                {
                    int ac = 0;
                    int rn; int.TryParse(row.GetAttribute("r"), out rn);
                    foreach (XmlElement c in U.Kids(row).ToList())
                    {
                        if (c.LocalName != "c") continue;
                        ac++;
                        int cc, rr;
                        string rf = c.GetAttribute("r");
                        if (U.ParseRef(rf, out cc, out rr)) ac = cc;
                        if (ac >= K)
                        {
                            // 确保有 r 属性
                            c.SetAttribute("r", U.NumToCol(ac + 1) + (rr > 0 ? rr : rn));
                        }
                        else if (rf.Length == 0) { }
                    }
                }
                foreach (XmlElement c in U.Kids(row))
                {
                    if (c.LocalName != "c") continue;
                    foreach (XmlElement f in U.Kids(c))
                    {
                        if (f.LocalName != "f") continue;
                        if (f.InnerText.Length > 0) f.InnerText = ShiftFormula(f.InnerText, thisSheet, targetSheet, K);
                        if (isTarget && f.HasAttribute("ref")) f.SetAttribute("ref", ShiftRefList(f.GetAttribute("ref"), K, true));
                    }
                }
            }
            if (!isTarget) return;

            foreach (XmlElement e in U.Kids(root).ToList())
            {
                switch (e.LocalName)
                {
                    case "dimension":
                        if (e.HasAttribute("ref")) e.SetAttribute("ref", ShiftRefList(e.GetAttribute("ref"), K, true));
                        break;
                    case "cols":
                        ShiftCols(doc, e, K);
                        break;
                    case "mergeCells":
                        foreach (XmlElement m in U.Kids(e)) if (m.HasAttribute("ref")) m.SetAttribute("ref", ShiftRangeRef(m.GetAttribute("ref"), K));
                        break;
                    case "autoFilter":
                        if (e.HasAttribute("ref")) e.SetAttribute("ref", ShiftRangeRef(e.GetAttribute("ref"), K));
                        foreach (XmlElement fc in e.GetElementsByTagName("filterColumn").OfType<XmlElement>())
                        { int id; if (int.TryParse(fc.GetAttribute("colId"), out id) && id + 1 >= K) fc.SetAttribute("colId", (id + 1).ToString()); }
                        break;
                    case "hyperlinks":
                        foreach (XmlElement h in U.Kids(e)) if (h.HasAttribute("ref")) h.SetAttribute("ref", ShiftRefList(h.GetAttribute("ref"), K, true));
                        break;
                    case "conditionalFormatting":
                        if (e.HasAttribute("sqref")) e.SetAttribute("sqref", ShiftRefList(e.GetAttribute("sqref"), K, true));
                        foreach (XmlElement f in U.Kids(e)) if (f.LocalName == "formula") f.InnerText = ShiftFormula(f.InnerText, thisSheet, targetSheet, K);
                        break;
                    case "dataValidations":
                        foreach (XmlElement dv in U.Kids(e))
                        {
                            if (dv.HasAttribute("sqref")) dv.SetAttribute("sqref", ShiftRefList(dv.GetAttribute("sqref"), K, true));
                            foreach (XmlElement f in U.Kids(dv)) if (f.LocalName == "formula1" || f.LocalName == "formula2") f.InnerText = ShiftFormula(f.InnerText, thisSheet, targetSheet, K);
                        }
                        break;
                    case "sheetViews":
                        foreach (XmlElement sv in U.Kids(e))
                        {
                            if (sv.HasAttribute("topLeftCell")) sv.SetAttribute("topLeftCell", ShiftRangeRef(sv.GetAttribute("topLeftCell"), K));
                            foreach (XmlElement sel in U.Kids(sv))
                            {
                                if (sel.LocalName != "selection") continue;
                                if (sel.HasAttribute("activeCell")) sel.SetAttribute("activeCell", ShiftRangeRef(sel.GetAttribute("activeCell"), K));
                                if (sel.HasAttribute("sqref")) sel.SetAttribute("sqref", ShiftRefList(sel.GetAttribute("sqref"), K, true));
                            }
                            foreach (XmlElement pane in U.Kids(sv))
                                if (pane.LocalName == "pane" && pane.HasAttribute("topLeftCell")) pane.SetAttribute("topLeftCell", ShiftRangeRef(pane.GetAttribute("topLeftCell"), K));
                        }
                        break;
                }
            }
        }

        static void ShiftCols(XmlDocument doc, XmlElement cols, int K)
        {
            var list = U.Kids(cols).Where(x => x.LocalName == "col").ToList();
            foreach (var c in list) cols.RemoveChild(c);
            var outList = new List<XmlElement>();
            foreach (var c in list)
            {
                int mn, mx;
                if (!int.TryParse(c.GetAttribute("min"), out mn)) mn = 1;
                if (!int.TryParse(c.GetAttribute("max"), out mx)) mx = mn;
                if (mx > 16384) mx = 16384;
                if (mx < K) { outList.Add(c); continue; }
                if (mn >= K)
                {
                    c.SetAttribute("min", (mn + 1).ToString());
                    c.SetAttribute("max", Math.Min(16384, mx + 1).ToString());
                    outList.Add(c); continue;
                }
                // 跨越插入位置：拆成前后两段
                var left = c;
                left.SetAttribute("max", (K - 1).ToString());
                var right = (XmlElement)c.CloneNode(true);
                right.SetAttribute("min", (K + 1).ToString());
                right.SetAttribute("max", Math.Min(16384, mx + 1).ToString());
                outList.Add(left);
                outList.Add(right);
            }
            foreach (var c in outList) cols.AppendChild(c);
        }

        // ---------- 其它部件中引用目标工作表的公式 ----------
        static void ShiftDefinedNames(Pkg p, string targetSheet, int K)
        {
            var wb = p.Xml("xl/workbook.xml");
            bool changed = false;
            var sheets = wb.GetElementsByTagName("sheet").OfType<XmlElement>().ToList();
            foreach (XmlElement dn in wb.GetElementsByTagName("definedName").OfType<XmlElement>())
            {
                string scope = targetSheet;
                if (dn.HasAttribute("localSheetId"))
                {
                    int li; if (int.TryParse(dn.GetAttribute("localSheetId"), out li) && li < sheets.Count) scope = sheets[li].GetAttribute("name");
                }
                string old = dn.InnerText;
                string nw = ShiftFormula(old, scope, targetSheet, K);
                if (nw != old) { dn.InnerText = nw; changed = true; }
            }
            if (changed) p.SetXml("xl/workbook.xml", wb);
        }

        static void ShiftTables(Pkg p, string sheetPart, int K)
        {
            var rels = p.Rels(sheetPart, false);
            if (rels == null) return;
            foreach (XmlElement r in U.Kids(rels.DocumentElement))
            {
                if (!r.GetAttribute("Type").EndsWith("/table")) continue;
                string tp = Pkg.ResolveTarget(sheetPart, r.GetAttribute("Target"));
                if (!p.Has(tp)) continue;
                var t = p.Xml(tp);
                var root = t.DocumentElement;
                bool hadFilter = U.Kids(root).Any(x => x.LocalName == "autoFilter");
                if (root.HasAttribute("ref")) root.SetAttribute("ref", ShiftRangeRef(root.GetAttribute("ref"), K));
                foreach (XmlElement af in U.Kids(root)) if (af.LocalName == "autoFilter" && af.HasAttribute("ref")) af.SetAttribute("ref", ShiftRangeRef(af.GetAttribute("ref"), K));
                var cols = U.Kids(root).FirstOrDefault(x => x.LocalName == "tableColumns");
                if (cols != null)
                {
                    // 表格范围的起始列
                    int sc, sr; string rf = root.GetAttribute("ref").Split(':')[0];
                    U.ParseRef(rf, out sc, out sr);
                    var list = U.Kids(cols).Where(x => x.LocalName == "tableColumn").ToList();
                    int kLocal = K - sc; // 新列在表格内的位置（0 起）
                    if (kLocal >= 0 && kLocal <= list.Count)
                    {
                        var names = new HashSet<string>(list.Select(x => x.GetAttribute("name")), StringComparer.OrdinalIgnoreCase);
                        string nm = "图片"; int n = 2; while (names.Contains(nm)) nm = "图片" + (n++);
                        var nc = t.CreateElement("tableColumn", U.NS);
                        nc.SetAttribute("name", nm);
                        if (kLocal < list.Count) cols.InsertBefore(nc, list[kLocal]); else cols.AppendChild(nc);
                        list = U.Kids(cols).Where(x => x.LocalName == "tableColumn").ToList();
                        for (int i = 0; i < list.Count; i++) list[i].SetAttribute("id", (i + 1).ToString());
                        cols.SetAttribute("count", list.Count.ToString());
                        if (hadFilter)
                        {
                            // 保持 autoFilter 与表格列一致：不额外处理
                        }
                    }
                }
                p.SetXml(tp, t);
            }
        }

        static void ShiftComments(Pkg p, string sheetPart, int K)
        {
            var rels = p.Rels(sheetPart, false);
            if (rels == null) return;
            foreach (XmlElement r in U.Kids(rels.DocumentElement))
            {
                string type = r.GetAttribute("Type");
                string tp = Pkg.ResolveTarget(sheetPart, r.GetAttribute("Target"));
                if (!p.Has(tp)) continue;
                if (type.EndsWith("/comments"))
                {
                    var d = p.Xml(tp);
                    foreach (XmlElement c in d.GetElementsByTagName("comment").OfType<XmlElement>())
                        if (c.HasAttribute("ref")) c.SetAttribute("ref", ShiftRangeRef(c.GetAttribute("ref"), K));
                    p.SetXml(tp, d);
                }
                else if (type.EndsWith("/vmlDrawing"))
                {
                    string txt = Encoding.UTF8.GetString(p.Get(tp));
                    txt = Regex.Replace(txt, @"<x:Anchor>\s*([^<]*)</x:Anchor>", m =>
                    {
                        var nums = m.Groups[1].Value.Split(',').Select(s => s.Trim()).ToArray();
                        int c1, c2;
                        if (nums.Length >= 8 && int.TryParse(nums[0], out c1) && int.TryParse(nums[4], out c2))
                        {
                            if (c1 + 1 >= K) c1++;
                            if (c2 + 1 >= K) c2++;
                            nums[0] = c1.ToString(); nums[4] = c2.ToString();
                        }
                        return "<x:Anchor>" + string.Join(", ", nums) + "</x:Anchor>";
                    });
                    txt = Regex.Replace(txt, @"<x:Column>(\d+)</x:Column>", m =>
                    {
                        int c = int.Parse(m.Groups[1].Value);
                        if (c + 1 >= K) c++;
                        return "<x:Column>" + c + "</x:Column>";
                    });
                    p.Set(tp, new UTF8Encoding(false).GetBytes(txt));
                }
            }
        }

        // ---------- 已有图形的锚点 ----------
        const string XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        static void ShiftDrawingAnchors(XmlDocument d, int K)
        {
            foreach (XmlElement a in U.Kids(d.DocumentElement))
            {
                foreach (XmlElement pt in U.Kids(a))
                {
                    if (pt.LocalName != "from" && pt.LocalName != "to") continue;
                    var col = U.Kids(pt).FirstOrDefault(x => x.LocalName == "col");
                    int c;
                    if (col != null && int.TryParse(col.InnerText, out c) && c + 1 >= K) col.InnerText = (c + 1).ToString();
                }
            }
        }

        // ---------- 图片缩放 ----------
        static byte[] MakeThumb(string file, int maxPx, out int w, out int h)
        {
            using (var fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var img = Image.FromStream(fs, true, true))
            {
                // 按 EXIF 方向旋转
                try
                {
                    if (img.PropertyIdList.Contains(0x0112))
                    {
                        int o = img.GetPropertyItem(0x0112).Value[0];
                        if (o == 3) img.RotateFlip(RotateFlipType.Rotate180FlipNone);
                        else if (o == 6) img.RotateFlip(RotateFlipType.Rotate90FlipNone);
                        else if (o == 8) img.RotateFlip(RotateFlipType.Rotate270FlipNone);
                    }
                }
                catch { }
                double scale = Math.Min(1.0, (double)maxPx / Math.Max(img.Width, img.Height));
                w = Math.Max(1, (int)Math.Round(img.Width * scale));
                h = Math.Max(1, (int)Math.Round(img.Height * scale));
                using (var bmp = new Bitmap(w, h, PixelFormat.Format24bppRgb))
                {
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.Clear(Color.White);
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.DrawImage(img, new Rectangle(0, 0, w, h));
                    }
                    var codec = ImageCodecInfo.GetImageEncoders().First(c => c.MimeType == "image/jpeg");
                    var ep = new EncoderParameters(1);
                    ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 85L);
                    using (var ms = new MemoryStream())
                    {
                        bmp.Save(ms, codec, ep);
                        return ms.ToArray();
                    }
                }
            }
        }

        static XmlElement GetOrCreateRow(SheetData sd, XmlDocument doc, int rn)
        {
            var r = sd.RowEl(rn);
            if (r != null) return r;
            r = doc.CreateElement("row", U.NS);
            r.SetAttribute("r", rn.ToString());
            XmlNode before = null;
            foreach (XmlElement x in U.Kids(sd.SheetDataEl))
            {
                int n; if (x.LocalName == "row" && int.TryParse(x.GetAttribute("r"), out n) && n > rn) { before = x; break; }
            }
            if (before != null) sd.SheetDataEl.InsertBefore(r, before); else sd.SheetDataEl.AppendChild(r);
            sd.Rows[rn] = r;
            return r;
        }

        // 在指定位置写入一个文本单元格（若不存在则按顺序插入）
        static XmlElement SetTextCell(XmlDocument doc, XmlElement row, int rn, int col, string text, string style)
        {
            XmlElement found = null, before = null;
            int ac = 0;
            foreach (XmlElement c in U.Kids(row))
            {
                if (c.LocalName != "c") continue;
                ac++;
                int cc, rr;
                if (U.ParseRef(c.GetAttribute("r"), out cc, out rr)) ac = cc;
                if (ac == col) { found = c; break; }
                if (ac > col) { before = c; break; }
            }
            if (found == null)
            {
                found = doc.CreateElement("c", U.NS);
                found.SetAttribute("r", U.NumToCol(col) + rn);
                if (before != null) row.InsertBefore(found, before); else row.AppendChild(found);
            }
            foreach (var ch in found.ChildNodes.OfType<XmlElement>().ToList()) found.RemoveChild(ch);
            found.SetAttribute("t", "inlineStr");
            if (style != null) found.SetAttribute("s", style);
            var isEl = doc.CreateElement("is", U.NS);
            var t = doc.CreateElement("t", U.NS);
            t.InnerText = text;
            isEl.AppendChild(t);
            found.AppendChild(isEl);
            return found;
        }

        public static Result MakeImages(Options o)
        {
            var res = new Result();
            var wb = new Workbook(o.File);
            var pics = new PicIndex(o.PicDir);
            var P = wb.P;
            int K = o.CodeCol + 1; // 新列位置

            // 工作表名 -> 部件
            var partToName = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var s in wb.Sheets) partToName[s.Part] = s.Name;

            var sd = new SheetData(P, o.SheetPart);
            var codes = ReadCodes(sd, o);
            res.Total = codes.Count;

            // 1) 所有工作表：移动列、修改公式
            foreach (var s in wb.Sheets)
            {
                if (!P.Has(s.Part)) continue;
                bool isTarget = string.Equals(s.Part, o.SheetPart, StringComparison.OrdinalIgnoreCase);
                var d = isTarget ? sd.Doc : P.Xml(s.Part);
                ShiftSheetColumns(d, K, isTarget, s.Name, o.SheetName);
                if (!isTarget) P.SetXml(s.Part, d);
            }
            ShiftDefinedNames(P, o.SheetName, K);
            ShiftTables(P, o.SheetPart, K);
            ShiftComments(P, o.SheetPart, K);

            var doc = sd.Doc;
            var root = doc.DocumentElement;

            // 2) 查找图片
            var matches = new List<KeyValuePair<int, string>>();
            var missingSet = new HashSet<string>();
            foreach (var kv in codes)
            {
                string img = pics.Find(kv.Value);
                if (img == null) { if (missingSet.Add(kv.Value)) res.Missing.Add(Lang.MissingRow(kv.Value, kv.Key)); continue; }
                matches.Add(new KeyValuePair<int, string>(kv.Key, img));
            }
            res.Matched = matches.Count;

            // 3) 表头“图片”（样式沿用货号表头）
            var hdrCell = sd.Cell(o.HeaderRow, o.CodeCol);
            string hdrStyle = hdrCell != null && hdrCell.HasAttribute("s") ? hdrCell.GetAttribute("s") : null;
            var hdrRow = GetOrCreateRow(sd, doc, o.HeaderRow);
            SetTextCell(doc, hdrRow, o.HeaderRow, K, Lang.ImageColumnName, hdrStyle);

            // 4) 列宽、行高
            double colWidth = Math.Round(o.RowPt * 4.0 / 3.0 / 7.0 * 0.95, 2); // 让列宽（像素）接近行高（像素）
            SetColWidth(doc, root, K, colWidth);
            double colPx = Math.Floor(((256 * colWidth + Math.Floor(128.0 / 7)) / 256) * 7);
            var rowPx = new Dictionary<int, double>();
            foreach (var m in matches)
            {
                var r = GetOrCreateRow(sd, doc, m.Key);
                double cur = 0; double.TryParse(r.GetAttribute("ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out cur);
                double ht = Math.Max(cur, o.RowPt);
                r.SetAttribute("ht", ht.ToString(CultureInfo.InvariantCulture));
                r.SetAttribute("customHeight", "1");
                rowPx[m.Key] = ht * 96.0 / 72.0;
            }

            // 5) 准备绘图部件
            var sheetRels = P.Rels(o.SheetPart, true);
            XmlElement drawingEl = U.Kids(root).FirstOrDefault(x => x.LocalName == "drawing");
            string drawingPart = null;
            XmlDocument dr = null;
            if (drawingEl != null)
            {
                string rid = drawingEl.GetAttribute("id", U.RNS);
                foreach (XmlElement rr in U.Kids(sheetRels.DocumentElement))
                    if (rr.GetAttribute("Id") == rid) drawingPart = Pkg.ResolveTarget(o.SheetPart, rr.GetAttribute("Target"));
                if (drawingPart != null && P.Has(drawingPart))
                {
                    dr = P.Xml(drawingPart);
                    ShiftDrawingAnchors(dr, K);
                }
                else dr = null;
            }
            if (dr == null && matches.Count > 0)
            {
                int n = 1;
                while (P.Has("xl/drawings/drawing" + n + ".xml")) n++;
                drawingPart = "xl/drawings/drawing" + n + ".xml";
                dr = new XmlDocument();
                dr.PreserveWhitespace = true;
                dr.LoadXml("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<xdr:wsDr xmlns:xdr=\"" + XDR + "\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"></xdr:wsDr>");
                string rid = Pkg.AddRel(sheetRels, U.RNS + "/drawing", Pkg.RelativeTarget(o.SheetPart, drawingPart), false);
                drawingEl = doc.CreateElement("drawing", U.NS);
                drawingEl.SetAttribute("id", U.RNS, rid);
                XmlIns.InsertOrdered(root, drawingEl);
                P.EnsureOverrideContentType(drawingPart, "application/vnd.openxmlformats-officedocument.drawing+xml");
            }

            if (matches.Count > 0)
            {
                P.EnsureDefaultContentType("jpeg", "image/jpeg");
                var drels = P.Rels(drawingPart, true);
                int maxId = 1;
                foreach (XmlElement cp in dr.GetElementsByTagName("cNvPr", XDR).OfType<XmlElement>())
                { int id; if (int.TryParse(cp.GetAttribute("id"), out id) && id > maxId) maxId = id; }
                // 其它命名空间下的 cNvPr
                foreach (XmlElement cp in dr.SelectNodes("//*[local-name()='cNvPr']").OfType<XmlElement>())
                { int id; if (int.TryParse(cp.GetAttribute("id"), out id) && id > maxId) maxId = id; }

                var mediaCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                var ridCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                int picNo = 0;
                foreach (var m in matches)
                {
                    int w, h;
                    string media;
                    if (!mediaCache.TryGetValue(m.Value, out media))
                    {
                        byte[] data;
                        try { data = MakeThumb(m.Value, o.ThumbPx, out w, out h); }
                        catch (Exception ex) { res.Notes.Add(Lang.NoteImageReadFail(Path.GetFileName(m.Value), ex.Message)); res.Matched--; continue; }
                        media = P.UniqueMediaName("jpeg");
                        P.Set(media, data);
                        mediaCache[m.Value] = media;
                        sizeCache[media] = new[] { w, h };
                    }
                    w = sizeCache[media][0]; h = sizeCache[media][1];
                    string prid;
                    if (!ridCache.TryGetValue(media, out prid))
                    {
                        prid = Pkg.AddRel(drels, U.RNS + "/image", Pkg.RelativeTarget(drawingPart, media), false);
                        ridCache[media] = prid;
                    }
                    // 计算图片在单元格中的位置（保持比例、居中、留边距）
                    double cw = colPx * 9525, ch = rowPx[m.Key] * 9525;
                    double pad = 3 * 9525;
                    double availW = cw - 2 * pad, availH = ch - 2 * pad;
                    double sc = Math.Min(availW / w, availH / h);
                    double iw = w * sc, ih = h * sc;
                    double x1 = (cw - iw) / 2, y1 = (ch - ih) / 2;
                    picNo++;
                    string xml = "<xdr:oneCellAnchor xmlns:xdr=\"" + XDR + "\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"" + U.RNS + "\">" +
                        "<xdr:from><xdr:col>" + (K - 1) + "</xdr:col><xdr:colOff>" + (long)Math.Round(x1) + "</xdr:colOff><xdr:row>" + (m.Key - 1) + "</xdr:row><xdr:rowOff>" + (long)Math.Round(y1) + "</xdr:rowOff></xdr:from>" +
                        "<xdr:ext cx=\"" + (long)Math.Round(iw) + "\" cy=\"" + (long)Math.Round(ih) + "\"/>" +
                        "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"" + (++maxId) + "\" name=\"图片 " + picNo + "\" descr=\"" + XmlEscape(Path.GetFileName(m.Value)) + "\"/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>" +
                        "<xdr:blipFill><a:blip r:embed=\"" + prid + "\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>" +
                        "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + (long)Math.Round(iw) + "\" cy=\"" + (long)Math.Round(ih) + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>" +
                        "<xdr:clientData/></xdr:oneCellAnchor>";
                    var frag = dr.CreateDocumentFragment();
                    frag.InnerXml = xml;
                    dr.DocumentElement.AppendChild(frag);
                }
                P.SetXml(drawingPart, dr);
                P.SetXml(Pkg.RelsNameFor(drawingPart), drels);
            }
            else if (dr != null && drawingPart != null) P.SetXml(drawingPart, dr);

            P.SetXml(o.SheetPart, doc);
            P.SetXml(Pkg.RelsNameFor(o.SheetPart), sheetRels);
            DropCalcChain(P);
            string outPath = OutputPath(o.File, Lang.OutputNameSuffix);
            P.Save(outPath);
            res.Output = outPath;
            res.Notes.Add(Lang.NoteCompressed);
            return res;
        }
        static Dictionary<string, int[]> sizeCache = new Dictionary<string, int[]>(StringComparer.OrdinalIgnoreCase);

        static string XmlEscape(string s)
        {
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }

        static void SetColWidth(XmlDocument doc, XmlElement root, int K, double width)
        {
            XmlElement cols = U.Kids(root).FirstOrDefault(x => x.LocalName == "cols");
            if (cols == null)
            {
                cols = doc.CreateElement("cols", U.NS);
                XmlIns.InsertOrdered(root, cols);
            }
            // 找到覆盖 K 的定义，作为样式参考（优先左边相邻列）
            XmlElement cover = null, left = null;
            foreach (XmlElement c in U.Kids(cols))
            {
                int mn, mx;
                int.TryParse(c.GetAttribute("min"), out mn); int.TryParse(c.GetAttribute("max"), out mx);
                if (mn <= K && K <= mx) cover = c;
                if (mx == K - 1) left = c;
            }
            var newCol = doc.CreateElement("col", U.NS);
            var src = left ?? cover;
            if (src != null && src.HasAttribute("style")) newCol.SetAttribute("style", src.GetAttribute("style"));
            newCol.SetAttribute("min", K.ToString());
            newCol.SetAttribute("max", K.ToString());
            newCol.SetAttribute("width", width.ToString(CultureInfo.InvariantCulture));
            newCol.SetAttribute("customWidth", "1");
            if (cover != null)
            {
                int mn, mx;
                int.TryParse(cover.GetAttribute("min"), out mn); int.TryParse(cover.GetAttribute("max"), out mx);
                if (mn == K && mx == K) { cols.ReplaceChild(newCol, cover); return; }
                if (mn < K)
                {
                    var l = cover; l.SetAttribute("max", (K - 1).ToString());
                    if (mx > K)
                    {
                        var r = (XmlElement)cover.CloneNode(true);
                        r.SetAttribute("min", (K + 1).ToString()); r.SetAttribute("max", mx.ToString());
                        cols.InsertAfter(r, l);
                    }
                    cols.InsertAfter(newCol, l);
                    return;
                }
                // mn == K < mx
                cover.SetAttribute("min", (K + 1).ToString());
                cols.InsertBefore(newCol, cover);
                return;
            }
            // 按顺序插入
            XmlNode before = null;
            foreach (XmlElement c in U.Kids(cols))
            {
                int mn; int.TryParse(c.GetAttribute("min"), out mn);
                if (mn > K) { before = c; break; }
            }
            if (before != null) cols.InsertBefore(newCol, before); else cols.AppendChild(newCol);
        }
    }

}
