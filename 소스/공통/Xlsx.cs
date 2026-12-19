using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

// .xlsx reading and editing without Excel. Built for the UiPath conversions: it reads values the way UiPath's
// workbook Read Range does and edits a template the way Excel's copy/paste, delete row and fill color do.
namespace UiPathConv
{
    public class UserError : Exception { public UserError(string m) : base(m) { } }

    // One cell value as read: Text is what UiPath's value.ToString() gives, Number is set for numeric cells
    public class XVal
    {
        public string Text = ""; public double? Number; public string Formula;
        public bool Empty { get { return Text.Length == 0; } }
        public override string ToString() { return Text; }
    }

    // A sheet's values, 1-based row and column
    public class Grid
    {
        public readonly Dictionary<int, Dictionary<int, XVal>> Rows = new Dictionary<int, Dictionary<int, XVal>>();
        public int LastRow, LastCol;
        public XVal At(int r, int c) { Dictionary<int, XVal> row; XVal x; return Rows.TryGetValue(r, out row) && row.TryGetValue(c, out x) ? x : null; }
        public string S(int r, int c) { var x = At(r, c); return x == null ? "" : x.Text; }
        public void Set(int r, int c, XVal v)
        {
            Dictionary<int, XVal> row; if (!Rows.TryGetValue(r, out row)) Rows[r] = row = new Dictionary<int, XVal>(); row[c] = v;
            if (v.Text.Length > 0) { if (r > LastRow) LastRow = r; if (c > LastCol) LastCol = c; }
        }
    }

    public static class Ref
    {
        public static int Col(string a1) { int c = 0; foreach (char ch in a1) { char u = char.ToUpperInvariant(ch); if (u >= 'A' && u <= 'Z') c = c * 26 + (u - 'A' + 1); else if (u != '$') break; } return c; }
        public static int Row(string a1) { int i = 0; while (i < a1.Length && !char.IsDigit(a1[i])) i++; int r; return i < a1.Length && int.TryParse(a1.Substring(i), out r) ? r : 0; }
        public static string ColName(int c) { string s = ""; while (c > 0) { s = (char)('A' + (c - 1) % 26) + s; c = (c - 1) / 26; } return s; }
        public static string Name(int r, int c) { return ColName(c) + r; }

        // A cell reference outside quotes, not part of a name or function: $A$1, A1, $A1, A$1 (an optional sheet prefix ends in !)
        static readonly Regex CellRe = new Regex(@"(""[^""]*"")|(?<![A-Za-z0-9_.])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])");
        static readonly Regex SqrefRe = new Regex(@"(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})");

        // Copy/paste: relative parts move with the cell, $ parts stay (what Excel does when a formula is pasted)
        public static string Move(string f, int dr, int dc)
        {
            if (string.IsNullOrEmpty(f) || (dr == 0 && dc == 0)) return f;
            return CellRe.Replace(f, m =>
            {
                if (m.Groups[1].Success) return m.Value;
                int c = Col(m.Groups[3].Value), r = int.Parse(m.Groups[5].Value);
                if (m.Groups[2].Value != "$") c += dc; if (m.Groups[4].Value != "$") r += dr;
                if (c < 1 || r < 1) return "#REF!";
                return m.Groups[2].Value + ColName(c) + m.Groups[4].Value + r;
            });
        }

        // Delete row: every reference below the deleted row moves up one, $ or not; a reference to the row itself breaks
        public static string AfterDelete(string f, int deleted)
        {
            if (string.IsNullOrEmpty(f)) return f;
            return CellRe.Replace(f, m =>
            {
                if (m.Groups[1].Success) return m.Value;
                int r = int.Parse(m.Groups[5].Value);
                if (r < deleted) return m.Value; if (r == deleted) return "#REF!";
                return m.Groups[2].Value + m.Groups[3].Value + m.Groups[4].Value + (r - 1);
            });
        }

        // Same for a space separated list of ranges (merged cells, conditional formats); null when nothing is left
        public static string SqrefAfterDelete(string sqref, int deleted)
        {
            var parts = new List<string>();
            foreach (var p in sqref.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var ends = p.Split(':'); int r1 = Row(ends[0]), r2 = Row(ends[ends.Length - 1]);
                if (r1 == deleted && r2 == deleted) continue;
                Func<string, bool, string> fix = (a, isEnd) => { int r = Row(a); if (r > deleted || (r == deleted && isEnd)) r--; return SqrefRe.Replace(a, m => m.Groups[1].Value + m.Groups[2].Value + m.Groups[3].Value + r); };
                parts.Add(ends.Length == 1 ? fix(ends[0], false) : fix(ends[0], false) + ":" + fix(ends[1], true));
            }
            return parts.Count == 0 ? null : string.Join(" ", parts);
        }
    }

    public enum Paste { All, Formulas, Formats }

    public class Workbook : IDisposable
    {
        const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        readonly ZipArchive z; readonly FileStream fs; readonly bool edit;
        readonly Dictionary<string, string> sheetParts = new Dictionary<string, string>();   // sheet name -> zip entry
        readonly List<string> sheetOrder = new List<string>();
        List<string> shared; XmlDocument styles, workbook; readonly Dictionary<string, Sheet> open = new Dictionary<string, Sheet>();
        readonly Dictionary<string, int> fillCache = new Dictionary<string, int>();

        Workbook(string path, bool edit)
        {
            this.edit = edit;
            try
            {
                fs = edit ? new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None) : new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                z = new ZipArchive(fs, edit ? ZipArchiveMode.Update : ZipArchiveMode.Read);
            }
            catch (IOException e) { if (fs != null) fs.Dispose(); throw new UserError("파일을 열 수 없습니다. 엑셀에서 열려 있으면 닫고 다시 해 주세요.\n" + path + "\n(" + e.Message + ")"); }
            catch (InvalidDataException) { if (fs != null) fs.Dispose(); throw new UserError("xlsx 형식이 아닌 파일입니다: " + path); }
            var rels = new Dictionary<string, string>(); var rd = Load("xl/_rels/workbook.xml.rels");
            foreach (XmlElement n in rd.DocumentElement.ChildNodes.OfType<XmlElement>()) { var t = n.GetAttribute("Target"); rels[n.GetAttribute("Id")] = t.StartsWith("/") ? t.Substring(1) : "xl/" + t; }
            workbook = Load("xl/workbook.xml");
            foreach (XmlElement n in workbook.GetElementsByTagName("sheet", Main))
            {
                string rid = null; foreach (XmlAttribute a in n.Attributes) if (a.LocalName == "id") rid = a.Value;
                var name = n.GetAttribute("name"); sheetOrder.Add(name); if (rid != null && rels.ContainsKey(rid)) sheetParts[name] = rels[rid];
            }
        }

        public static Workbook Read(string path) { return new Workbook(path, false); }
        public static Workbook Edit(string path) { return new Workbook(path, true); }
        public IList<string> SheetNames { get { return sheetOrder; } }
        public bool HasSheet(string name) { return sheetParts.ContainsKey(name); }

        XmlDocument Load(string part)
        {
            var e = z.GetEntry(part); if (e == null) return null;
            var d = new XmlDocument { PreserveWhitespace = true }; using (var s = e.Open()) d.Load(s); return d;
        }

        void Put(string part, XmlDocument d)
        {
            var old = z.GetEntry(part); if (old != null) old.Delete();
            using (var s = z.CreateEntry(part, CompressionLevel.Optimal).Open())
            using (var w = XmlWriter.Create(s, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false })) d.Save(w);
        }

        List<string> Shared()
        {
            if (shared != null) return shared;
            shared = new List<string>(); var d = Load("xl/sharedStrings.xml"); if (d == null) return shared;
            foreach (XmlElement si in d.DocumentElement.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "si")) shared.Add(InlineText(si));
            return shared;
        }

        // Text of <si> or <is>: plain <t> plus rich text runs, phonetic hints left out
        static string InlineText(XmlElement e)
        {
            var sb = new StringBuilder();
            foreach (XmlElement k in e.ChildNodes.OfType<XmlElement>())
            {
                if (k.LocalName == "t") sb.Append(k.InnerText);
                else if (k.LocalName == "r") foreach (XmlElement t in k.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "t")) sb.Append(t.InnerText);
            }
            return sb.ToString();
        }

        string Part(string sheet)
        {
            string p; if (!sheetParts.TryGetValue(sheet, out p) || z.GetEntry(p) == null) throw new UserError("'" + sheet + "' 시트가 없습니다.");
            return p;
        }

        // Values of a whole sheet, cached results for formula cells
        public Grid Values(string sheet)
        {
            var g = new Grid(); var d = Load(Part(sheet)); var ss = Shared();
            var data = d.DocumentElement.ChildNodes.OfType<XmlElement>().First(x => x.LocalName == "sheetData");
            int rowNo = 0;
            foreach (XmlElement row in data.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "row"))
            {
                int r; rowNo = int.TryParse(row.GetAttribute("r"), out r) ? r : rowNo + 1; int colNo = 0;
                foreach (XmlElement c in row.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "c"))
                {
                    var a = c.GetAttribute("r"); colNo = a.Length > 0 ? Ref.Col(a) : colNo + 1;
                    var x = CellValue(c, ss); if (x != null) g.Set(rowNo, colNo, x);
                }
            }
            return g;
        }

        static XVal CellValue(XmlElement c, List<string> ss)
        {
            string t = c.GetAttribute("t"), v = null, f = null; XmlElement inl = null;
            foreach (XmlElement k in c.ChildNodes.OfType<XmlElement>()) { if (k.LocalName == "v") v = k.InnerText; else if (k.LocalName == "f") f = k.InnerText; else if (k.LocalName == "is") inl = k; }
            var x = new XVal { Formula = string.IsNullOrEmpty(f) ? null : f };
            if (t == "inlineStr") x.Text = inl == null ? "" : InlineText(inl);
            else if (v == null) return x.Formula == null ? null : x;
            else if (t == "s") { int i; x.Text = int.TryParse(v, out i) && i >= 0 && i < ss.Count ? ss[i] : ""; }
            else if (t == "b") x.Text = v == "1" ? "True" : "False";
            else if (t == "str" || t == "e") x.Text = v;
            else
            {
                double d; if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) { x.Number = d; x.Text = d.ToString("R", CultureInfo.InvariantCulture); } else x.Text = v;
            }
            return x;
        }

        public Sheet Sheet(string name)
        {
            if (!edit) throw new InvalidOperationException("read only");
            Sheet s; if (!open.TryGetValue(name, out s)) open[name] = s = new Sheet(this, name, Load(Part(name)));
            return s;
        }

        // Fill color the way UiPath's Set Range Color does it: the cell keeps its style, only the fill changes
        internal int WithFill(int xf, string argb)
        {
            var key = xf + "|" + argb; int found; if (fillCache.TryGetValue(key, out found)) return found;
            if (styles == null) styles = Load("xl/styles.xml");
            var root = styles.DocumentElement; Func<string, XmlElement> kid = n => root.ChildNodes.OfType<XmlElement>().FirstOrDefault(x => x.LocalName == n);
            var fills = kid("fills"); var cellXfs = kid("cellXfs");
            var fill = styles.CreateElement("fill", Main); var pf = styles.CreateElement("patternFill", Main); pf.SetAttribute("patternType", "solid");
            var fg = styles.CreateElement("fgColor", Main); fg.SetAttribute("rgb", argb); var bg = styles.CreateElement("bgColor", Main); bg.SetAttribute("indexed", "64");
            pf.AppendChild(fg); pf.AppendChild(bg); fill.AppendChild(pf); fills.AppendChild(fill);
            int fillId = fills.ChildNodes.OfType<XmlElement>().Count() - 1; fills.SetAttribute("count", (fillId + 1).ToString());
            var xfs = cellXfs.ChildNodes.OfType<XmlElement>().ToList();
            var copy = (XmlElement)(xf < xfs.Count ? xfs[xf] : xfs[0]).CloneNode(true); copy.SetAttribute("fillId", fillId.ToString()); copy.SetAttribute("applyFill", "1");
            cellXfs.AppendChild(copy); int id = xfs.Count; cellXfs.SetAttribute("count", (id + 1).ToString());
            fillCache[key] = id; return id;
        }

        // Defined names (print area, print titles) of a sheet follow a deleted row
        internal void NamesAfterDelete(string sheet, int deleted)
        {
            int idx = sheetOrder.IndexOf(sheet);
            foreach (XmlElement n in workbook.GetElementsByTagName("definedName", Main))
            {
                var local = n.GetAttribute("localSheetId"); var text = n.InnerText;
                bool mine = local == idx.ToString() || text.Contains(sheet + "!") || text.Contains("'" + sheet + "'!");
                if (!mine) continue;
                n.InnerText = Regex.Replace(text, @"(!\$?[A-Z]{0,3}\$?)(\d+)(:\$?[A-Z]{0,3}\$?)(\d+)|(!\$?[A-Z]{1,3}\$?)(\d+)", m =>
                {
                    Func<int, bool, int> fix = (r, end) => r > deleted || (r == deleted && end) ? r - 1 : r;
                    if (m.Groups[2].Success) return m.Groups[1].Value + fix(int.Parse(m.Groups[2].Value), false) + m.Groups[3].Value + fix(int.Parse(m.Groups[4].Value), true);
                    return m.Groups[5].Value + fix(int.Parse(m.Groups[6].Value), false);
                });
            }
        }

        public void Save()
        {
            foreach (var s in open.Values) { s.Finish(); Put(Part(s.Name), s.Doc); }
            if (styles != null) Put("xl/styles.xml", styles);
            // Pasted formulas have no stored results, so Excel must calculate everything when the file opens
            var calc = workbook.GetElementsByTagName("calcPr", Main).OfType<XmlElement>().FirstOrDefault();
            if (calc == null)
            {
                calc = workbook.CreateElement("calcPr", Main);
                var after = workbook.DocumentElement.ChildNodes.OfType<XmlElement>().LastOrDefault(x => x.LocalName == "sheets" || x.LocalName == "functionGroups" || x.LocalName == "externalReferences" || x.LocalName == "definedNames");
                if (after != null) workbook.DocumentElement.InsertAfter(calc, after); else workbook.DocumentElement.AppendChild(calc);
            }
            calc.SetAttribute("fullCalcOnLoad", "1");
            Put("xl/workbook.xml", workbook);
            var chain = z.GetEntry("xl/calcChain.xml");   // a stale calculation chain makes Excel report damage
            if (chain != null)
            {
                chain.Delete();
                foreach (var part in new[] { "[Content_Types].xml", "xl/_rels/workbook.xml.rels" })
                {
                    var d = Load(part); bool changed = false;
                    foreach (var n in d.DocumentElement.ChildNodes.OfType<XmlElement>().Where(x => (x.GetAttribute("PartName") + x.GetAttribute("Target")).EndsWith("calcChain.xml")).ToList()) { d.DocumentElement.RemoveChild(n); changed = true; }
                    if (changed) Put(part, d);
                }
            }
        }

        public void Dispose() { try { z.Dispose(); } finally { fs.Dispose(); } }
    }

    // One worksheet being edited. Cells are kept in the file's own XML so everything not touched stays as it was.
    public class Sheet
    {
        readonly Workbook wb; public readonly string Name; internal readonly XmlDocument Doc; readonly string ns; readonly XmlElement data;
        readonly SortedDictionary<int, XmlElement> rows = new SortedDictionary<int, XmlElement>();
        readonly Dictionary<long, XmlElement> cells = new Dictionary<long, XmlElement>();
        static long Key(int r, int c) { return (long)r * 20000 + c; }

        internal Sheet(Workbook wb, string name, XmlDocument d)
        {
            this.wb = wb; Name = name; Doc = d; ns = d.DocumentElement.NamespaceURI;
            data = d.DocumentElement.ChildNodes.OfType<XmlElement>().First(x => x.LocalName == "sheetData");
            int rowNo = 0;
            foreach (XmlElement row in data.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "row").ToList())
            {
                int r; rowNo = int.TryParse(row.GetAttribute("r"), out r) ? r : rowNo + 1; row.SetAttribute("r", rowNo.ToString()); row.RemoveAttribute("spans"); rows[rowNo] = row; int colNo = 0;
                foreach (XmlElement c in row.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "c"))
                {
                    var a = c.GetAttribute("r"); colNo = a.Length > 0 ? Ref.Col(a) : colNo + 1; c.SetAttribute("r", Ref.Name(rowNo, colNo)); cells[Key(rowNo, colNo)] = c;
                }
            }
            ExpandShared();
        }

        XmlElement Kid(XmlElement e, string n) { return e.ChildNodes.OfType<XmlElement>().FirstOrDefault(x => x.LocalName == n); }

        // A shared formula is stored once for a block of cells; write it out in every cell so cells can be copied one by one
        void ExpandShared()
        {
            var masters = new Dictionary<string, KeyValuePair<long, string>>();
            foreach (var kv in cells)
            {
                var f = Kid(kv.Value, "f"); if (f == null || f.GetAttribute("t") != "shared" || f.InnerText.Length == 0) continue;
                masters[f.GetAttribute("si")] = new KeyValuePair<long, string>(kv.Key, f.InnerText);
            }
            foreach (var kv in cells)
            {
                var f = Kid(kv.Value, "f"); if (f == null || f.GetAttribute("t") != "shared") continue;
                KeyValuePair<long, string> m; if (!masters.TryGetValue(f.GetAttribute("si"), out m)) continue;
                int r = (int)(kv.Key / 20000), c = (int)(kv.Key % 20000), mr = (int)(m.Key / 20000), mc = (int)(m.Key % 20000);
                var text = Ref.Move(m.Value, r - mr, c - mc); f.RemoveAllAttributes(); f.InnerText = text;
            }
        }

        XmlElement RowEl(int r)
        {
            XmlElement row; if (rows.TryGetValue(r, out row)) return row;
            row = Doc.CreateElement("row", ns); row.SetAttribute("r", r.ToString());
            var next = rows.Keys.Where(k => k > r).Select(k => rows[k]).FirstOrDefault();
            if (next != null) data.InsertBefore(row, next); else data.AppendChild(row);
            rows[r] = row; return row;
        }

        public XmlElement Cell(int r, int c, bool create)
        {
            XmlElement cell; if (cells.TryGetValue(Key(r, c), out cell) || !create) return cell;
            var row = RowEl(r); cell = Doc.CreateElement("c", ns); cell.SetAttribute("r", Ref.Name(r, c));
            var next = row.ChildNodes.OfType<XmlElement>().FirstOrDefault(x => x.LocalName == "c" && Ref.Col(x.GetAttribute("r")) > c);
            if (next != null) row.InsertBefore(cell, next); else row.AppendChild(cell);
            // A new cell takes the row's own style, as Excel does
            if (row.GetAttribute("customFormat") == "1" && row.HasAttribute("s")) cell.SetAttribute("s", row.GetAttribute("s"));
            cells[Key(r, c)] = cell; return cell;
        }

        public int Style(int r, int c) { var x = Cell(r, c, false); int s; return x != null && int.TryParse(x.GetAttribute("s"), out s) ? s : 0; }
        public void SetStyle(int r, int c, int s) { var x = Cell(r, c, true); if (s == 0) x.RemoveAttribute("s"); else x.SetAttribute("s", s.ToString()); }

        void ClearContent(XmlElement c)
        {
            foreach (var k in c.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "f" || x.LocalName == "v" || x.LocalName == "is").ToList()) c.RemoveChild(k);
            c.RemoveAttribute("t"); c.RemoveAttribute("cm"); c.RemoveAttribute("vm");
        }

        // null clears the value, a string is written as text ("" too: UiPath's Write Range leaves an empty text there),
        // a number as a number rounded to 15 significant digits, as Excel does with every number written into a cell
        public void SetValue(int r, int c, object v)
        {
            var cell = Cell(r, c, v != null); if (cell == null) return; ClearContent(cell);
            if (v == null || v is DBNull) return;
            if (v is string)
            {
                var s = (string)v;
                cell.SetAttribute("t", "inlineStr"); var i = Doc.CreateElement("is", ns); var t = Doc.CreateElement("t", ns);
                t.InnerText = s; if (s.Trim() != s || s.Contains("\n")) t.SetAttribute("xml:space", "preserve"); i.AppendChild(t); cell.AppendChild(i);
                return;
            }
            var e = Doc.CreateElement("v", ns); e.InnerText = Excel15(Convert.ToDouble(v, CultureInfo.InvariantCulture)).ToString("R", CultureInfo.InvariantCulture); cell.AppendChild(e);
        }

        static double Excel15(double d)
        {
            if (d == 0 || double.IsNaN(d) || double.IsInfinity(d)) return d;
            return double.Parse(d.ToString("G15", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
        }

        public void SetFormula(int r, int c, string formula)
        {
            var cell = Cell(r, c, true); ClearContent(cell);
            var f = Doc.CreateElement("f", ns); f.InnerText = formula.StartsWith("=") ? formula.Substring(1) : formula; cell.AppendChild(f);
        }

        class Snap { public int Style; public XmlElement Content; public bool Exists; }

        // Excel's Copy + Paste Special. A destination that is a whole multiple of the source is filled by repeating it,
        // otherwise the source is pasted once at the destination's top left. dest may list several areas.
        public void Copy(string source, string dest, Paste mode)
        {
            int sr1, sc1, sr2, sc2; Area(source, out sr1, out sc1, out sr2, out sc2);
            int h = sr2 - sr1 + 1, w = sc2 - sc1 + 1; var snap = new Snap[h, w];
            for (int i = 0; i < h; i++) for (int j = 0; j < w; j++)
            {
                var x = Cell(sr1 + i, sc1 + j, false); int s; snap[i, j] = new Snap { Exists = x != null, Style = x != null && int.TryParse(x.GetAttribute("s"), out s) ? s : 0, Content = x == null ? null : (XmlElement)x.CloneNode(true) };
            }
            foreach (var part in dest.Split(','))
            {
                int dr1, dc1, dr2, dc2; Area(part.Trim(), out dr1, out dc1, out dr2, out dc2);
                int dh = dr2 - dr1 + 1, dw = dc2 - dc1 + 1;
                if (dh % h != 0 || dw % w != 0) { dh = h; dw = w; }
                for (int i = 0; i < dh; i++) for (int j = 0; j < dw; j++)
                {
                    var src = snap[i % h, j % w]; int r = dr1 + i, c = dc1 + j;
                    if (mode != Paste.Formulas) { if (src.Exists || Cell(r, c, false) != null) SetStyle(r, c, src.Style); }
                    if (mode == Paste.Formats) continue;
                    var cell = Cell(r, c, src.Exists && src.Content.HasChildNodes); if (cell == null) continue; ClearContent(cell);
                    if (!src.Exists) continue;
                    int fromR = sr1 + i % h, fromC = sc1 + j % w;
                    foreach (XmlElement k in src.Content.ChildNodes.OfType<XmlElement>())
                    {
                        if (k.LocalName == "f")
                        {
                            var f = Doc.CreateElement("f", ns); f.InnerText = Ref.Move(k.InnerText, r - fromR, c - fromC);
                            // An array formula (a dynamic array one in new Excel, cm="1") stays an array formula, as Excel pastes it
                            if (k.GetAttribute("t") == "array") { f.SetAttribute("t", "array"); f.SetAttribute("ref", Ref.Move(k.GetAttribute("ref").Length > 0 ? k.GetAttribute("ref") : Ref.Name(fromR, fromC), r - fromR, c - fromC)); }
                            cell.AppendChild(f);
                            if (src.Content.HasAttribute("cm")) cell.SetAttribute("cm", src.Content.GetAttribute("cm"));
                        }
                        else if (k.LocalName == "v" || k.LocalName == "is") cell.AppendChild(Doc.ImportNode(k, true));
                    }
                    if (Kid(cell, "f") != null) { var v = Kid(cell, "v"); if (v != null) cell.RemoveChild(v); }   // results are recalculated on open
                    else { var t = src.Content.GetAttribute("t"); if (t.Length > 0) cell.SetAttribute("t", t); }
                }
            }
        }

        static void Area(string a, out int r1, out int c1, out int r2, out int c2)
        {
            var p = a.Replace("$", "").Split(':'); r1 = Ref.Row(p[0]); c1 = Ref.Col(p[0]); r2 = p.Length > 1 ? Ref.Row(p[1]) : r1; c2 = p.Length > 1 ? Ref.Col(p[1]) : c1;
            if (r2 < r1) { var t = r1; r1 = r2; r2 = t; } if (c2 < c1) { var t = c1; c1 = c2; c2 = t; }   // Excel reads A7:L6 as A6:L7
            if (r1 < 1 || c1 < 1) throw new ArgumentException("잘못된 범위: " + a);
        }

        public void Fill(string range, string argb)
        {
            int r1, c1, r2, c2; Area(range, out r1, out c1, out r2, out c2);
            for (int r = r1; r <= r2; r++) for (int c = c1; c <= c2; c++) SetStyle(r, c, wb.WithFill(Style(r, c), argb));
        }

        // Excel's Delete row: rows below move up and every reference follows them
        public void DeleteRow(int r)
        {
            XmlElement gone; if (rows.TryGetValue(r, out gone)) data.RemoveChild(gone);
            var moved = rows.Where(kv => kv.Key > r).OrderBy(kv => kv.Key).ToList(); rows.Remove(r);
            foreach (var kv in moved) rows.Remove(kv.Key);
            var newCells = new Dictionary<long, XmlElement>();
            foreach (var kv in cells) { int cr = (int)(kv.Key / 20000), cc = (int)(kv.Key % 20000); if (cr == r) continue; if (cr > r) { cr--; kv.Value.SetAttribute("r", Ref.Name(cr, cc)); } newCells[Key(cr, cc)] = kv.Value; }
            cells.Clear(); foreach (var kv in newCells) cells[kv.Key] = kv.Value;
            foreach (var kv in moved) { kv.Value.SetAttribute("r", (kv.Key - 1).ToString()); rows[kv.Key - 1] = kv.Value; }
            foreach (var c in cells.Values)
            {
                var f = Kid(c, "f"); if (f == null) continue; f.InnerText = Ref.AfterDelete(f.InnerText, r);
                if (f.HasAttribute("ref")) { var a = Ref.SqrefAfterDelete(f.GetAttribute("ref"), r); if (a != null) f.SetAttribute("ref", a); }
            }

            foreach (XmlElement e in Doc.DocumentElement.GetElementsByTagName("*").OfType<XmlElement>().ToList())
            {
                if (e.LocalName == "mergeCell" || e.LocalName == "hyperlink")
                {
                    var v = Ref.SqrefAfterDelete(e.GetAttribute("ref"), r); if (v == null) e.ParentNode.RemoveChild(e); else e.SetAttribute("ref", v);
                }
                else if (e.LocalName == "conditionalFormatting" || e.LocalName == "dataValidation" || e.LocalName == "selection")
                {
                    var v = Ref.SqrefAfterDelete(e.GetAttribute("sqref"), r); if (v == null) e.ParentNode.RemoveChild(e); else e.SetAttribute("sqref", v);
                    if (e.LocalName == "selection" && e.HasAttribute("activeCell")) { var a = Ref.SqrefAfterDelete(e.GetAttribute("activeCell"), r); if (a == null) e.RemoveAttribute("activeCell"); else e.SetAttribute("activeCell", a); }
                }
                else if (e.LocalName == "formula" && e.ParentNode != null && ((XmlElement)e.ParentNode).LocalName == "cfRule") e.InnerText = Ref.AfterDelete(e.InnerText, r);
                else if (e.LocalName == "pane")
                {
                    int y; if (e.GetAttribute("state").StartsWith("frozen") && int.TryParse(e.GetAttribute("ySplit"), out y) && y >= r) e.SetAttribute("ySplit", (y - 1).ToString());
                    if (e.HasAttribute("topLeftCell")) { var a = Ref.SqrefAfterDelete(e.GetAttribute("topLeftCell"), r); if (a != null) e.SetAttribute("topLeftCell", a); }
                }
            }
            foreach (var m in Doc.DocumentElement.ChildNodes.OfType<XmlElement>().Where(x => x.LocalName == "mergeCells").ToList()) { int n = m.ChildNodes.OfType<XmlElement>().Count(); if (n == 0) Doc.DocumentElement.RemoveChild(m); else m.SetAttribute("count", n.ToString()); }
            wb.NamesAfterDelete(Name, r);
        }

        internal void Finish()
        {
            foreach (var row in rows.Values.Where(x => !x.HasChildNodes && x.Attributes.Count == 1).ToList()) { data.RemoveChild(row); }
            var dim = Doc.DocumentElement.ChildNodes.OfType<XmlElement>().FirstOrDefault(x => x.LocalName == "dimension");
            if (dim != null && cells.Count > 0)
            {
                int maxR = cells.Keys.Max(k => (int)(k / 20000)), maxC = cells.Keys.Max(k => (int)(k % 20000)), minR = cells.Keys.Min(k => (int)(k / 20000)), minC = cells.Keys.Min(k => (int)(k % 20000));
                dim.SetAttribute("ref", Ref.Name(minR, minC) + ":" + Ref.Name(maxR, maxC));
            }
        }
    }
}
