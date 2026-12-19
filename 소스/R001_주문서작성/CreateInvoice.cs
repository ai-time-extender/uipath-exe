using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

// R001_CreateInvoice 1.0.3 (주문서 작성), Processes/Excel/Excel_CreateInoice.xaml, step by step.
// Each block names the UiPath sequence it replaces. Output matches UiPath's, except that
// (1) GUIDE rows without TUBE rows no longer stop the run and (2) the result is always .xlsx.
namespace UiPathConv
{
    public static class CreateInvoice
    {
        // GetConfig.cs "Product types" (order matters: it is the order of the blocks in the result)
        public static readonly string[] ProductTypes = { "WIRE", "TERMINAL", "HOUSING", "COVER", "TUBE", "GUIDE", "TAPE", "TIE", "LABEL", "CORE", "FOAM-PE", "SENSOR", "BAND", "기타자재", "SPONGE" };
        // GetConfig.cs "Invoice template": the result's columns A to L
        public static readonly string[] Columns = { "란", "행", "종류+규격", "모델", "소요량", "단위", "단가 화폐", "단가", "금액 화폐", "금액", "소요량 합계", "금액 합계" };
        const int Block = 0, Line = 1, Kind = 2, Model = 3, Qty = 4, Unit = 5, PriceCur = 6, Price = 7, AmountCur = 8, Amount = 9, QtySum = 10, AmountSum = 11;
        public const string TemplateName = "InvoiceTemplate.xlsx";

        public static string Run(string resourcePath, string templatePath, Action<string> log)
        {
            if (!File.Exists(resourcePath)) throw new UserError("파일이 없습니다: " + resourcePath);
            log("원본 파일: " + resourcePath);
            string firstSheet; Grid sheet;

            // Get resource data: first sheet, read without headers
            using (var wb = Workbook.Read(ExcelCom.AsXlsx(resourcePath, log))) { firstSheet = wb.SheetNames[0]; sheet = wb.Values(firstSheet); }
            log("첫 번째 시트: " + firstSheet);

            // Get data start row, column: the first row with a cell that is exactly "EA"; data starts one row up, two columns left
            int eaRow = 0, eaCol = 0;
            for (int r = 1; r <= sheet.LastRow && eaRow == 0; r++) for (int c = 1; c <= sheet.LastCol; c++) if (sheet.S(r, c) == "EA") { eaRow = r; eaCol = c; break; }
            if (eaRow == 0) throw new UserError("값이 'EA'인 셀을 찾지 못했습니다. (Failed finding ea cell)");
            int startRow = eaRow - 1, startCol = eaCol - 2;
            if (startRow < 1 || startCol < 1) throw new UserError("'EA' 셀(" + Ref.Name(eaRow, eaCol) + ")이 너무 위쪽이나 왼쪽에 있어 데이터 시작 위치를 정할 수 없습니다.");
            log("데이터 시작 셀: " + Ref.Name(startRow, startCol));

            // Get raw data: 7 columns from the start cell; a row with an empty 금액 names the model of the rows under it
            var raw = new List<object[]>(); string modelName = null;
            for (int r = startRow; r <= sheet.LastRow; r++)
            {
                Func<int, XVal> at = i => sheet.At(r, startCol + i) ?? new XVal();
                if (at(0).Text.StartsWith("TOTAL")) break;
                if (string.IsNullOrWhiteSpace(at(6).Text)) { modelName = "/" + at(0).Text; continue; }
                var row = new object[Columns.Length];
                row[Kind] = at(0).Text; row[Model] = modelName; row[Qty] = Num(at(1), true, "소요량", r, startCol + 1);
                row[Unit] = at(2).Text; row[PriceCur] = at(3).Text; row[Price] = Num(at(4), false, "단가", r, startCol + 4);
                row[AmountCur] = at(5).Text; row[Amount] = Num(at(6), false, "금액", r, startCol + 6);
                raw.Add(row);
            }
            log("자재 행 " + raw.Count + "개");
            var models = raw.Select(x => Str(x[Model])).Distinct().ToList();

            // Get data of each product type (Dictionary keeps the order in which keys were first added)
            var keys = new List<string>(); var pairs = new Dictionary<string, List<object[]>>();
            Action<string, List<object[]>> set = (k, v) => { if (!pairs.ContainsKey(k)) keys.Add(k); pairs[k] = v; };
            Func<List<object[]>, List<object[]>> byModel = l => l.OrderBy(x => models.IndexOf(Str(x[Model]))).ToList();   // OrderBy is stable, like LINQ in UiPath
            foreach (var pt in ProductTypes)
            {
                // UiPath compares with "TUBE " (trailing space), so only TAPE is created in advance. Kept as it is:
                // an empty TAPE block still gets a 0 subtotal row and uses up a 란 number, exactly as UiPath does.
                if (pt == "TUBE " || pt == "TAPE") set(pt, new List<object[]>());
                var rows = raw.Where(x => pt == "기타자재" ? !ProductTypes.Any(p => Str(x[Kind]).StartsWith(p)) : Str(x[Kind]).StartsWith(pt)).ToList();
                if (rows.Count == 0) continue;
                if (pt == "GUIDE")
                {
                    if (!pairs.ContainsKey("TUBE")) set("TUBE", new List<object[]>());   // UiPath stops here with an error (no TUBE rows)
                    pairs["TUBE"].AddRange(rows.Select(Clone)); pairs["TUBE"] = byModel(pairs["TUBE"]); continue;
                }
                if (pt == "TIE") { pairs["TAPE"].AddRange(rows.Select(Clone)); pairs["TAPE"] = byModel(pairs["TAPE"]); continue; }
                set(pt, rows.Select(Clone).ToList());
            }

            // Set block, line: a new 란 per product type (per item for 기타자재), at most 99 lines per 란, a subtotal per block
            var result = new List<object[]>(); int blockNum = 0, lineNum = 0;
            foreach (var key in keys)
            {
                var rows = pairs[key]; bool etc = key == "기타자재";
                if (!etc) { blockNum++; lineNum = 0; }
                foreach (var row in rows)
                {
                    if (etc)
                    {
                        blockNum++; lineNum = 1; row[Block] = blockNum.ToString("00"); row[Line] = lineNum.ToString("00");
                        var total = new object[Columns.Length]; total[QtySum] = row[Qty]; total[AmountSum] = row[Amount];
                        result.Add(row); result.Add(total);
                    }
                    else
                    {
                        lineNum++; if (lineNum == 100) { blockNum++; lineNum = 1; }
                        row[Block] = blockNum.ToString("00"); row[Line] = lineNum.ToString("00");
                    }
                }
                if (!etc)
                {
                    result.AddRange(rows);
                    var total = new object[Columns.Length];
                    total[QtySum] = rows.Aggregate(0.0, (s, x) => s + Convert.ToDouble(x[Qty]));
                    total[AmountSum] = rows.Aggregate(0.0, (s, x) => s + Convert.ToDouble(x[Amount]));
                    result.Add(total);
                }
            }

            // Total sum
            var grand = new object[Columns.Length]; grand[Kind] = "총합계";
            grand[QtySum] = result.Aggregate(0.0, (s, x) => s + (x[QtySum] == null ? 0 : Convert.ToDouble(x[QtySum])));
            grand[AmountSum] = result.Aggregate(0.0, (s, x) => s + (x[AmountSum] == null ? 0 : Convert.ToDouble(x[AmountSum])));
            result.Add(grand);

            // Save result: copy the template, write the table to Sheet1 from A1 with the column names, color full 란 (line 99) yellow
            var resultPath = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(resourcePath)), Path.GetFileNameWithoutExtension(resourcePath) + "_변환결과.xlsx");
            File.Copy(templatePath, resultPath, true); File.SetAttributes(resultPath, FileAttributes.Normal);
            using (var wb = Workbook.Edit(resultPath))
            {
                var ws = wb.Sheet("Sheet1");
                for (int c = 0; c < Columns.Length; c++) ws.SetValue(1, c + 1, Columns[c]);
                for (int i = 0; i < result.Count; i++) for (int c = 0; c < Columns.Length; c++) ws.SetValue(i + 2, c + 1, result[i][c] ?? "");   // empty cells hold "" as in UiPath's result
                for (int i = 0; i < result.Count; i++) if (Str(result[i][Line]) == "99") ws.Fill(string.Format("A{0}:L{0}", i + 2), "FFFFFF00");
                wb.Save();
            }
            log("결과 행 " + result.Count + "개, 란 " + blockNum + "개");
            log("결과 파일: " + resultPath);
            return resultPath;
        }

        static object[] Clone(object[] x) { return (object[])x.Clone(); }
        static string Str(object o) { return o == null ? "" : Convert.ToString(o, CultureInfo.InvariantCulture); }

        // CDbl in UiPath: a number cell as it is, text that reads as a number is converted, anything else stops the run
        static object Num(XVal v, bool required, string what, int r, int c)
        {
            if (v.Number.HasValue) return v.Number.Value;
            if (v.Text.Length == 0) { if (required) throw new UserError(Ref.Name(r, c) + " 셀의 " + what + "이 비어 있습니다."); return null; }
            double d;
            if (double.TryParse(v.Text, NumberStyles.Any, CultureInfo.CurrentCulture, out d) || double.TryParse(v.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out d)) return d;
            throw new UserError(Ref.Name(r, c) + " 셀의 " + what + "이 숫자가 아닙니다: " + v.Text);
        }
    }
}
