using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

// R002_CreateInventoryBalance 1.0.6 (해외임가공 잔량관리), Processes/Excel/Excel_CreateInventoryBalance.xaml, step by step.
// Each block names the UiPath sequence it replaces. The copy/paste steps do what Excel does when UiPath pastes.
// Differences from UiPath: the two pastes that stop UiPath when there is nothing to mark are skipped instead
// (same fix as R002_fix/Excel_CreateInventoryBalance.xaml), and the result is always .xlsx.
namespace UiPathConv
{
    public static class CreateInventoryBalance
    {
        public const string TemplateName = "InventoryBalanceTemplate.xlsx";
        static readonly string[] Removed = { "단가 화폐", "단가", "금액 화폐", "금액", "소요량 합계", "금액 합계" };
        // Color models: Color.Yellow, Color.Orange, Color.LightGray, Color.LightGreen
        static readonly string[] ModelColors = { "FFFFFF00", "FFFFA500", "FFD3D3D3", "FF90EE90" };
        const int DummyRow = 1;   // Delete Rows 'Bold row': position 1 of the whole sheet

        public static string Run(string invoicePath, string modelFolder, string templatePath, Action<string> log)
        {
            if (!File.Exists(invoicePath)) throw new UserError("인보이스 파일이 없습니다: " + invoicePath);
            if (!Directory.Exists(modelFolder)) throw new UserError("모델 폴더가 없습니다: " + modelFolder);
            log("인보이스: " + invoicePath); log("모델 폴더: " + modelFolder);

            // Get invoice data: Sheet1 with headers, drop the price columns, drop the last two rows (last subtotal and 총합계)
            List<string> cols; var inv = new List<XVal[]>();
            using (var wb = Workbook.Read(ExcelCom.AsXlsx(invoicePath, log)))
            {
                var g = wb.Values("Sheet1");
                var all = Enumerable.Range(1, Math.Max(g.LastCol, 1)).Select(c => g.S(1, c)).ToList();
                foreach (var name in Removed) if (!all.Contains(name)) throw new UserError("인보이스 Sheet1 1행에 '" + name + "' 열이 없습니다.");
                var keep = Enumerable.Range(0, all.Count).Where(i => !Removed.Contains(all[i])).ToList(); cols = keep.Select(i => all[i]).ToList();
                for (int r = 2; r <= g.LastRow; r++) inv.Add(keep.Select(i => g.At(r, i + 1) ?? new XVal()).ToArray());
            }
            foreach (var need in new[] { "행", "모델", "소요량" }) if (!cols.Contains(need)) throw new UserError("인보이스 Sheet1 1행에 '" + need + "' 열이 없습니다.");
            if (inv.Count == 0) throw new UserError("인보이스에 데이터가 없습니다. (Empty invoice)");
            if (inv.Count < 2) throw new UserError("인보이스 데이터가 2행보다 적어 소계와 총합계 행을 지울 수 없습니다.");
            inv.RemoveAt(inv.Count - 1); inv.RemoveAt(inv.Count - 1);
            int cLine = cols.IndexOf("행"), cModel = cols.IndexOf("모델"), cQty = cols.IndexOf("소요량"), n = inv.Count;
            Func<int, string> model = i => inv[i][cModel].Text;
            log("인보이스 행 " + n + "개 (마지막 소계, 총합계 제외)");

            // Get model data: quantity in D2 of the sheet named after the model, in the first .xlsx whose name starts with the model
            var files = Directory.GetFiles(modelFolder, "*.xlsx").OrderBy(f => Path.GetFileName(f), StringComparer.OrdinalIgnoreCase).ToList();
            var models = inv.Where(r => !string.IsNullOrWhiteSpace(r[cModel].Text)).Select(r => r[cModel].Text.Replace("/", string.Empty)).Distinct().ToList();
            var qty = new List<double>();
            foreach (var m in models)
            {
                var hits = files.Where(f => Path.GetFileName(f).StartsWith(m)).ToList();
                if (hits.Count == 0) throw new UserError("지정하신 폴더에 다음의 모델 파일이 없습니다.: " + m);
                if (hits.Count > 1) log("주의: 모델 " + m + "에 맞는 파일이 " + hits.Count + "개입니다. UiPath처럼 첫 번째 파일을 씁니다: " + string.Join(", ", hits.Select(Path.GetFileName)));
                XVal d2;
                using (var wb = Workbook.Read(hits[0]))
                {
                    if (!wb.HasSheet(m)) throw new UserError(Path.GetFileName(hits[0]) + " 파일에 '" + m + "' 시트가 없습니다.");
                    d2 = wb.Values(m).At(2, 4) ?? new XVal();
                }
                qty.Add(Num(d2, Path.GetFileName(hits[0]) + "의 " + m + "!D2 (모델 수량)"));
                log("모델 " + (qty.Count) + ". " + m + " 수량 " + qty.Last().ToString(CultureInfo.InvariantCulture) + " (" + Path.GetFileName(hits[0]) + ")");
            }

            // Copy template file
            var reportPath = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(invoicePath)), Path.GetFileNameWithoutExtension(invoicePath) + "_잔량관리.xlsx");
            File.Copy(templatePath, reportPath, true); File.SetAttributes(reportPath, FileAttributes.Normal);

            using (var wb = Workbook.Edit(reportPath))
            {
                var ws = wb.Sheet("Sheet1");

                // Model: NO, 모델명, 수량 from P7, formats of P7:S7 down
                for (int i = 0; i < models.Count; i++) { ws.SetValue(7 + i, 16, i + 1); ws.SetValue(7 + i, 17, Typed(models[i])); ws.SetValue(7 + i, 18, qty[i]); }
                ws.Copy("P7:S7", "P7:S" + (models.Count + 6), Paste.Formats);

                // Use per product: 소요량 / model quantity in column O, empty where there is no model
                for (int i = 0; i < n; i++)
                {
                    var m = model(i).Replace("/", string.Empty);
                    ws.SetValue(7 + i, 15, string.IsNullOrWhiteSpace(m) ? (object)null : Num(inv[i][cQty], "인보이스 " + (i + 2) + "행 소요량") / qty[models.IndexOf(m)]);
                }
                ws.Copy("O7", "O7:O" + (n + 6), Paste.Formats);

                // Inventory balance: the invoice from C7, formats of A7:L7 and formulas of J7:L7 down
                for (int i = 0; i < n; i++) for (int j = 0; j < cols.Count; j++) { var v = inv[i][j]; ws.SetValue(7 + i, 3 + j, v.Number.HasValue ? (object)v.Number.Value : Typed(v.Text)); }
                ws.Copy("A7:L7", "A7:L" + (n + 6), Paste.Formats);
                ws.Copy("J7:L7", "J7:L" + (n + 6), Paste.Formulas);

                // Mark 99, 01: where a 란 is full (line 99 followed by line 01) both rows get the formats of row 1
                var mark = Enumerable.Range(0, Math.Max(n - 1, 0)).Where(i => inv[i][cLine].Text == "99" && inv[i + 1][cLine].Text == "01").SelectMany(i => new[] { i, i + 1 }).Distinct().ToList();
                if (mark.Count > 0) ws.Copy("A1:L1", string.Join(",", mark.Select(i => "A" + (i + 7))), Paste.Formats);
                log("꽉 찬 란 표시 " + mark.Count / 2 + "곳");

                // Use for group: between the subtotal rows (no model), per model: M7:N7 into the model's first row,
                // and 금일 사용량 =$N$first*O in column I for all its rows
                var empty = Enumerable.Range(0, n).Where(i => string.IsNullOrWhiteSpace(model(i))).ToList(); empty.Add(n);
                var groups = new List<KeyValuePair<int, int>>();   // first and last row index of each model group, in order
                for (int k = 0; k < empty.Count; k++)
                {
                    int skip = k == 0 ? 0 : empty[k - 1] + 1, take = empty[k] - skip;
                    foreach (var grp in Enumerable.Range(skip, Math.Max(take, 0)).GroupBy(i => model(i)))
                        groups.Add(new KeyValuePair<int, int>(grp.First(), grp.Last()));
                }
                foreach (var gr in groups)
                {
                    int first = gr.Key + 7, last = gr.Value + 7;
                    ws.Copy("M7:N7", "M" + first, Paste.All);
                    ws.SetFormula(first, 9, string.Format("=$N${0}*O{0}", first));
                    ws.Copy("I" + first, "I" + first + ":I" + last, Paste.Formulas);
                }
                log("모델 묶음 " + groups.Count + "개");

                // Write header: each subtotal row becomes a copy of the header row 6, and its column O gets cell A1
                var heads = empty.Where(i => i < n).ToList();
                if (heads.Count > 0)
                {
                    ws.Copy("A6:L6", string.Join(",", heads.Select(i => string.Format("A{0}:L{0}", i + 7))), Paste.All);
                    ws.Copy("A1", string.Join(",", heads.Select(i => "O" + (i + 7))), Paste.All);
                }

                // Remove dummy rows: the bold sample row 1 goes, everything moves up one row
                ws.DeleteRow(DummyRow);

                // Color models: each model group in turn yellow, orange, light gray, light green (rows are one higher now)
                for (int k = 0; k < groups.Count; k++) ws.Fill(string.Format("A{0}:L{1}", groups[k].Key + 6, groups[k].Value + 6), ModelColors[k % ModelColors.Length]);

                wb.Save();
            }
            log("결과 파일: " + reportPath);
            return reportPath;
        }

        // UiPath's Write DataTable to Excel goes through Excel, which reads text that looks like a number as a number,
        // as if it were typed: 란 and 행 "01" become 1 and show as 01 through the template's "00" format
        static object Typed(string s)
        {
            if (string.IsNullOrEmpty(s)) return null; double d;
            return double.TryParse(s, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.CurrentCulture, out d) ? (object)d : s;
        }

        // ReadCell to Double / CDbl in UiPath
        static double Num(XVal v, string what)
        {
            if (v.Number.HasValue) return v.Number.Value; double d;
            if (double.TryParse(v.Text, NumberStyles.Any, CultureInfo.CurrentCulture, out d) || double.TryParse(v.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out d)) return d;
            throw new UserError(what + "이 숫자가 아닙니다: '" + v.Text + "'");
        }
    }
}
