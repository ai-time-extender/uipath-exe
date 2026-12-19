using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace UiPathConv
{
    // .xls and .xlsb can only be read through Excel itself: it saves a temporary .xlsx copy, hidden, macros off
    public static class ExcelCom
    {
        public static string AsXlsx(string path, Action<string> log)
        {
            var ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".xlsx" || ext == ".xlsm") return path;
            var t = Type.GetTypeFromProgID("Excel.Application");
            if (t == null) throw new UserError("이 컴퓨터에 엑셀이 없어 " + ext + " 파일을 열 수 없습니다. 엑셀에서 .xlsx로 저장한 뒤 다시 골라 주세요.");
            log("엑셀로 " + ext + " 파일을 .xlsx로 바꾸는 중");
            var tmp = Path.Combine(Path.GetTempPath(), "uipathconv_" + Guid.NewGuid().ToString("N") + ".xlsx");
            dynamic app = Activator.CreateInstance(t), wb = null;
            try
            {
                app.Visible = false; app.DisplayAlerts = false; app.AutomationSecurity = 3; app.AskToUpdateLinks = false; app.EnableEvents = false;
                wb = app.Workbooks.Open(path, 0, true); wb.SaveAs(tmp, 51); wb.Close(false); wb = null;   // 51 = xlOpenXMLWorkbook
            }
            finally
            {
                try { if (wb != null) wb.Close(false); } catch { }
                try { app.Quit(); } catch { }
                try { Marshal.FinalReleaseComObject(app); } catch { }
                GC.Collect(); GC.WaitForPendingFinalizers();
            }
            return tmp;
        }
    }

    // The template UiPath downloaded from the Orchestrator storage bucket: a file of that name next to the program wins,
    // otherwise the copy built into the program is used
    public static class Template
    {
        public static string Get(string name)
        {
            var exeDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            foreach (var p in new[] { Path.Combine(exeDir, name), Path.Combine(exeDir, "템플릿", name) }) if (File.Exists(p)) return p;
            using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
            {
                if (s == null) throw new UserError("템플릿 " + name + " 파일이 없습니다. 프로그램과 같은 폴더에 넣어 주세요.");
                var tmp = Path.Combine(Path.GetTempPath(), "uipathconv_" + Guid.NewGuid().ToString("N") + "_" + name);
                using (var f = File.Create(tmp)) s.CopyTo(f);
                return tmp;
            }
        }
    }

    // A small window: pick the inputs, press the button, read the log. Same look as 임가공잔량차감.
    public class RunForm : Form
    {
        public class Field { public string Label, Hint; public bool Folder; public TextBox Box = new TextBox(); }
        readonly List<Field> fields; readonly Func<string[], Action<string>, string> work; readonly TextBox log = new TextBox(); readonly Button run = new Button(), guide = new Button(); readonly string title;

        public RunForm(string title, string button, Func<string[], Action<string>, string> work, params Field[] fields)
        {
            this.title = title; this.work = work; this.fields = fields.ToList();
            Text = title + " " + Updater.Current; Font = new Font("맑은 고딕", 10F); AutoScaleMode = AutoScaleMode.Dpi; AutoScaleDimensions = new SizeF(96, 96); StartPosition = FormStartPosition.CenterScreen; ClientSize = new Size(760, 420); MinimumSize = new Size(560, 320); AllowDrop = true;
            var top = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, Padding = new Padding(14, 12, 14, 4) };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            foreach (var f in fields)
            {
                var fld = f; fld.Box.Dock = DockStyle.Fill; fld.Box.Margin = new Padding(0, 4, 6, 4);
                var pick = new Button { Text = "찾아보기", AutoSize = true }; pick.Click += (s, e) => Pick(fld);
                top.Controls.Add(new Label { Text = fld.Label, AutoSize = true, Margin = new Padding(0, 8, 8, 0) }); top.Controls.Add(fld.Box); top.Controls.Add(pick);
            }
            run.Text = button; run.AutoSize = true; run.Padding = new Padding(14, 4, 14, 4); run.Margin = new Padding(14, 6, 0, 6);
            guide.Text = "사용법 받기"; guide.AutoSize = true; guide.Padding = new Padding(10, 4, 10, 4); guide.Margin = new Padding(8, 6, 0, 6);
            var act = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true }; act.Controls.Add(run); act.Controls.Add(guide);
            log.Multiline = true; log.ReadOnly = true; log.ScrollBars = ScrollBars.Vertical; log.Dock = DockStyle.Fill; log.BackColor = SystemColors.Window;
            var mid = new Panel { Dock = DockStyle.Fill, Padding = new Padding(14, 4, 14, 14) }; mid.Controls.Add(log);
            Controls.Add(mid); Controls.Add(act); Controls.Add(top);
            run.Click += (s, e) => Go(); guide.Click += (s, e) => SaveGuide();
            DragEnter += (s, e) => { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy; };
            DragDrop += (s, e) => { foreach (var p in (string[])e.Data.GetData(DataFormats.FileDrop)) { var f = fields.FirstOrDefault(x => x.Folder == Directory.Exists(p)); if (f != null) f.Box.Text = p; } };
            Load += (s, e) => { if (Updater.CleanOld()) Say(Updater.Current + " 버전으로 업데이트했습니다."); };
            Shown += (s, e) => System.Threading.ThreadPool.QueueUserWorkItem(x => { var u = Updater.Check(); if (u != null) try { BeginInvoke(new Action(() => OfferUpdate(u))); } catch (InvalidOperationException) { } });
        }

        // A newer version is in the GitHub release: ask, download, check, swap, restart
        void OfferUpdate(UpdateInfo u)
        {
            if (!run.Enabled) return;
            if (MessageBox.Show(this, "새 버전 " + u.Version + "이 있습니다. 지금 업데이트할까요?" + (u.Notes.Length > 0 ? "\n\n바뀐 내용\n" + u.Notes : "") + "\n\n프로그램이 잠시 닫혔다가 다시 열립니다.", title, MessageBoxButtons.YesNo, MessageBoxIcon.Information) != DialogResult.Yes) return;
            if (!run.Enabled) return;
            run.Enabled = false; Say("새 버전을 내려받는 중");
            System.Threading.ThreadPool.QueueUserWorkItem(x =>
            {
                Exception err = null;
                try { Updater.Install(u); } catch (Exception e) { err = e; }
                BeginInvoke(new Action(() =>
                {
                    if (err != null) { run.Enabled = true; Say("업데이트 못 함: " + err.Message); MessageBox.Show(this, err is UserError ? err.Message : err.ToString(), title + " - 업데이트", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                    try { System.Diagnostics.Process.Start(Updater.Exe); } catch { }
                    Close();
                }));
            });
        }

        // The usage guide (PowerPoint) travels inside the program, so it always matches the version and needs no internet
        public const string GuideName = "주문서·잔량관리 사용법.pptx";
        public static bool WriteGuide(string path)
        {
            using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream("guide.pptx"))
            {
                if (s == null) return false;
                using (var f = File.Create(path)) s.CopyTo(f);
                return true;
            }
        }

        void SaveGuide()
        {
            using (var d = new SaveFileDialog { Title = "사용법을 저장할 곳", Filter = "파워포인트 파일|*.pptx", FileName = GuideName, InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory) })
            {
                if (d.ShowDialog(this) != DialogResult.OK) return;
                try { if (!WriteGuide(d.FileName)) { MessageBox.Show(this, "이 프로그램에는 사용법이 들어 있지 않습니다.", title); return; } }
                catch (Exception e) { MessageBox.Show(this, "사용법을 저장하지 못했습니다. 같은 파일이 열려 있으면 닫고 다시 눌러 주세요.\n\n" + e.Message, title, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                if (MessageBox.Show(this, "사용법을 저장했습니다.\n\n" + d.FileName + "\n\n지금 열까요?", title, MessageBoxButtons.YesNo, MessageBoxIcon.Information) != DialogResult.Yes) return;
                try { System.Diagnostics.Process.Start(d.FileName); } catch (Exception e) { MessageBox.Show(this, "파일을 열지 못했습니다. 파워포인트가 있는 PC에서 열어 주세요.\n\n" + e.Message, title); }
            }
        }

        // A file that Excel holds open cannot be overwritten: say so in words
        public static string Explain(Exception e)
        {
            if (e is UserError) return e.Message;
            if (e is IOException || e is UnauthorizedAccessException) return "파일을 쓰지 못했습니다. 결과 파일이 엑셀에서 열려 있으면 닫고 다시 눌러 주세요.\n\n" + e.Message;
            return e.ToString();
        }

        void Pick(Field f)
        {
            if (f.Folder) { using (var d = new FolderBrowserDialog { Description = f.Hint, SelectedPath = f.Box.Text }) if (d.ShowDialog(this) == DialogResult.OK) f.Box.Text = d.SelectedPath; }
            else using (var d = new OpenFileDialog { Filter = "Excel|*.xlsx;*.xls;*.xlsm;*.xlsb", Title = f.Hint }) if (d.ShowDialog(this) == DialogResult.OK) f.Box.Text = d.FileName;
        }

        void Say(string s) { if (InvokeRequired) { BeginInvoke(new Action<string>(Say), s); return; } log.AppendText(DateTime.Now.ToString("HH:mm:ss") + "  " + s + Environment.NewLine); }

        void Go()
        {
            foreach (var f in fields) if (f.Box.Text.Trim().Length == 0) { MessageBox.Show(this, f.Label + "을(를) 골라 주세요.", title); return; }
            var args = fields.Select(f => f.Box.Text.Trim()).ToArray(); run.Enabled = false; log.Clear();
            System.Threading.ThreadPool.QueueUserWorkItem(x =>
            {
                string done = null; Exception err = null;
                try { done = work(args, Say); } catch (Exception e) { err = e; }
                BeginInvoke(new Action(() =>
                {
                    run.Enabled = true;
                    if (err != null) { Say("오류: " + err.Message); MessageBox.Show(this, Explain(err), title + " - 오류", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
                    if (MessageBox.Show(this, "완료했습니다.\n\n" + done + "\n\n결과 파일을 열까요?", title, MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                        try { System.Diagnostics.Process.Start(done); } catch (Exception e) { MessageBox.Show(this, e.Message, title); }
                }));
            });
        }
    }

    public static class Cli
    {
        // name.exe /run arg1 arg2 ... : the same work without the window, for checking; the log goes to stdout and run.log
        public static int Run(string[] a, Func<string[], Action<string>, string> work)
        {
            var log = new StringBuilder(); Action<string> say = s => { Console.WriteLine(s); log.AppendLine(s); }; int code = 0;
            try { say("완료: " + work(a.Skip(1).ToArray(), say)); }
            catch (UserError e) { say("오류: " + e.Message); code = 1; }
            catch (IOException e) { say("오류: " + RunForm.Explain(e)); code = 1; }
            catch (Exception e) { say("오류: " + e); code = 2; }
            try { File.WriteAllText(Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location), "run.log"), log.ToString(), new UTF8Encoding(true)); } catch { }
            return code;
        }
    }
}
