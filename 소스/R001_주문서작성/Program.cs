using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: AssemblyTitle("주문서 작성 (R001_CreateInvoice)")]
[assembly: AssemblyProduct("주문서 작성")]
[assembly: AssemblyVersion("1.0.4.0")]

namespace UiPathConv
{
    static class Program
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();

        static string Work(string[] a, Action<string> log) { return CreateInvoice.Run(a[0], Template.Get(CreateInvoice.TemplateName), log); }

        // 주문서작성.exe                 : window (Browse For File 'Resource' in UiPath's Process.xaml)
        // 주문서작성.exe /run 원본.xlsx  : same work without the window
        [STAThread]
        static int Main(string[] a)
        {
            if (a.Length >= 2 && a[0] == "/run") return Cli.Run(a, Work);
            Updater.Name = "CreateInvoice";   // file name in the GitHub release
            try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new RunForm("주문서 작성", "결과 파일 만들기", Work,
                new RunForm.Field { Label = "원본 엑셀", Hint = "주문서 원본 엑셀 파일" }));
            return 0;
        }
    }
}
