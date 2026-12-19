using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: AssemblyTitle("잔량관리 작성 (R002_CreateInventoryBalance)")]
[assembly: AssemblyProduct("잔량관리 작성")]
[assembly: AssemblyVersion("1.0.7.0")]

namespace UiPathConv
{
    static class Program
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();

        static string Work(string[] a, Action<string> log) { return CreateInventoryBalance.Run(a[0], a[1], Template.Get(CreateInventoryBalance.TemplateName), log); }

        // 잔량관리작성.exe                                : window (Browse For File 'Invoice', Browse For Folder 'Model')
        // 잔량관리작성.exe /run 인보이스.xlsx 모델폴더   : same work without the window
        [STAThread]
        static int Main(string[] a)
        {
            if (a.Length >= 3 && a[0] == "/run") return Cli.Run(a, Work);
            Updater.Name = "CreateInventoryBalance";   // file name in the GitHub release
            try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new RunForm("잔량관리 작성", "결과 파일 만들기", Work,
                new RunForm.Field { Label = "인보이스 (주문서 결과)", Hint = "주문서 작성 결과 파일 (_변환결과.xlsx)" },
                new RunForm.Field { Label = "모델 폴더", Hint = "모델별 엑셀 파일이 들어 있는 폴더", Folder = true }));
            return 0;
        }
    }
}
