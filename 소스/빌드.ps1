# 실행 파일 만들기: 이 폴더에서 PowerShell로 실행. 윈도우에 들어 있는 .NET 컴파일러만 씁니다. 템플릿 엑셀도 프로그램 안에 들어갑니다.
# 템플릿 폴더에 InvoiceTemplate.xlsx, InventoryBalanceTemplate.xlsx를 두고 실행하세요. 템플릿을 바꾸면 다시 빌드하거나, exe 옆에 같은 이름으로 두면 그 파일을 씁니다.
$here = Split-Path -Parent $MyInvocation.MyCommand.Path; $top = Split-Path -Parent $here
$csc = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$refs = 'System.dll','System.Core.dll','System.Xml.dll','System.Drawing.dll','System.Windows.Forms.dll','Microsoft.CSharp.dll','System.IO.Compression.dll','System.IO.Compression.FileSystem.dll' | ForEach-Object { "/r:$_" }
$common = Get-ChildItem "$here\공통\*.cs" | ForEach-Object FullName
function Build($exe, $dir, $template) {
    $res = @(); $t = "$here\템플릿\$template"
    $g = "$top\사용법.pptx"; if (Test-Path $g) { $res += "/resource:$g,guide.pptx" } else { "주의: 사용법.pptx가 없어 프로그램 안에 넣지 못했습니다." }
    if (Test-Path $t) { $res += "/resource:$t,$template" } else { "주의: 템플릿\$template 이 없어 프로그램 안에 넣지 못했습니다. 실행할 때 exe 옆에 두어야 합니다." }
    & $csc /nologo /target:winexe /platform:anycpu /optimize+ "/out:$top\$exe" $refs $res $common (Get-ChildItem "$here\$dir\*.cs" | ForEach-Object FullName)
    if ($LASTEXITCODE -eq 0) { "$exe 완료" } else { "$exe 실패"; $script:failed = $true }
}
$failed = $false
Build '주문서작성.exe' 'R001_주문서작성' 'InvoiceTemplate.xlsx'
Build '잔량관리작성.exe' 'R002_잔량관리' 'InventoryBalanceTemplate.xlsx'
if ($failed) { exit 1 }
