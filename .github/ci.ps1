# GitHub에서 올릴 때마다 실행: 빌드, 테스트 데이터로 실행 확인, 이름 검사, 새 버전이면 배포(릴리스).
# 배포는 Program.cs의 AssemblyVersion이 올라간 프로그램이 있을 때만 합니다. 버전을 안 올리면 빌드와 테스트만 합니다.
$ErrorActionPreference = 'Stop'
# A native program writing to stderr must not stop the script by itself: its exit code decides
function Native([scriptblock]$b) { $e = $ErrorActionPreference; $ErrorActionPreference = 'Continue'; try { & $b 2>&1 | ForEach-Object { "$_" } } finally { $ErrorActionPreference = $e } }
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$programs = @(
    @{ Exe = '주문서작성.exe'; Name = 'CreateInvoice'; Label = '주문서작성' },
    @{ Exe = '잔량관리작성.exe'; Name = 'CreateInventoryBalance'; Label = '잔량관리작성' }
)

# 1. 빌드 (윈도우에 들어 있는 csc.exe)
& "$root\소스\빌드.ps1"
if ($LASTEXITCODE -ne 0) { throw '빌드 실패' }
# 사용법.pptx가 두 프로그램 안에 그대로 들어갔는지 확인 ([사용법 받기] 버튼이 꺼내 주는 파일)
$latin = [Text.Encoding]::GetEncoding(28591)
$guide = $latin.GetString([IO.File]::ReadAllBytes("$root\사용법.pptx"))
foreach ($p in $programs) { if (-not $latin.GetString([IO.File]::ReadAllBytes("$root\$($p.Exe)")).Contains($guide)) { throw "$($p.Exe) 안에 사용법.pptx가 없습니다" } }
'사용법 포함 확인'

# 2. 테스트 데이터로 창 없이 실행 (/run). 결과는 run.log에 남습니다.
$work = Join-Path $env:RUNNER_TEMP '테스트'
if (Test-Path $work) { Remove-Item $work -Recurse -Force }
Copy-Item "$root\테스트" $work -Recurse
$empty = Join-Path $work '빈폴더'; New-Item -ItemType Directory $empty | Out-Null

function RunExe($exe, [string[]]$arguments, $want) {
    $line = '/run ' + (($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' ')
    $p = Start-Process -FilePath "$root\$exe" -ArgumentList $line -Wait -PassThru -NoNewWindow
    Get-Content "$root\run.log" -Encoding UTF8
    if ($p.ExitCode -ne $want) { throw "$exe $line : 종료 코드 $($p.ExitCode), 기대 $want" }
}
foreach ($s in '원본샘플', '작은샘플') {
    RunExe '주문서작성.exe' @("$work\$s.xlsx") 0
    if (-not (Test-Path "$work\${s}_변환결과.xlsx")) { throw "$s 주문서 결과가 없습니다" }
    RunExe '잔량관리작성.exe' @("$work\${s}_변환결과.xlsx", "$work\모델") 0
    if (-not (Test-Path "$work\${s}_변환결과_잔량관리.xlsx")) { throw "$s 잔량관리 결과가 없습니다" }
}
RunExe '잔량관리작성.exe' @("$work\원본샘플_변환결과.xlsx", $empty) 1   # 모델 파일이 없으면 안내 오류로 끝나야 함

# 3. 주문서 결과를 따로 만든 Python 구현과 셀 단위로 비교
Native { python -m pip install --quiet --disable-pip-version-check openpyxl }
if ($LASTEXITCODE -ne 0) { throw 'openpyxl 설치 실패' }
foreach ($s in '원본샘플', '작은샘플') {
    Native { python "$root\테스트\check_r001.py" "$work\$s.xlsx" "$work\${s}_변환결과.xlsx" }
    if ($LASTEXITCODE -ne 0) { throw "$s 주문서 결과가 Python 구현과 다릅니다" }
}

# 4. 공개 저장소라서 회사 이름이 들어가면 멈춥니다. 저장소 Settings > Secrets의 BLOCKED_WORDS(쉼표로 구분)에 이름을 넣어 두면 그것도 검사합니다.
# 로그도 공개되므로 BLOCKED_WORDS의 이름은 로그에 쓰지 않습니다.
$words = @('absPath', 'RpaWorkspace', '주식회사', '(주)', '㈜'); $shown = $words.Count
if ($env:BLOCKED_WORDS) { $words += @($env:BLOCKED_WORDS.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
Add-Type -AssemblyName System.IO.Compression
function Texts($path) {
    $b = [IO.File]::ReadAllBytes($path)
    $out = @([Text.Encoding]::UTF8.GetString($b), [Text.Encoding]::Unicode.GetString($b), [Text.Encoding]::Unicode.GetString($b, 1, $b.Length - 1))
    if ($path -match '\.(xlsx|zip|pptx)$') {
        $z = New-Object IO.Compression.ZipArchive((New-Object IO.MemoryStream(, $b)))
        foreach ($e in $z.Entries) { $r = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); $out += $r.ReadToEnd(); $r.Close() }
        $z.Dispose()
    }
    $out
}
$files = @(Get-ChildItem $root -Recurse -File | Where-Object { $_.FullName -notmatch '\\\.git\\' -and $_.Name -ne 'ci.ps1' })
foreach ($f in $files) { foreach ($t in (Texts $f.FullName)) { for ($i = 0; $i -lt $words.Count; $i++) { if ($t.Contains($words[$i])) {
    $what = if ($i -lt $shown) { "'" + $words[$i] + "'" } else { 'BLOCKED_WORDS에 넣은 이름' }
    throw "공개하면 안 되는 글자가 있습니다: $($f.FullName.Substring($root.Length + 1)), $what" } } } }
'이름 검사 통과'

# 5. 새 버전이면 배포
$vers = @{}
foreach ($p in $programs) { $v = (Get-Item "$root\$($p.Exe)").VersionInfo; $vers[$p.Name] = "$($v.FileMajorPart).$($v.FileMinorPart).$($v.FileBuildPart)" }
$tag = ($programs | ForEach-Object { "$($_.Name)-$($vers[$_.Name])" }) -join '_'
$title = ($programs | ForEach-Object { "$($_.Label) $($vers[$_.Name])" }) -join ' · '
"버전: $title"
if ($env:GITHUB_EVENT_NAME -eq 'pull_request') { '풀 리퀘스트라서 배포하지 않습니다.'; return }
Native { gh release view $tag --repo $env:GITHUB_REPOSITORY } | Out-Null
if ($LASTEXITCODE -eq 0) { '이미 배포한 버전이라 배포하지 않습니다. 새로 배포하려면 Program.cs의 AssemblyVersion을 올리세요.'; return }

$notes = '수동 배포'
$ev = Get-Content $env:GITHUB_EVENT_PATH -Raw -Encoding UTF8 | ConvertFrom-Json
if ($ev.head_commit -and $ev.head_commit.message) {
    # 커밋 메시지가 업데이트 안내창의 "바뀐 내용"이 됩니다. 끝의 서명 줄(Co-Authored-By 등)은 뺍니다.
    $notes = ((($ev.head_commit.message -replace "`r", '') -split "`n") | Where-Object { $_ -notmatch '^\s*(Co-Authored-By|Claude-Session|Signed-off-by):' }) -join "`n"
    $notes = $notes.Trim(); if (-not $notes) { $notes = '수정' }
}
$out = Join-Path $env:RUNNER_TEMP 'release'; New-Item -ItemType Directory -Force $out | Out-Null
$pack = Join-Path $env:RUNNER_TEMP 'pack'; New-Item -ItemType Directory -Force $pack | Out-Null
$utf8 = New-Object Text.UTF8Encoding($false)
$assets = @()
foreach ($p in $programs) {
    Copy-Item "$root\$($p.Exe)" "$out\$($p.Name).exe"; Copy-Item "$root\$($p.Exe)" "$pack\$($p.Exe)"
    [IO.File]::WriteAllText("$out\$($p.Name).version.txt", "$($vers[$p.Name])`r`n$((Get-FileHash "$root\$($p.Exe)").Hash)`r`n$notes", $utf8)
    $assets += "$out\$($p.Name).exe", "$out\$($p.Name).version.txt"
}
Copy-Item "$root\사용법.pptx" "$pack\사용법.pptx"
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory($pack, "$out\programs.zip", 'Optimal', $false, [Text.Encoding]::UTF8)
$assets += "$out\programs.zip"
[IO.File]::WriteAllText("$out\notes.md", "$notes`n`n처음 받을 때는 programs.zip을 내려받아 푸세요. 그다음부터는 프로그램을 켤 때 새 버전을 알려 줍니다.", $utf8)
Native { gh release create $tag @assets --repo $env:GITHUB_REPOSITORY --title $title --notes-file "$out\notes.md" --latest }
if ($LASTEXITCODE -ne 0) { throw '배포 실패' }
"배포 완료: $tag"
