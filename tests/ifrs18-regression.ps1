# IFRS 1118호 도구 회귀 시험 (가상 샘플만 사용). 마스터 양식(templates\IFRS18_master_v2.xlsx)이 없으면 건너뛴다.
# 흐름: ifrs18-init → ifrs18-journal(List/Build) → 샘플 분류 단계 → ifrs18-finish(예시 시트 삭제) → ifrs18-verify. 핵심 숫자를 확인한다.
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tests\ifrs18-regression.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$master = Join-Path $root 'templates\IFRS18_master_v2.xlsx'
if (-not (Test-Path -LiteralPath $master)) { Write-Output "SKIP: 마스터 양식이 없습니다($master)"; exit 0 }
$fx = Join-Path $root 'tests\fixtures\sample-ifrs18-journal.xlsx'
$tmp = Join-Path $env:TEMP ('ifrs18-reg-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $tmp | Out-Null
function Run($script, [string[]]$a) { & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root $script) @a; if ($LASTEXITCODE -ne 0) { throw "$script 실패(exit $LASTEXITCODE)" } }
Run 'tools\ifrs18-init.ps1' @('-Company', 'TST', '-Year', '2025', '-BaseDate', '2025-12-31', '-Attach', "$fx|분개장;$fx|퇴직급여", '-OutDir', $tmp) | Out-Null
$work = Join-Path $tmp 'IFRS18_TST_FY2025-v1.xlsx'
Set-Content (Join-Path $tmp 'plcodes.txt') ("40400", "41200", "45500", "50800", "51800", "80100", "80800", "80900", "81100", "90100", "92000", "93100", "99900") -Encoding ASCII
Run 'tools\ifrs18-journal.ps1' @('-Work', $work, '-Sheet', '분개장', '-Mode', 'Build', '-PlCodes', (Join-Path $tmp 'plcodes.txt')) | Out-Null
Run 'tests\fixtures\sample-ifrs18-amy-steps.ps1' @('-Work', $work, '-OutDir', (Join-Path $tmp 'verify'), '-Root', $root) | Out-Null
$fout = & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'tools\ifrs18-finish.ps1') -Work $work
$fout | ForEach-Object { Write-Output $_ }
if ($LASTEXITCODE -ne 0) { Write-Output 'FAIL: ifrs18-finish'; exit 1 }
$vout = & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'tools\ifrs18-verify.ps1') -Work $work -OutDir (Join-Path $tmp 'verify')
$fail = @($vout | Where-Object { $_ -like 'FAIL*' }).Count
# 핵심 숫자 재확인
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($work, 0, $true); $pl = $wb.Worksheets.Item('PL_재구분_수행')
    $got = @{ '1118 영업이익' = [double]$pl.Range('H14').Value2; '1118 당기순이익' = [double]$pl.Range('H22').Value2; '현행 영업이익' = [double]$pl.Range('C12').Value2; '재무비용' = [double]$pl.Range('H19').Value2 }
    $wb.Close($false)
} finally { $xl.Quit() }
$exp = @{ '1118 영업이익' = 2183000; '1118 당기순이익' = 2119000; '현행 영업이익' = 2174000; '재무비용' = -26000 }
$bad = @(); foreach ($k in $exp.Keys) { if ($got[$k] -ne $exp[$k]) { $bad += "$k 기대 $($exp[$k]) 실제 $($got[$k])" } }
Write-Output "verify FAIL $fail 건, 숫자 불일치 $($bad.Count) 건"
$bad | ForEach-Object { Write-Output "  $_" }
Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
if ($fail -gt 0 -or $bad.Count -gt 0) { exit 1 }
Write-Output 'PASS'