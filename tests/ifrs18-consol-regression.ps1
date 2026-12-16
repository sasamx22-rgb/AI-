# IFRS 1118호 연결 도구 회귀 시험 (가상 샘플만 사용). 연결 마스터(templates\IFRS18_consol_master_v2.xlsx)가 없으면 건너뛴다.
# 흐름: ifrs18-consol-init(회사 2개, PBC 첨부, 기준일 링크) → 샘플 연결IS 링크 단계 → ifrs18-finish(예시 시트 삭제) → ifrs18-verify(연결, CF 틀만). 핵심 숫자를 확인한다.
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tests\ifrs18-consol-regression.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$master = Join-Path $root 'templates\IFRS18_consol_master_v2.xlsx'
if (-not (Test-Path -LiteralPath $master)) { Write-Output "SKIP: 연결 마스터 양식이 없습니다($master)"; exit 0 }
$fx = Join-Path $root 'tests\fixtures\sample-ifrs18-consol-pbc.xlsx'
if (-not (Test-Path -LiteralPath $fx)) { & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'tests\fixtures\make-sample-ifrs18-consol.ps1') | Out-Null }
$tmp = Join-Path $env:TEMP ('ifrs18-creg-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $tmp | Out-Null
function Run($script, [string[]]$a) { & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root $script) @a; if ($LASTEXITCODE -ne 0) { throw "$script 실패(exit $LASTEXITCODE)" } }
Run 'tools\ifrs18-consol-init.ps1' @('-Company', 'TSC', '-Year', '2025', '-Companies', '가상A;가상B', '-OutDir', $tmp, '-Attach', "$fx|가상A PL|1.가상A PL;$fx|가상B PL|2.가상B PL;$fx|연결PL정산표|연결PL정산표") | Out-Null
$work = Join-Path $tmp 'IFRS18_TSC_FY2025-consol-v1.xlsx'
Run 'tests\fixtures\sample-ifrs18-consol-amy-steps.ps1' @('-Work', $work, '-OutDir', (Join-Path $tmp 'verify'), '-Root', $root) | Out-Null
Run 'tools\ifrs18-finish.ps1' @('-Work', $work)
$vout = & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'tools\ifrs18-verify.ps1') -Work $work -OutDir (Join-Path $tmp 'verify') -CfFrameOnly
$fail = @($vout | Where-Object { $_ -like 'FAIL*' }).Count
# 핵심 숫자 재확인 (회사 2개 → 연결IS 열: 회사 D·E, 단순 합계 F, Dr G, Cr H, 범주변경 I, 연결IS J)
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($work, 0, $true); $is = $wb.Worksheets.Item('연결IS')
    $got = @{ '연결 매출액' = [double]$is.Range('J41').Value2; '연결 영업이익' = [double]$is.Range('J47').Value2; '연결 투자수익' = [double]$is.Range('J48').Value2
              '연결 재무비용' = [double]$is.Range('J52').Value2; '연결 당기순이익' = [double]$is.Range('J55').Value2; '단순합계 당기순이익' = [double]$is.Range('F55').Value2
              '2번 검증 행 합' = [double]$is.Range('D56').Value2 + [double]$is.Range('E56').Value2 + [double]$is.Range('J56').Value2
              '1번 1118 당기순이익' = [double]$is.Range('G22').Value2; '1번 현재 당기순이익' = [double]$is.Range('C20').Value2 }
    $wb.Close($false)
} finally { $xl.Quit() }
$exp = @{ '연결 매출액' = 2900000; '연결 영업이익' = 903000; '연결 투자수익' = 12000; '연결 재무비용' = -24000; '연결 당기순이익' = 821000; '단순합계 당기순이익' = 821000; '2번 검증 행 합' = 0; '1번 1118 당기순이익' = 821000; '1번 현재 당기순이익' = 821000 }
$bad = @(); foreach ($k in $exp.Keys) { if ($got[$k] -ne $exp[$k]) { $bad += "$k 기대 $($exp[$k]) 실제 $($got[$k])" } }
Write-Output "verify FAIL $fail 건, 숫자 불일치 $($bad.Count) 건"
$vout | Where-Object { $_ -like 'FAIL*' } | ForEach-Object { Write-Output "  $_" }
$bad | ForEach-Object { Write-Output "  $_" }
Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
if ($fail -gt 0 -or $bad.Count -gt 0) { exit 1 }
Write-Output 'PASS'
