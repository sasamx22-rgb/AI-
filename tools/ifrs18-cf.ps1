# 검증 칸 조건부 서식 적용 도구 (에이미용)
# 지정한 범위에 "값이 TRUE이거나 0이거나 '일치'이면 배경 #BDD7EE, 글자 #1F4E79" 조건부 서식을 넣는다.
# 같은 범위의 기존 조건부 서식은 먼저 지운다(중복 방지). 여러 범위는 ';' 로 구분한다.
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-cf.ps1 -Work <결과.xlsx> -Sheet 총괄표_별도_수행 -Range "N7:N60;N61"
param(
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Sheet,
    [Parameter(Mandatory = $true)][string]$Range
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'tools\ifrs18-lib.ps1')
$xl = Start-Xl
try {
    $wb = $xl.Workbooks.Open((Resolve-Path -LiteralPath $Work).Path, 0, $false)
    $ws = $wb.Worksheets.Item($Sheet)
    foreach ($a in ($Range -split ';' | Where-Object { $_ })) {
        $null = Set-VerifyCF $ws $a.Trim()
        $n = $ws.Range($a.Trim()).FormatConditions.Count
        Write-Output "조건부 서식 적용: $Sheet!$($a.Trim()) (이 범위의 규칙 수 $n)"
    }
    $wb.Save()
    $wb.Close($false)
}
finally { Stop-Xl $xl }
