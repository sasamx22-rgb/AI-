# IFRS 1118호 마스터 양식 v2 만들기: 완성된 예시 시트를 포함한다 (개발·관리용, 로컬 실행)
#
# 에이미는 `예시>>` 뒤의 완성 시트를 보고 `_수행` 시트를 작성하고, 작성 후 tools\ifrs18-finish.ps1 로 예시 시트를 지운다.
#   - 앞쪽(결과에 남는 구역): 사용법, 구분 시트, _수행 틀 8종, PBC>>, IFRS18이슈
#   - 예시>> 뒤(작업 후 삭제되는 구역): 완성된 예시 시트 + 예시 회사의 PBC 시트(이름 끝에 "(예시)")
#   - 지우는 것: 숨김 시트, 깨진·외부 이름 정의, 문서 속성
# 결과에는 예시 회사의 실제 자료가 들어 있다. templates/ (커밋 제외)에만 둔다.
#
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-build-master-example.ps1 -Source "C:\...\(예시) IFRS18_작업파일_별도.v16.xlsx"
param(
    [Parameter(Mandatory = $true)][string]$Source,
    [string]$Dest = "",
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if (-not $Dest) { $Dest = Join-Path $root 'templates\IFRS18_master_v2.xlsx' }

$frames = @('PL_재구분_수행', 'CF_재구분_수행', '총괄표_별도_수행', '계정벌범주재분류_수행', '분개장(작업)_수행',
            '판관비_투자재무분류_수행', '영업외손익_영업분류_수행', '애매한분류_수행')
$need = $frames + @('사용법', 'PBC>>', '예시>>', 'IFRS18이슈', 'PL_재구분')

if (-not (Test-Path -LiteralPath $Source)) { throw "원본 파일이 없습니다: $Source" }
if ((Test-Path -LiteralPath $Dest) -and -not $Force) { throw "이미 있습니다. 덮어쓰려면 -Force: $Dest" }

$report = New-Object System.Collections.Generic.List[string]
$xl = Start-Xl
$step = 'open'
try {
    $wb = $xl.Workbooks.Open((Resolve-Path -LiteralPath $Source).Path, 0, $true)
    $xl.Calculation = -4135                                  # 수동 계산 (예시 수식 5만여 개)
    if (Test-Path -LiteralPath $Dest) { Remove-Item -LiteralPath $Dest -Force }
    $wb.SaveAs($Dest, 51)

    $step = '1) 시트 확인'
    $names = @(); foreach ($s in $wb.Worksheets) { $names += $s.Name }
    foreach ($k in $need) { if ($names -notcontains $k) { throw "필요한 시트가 없습니다: $k" } }

    $step = '2) 상세내역 서식 견본'
    $src = $wb.Worksheets.Item('PL_재구분'); $dst = $wb.Worksheets.Item('PL_재구분_수행')
    $src.Range('B37:K47').Copy() | Out-Null
    $dst.Range('B37').PasteSpecial(-4122) | Out-Null
    for ($r = 37; $r -le 47; $r++) { $dst.Rows.Item($r).RowHeight = $src.Rows.Item($r).RowHeight }
    $null = $dst.Range('B37:K47').FormatConditions.Delete()

    $step = '3) 숨김 시트 삭제'
    $deleted = @()
    foreach ($n in $names) {
        $ws = $wb.Worksheets.Item($n)
        if ($ws.Visible -ne -1) { $ws.Visible = -1; $ws.Delete(); $deleted += $n }
    }
    $report.Add("숨김 시트 $($deleted.Count)개 삭제")

    $step = '4) 예시 회사 PBC 를 예시 구역으로'
    $iP = $wb.Worksheets.Item('PBC>>').Index; $iE = $wb.Worksheets.Item('예시>>').Index
    $pbc = @()
    for ($i = $iP + 1; $i -lt $iE; $i++) { $n = $wb.Worksheets.Item($i).Name; if ($n -ne 'IFRS18이슈') { $pbc += $n } }
    foreach ($n in $pbc) {
        $ws = $wb.Worksheets.Item($n)
        $ws.Name = $n + '(예시)'                              # 이름을 바꾸면 예시 시트의 수식 참조도 따라 바뀐다
        $ws.Move([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
        $report.Add("예시 구역으로 이동: $n → $n(예시)")
    }
    $wb.Worksheets.Item('IFRS18이슈').Move($wb.Worksheets.Item('예시>>'))

    $step = '5) 이름 정의, 외부 링크'
    $links = $wb.LinkSources(1)
    if ($null -ne $links) { foreach ($l in $links) { $wb.BreakLink($l, 1) }; $report.Add("외부 링크 $(@($links).Count)개 값으로 고정") }
    $del = 0
    for ($i = $wb.Names.Count; $i -ge 1; $i--) {
        $nm = $wb.Names.Item($i)
        if ($nm.Name -match '_xlfn') { continue }
        if ($nm.RefersTo -match '\[|#REF!' -or $nm.Name -notmatch '_xlnm') { try { $nm.Delete(); $del++ } catch { } }
    }
    $report.Add("이름 정의 $del 개 삭제")

    $step = '6) 사용법, 문서 속성'
    $guide = $wb.Worksheets.Item('사용법')
    if ($guide.Range('B3').Value2 -match '^사용할 스킬') {
        $guide.Range('B3').Value2 = '작업 방식: 채팅앱에서 에이미가 이 양식을 복사해 작성합니다 (예시 시트를 보고 _수행 시트 작성 → 예시 시트 삭제)'
    }
    $wb.RemoveDocumentInformation(99)

    $step = '7) 점검'
    $problems = @()
    $iE = $wb.Worksheets.Item('예시>>').Index
    $exNames = @(); for ($i = $iE; $i -le $wb.Worksheets.Count; $i++) { $exNames += $wb.Worksheets.Item($i).Name }
    foreach ($f in $frames) {
        $ws = $wb.Worksheets.Item($f)
        if ($ws.Index -ge $iE) { $problems += "$f 가 예시 구역에 있음"; continue }
        $cells = $null; try { $cells = $ws.UsedRange.SpecialCells(-4123) } catch { }
        if ($null -eq $cells) { continue }
        foreach ($c in $cells.Cells) {
            $fx = [string]$c.Formula
            if ($fx -match '#REF!') { $problems += "#REF! $f!$($c.Address($false,$false))"; continue }
            foreach ($e in $exNames) {
                if ($fx.Contains("'" + $e + "'!") -or $fx -match ('(^|[=+\-*/(,&])' + [regex]::Escape($e) + '!')) { $problems += "$f!$($c.Address($false,$false)) 가 예시 시트 '$e' 를 참조"; break }
            }
        }
    }
    $report.Add('시트 순서: ' + ((@($wb.Worksheets) | ForEach-Object { $_.Name }) -join ' | '))
    $wb.Worksheets.Item('사용법').Activate()
    $wb.Save()
    $wb.Close($false)

    $report | ForEach-Object { Write-Output $_ }
    if ($problems.Count) {
        Write-Output "== 문제 $($problems.Count)건 =="; $problems | Select-Object -First 40 | ForEach-Object { Write-Output $_ }
        Write-Output '결과: FAIL'; exit 1
    }
    Write-Output "결과: PASS → $Dest"
}
catch { Write-Output "실패 단계: $step"; Write-Output $_.InvocationInfo.PositionMessage; throw }
finally { Stop-Xl $xl }
