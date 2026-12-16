# IFRS 1118호 연결 마스터 양식 v2 만들기: 완성된 예시 시트를 포함한다 (개발·관리용, 로컬 실행)
#
# 에이미는 `예시>>` 뒤의 완성 시트를 보고 연결IS·연결CF 를 작성하고, 작성 후 tools\ifrs18-finish.ps1 로 예시 시트를 지운다.
#   - 앞쪽(결과에 남는 구역): 사용법, 연결정산표>>, 연결IS·연결CF 틀(v1 마스터에서 복사), PBC>>
#   - 예시>> 뒤(작업 후 삭제되는 구역): 완성된 연결IS·연결CF + 예시의 PBC 시트 (이름 끝에 "(예시)")
#   - 지우는 것: 숨김 시트, 이름 정의, 외부 링크, 문서 속성
# 결과는 templates/ (커밋 제외)에만 둔다.
#
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-build-consol-master-example.ps1 -Source "C:\...\(예시) IFRS18_작업파일_연결.xlsx"
param(
    [Parameter(Mandatory = $true)][string]$Source,
    [string]$Frames = '',
    [string]$Dest = '',
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if (-not $Frames) { $Frames = Join-Path $root 'templates\IFRS18_consol_master_v1.xlsx' }
if (-not $Dest) { $Dest = Join-Path $root 'templates\IFRS18_consol_master_v2.xlsx' }
if (-not (Test-Path -LiteralPath $Source)) { throw "원본 파일이 없습니다: $Source" }
if (-not (Test-Path -LiteralPath $Frames)) { throw "틀 양식이 없습니다: $Frames (tools\ifrs18-build-consol-master.ps1 로 만든다)" }
if ((Test-Path -LiteralPath $Dest) -and -not $Force) { throw "이미 있습니다. 덮어쓰려면 -Force: $Dest" }

$out = @('연결IS', '연결CF')
$report = New-Object System.Collections.Generic.List[string]
$xl = Start-Xl
$step = 'open'
try {
    $wb = $xl.Workbooks.Open((Resolve-Path -LiteralPath $Source).Path, 0, $true)
    $xl.Calculation = -4135
    if (Test-Path -LiteralPath $Dest) { Remove-Item -LiteralPath $Dest -Force }
    $wb.SaveAs($Dest, 51)

    $step = '1) 시트 확인, 숨김 시트 삭제'
    $names = @(); foreach ($s in $wb.Worksheets) { $names += $s.Name }
    foreach ($k in $out + @('사용법', '연결정산표>>', 'PBC>>')) { if ($names -notcontains $k) { throw "필요한 시트가 없습니다: $k" } }
    $deleted = 0
    foreach ($n in $names) {
        $ws = $wb.Worksheets.Item($n)
        if ($ws.Visible -ne -1) { $ws.Visible = -1; $ws.Delete(); $deleted++ }
    }
    $report.Add("숨김 시트 $deleted 개 삭제")

    $step = '2) 이름 정의, 외부 링크'
    $links = $wb.LinkSources(1)
    if ($null -ne $links) { foreach ($l in $links) { $wb.BreakLink($l, 1) }; $report.Add("외부 링크 $(@($links).Count)개 값으로 고정") }
    $del = 0
    for ($i = $wb.Names.Count; $i -ge 1; $i--) {
        $nm = $wb.Names.Item($i)
        if ($nm.Name -match '_xlfn') { continue }
        if ($nm.RefersTo -match '\[|#REF!' -or $nm.Name -notmatch '_xlnm') { try { $nm.Delete(); $del++ } catch { } }
    }
    $report.Add("이름 정의 $del 개 삭제")

    $step = '3) 예시 구역 만들기'
    $iP = $wb.Worksheets.Item('PBC>>').Index
    $pbc = @(); for ($i = $iP + 1; $i -le $wb.Worksheets.Count; $i++) { $pbc += $wb.Worksheets.Item($i).Name }
    $wb.Worksheets.Item('PBC>>').Copy([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null
    $wb.Worksheets.Item($wb.Worksheets.Count).Name = '예시>>'
    foreach ($n in $out + $pbc) {
        $ws = $wb.Worksheets.Item($n)
        $ws.Name = $n + '(예시)'                              # 이름을 바꾸면 예시 시트의 수식 참조도 따라 바뀐다
        $ws.Move([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    }
    $report.Add("예시 구역 시트 $(($out + $pbc).Count)개")

    $step = '4) 틀 복사'
    $mw = $xl.Workbooks.Open((Resolve-Path -LiteralPath $Frames).Path, 0, $true)
    $mw.Worksheets.Item([object[]]$out).Copy([Type]::Missing, $wb.Worksheets.Item('연결정산표>>')) | Out-Null
    $mw.Close($false)

    $step = '5) 사용법, 문서 속성'
    $guide = $wb.Worksheets.Item('사용법')
    if ($guide.Range('B3').Value2 -match '^사용할 스킬') {
        $guide.Range('B3').Value2 = '작업 방식: 채팅앱에서 에이미가 이 양식을 복사해 작성합니다 (예시 시트를 보고 연결IS·연결CF 작성 → 예시 시트 삭제)'
    }
    $wb.RemoveDocumentInformation(99)

    $step = '6) 점검'
    $problems = @()
    foreach ($s in $wb.Worksheets) {
        $cells = $null; try { $cells = $s.UsedRange.SpecialCells(-4123) } catch { }
        if ($null -eq $cells) { continue }
        $isFrame = $out -contains $s.Name
        foreach ($c in $cells.Cells) {
            $fx = [string]$c.Formula
            if ($isFrame -and ($fx -match '#REF!|\[|\(예시\)')) { $problems += "$($s.Name)!$($c.Address($false,$false)) 틀 수식 이상: $fx" }
        }
    }
    $left = $wb.LinkSources(1)
    if ($null -ne $left) { $problems += "외부 링크가 남음: $($left -join '; ')" }
    $report.Add('시트 순서: ' + ((@($wb.Worksheets) | ForEach-Object { $_.Name }) -join ' | '))
    $wb.Worksheets.Item('사용법').Activate()
    $xl.Calculation = -4105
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
