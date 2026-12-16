# IFRS 1118호 연결 마스터 양식 만들기 (개발·관리용, 로컬 실행)
#
# 사용자가 준 예시 연결 작업 파일에서 "빈 틀"만 남겨 templates/IFRS18_consol_master_v1.xlsx 를 만든다.
#   - 남기는 것: 사용법, 연결정산표>>, 연결IS, 연결CF, PBC>> (표 구조·서식만)
#   - 지우는 것: PBC 데이터 시트(연결PL정산표·연결CF정산표·회사별 PL/CF), 숨김 숫자 시트, 이름 정의, 문서 속성,
#               연결IS·연결CF 안의 다른 시트를 가리키는 수식(링크는 에이미가 자료의 라벨을 읽어 새로 쓴다)
# 원본 파일은 읽기 전용으로 열고 수정하지 않는다. 결과는 templates/ (커밋 제외)에 둔다.
# 실제 회사 데이터가 남지 않았는지 -Forbid 로 받은 문자열을 모든 셀에서 검색한다(이 파일에 회사명을 적지 않는다).
#
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-build-consol-master.ps1 `
#         -Source "C:\...\(예시) IFRS18_작업파일_연결.xlsx" -Forbid "회사명1","회사명2" -Force
param(
    [Parameter(Mandatory = $true)][string]$Source,
    [string]$Dest = '',
    [string[]]$Forbid = @(),
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if (-not $Dest) { $Dest = Join-Path $root 'templates\IFRS18_consol_master_v1.xlsx' }
. (Join-Path $root 'tools\ifrs18-lib.ps1')
$keep = @('사용법', '연결정산표>>', '연결IS', '연결CF', 'PBC>>')
$linkSheets = @('연결IS', '연결CF')

if (-not (Test-Path -LiteralPath $Source)) { throw "원본 파일이 없습니다: $Source" }
if ((Test-Path -LiteralPath $Dest) -and -not $Force) { throw "이미 있습니다. 덮어쓰려면 -Force: $Dest" }
$destDir = Split-Path -Parent $Dest
if (-not (Test-Path -LiteralPath $destDir)) { New-Item -ItemType Directory -Path $destDir | Out-Null }

$xl = Start-Xl
$report = New-Object System.Collections.Generic.List[string]
$step = ''
try {
    $wb = $xl.Workbooks.Open($Source, 0, $true)
    if (Test-Path -LiteralPath $Dest) { Remove-Item -LiteralPath $Dest -Force }
    $wb.SaveAs($Dest, 51)

    $step = '1) 시트 이름 확인'
    $names = @(); foreach ($s in $wb.Worksheets) { $names += $s.Name }
    foreach ($k in $keep) { if ($names -notcontains $k) { throw "필요한 시트가 없습니다: $k (예시 파일이 다른 구성입니다)" } }

    $step = '2) 다른 시트를 가리키는 수식 지우기'
    foreach ($n in $linkSheets) {
        $ws = $wb.Worksheets.Item($n); $cleared = 0
        $f = $ws.UsedRange.Find('!', [Type]::Missing, -4123, 2)
        if ($null -ne $f) {
            $first = $f.Address($false, $false); $c = $f; $guard = 0; $targets = New-Object System.Collections.Generic.List[string]
            do { if ($c.HasFormula) { $targets.Add($c.Address($false, $false)) }; $c = $ws.UsedRange.FindNext($c); $guard++ } while ($null -ne $c -and $c.Address($false, $false) -ne $first -and $guard -lt 5000)
            foreach ($a in $targets) { $ws.Range($a).ClearContents() | Out-Null; $cleared++ }
        }
        # 값으로 입력된 숫자(연결조정 금액 등 회사 데이터일 수 있음)도 지운다. 문자(라벨)는 남긴다.
        $nums = 0; try { $rg = $ws.UsedRange.SpecialCells(2, 1); $nums = $rg.Count; $rg.ClearContents() | Out-Null } catch { }   # xlConstants, xlNumbers
        $report.Add("$n : 다른 시트 참조 수식 $cleared 칸, 숫자 상수 $nums 칸 지움")
    }

    $step = '3) 시트 삭제'
    $deleted = @()
    foreach ($n in $names) {
        if ($keep -contains $n) { continue }
        $ws = $wb.Worksheets.Item($n); $ws.Visible = -1; $ws.Delete(); $deleted += $n
    }
    $report.Add("삭제한 시트 $($deleted.Count)개: " + ($deleted -join ', '))

    $step = '4) 이름 정의 정리'
    $nameCount = $wb.Names.Count; $delNames = 0
    for ($i = $wb.Names.Count; $i -ge 1; $i--) {
        $nm = $wb.Names.Item($i)
        if ($nm.Name -notmatch '_xlnm') { try { $nm.Delete(); $delNames++ } catch { $report.Add("이름 삭제 불가(무시): $($nm.Name)") } }
        elseif ($nm.RefersTo -match '#REF!') { $nm.Delete(); $delNames++ }
    }
    $report.Add("이름 정의 $nameCount 개 중 $delNames 개 삭제")

    $step = '5) 사용법 문구'
    $guide = $wb.Worksheets.Item('사용법')
    $fnd = $guide.UsedRange.Find('ifrs-consol-settlement', [Type]::Missing, -4123, 2)
    if ($null -ne $fnd) { $fnd.Value2 = '채팅앱의 에이미가 ifrs18-consol 스킬로 회사 수 N을 자동 인식해 작성(상세 규칙 포함)'; $report.Add("사용법 스킬 이름 문구 교체: $($fnd.Address($false,$false))") }

    $step = '5-2) 연결IS 1번 표 라벨 보정'
    $isw = $wb.Worksheets.Item('연결IS'); $lbl = $isw.Range('B18')
    if ([string]$lbl.Value2 -eq '법인세비용차감전순손실') { $lbl.Value2 = '법인세비용차감전순이익'; $report.Add('연결IS B18 라벨 보정: 순손실 -> 순이익(1118 열 라벨과 일치)') }

    $step = '6) 문서 속성 제거'
    $wb.RemoveDocumentInformation(99)

    $step = '7) 점검'
    $problems = New-Object System.Collections.Generic.List[string]
    foreach ($ws in $wb.Worksheets) {
        $ur = $ws.UsedRange; $vals = $ur.Formula
        $rows = $ur.Rows.Count; $cols = $ur.Columns.Count; $r0 = $ur.Row; $c0 = $ur.Column
        if ($rows * $cols -eq 1) { $vals = New-Object 'object[,]' 1, 1; $vals[0, 0] = $ur.Formula }
        $lo1 = $vals.GetLowerBound(0); $lo2 = $vals.GetLowerBound(1)
        for ($i = 0; $i -lt $rows; $i++) { for ($j = 0; $j -lt $cols; $j++) {
            $v = $vals[($lo1 + $i), ($lo2 + $j)]
            if ($v -isnot [string] -or $v -eq '') { continue }
            $addr = $ws.Cells.Item($r0 + $i, $c0 + $j).Address($false, $false)
            if ($v -match '#REF!') { $problems.Add("#REF! $($ws.Name)!$addr") }
            if ($v -match '\[[^\]]+\.xls') { $problems.Add("외부링크 $($ws.Name)!$addr") }
            if ($v.StartsWith('=') -and $v.Contains('!')) { $problems.Add("다른 시트 참조 수식 남음 $($ws.Name)!$addr") }
            foreach ($f in $Forbid) { if ($f -and $v.Contains($f)) { $problems.Add("금지문자열 '$f' $($ws.Name)!$addr") } }
        } }
        $const = 0; try { $const = $ws.UsedRange.SpecialCells(2).Count } catch { }
        $report.Add(('{0,-14} 사용범위 {1,-14} 상수 셀 {2}' -f $ws.Name, $ws.UsedRange.Address($false, $false), $const))
    }
    $links = $wb.LinkSources(1); if ($null -ne $links) { $problems.Add('외부 링크 원본: ' + ($links -join '; ')) }
    $wb.Worksheets.Item('사용법').Activate()
    $wb.Save(); $wb.Close($false)

    $report | ForEach-Object { Write-Output $_ }
    if ($problems.Count -gt 0) {
        Write-Output "== 문제 $($problems.Count)건 =="; $problems | Select-Object -First 60 | ForEach-Object { Write-Output $_ }
        Write-Output '결과: FAIL (마스터를 쓰기 전에 위 문제를 해결하세요)'; exit 1
    }
    Write-Output "결과: PASS → $Dest"
}
catch { Write-Output "실패 단계: $step"; throw }
finally { Stop-Xl $xl }
