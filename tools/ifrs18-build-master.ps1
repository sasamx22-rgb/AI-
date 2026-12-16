# IFRS 1118호 마스터 양식 만들기 (개발·관리용, 로컬 실행)
#
# 사용자가 준 예시 작업 파일(별도)에서 "빈 틀"만 남겨 templates/IFRS18_master_v1.xlsx 를 만든다.
#   - 남기는 것: 사용법, 구분 시트(정산표>> 작업>> 이슈메모>> PBC>>), _수행 틀 8종, IFRS18이슈
#   - 지우는 것: 예시 시트, PBC 데이터 시트(분개장원본·손익전표·퇴직급여 등), 숨김 숫자 시트, 이름 정의, 문서 속성(작성자 등)
#   - PL_재구분_수행의 "2. 상세내역"은 틀에 서식이 없어서, 예시 시트의 첫 블록 서식을 옮겨 둔다(값은 복사하지 않음).
# 원본 파일은 읽기 전용으로 열고 수정하지 않는다. 결과 파일은 templates/ (커밋 제외)에 둔다.
# 실제 회사 데이터가 남지 않았는지 -Forbid 로 받은 문자열을 모든 셀에서 검색해 확인한다(이 파일에 회사명을 적지 않는다).
#
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-build-master.ps1 `
#         -Source "C:\...\(예시) IFRS18_작업파일_별도.v16.xlsx" -Forbid "회사명1","회사명2"
param(
    [Parameter(Mandatory = $true)][string]$Source,
    [string]$Dest = "",
    [string[]]$Forbid = @(),
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
if (-not $Dest) { $Dest = Join-Path (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)) 'templates\IFRS18_master_v1.xlsx' }

$keep = @('사용법', '정산표>>', 'PL_재구분_수행', 'CF_재구분_수행', '작업>>', '총괄표_별도_수행',
          '계정벌범주재분류_수행', '분개장(작업)_수행', '이슈메모>>', '판관비_투자재무분류_수행',
          '영업외손익_영업분류_수행', '애매한분류_수행', 'PBC>>', 'IFRS18이슈')
$exampleSheet = 'PL_재구분'           # 상세내역 서식 원본(삭제 전에 사용)
$detailRows   = '37:47'               # "2. 상세내역" 제목 + 첫 블록(제목·헤더·항목 5행·소계·검증)

if (-not (Test-Path -LiteralPath $Source)) { throw "원본 파일이 없습니다: $Source" }
if ((Test-Path -LiteralPath $Dest) -and -not $Force) { throw "이미 있습니다. 덮어쓰려면 -Force: $Dest" }
$destDir = Split-Path -Parent $Dest
if (-not (Test-Path -LiteralPath $destDir)) { New-Item -ItemType Directory -Path $destDir | Out-Null }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 3   # 매크로 사용 안 함
$report = New-Object System.Collections.Generic.List[string]
try {
    $wb = $xl.Workbooks.Open($Source, 0, $true)       # 링크 갱신 안 함, 읽기 전용
    if (Test-Path -LiteralPath $Dest) { Remove-Item -LiteralPath $Dest -Force }
    $wb.SaveAs($Dest, 51)                              # 이후 작업은 복사본

    $step = "1) "; # 1) 시트 이름 확인
    $names = @(); foreach ($s in $wb.Worksheets) { $names += $s.Name }
    foreach ($k in $keep + $exampleSheet) {
        if ($names -notcontains $k) { throw "필요한 시트가 없습니다: $k (예시 파일이 다른 구성입니다)" }
    }

    $step = "2) "; # 2) 상세내역 서식 옮기기 (값 아님, 서식만)
    $src = $wb.Worksheets.Item($exampleSheet)
    $dst = $wb.Worksheets.Item('PL_재구분_수행')
    $src.Range("B$($detailRows.Split(':')[0]):K$($detailRows.Split(':')[1])").Copy() | Out-Null
    $dst.Range("B$($detailRows.Split(':')[0])").PasteSpecial(-4122) | Out-Null    # xlPasteFormats
    for ($r = [int]$detailRows.Split(':')[0]; $r -le [int]$detailRows.Split(':')[1]; $r++) {
        $dst.Rows.Item($r).RowHeight = $src.Rows.Item($r).RowHeight
    }
    $rng = $dst.Range("B$($detailRows.Split(':')[0]):K$($detailRows.Split(':')[1])")
    $null = $rng.FormatConditions.Delete()   # 조건부 서식은 도구가 규칙대로 새로 넣는다
    $report.Add("상세내역 서식 견본: 예시 $exampleSheet 행 $detailRows → PL_재구분_수행")

    $step = "3) "; # 3) 시트 삭제 (숨김 포함)
    $deleted = @()
    foreach ($n in $names) {
        if ($keep -contains $n) { continue }
        $ws = $wb.Worksheets.Item($n)
        $ws.Visible = -1
        $ws.Delete()
        $deleted += $n
    }
    $report.Add("삭제한 시트 $($deleted.Count)개: " + ($deleted -join ', '))

    $step = "4) "; # 4) 이름 정의 정리 (_xlnm 인쇄·필터 이름만 남김)
    $nameCount = $wb.Names.Count; $delNames = 0
    for ($i = $wb.Names.Count; $i -ge 1; $i--) {
        $nm = $wb.Names.Item($i)
        if ($nm.Name -notmatch "_xlnm") { try { $nm.Delete(); $delNames++ } catch { $report.Add("이름 삭제 불가(무시): $($nm.Name) → $($nm.RefersTo)") } }
        elseif ($nm.RefersTo -match '#REF!') { $nm.Delete(); $delNames++ }
    }
    $report.Add("이름 정의 $nameCount 개 중 $delNames 개 삭제")

    $step = "5) "; # 5) 사용법 안내 문구(스킬 이름) 채팅앱용으로
    $guide = $wb.Worksheets.Item('사용법')
    if ($guide.Range('B3').Value2 -match '^사용할 스킬') {
        $guide.Range('B3').Value2 = '작업 방식: 채팅앱에서 에이미가 이 양식을 복사해 작성합니다 (분개장 원본 → 손익전표 → 1118호 범주 분류 → 총괄표 → PL·CF 재구분)'
    }

    $step = "6) "; # 6) 문서 속성(작성자·최근 사용자 등) 제거
    $wb.RemoveDocumentInformation(99)   # xlRDIAll

    $step = "7) "; # 7) 점검: #REF!, 외부 링크, 금지 문자열, 값 상수 현황
    $problems = New-Object System.Collections.Generic.List[string]
    foreach ($ws in $wb.Worksheets) {
        $ur = $ws.UsedRange
        $vals = $ur.Formula
        $r0 = $ur.Row; $c0 = $ur.Column
        $rows = $ur.Rows.Count; $cols = $ur.Columns.Count
        if ($rows * $cols -eq 1) { $vals = New-Object 'object[,]' 1, 1; $vals[0, 0] = $ur.Formula }
        $lo1 = $vals.GetLowerBound(0); $lo2 = $vals.GetLowerBound(1)
        for ($i = 0; $i -lt $rows; $i++) {
            for ($j = 0; $j -lt $cols; $j++) {
                $v = $vals[($lo1 + $i), ($lo2 + $j)]
                if ($v -isnot [string] -or $v -eq '') { continue }
                $addr = $ws.Cells.Item($r0 + $i, $c0 + $j).Address($false, $false)
                if ($v -match '#REF!') { $problems.Add("#REF! $($ws.Name)!$addr") }
                if ($v -match '\[[^\]]+\.xls') { $problems.Add("외부링크 $($ws.Name)!$addr") }
                foreach ($f in $Forbid) { if ($f -and $v.Contains($f)) { $problems.Add("금지문자열 '$f' $($ws.Name)!$addr") } }
            }
        }
        $const = 0
        try { $const = $ws.UsedRange.SpecialCells(2).Count } catch { }   # xlCellTypeConstants
        $report.Add(("{0,-28} 사용범위 {1,-14} 상수 셀 {2}" -f $ws.Name, $ws.UsedRange.Address($false, $false), $const))
    }
    $links = $wb.LinkSources(1)
    if ($null -ne $links) { $problems.Add("외부 링크 원본: " + ($links -join '; ')) }

    $wb.Worksheets.Item('사용법').Activate()
    $wb.Save()
    $wb.Close($false)

    $report | ForEach-Object { Write-Output $_ }
    if ($problems.Count -gt 0) {
        Write-Output "== 문제 $($problems.Count)건 =="
        $problems | Select-Object -First 60 | ForEach-Object { Write-Output $_ }
        Write-Output "결과: FAIL (마스터를 쓰기 전에 위 문제를 해결하세요)"
        exit 1
    }
    Write-Output "결과: PASS → $Dest"
}
catch { Write-Output "실패 단계: $step"; throw }
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
