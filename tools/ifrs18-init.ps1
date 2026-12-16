# IFRS 1118호 작업 통합문서 시작 도구 (에이미용)
#   1) templates/IFRS18_master_v2.xlsx (완성된 예시 시트 포함) 를 outputs/<약칭>/IFRS18_<약칭>_FY<연도>-v<N>.xlsx 로 복사
#   2) 기초정보 시트(기준일 이름 정의, 자료 매핑 표) 생성, 사용법에 한 줄 추가
#   3) 작업 시트의 "기준일 …" 표시 셀을 =기준일 수식으로 연결
#   4) -Attach 로 지정한 PBC 시트를 원본 그대로 PBC>> 뒤에 첨부(외부 링크는 값으로 고정하고 보고)
# 마스터와 원본 파일은 수정하지 않는다. 같은 이름의 결과 파일이 있으면 중단한다(덮어쓰지 않음).
#
# 사용 예:
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-init.ps1 -Company ABC -Year 2025 `
#     -BaseDate 2025-12-31 -Attach "C:\...\분개장.xlsx|분개장","C:\...\분개장.xlsx|퇴직급여"
# -Attach 항목은 "파일경로|시트이름". 같은 파일의 여러 시트는 항목을 나눠서 적는다.
param(
    [Parameter(Mandatory = $true)][string]$Company,
    [Parameter(Mandatory = $true)][int]$Year,
    [Parameter(Mandatory = $true)][string]$BaseDate,
    [string[]]$Attach = @(),
    [int]$Version = 1,
    [string]$CompanyName = '',
    [string]$Master = '',
    [string]$OutDir = ''
)
$ErrorActionPreference = 'Stop'
# -File 실행에서는 배열 인수가 한 문자열로 오므로 ';' 로도 나눈다 (예: -Attach "a.xlsx|분개장;a.xlsx|퇴직급여")
$Attach = @(($Attach -join ';') -split ';' | Where-Object { $_ })
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if (-not $Master) { $Master = Join-Path $root 'templates\IFRS18_master_v2.xlsx' }
if (-not $OutDir) { $OutDir = Join-Path $root "outputs\$Company" }
if (-not (Test-Path -LiteralPath $Master)) { throw "마스터 양식이 없습니다: $Master (tools\ifrs18-build-master-example.ps1 로 만든다)" }
$bd = [datetime]::Parse($BaseDate)
$out = Join-Path $OutDir ("IFRS18_{0}_FY{1}-v{2}.xlsx" -f $Company, $Year, $Version)
if (Test-Path -LiteralPath $out) { throw "이미 있습니다(덮어쓰지 않음): $out" }
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
Copy-Item -LiteralPath $Master -Destination $out

$report = New-Object System.Collections.Generic.List[string]
$xl = Start-Xl
$openSrc = @{}
try {
    $wb = $xl.Workbooks.Open($out, 0, $false)
    $guide = $wb.Worksheets.Item('사용법')

    # ---- 기초정보 시트 ----
    $ws = $wb.Worksheets.Add([Type]::Missing, $guide)
    $ws.Name = '기초정보'
    $ws.Tab.Color = $guide.Tab.Color
    $ws.Cells.Font.Name = '맑은 고딕'; $ws.Cells.Font.Size = 10
    $ws.Columns.Item(1).ColumnWidth = 2
    $ws.Columns.Item(2).ColumnWidth = 24; $ws.Columns.Item(3).ColumnWidth = 26
    $ws.Columns.Item(4).ColumnWidth = 36; $ws.Columns.Item(5).ColumnWidth = 30; $ws.Columns.Item(6).ColumnWidth = 14
    # 서식은 사용법 시트의 제목·섹션·헤더·본문에서 복사
    $fmt = @(@('B2:D2', 'B2:F2'), @('B5:D5', 'B4:F4'), @('B6:D6', 'B5:F5'), @('B14:D14', 'B13:F13'))
    $copyFmt = {
        param($srcAddr, $dstAddr)
        $guide.Range($srcAddr).Copy() | Out-Null
        $ws.Range($dstAddr).PasteSpecial(-4122) | Out-Null
    }
    & $copyFmt 'B2:D2' 'B2:F2'
    & $copyFmt 'B5:D5' 'B4:F4'
    & $copyFmt 'B6:D6' 'B5:F5'
    & $copyFmt 'B6:D6' 'B14:F14'
    & $copyFmt 'B5:D5' 'B13:F13'
    $ws.Range('B2').Value2 = 'IFRS 1118호 전환  |  기초정보'
    $ws.Range('B4').Value2 = '1. 입력 (기준일을 바꾸면 작업 시트의 기준일 표시가 따라 바뀝니다)'
    $ws.Range('B5').Value2 = '항목'; $ws.Range('C5').Value2 = '값'; $ws.Range('D5').Value2 = '설명'
    $ws.Range('B6').Value2 = '기준일'; $ws.Range('C6').Value2 = $bd.ToOADate(); $ws.Range('C6').NumberFormat = 'yyyy.mm.dd'
    $ws.Range('D6').Value2 = '보고 기준일 (이름 정의 기준일)'
    $ws.Range('B7').Value2 = '회사명'; if ($CompanyName) { $ws.Range('C7').Value2 = [string]$CompanyName }; $ws.Range('D7').Value2 = '선택 입력'
    $ws.Range('B8').Value2 = '단위'; $ws.Range('C8').Value2 = '원'; $ws.Range('D8').Value2 = '선택 입력'
    $ws.Range('B9').Value2 = '기준일 표시'; $ws.Range('C9').Formula = '=TEXT(기준일,"yyyy.mm.dd")'; $ws.Range('D9').Value2 = '수식 (표시용)'
    $ws.Range('B10').Value2 = '기준일 전표형'; $ws.Range('C10').Formula = '=TEXT(기준일,"yyyy-mm-dd")'; $ws.Range('D10').Value2 = '수식 (추가 회계처리 전표일자용)'
    $ws.Range('B11').Value2 = '회계연도'; $ws.Range('C11').Formula = '=YEAR(기준일)'; $ws.Range('D11').Value2 = '수식'
    $ws.Range('B6:D11').Font.Color = 0
    # 이름 정의는 기준일 셀을 가리킨 뒤 수식을 쓴다 (수식 쓰기 전에 이름이 있어야 한다)
    $wb.Names.Add('기준일', '=기초정보!$C$6') | Out-Null
    $ws.Range('C9').Formula = '=TEXT(기준일,"yyyy.mm.dd")'
    $ws.Range('C10').Formula = '=TEXT(기준일,"yyyy-mm-dd")'
    $ws.Range('C11').Formula = '=YEAR(기준일)'
    foreach ($a in 'C6', 'C7', 'C8') {
        $ws.Range($a).Font.Color = (Get-ColorInt '#0000FF'); $ws.Range($a).Interior.Color = (Get-ColorInt '#FFF2CC')
    }
    $ws.Range('B13').Value2 = '2. 자료 매핑 (제출/건너뜀 기록, 이후 수식은 이 표의 실제 시트·범위를 참조)'
    $heads = '역할', '제출/건너뜀', '원본 파일명', '시트·범위', '확신도'
    for ($i = 0; $i -lt 5; $i++) { $ws.Cells.Item(14, 2 + $i).Value2 = [string]$heads[$i] }
    $roles = '분개장', '조정분개', '손익 비교자료', '현금흐름 자료', '이자원가 구분 자료', '회사 추가 분류 기준'
    for ($i = 0; $i -lt $roles.Count; $i++) {
        $ws.Cells.Item(15 + $i, 2).Value2 = [string]$roles[$i]
        $ws.Cells.Item(15 + $i, 3).Value2 = '미정'
    }
    $ws.Range('B15:F20').Font.Color = 0
    $ws.Range('B15:F20').Borders.LineStyle = 1
    $ws.Range('B15:F20').Borders.Color = (Get-ColorInt '#BFBFBF')
    $ws.Range('B6:D11').Borders.LineStyle = 1
    $ws.Range('B6:D11').Borders.Color = (Get-ColorInt '#BFBFBF')
    $ws.Activate()
    try { $xl.ActiveWindow.DisplayGridlines = $false } catch { }
    $report.Add('기초정보 시트 생성 (사용법 바로 뒤), 이름 정의 기준일 = 기초정보!$C$6')

    # 사용법에 안내 한 줄
    $lastRow = $guide.UsedRange.Row + $guide.UsedRange.Rows.Count - 1
    $nr = $lastRow + 2
    $guide.Range('B7:D7').Copy() | Out-Null
    $guide.Range("B${nr}:D${nr}").PasteSpecial(-4122) | Out-Null
    $guide.Range("B$nr").Value2 = '기초정보'
    $guide.Range("C$nr").Value2 = '기준일·회사명 입력, 자료 매핑(제출/건너뜀) 기록. 기준일을 바꾸면 작업 시트의 기준일 표시가 따라 바뀜'
    $guide.Range("D$nr").Value2 = '비워 두면 기준일 표시가 0으로 보임'

    # ---- 기준일 표시 셀 연결 ----
    $linked = 0
    foreach ($sn in 'PL_재구분_수행', 'CF_재구분_수행', '총괄표_별도_수행', '계정벌범주재분류_수행') {
        $sh = $wb.Worksheets.Item($sn)
        $top = $sh.Range($sh.Cells.Item(1, 1), $sh.Cells.Item(8, 12))
        foreach ($cell in $top.Cells) {
            $v = $cell.Value2
            if (($v -is [string]) -and ($v -match '^기준일\s')) {
                $cell.Formula = '="기준일 "&TEXT(기준일,"yyyy.mm.dd")'
                $linked++
                $report.Add("기준일 연결: $sn!$($cell.Address($false, $false))")
            }
        }
    }
    if ($linked -eq 0) { $report.Add('경고: 기준일 표시 셀을 찾지 못함(틀에 "기준일 …" 글자가 없음)') }

    # ---- PBC 첨부 ----
    $before = $wb.Worksheets.Item('IFRS18이슈')     # PBC>> 뒤, IFRS18이슈 앞에 붙인다
    foreach ($item in $Attach) {
        $parts = $item.Split('|')
        if ($parts.Count -ne 2) { throw "-Attach 형식은 '파일경로|시트이름' 입니다: $item" }
        $path = $parts[0]; $sheet = $parts[1]
        if (-not (Test-Path -LiteralPath $path)) { throw "첨부 원본이 없습니다: $path" }
        if (-not $openSrc.ContainsKey($path)) { $openSrc[$path] = $xl.Workbooks.Open($path, 0, $true) }
        $srcWb = $openSrc[$path]
        $srcWs = $srcWb.Worksheets.Item($sheet)
        $target = $sheet
        $exists = $false; foreach ($s in $wb.Worksheets) { if ($s.Name -eq $target) { $exists = $true } }
        $srcWs.Copy($before) | Out-Null
        $newWs = $wb.Worksheets.Item($before.Index - 1)
        if ($exists) {
            $alt = $sheet + '(' + [IO.Path]::GetFileNameWithoutExtension($path) + ')'
            if ($alt.Length -gt 31) { $alt = $alt.Substring(0, 31) }
            $newWs.Name = $alt; $target = $alt
        } else { $newWs.Name = $sheet }
        $newWs.Visible = -1
        $ur = $newWs.UsedRange
        $report.Add("PBC 첨부: '$($target)' ← $([IO.Path]::GetFileName($path))!$sheet ($($ur.Address($false, $false)))")
    }
    # 외부 링크는 값으로 고정
    $links = $wb.LinkSources(1)
    if ($null -ne $links) {
        foreach ($l in $links) { $wb.BreakLink($l, 1); $report.Add("외부 링크를 값으로 고정: $l") }
    }
    # 가져오면서 딸려 온 이름 정의 중 외부·깨진 것 제거
    for ($i = $wb.Names.Count; $i -ge 1; $i--) {
        $nm = $wb.Names.Item($i)
        if ($nm.Name -eq '기준일' -or $nm.Name -match '_xlnm|_xlfn') { continue }
        if ($nm.RefersTo -match '\[|#REF!') { try { $nm.Delete() } catch { } }
    }
    $wb.Worksheets.Item('사용법').Activate()
    $wb.Save()
    $wb.Close($false)
}
catch { Write-Output ("오류 위치: " + $_.InvocationInfo.PositionMessage); throw }
finally {
    foreach ($k in $openSrc.Keys) { try { $openSrc[$k].Close($false) } catch { } }
    Stop-Xl $xl
}
$report | ForEach-Object { Write-Output $_ }
Write-Output "결과: $out"
