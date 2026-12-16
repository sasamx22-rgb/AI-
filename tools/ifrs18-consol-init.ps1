# IFRS 1118호 연결 작업 통합문서 시작 도구 (에이미용)
#   1) templates/IFRS18_consol_master_v2.xlsx (완성된 예시 시트 포함) 를 outputs/<약칭>/IFRS18_<약칭>_FY<연도>-consol-v<N>.xlsx 로 복사
#   2) -Companies 로 받은 회사 수 N 에 맞게 연결IS·연결CF 의 회사 열을 늘리거나 줄이고(합계 수식 범위 보정), 회사 머리글을 쓴다
#   3) -Attach 로 지정한 PBC 시트를 원본 그대로 PBC>> 뒤, 예시>> 앞에 첨부(선택적으로 새 이름 지정)
#   4) 연결IS·연결CF 의 "기준일 …" 셀을 첨부한 1번 회사 PL·CF 시트의 기준일 셀 링크로 바꾼다(못 찾으면 그대로 두고 보고)
# 금액 링크(회사별·연결조정·상세내역)는 이 도구가 만들지 않는다. 에이미가 자료의 라벨을 읽어 새로 쓴다(스킬 ifrs18-consol).
# 마스터와 원본 파일은 수정하지 않는다. 같은 이름의 결과 파일이 있으면 중단한다(덮어쓰지 않음).
#
# 사용 예:
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-consol-init.ps1 -Company ABC -Year 2025 `
#     -Companies "ABC;DEF" -Attach "C:\...\ABC.xlsx|PL결과|1.ABC PL;C:\...\DEF.xlsx|PL결과|2.DEF PL;C:\...\연결.xlsx|PL정산표|연결PL정산표"
# -Attach 항목은 "파일경로|시트이름[|새 시트 이름]" 이고 항목은 ';' 로 구분한다. 연결CF 자료가 없으면 CF 시트는 붙이지 않는다.
param(
    [Parameter(Mandatory = $true)][string]$Company,
    [Parameter(Mandatory = $true)][int]$Year,
    [Parameter(Mandatory = $true)][string]$Companies,
    [string[]]$Attach = @(),
    [int]$Version = 1,
    [string]$Master = '',
    [string]$OutDir = ''
)
$ErrorActionPreference = 'Stop'
$Attach = @(($Attach -join ';') -split ';' | Where-Object { $_ })
$names = @(($Companies -split ';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
if ($names.Count -lt 2) { throw '연결은 회사가 2개 이상이어야 합니다(-Companies "A;B;...").' }
$N = $names.Count
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if (-not $Master) { $Master = Join-Path $root 'templates\IFRS18_consol_master_v2.xlsx' }
if (-not $OutDir) { $OutDir = Join-Path $root "outputs\$Company" }
if (-not (Test-Path -LiteralPath $Master)) { throw "연결 마스터 양식이 없습니다: $Master (tools\ifrs18-build-consol-master-example.ps1 로 만든다)" }
$out = Join-Path $OutDir ("IFRS18_{0}_FY{1}-consol-v{2}.xlsx" -f $Company, $Year, $Version)
if (Test-Path -LiteralPath $out) { throw "이미 있습니다(덮어쓰지 않음): $out" }
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
Copy-Item -LiteralPath $Master -Destination $out

# 열 늘리기/줄이기: $rowFrom:$rowTo 범위에서 회사 열 N0(마스터는 4)을 N 으로 바꾼다.
#   $firstCo = 첫 회사 열 번호, 마스터의 마지막 회사 열 = $firstCo + 3, 단순 합계 열 = $firstCo + 4
function Resize-CompanyCols($ws, [int]$rowFrom, [int]$rowTo, [int]$firstCo, [int]$n) {
    $k = $n - 4
    if ($k -eq 0) { return }
    $lastCo = $firstCo + 3                       # 마스터의 마지막 회사 열
    $rg = $ws.Range($ws.Cells.Item($rowFrom, 1), $ws.Cells.Item($rowTo, 1))
    if ($k -gt 0) {
        $ins = $ws.Range($ws.Cells.Item($rowFrom, $lastCo + 1), $ws.Cells.Item($rowTo, $lastCo + $k))
        $ins.Insert(-4161) | Out-Null            # xlShiftToRight
        $tmpl = $ws.Range($ws.Cells.Item($rowFrom, $lastCo), $ws.Cells.Item($rowTo, $lastCo))
        $tmpl.Copy() | Out-Null
        $ws.Range($ws.Cells.Item($rowFrom, $lastCo + 1), $ws.Cells.Item($rowTo, $lastCo + $k)).PasteSpecial(-4104) | Out-Null
    } else {
        $del = $ws.Range($ws.Cells.Item($rowFrom, $firstCo + $n), $ws.Cells.Item($rowTo, $lastCo))
        $del.Delete(-4159) | Out-Null            # xlShiftToLeft
    }
    # 단순 합계 열의 SUM(첫회사:마지막회사) 범위를 새 회사 수에 맞춘다
    $sumCol = $firstCo + $n
    $a1 = $ws.Cells.Item(1, $firstCo).Address($false, $false) -replace '\d+', ''
    $a2 = $ws.Cells.Item(1, $firstCo + $n - 1).Address($false, $false) -replace '\d+', ''
    $fixed = 0
    for ($r = $rowFrom; $r -le $rowTo; $r++) {
        $c = $ws.Cells.Item($r, $sumCol)
        if ($c.HasFormula) {
            $f = [string]$c.Formula
            $nf = [regex]::Replace($f, '^=SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$', { param($m) if ($m.Groups[2].Value -eq $m.Groups[4].Value) { "=SUM($a1$($m.Groups[2].Value):$a2$($m.Groups[4].Value))" } else { $m.Value } })
            if ($nf -ne $f) { $c.Formula = $nf; $fixed++ }
        }
    }
    return $fixed
}

$report = New-Object System.Collections.Generic.List[string]
$xl = Start-Xl
$openSrc = @{}
try {
    $wb = $xl.Workbooks.Open($out, 0, $false)
    $is = $wb.Worksheets.Item('연결IS'); $cf = $wb.Worksheets.Item('연결CF')

    # ---- 회사 열 수 맞추기 (마스터는 4개) ----
    if ($N -ne 4) {
        # 연결IS 2번 표: 회사 열 D(4)~, 헤더·표 범위는 "목표 범주" 머리글 위(연결조정 띠) ~ 검증 행
        $hdr = $null; for ($r = 30; $r -le 60; $r++) { if ([string]$is.Cells.Item($r, 2).Value2 -eq '목표 범주') { $hdr = $r; break } }
        if (-not $hdr) { throw '연결IS 2번 표의 "목표 범주" 머리글을 찾지 못했습니다.' }
        $ver = $null; for ($r = $hdr + 1; $r -le $hdr + 40; $r++) { if ([string]$is.Cells.Item($r, 2).Value2 -eq '검증') { $ver = $r; break } }
        if (-not $ver) { throw '연결IS 2번 표의 "검증" 행을 찾지 못했습니다.' }
        $f1 = Resize-CompanyCols $is ($hdr - 1) $ver 4 $N
        $report.Add("연결IS 2번 표: 회사 열 $N 개로 조정 (합계 수식 $f1 칸 보정)")
        # 상세내역 6개 블록: 제목 행 "(n) … 상세내역" ~ 검증 행, 회사 열 C(3)~
        $blocks = @(); $lastRow = $is.UsedRange.Row + $is.UsedRange.Rows.Count - 1
        for ($r = $ver + 1; $r -le $lastRow; $r++) {
            $b = [string]$is.Cells.Item($r, 2).Value2
            if ($b -match '^\(\d\)\s.*상세내역') { $blocks += , @($r, 0) }
        }
        for ($i = 0; $i -lt $blocks.Count; $i++) {
            for ($r = $blocks[$i][0] + 1; $r -le $lastRow; $r++) { if ([string]$is.Cells.Item($r, 2).Value2 -eq '검증') { $blocks[$i][1] = $r; break } }
        }
        # 아래 블록부터 처리해야 위 블록의 행 번호가 흔들리지 않는다(셀 이동은 가로뿐이라 사실 무관하지만 안전하게)
        $tot = 0; foreach ($bk in ($blocks | Sort-Object { $_[0] } -Descending)) { $tot += (Resize-CompanyCols $is $bk[0] $bk[1] 3 $N) }
        $report.Add("연결IS 상세내역 $($blocks.Count)개 블록: 회사 열 $N 개로 조정 (합계 수식 $tot 칸 보정)")
        # 연결CF 2·3번 표: 회사 열 C(3)~, 머리글 "과목 | 단순 합계 …" 행 ~ 검증 행
        $cfHeads = @(); $cfLast = $cf.UsedRange.Row + $cf.UsedRange.Rows.Count - 1
        for ($r = 50; $r -le $cfLast; $r++) { if (([string]$cf.Cells.Item($r, 2).Value2 -eq '과목') -and ([string]$cf.Cells.Item($r, 7).Value2 -eq '단순 합계')) { $cfHeads += $r } }
        $cfBlocks = @(); foreach ($h in $cfHeads) { for ($r = $h + 1; $r -le $cfLast; $r++) { if ([string]$cf.Cells.Item($r, 2).Value2 -eq '검증') { $cfBlocks += , @(($h - 1), $r); break } } }
        $tot2 = 0; foreach ($bk in ($cfBlocks | Sort-Object { $_[0] } -Descending)) { $tot2 += (Resize-CompanyCols $cf $bk[0] $bk[1] 3 $N) }
        $report.Add("연결CF $($cfBlocks.Count)개 표: 회사 열 $N 개로 조정 (합계 수식 $tot2 칸 보정)")
    } else { $report.Add('회사 4개: 열 조정 없음') }
    # 회사 머리글(연결IS 2번 표). 연결CF 머리글 행(과목 | 회사1 …)과 상세내역 머리글은 마스터 수식이 이 행을 링크하거나 같은 글자를 쓴다.
    $hdrRow = $null; for ($r = 30; $r -le 60; $r++) { if ([string]$is.Cells.Item($r, 2).Value2 -eq '목표 범주') { $hdrRow = $r; break } }
    for ($i = 0; $i -lt $N; $i++) { $is.Cells.Item($hdrRow, 4 + $i).Value2 = [string]$names[$i] }
    foreach ($r in 1..200) {
        if (([string]$cf.Cells.Item($r, 2).Value2 -eq '과목') -and ([string]$cf.Cells.Item($r, 7 + $N - 4).Value2 -eq '단순 합계')) {
            for ($i = 0; $i -lt $N; $i++) { $cf.Cells.Item($r - 0, 3 + $i).Formula = "=연결IS!" + $is.Cells.Item($hdrRow, 4 + $i).Address($true, $true) }
        }
    }
    $report.Add('회사 머리글: ' + ($names -join ' / '))

    # ---- PBC 첨부 (PBC>> 뒤, 예시>> 앞. 예시 구역이 없는 양식이면 맨 끝) ----
    $attached = @{}
    foreach ($item in $Attach) {
        $p = $item.Split('|')
        if ($p.Count -lt 2 -or $p.Count -gt 3) { throw "-Attach 형식은 '파일경로|시트이름[|새 이름]' 입니다: $item" }
        $path = $p[0]; $sheet = $p[1]; $newName = $(if ($p.Count -eq 3 -and $p[2]) { $p[2] } else { $sheet })
        if (-not (Test-Path -LiteralPath $path)) { throw "첨부 원본이 없습니다: $path" }
        if ($newName.Length -gt 31) { throw "시트 이름은 31자 이하여야 합니다: $newName" }
        if (-not $openSrc.ContainsKey($path)) { $openSrc[$path] = $xl.Workbooks.Open($path, 0, $true) }
        $srcWs = $openSrc[$path].Worksheets.Item($sheet)
        $dup = $false; foreach ($s in $wb.Worksheets) { if ($s.Name -eq $newName) { $dup = $true } }
        if ($dup) { throw "이미 같은 이름의 시트가 있습니다: $newName" }
        $ex = $null; foreach ($s in $wb.Worksheets) { if ($s.Name -eq '예시>>') { $ex = $s } }
        if ($null -ne $ex) { $srcWs.Copy($ex) | Out-Null; $nw = $wb.Worksheets.Item($ex.Index - 1) }
        else { $srcWs.Copy([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null; $nw = $wb.Worksheets.Item($wb.Worksheets.Count) }
        $nw.Name = $newName; $nw.Visible = -1
        $attached[$newName] = $nw
        $report.Add("PBC 첨부: '$newName' ← $([IO.Path]::GetFileName($path))!$sheet ($($nw.UsedRange.Address($false, $false)))")
    }
    $links = $wb.LinkSources(1)
    if ($null -ne $links) { foreach ($l in $links) { $wb.BreakLink($l, 1); $report.Add("외부 링크를 값으로 고정: $l") } }
    for ($i = $wb.Names.Count; $i -ge 1; $i--) {
        $nm = $wb.Names.Item($i)
        if ($nm.Name -match '_xlnm|_xlfn') { continue }
        if ($nm.RefersTo -match '\[|#REF!') { try { $nm.Delete() } catch { } }
    }

    # ---- 기준일 링크 ----
    function Find-BaseDateCell($sheetObj) {
        $top = $sheetObj.Range($sheetObj.Cells.Item(1, 1), $sheetObj.Cells.Item(8, 12))
        foreach ($cell in $top.Cells) { $v = $cell.Value2; if (($v -is [string]) -and ($v -match '^기준일')) { return $cell } }
        return $null
    }
    foreach ($pair in @(@('연결IS', 'PL'), @('연결CF', 'CF'))) {
        $target = $wb.Worksheets.Item($pair[0])
        $tcell = Find-BaseDateCell $target
        $src = $null
        foreach ($k in ($attached.Keys | Sort-Object)) { if ($k -match '^1\.' -and $k -match ($pair[1] + '\s*$')) { $src = $attached[$k]; $srcName = $k } }
        if ($null -eq $tcell) { $report.Add("경고: $($pair[0]) 에 '기준일 …' 표시 셀이 없음"); continue }
        $fallback = $false
        if ($null -eq $src -and $pair[1] -eq 'CF') {
            # 연결CF 자료가 없으면(틀만) 기준일은 1번 회사 PL 시트의 기준일 셀을 링크한다(마스터에 남은 예전 날짜 글자를 없애기 위함)
            foreach ($k in ($attached.Keys | Sort-Object)) { if ($k -match '^1\.' -and $k -match 'PL\s*$') { $src = $attached[$k]; $srcName = $k; $fallback = $true } }
        }
        if ($null -eq $src) { $report.Add("미연결: $($pair[0]) 기준일 - 첨부된 1번 회사 $($pair[1]) 시트가 없음. 마스터에 남은 예전 날짜 글자($($tcell.Text))가 그대로이니 에이미가 링크하거나 보고"); continue }
        $sc = Find-BaseDateCell $src
        if ($null -eq $sc) { $report.Add("미연결: $($pair[0]) 기준일 - '$srcName' 시트에서 '기준일' 글자를 못 찾음(에이미가 확인)"); continue }
        $tcell.Formula = "='" + $srcName + "'!" + $sc.Address($false, $false)
        $report.Add("기준일 링크: $($pair[0])!$($tcell.Address($false,$false)) = '$srcName'!$($sc.Address($false,$false)) -> $($tcell.Text)" + $(if ($fallback) { ' (연결CF 자료 없음: 1번 회사 PL 기준일로 대체)' } else { '' }))
    }
    $wb.Worksheets.Item('사용법').Activate()
    $wb.Save(); $wb.Close($false)
}
catch { Write-Output ("오류 위치: " + $_.InvocationInfo.PositionMessage); throw }
finally {
    foreach ($k in $openSrc.Keys) { try { $openSrc[$k].Close($false) } catch { } }
    Stop-Xl $xl
}
$report | ForEach-Object { Write-Output $_ }
Write-Output "결과: $out"
