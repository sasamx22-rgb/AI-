# IFRS 1118호 분개장 처리 도구 (에이미용): Step 1 손익전표 추출 + Step 2 분개장(작업)_수행 본문 채우기
#
# 두 가지 모드
#   -Mode List  : 분개장 시트의 (Code, 계정과목)별 건수·차변·대변 합계를 -OutFile 에 TSV 로 쓴다.
#                 에이미가 이 목록에서 손익 계정을 판단해 코드 목록(-PlCodes, 한 줄에 코드 하나)을 만든다.
#   -Mode Build : 코드 목록에 해당하는 전표 라인을 원본 그대로 '손익전표' 시트로 추출하고,
#                 '분개장(작업)_수행'의 (2) 기존 회계처리에 채운다(원본 열 순서 유지 + 순액·범주·신설 계정명·신설 Code).
#                 범주 칸은 비워 둔다(다음 단계 범주 분류에서 채운다).
#
# 원본 분개장 시트(PBC)는 수정하지 않는다. 헤더 행·열 구성(빈·중복 헤더 포함)은 그대로 옮긴다.
# 사용:
#   ... ifrs18-journal.ps1 -Work <결과.xlsx> -Sheet 분개장 -Mode List  -OutFile accounts.tsv
#   ... ifrs18-journal.ps1 -Work <결과.xlsx> -Sheet 분개장 -Mode Build -PlCodes plcodes.txt
param(
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Sheet,
    [ValidateSet('List', 'Build')][string]$Mode = 'Build',
    [int]$HeaderRow = 1,
    [string]$PlCodes = '',
    [string]$OutFile = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if (-not (Test-Path -LiteralPath $Work)) { throw "작업 파일이 없습니다: $Work" }
$report = New-Object System.Collections.Generic.List[string]

function ColL([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [string][char](65 + $m) + $s; $n = [math]::Floor(($n - 1) / 26) }; $s }

$xl = Start-Xl
try {
    $wb = $xl.Workbooks.Open($Work, 0, ($Mode -eq 'List'))
    $src = $wb.Worksheets.Item($Sheet)
    $ur = $src.UsedRange
    $lastRow = $ur.Row + $ur.Rows.Count - 1
    $lastCol = $ur.Column + $ur.Columns.Count - 1
    $data = $src.Range($src.Cells.Item($HeaderRow, 1), $src.Cells.Item($lastRow, $lastCol)).Value2
    $n = $lastRow - $HeaderRow            # 데이터 행 수
    $nc = $lastCol
    # 헤더 문자열
    $heads = @(); for ($j = 1; $j -le $nc; $j++) { $heads += [string]$data[1, $j] }
    # 필수 열 찾기 (Code 가 여러 개면 계정과목 바로 왼쪽의 것)
    $iName = [array]::IndexOf($heads, '계정과목') + 1
    $iDr = [array]::IndexOf($heads, '차변') + 1
    $iCr = [array]::IndexOf($heads, '대변') + 1
    if ($iName -lt 1 -or $iDr -lt 1 -or $iCr -lt 1) { throw "머리글에서 계정과목·차변·대변을 찾지 못했습니다(헤더 행 $HeaderRow): $($heads -join ' | ')" }
    $iCode = 0
    for ($j = 1; $j -le $nc; $j++) { if ($heads[$j - 1] -eq 'Code' -and $j -lt $iName) { $iCode = $j } }
    if ($iCode -eq 0) { for ($j = 1; $j -le $nc; $j++) { if ($heads[$j - 1] -eq 'Code') { $iCode = $j; break } } }
    if ($iCode -eq 0) { throw 'Code 열을 찾지 못했습니다.' }
    $report.Add("원본 '$Sheet': 데이터 $n 행, 열 $nc 개, Code=$(ColL $iCode) 계정과목=$(ColL $iName) 차변=$(ColL $iDr) 대변=$(ColL $iCr)")

    function CodeOf($v) { if ($null -eq $v) { return '' }; return ([string]$v).Trim() }
    function Num($v) { if ($v -is [double]) { return $v } ; if ($null -eq $v -or $v -eq '') { return 0.0 }; $d = 0.0; if ([double]::TryParse([string]$v, [ref]$d)) { return $d }; return 0.0 }

    if ($Mode -eq 'List') {
        $acc = @{}
        $totDr = 0.0; $totCr = 0.0; $noCode = 0
        for ($i = 2; $i -le $n + 1; $i++) {
            $code = CodeOf $data[$i, $iCode]
            if (-not $code) { $noCode++; continue }   # 합계·소계·빈 행
            $key = $code + "`t" + [string]$data[$i, $iName]
            if (-not $acc.ContainsKey($key)) { $acc[$key] = @(0, 0.0, 0.0) }
            $dr = Num $data[$i, $iDr]; $cr = Num $data[$i, $iCr]
            $acc[$key][0]++; $acc[$key][1] += $dr; $acc[$key][2] += $cr
            $totDr += $dr; $totCr += $cr
        }
        $lines = @("Code`t계정과목`t건수`t차변합`t대변합")
        foreach ($k in ($acc.Keys | Sort-Object)) { $v = $acc[$k]; $lines += ("{0}`t{1}`t{2}`t{3}" -f $k, $v[0], $v[1], $v[2]) }
        if (-not $OutFile) { throw '-OutFile 이 필요합니다.' }
        [IO.File]::WriteAllText($OutFile, ($lines -join "`r`n"), (New-Object Text.UTF8Encoding($true)))
        $report.Add("계정 목록 $($acc.Count)개 → $OutFile")
        $report.Add(("전체 차변 {0:N0} / 대변 {1:N0} / 차이 {2:N0}" -f $totDr, $totCr, ($totDr - $totCr)))
        if ($noCode) { $report.Add("Code 가 없는 행 $noCode 개(합계·빈 행 등)는 집계에서 뺐습니다.") }
        $wb.Close($false)
        $report | ForEach-Object { Write-Output $_ }
        return
    }

    # ---------------- Build ----------------
    if (-not $PlCodes -or -not (Test-Path -LiteralPath $PlCodes)) { throw '-PlCodes 코드 목록 파일이 필요합니다.' }
    $plSet = @{}
    foreach ($l in [IO.File]::ReadAllLines($PlCodes, [Text.Encoding]::UTF8)) { $t = $l.Trim(); if ($t) { $plSet[$t] = $true } }
    if ($plSet.Count -eq 0) { throw '코드 목록이 비어 있습니다.' }

    $sel = New-Object System.Collections.Generic.List[int]
    $sumDrAll = 0.0; $sumCrAll = 0.0
    for ($i = 2; $i -le $n + 1; $i++) {
        $sumDrAll += (Num $data[$i, $iDr]); $sumCrAll += (Num $data[$i, $iCr])
        if ($plSet.ContainsKey((CodeOf $data[$i, $iCode]))) { $sel.Add($i) }
    }
    $m = $sel.Count
    if ($m -eq 0) { throw '코드 목록에 해당하는 전표 라인이 없습니다.' }
    $arr = New-Object 'object[,]' $m, $nc
    $sumDr = 0.0; $sumCr = 0.0
    for ($k = 0; $k -lt $m; $k++) {
        $i = $sel[$k]
        for ($j = 1; $j -le $nc; $j++) { $arr[$k, ($j - 1)] = Get-RawValue $data[$i, $j] }
        $sumDr += (Num $data[$i, $iDr]); $sumCr += (Num $data[$i, $iCr])
    }

    # 열 서식(숫자·텍스트·날짜)은 원본 첫 데이터 행에서 가져온다
    $colFmt = @(); for ($j = 1; $j -le $nc; $j++) { $colFmt += [string]$src.Cells.Item($HeaderRow + 1, $j).NumberFormat }

    # ---- 손익전표 시트 ----
    $before = $wb.Worksheets.Item('IFRS18이슈')
    foreach ($s in @($wb.Worksheets)) { if ($s.Name -eq '손익전표') { throw "'손익전표' 시트가 이미 있습니다(덮어쓰지 않음). 새 버전에서 작업하세요." } }
    $pl = $wb.Worksheets.Add($before)
    $pl.Name = '손익전표'
    $src.Range($src.Cells.Item($HeaderRow, 1), $src.Cells.Item($HeaderRow, $nc)).Copy() | Out-Null
    $pl.Range($pl.Cells.Item(1, 1), $pl.Cells.Item(1, $nc)).PasteSpecial(-4122) | Out-Null
    for ($j = 1; $j -le $nc; $j++) {
        $pl.Columns.Item($j).ColumnWidth = $src.Columns.Item($j).ColumnWidth
        $pl.Range($pl.Cells.Item(2, $j), $pl.Cells.Item($m + 1, $j)).NumberFormat = $colFmt[$j - 1]
        $hv = $data[1, $j]; if ($null -ne $hv) { $pl.Cells.Item(1, $j).Value2 = (Get-RawValue $hv) }
    }
    $how1 = Set-RangeValue $pl.Range($pl.Cells.Item(2, 1), $pl.Cells.Item($m + 1, $nc)) $arr
    $report.Add("손익전표 쓰기 방식: $how1")
    $chkDr = $xl.WorksheetFunction.Sum($pl.Range($pl.Cells.Item(2, $iDr), $pl.Cells.Item($m + 1, $iDr)))
    $chkCr = $xl.WorksheetFunction.Sum($pl.Range($pl.Cells.Item(2, $iCr), $pl.Cells.Item($m + 1, $iCr)))
    $report.Add(("손익전표: {0} 행 (원본 {1} 행 중). 차변 {2:N0} / 대변 {3:N0} (시트 합계 {4:N0} / {5:N0})" -f $m, $n, $sumDr, $sumCr, $chkDr, $chkCr))
    if ([math]::Abs($chkDr - $sumDr) -gt 0.5 -or [math]::Abs($chkCr - $sumCr) -gt 0.5) { throw '손익전표 합계가 원본 추출 합계와 다릅니다.' }
    # 첫 데이터 행 누락 점검: 원본에서 처음 선택된 행의 Code 와 시트 첫 행 Code 대조
    $firstSrc = CodeOf $data[$sel[0], $iCode]; $firstPl = CodeOf $pl.Cells.Item(2, $iCode).Value2
    $report.Add("첫 행 대조: 원본 Code '$firstSrc' / 손익전표 Code '$firstPl' " + $(if ($firstSrc -eq $firstPl) { '일치' } else { '불일치' }))
    if ($firstSrc -ne $firstPl) { throw '손익전표 첫 행이 원본과 다릅니다.' }

    # ---- 분개장(작업)_수행 ----
    $jw = $wb.Worksheets.Item('분개장(작업)_수행')
    # 서식 견본을 임시 시트에 보관 (아래에서 틀 영역을 지우기 전에)
    $tmp = $wb.Worksheets.Add($before); $tmp.Name = '_fmt'
    $fmtSrc = @{ hOrig = 'B3'; hWork = 'M3'; bDate = 'B15'; bText = 'E15'; bNum = 'G15'; bNet = 'I15'; bWork = 'M15'; bWork2 = 'N15' }
    $pos = @{}; $row = 1
    foreach ($k in 'hOrig', 'hWork', 'bDate', 'bText', 'bNum', 'bNet', 'bWork', 'bWork2') {
        $jw.Range($fmtSrc[$k]).Copy() | Out-Null
        $tmp.Cells.Item($row, 1).PasteSpecial(-4122) | Out-Null
        $pos[$k] = $tmp.Cells.Item($row, 1); $row++
    }
    $colNet = 2 + $nc + 1; $colCat = $colNet + 1; $colNm = $colNet + 2; $colCd = $colNet + 3
    $widths = @{}
    # 기존 틀 본문·헤더 영역 지우기 (헤더 행 3·14, 본문 4~11·15~)
    $lastJ = [Math]::Max($jw.UsedRange.Row + $jw.UsedRange.Rows.Count - 1, 15 + $m)
    $jw.Range($jw.Cells.Item(3, 2), $jw.Cells.Item(3, 20)).Clear() | Out-Null
    $jw.Range($jw.Cells.Item(14, 2), $jw.Cells.Item(14, 20)).Clear() | Out-Null
    $jw.Range($jw.Cells.Item(4, 2), $jw.Cells.Item(11, 20)).Clear() | Out-Null
    $jw.Range($jw.Cells.Item(15, 2), $jw.Cells.Item($lastJ, 20)).Clear() | Out-Null
    $jw.AutoFilterMode = $false
    $setHeader = {
        param($hr)
        for ($j = 1; $j -le $nc; $j++) {
            $c = $jw.Cells.Item($hr, 1 + $j)
            $pos['hOrig'].Copy() | Out-Null; $c.PasteSpecial(-4122) | Out-Null
            $hv = $data[1, $j]; if ($null -ne $hv) { $c.Value2 = (Get-RawValue $hv) }
        }
        $wn = @('순액', 'K-IFRS 1118호(별도)', '별도 신설 계정명', '별도 신설 Code')
        for ($q = 0; $q -lt 4; $q++) {
            $c = $jw.Cells.Item($hr, $colNet + $q)
            $pos['hWork'].Copy() | Out-Null; $c.PasteSpecial(-4122) | Out-Null
            $c.Value2 = [string]$wn[$q]
        }
    }
    & $setHeader 3
    & $setHeader 14
    $firstB = 4; $lastB = 11
    $bodyFmt = {
        param($r1, $r2)
        for ($j = 1; $j -le $nc; $j++) {
            $kind = 'bText'; if ($heads[$j - 1] -eq '전표일자') { $kind = 'bDate' }; if ($j -eq $iDr -or $j -eq $iCr) { $kind = 'bNum' }
            $rg = $jw.Range($jw.Cells.Item($r1, 1 + $j), $jw.Cells.Item($r2, 1 + $j))
            $pos[$kind].Copy() | Out-Null; $rg.PasteSpecial(-4122) | Out-Null
            if ($kind -ne 'bNum') { $rg.NumberFormat = $colFmt[$j - 1] }
        }
        $rg = $jw.Range($jw.Cells.Item($r1, $colNet), $jw.Cells.Item($r2, $colNet)); $pos['bNet'].Copy() | Out-Null; $rg.PasteSpecial(-4122) | Out-Null
        $rg = $jw.Range($jw.Cells.Item($r1, $colCat), $jw.Cells.Item($r2, $colCat)); $pos['bWork'].Copy() | Out-Null; $rg.PasteSpecial(-4122) | Out-Null
        $rg = $jw.Range($jw.Cells.Item($r1, $colNm), $jw.Cells.Item($r2, $colCd)); $pos['bWork2'].Copy() | Out-Null; $rg.PasteSpecial(-4122) | Out-Null
        $jw.Range($jw.Cells.Item($r1, $colNm), $jw.Cells.Item($r2, $colCd)).NumberFormat = 'G/표준'
        $jw.Range($jw.Cells.Item($r1, $colCd), $jw.Cells.Item($r2, $colCd)).NumberFormat = '@'
    }
    $putFormulas = {
        param($r1, $r2)
        $cDr = ColL (1 + $iDr); $cCr = ColL (1 + $iCr); $cNm = ColL (1 + $iName); $cCo = ColL (1 + $iCode); $cCat = ColL $colCat
        # 새 Code 열은 텍스트 서식이면 수식이 글자로 저장되므로 일반 서식으로 먼저 바꾼다
        $jw.Range($jw.Cells.Item($r1, $colCd), $jw.Cells.Item($r2, $colCd)).NumberFormat = 'G/표준'
        $jw.Range($jw.Cells.Item($r1, $colNet), $jw.Cells.Item($r2, $colNet)).Formula = "=$cCr$r1-$cDr$r1"
        $jw.Range($jw.Cells.Item($r1, $colNm), $jw.Cells.Item($r2, $colNm)).Formula = "=IF($cCat$r1=`"`",`"`",$cNm$r1&`"_`"&LEFT($cCat$r1,2))"
        $jw.Range($jw.Cells.Item($r1, $colCd), $jw.Cells.Item($r2, $colCd)).Formula = "=IF($cCat$r1=`"`",`"`",$cCo$r1&`"-`"&IF($cCat$r1=`"영업범주`",1,IF($cCat$r1=`"투자범주`",2,IF($cCat$r1=`"재무범주`",3,IF($cCat$r1=`"법인세범주`",4,`"오류`")))))"
    }
    & $bodyFmt 4 11
    & $putFormulas 4 11
    $e = 14 + $m
    & $bodyFmt 15 $e
    # 값 쓰기 (원본 열 순서 그대로)
    $how2 = Set-RangeValue $jw.Range($jw.Cells.Item(15, 2), $jw.Cells.Item($e, 1 + $nc)) $arr
    & $putFormulas 15 $e
    # 열 너비: 원본 열은 손익전표 너비, 작업 열은 틀 너비
    for ($j = 1; $j -le $nc; $j++) { $jw.Columns.Item(1 + $j).ColumnWidth = [Math]::Max($src.Columns.Item($j).ColumnWidth, 9) }
    $jw.Columns.Item(2 + $nc).ColumnWidth = 1.89
    $jw.Columns.Item($colNet).ColumnWidth = 16.22; $jw.Columns.Item($colCat).ColumnWidth = 24.89
    $jw.Columns.Item($colNm).ColumnWidth = 30; $jw.Columns.Item($colCd).ColumnWidth = 18
    # 필터는 (2) 헤더 행에
    $jw.Range($jw.Cells.Item(14, 2), $jw.Cells.Item($e, $colCd)).AutoFilter() | Out-Null
    $tmp.Delete()
    $xl.Calculate()
    $netSum = $xl.WorksheetFunction.Sum($jw.Range($jw.Cells.Item(15, $colNet), $jw.Cells.Item($e, $colNet)))
    $report.Add(("분개장(작업)_수행 (2): 15~{0}행 ({1} 줄), 열 {2}~{3} + 작업 열 {4}~{5}. 순액 합계 {6:N0} (대변-차변 {7:N0})" -f $e, $m, (ColL 2), (ColL (1 + $nc)), (ColL $colNet), (ColL $colCd), $netSum, ($sumCr - $sumDr)))
    if ([math]::Abs($netSum - ($sumCr - $sumDr)) -gt 0.5) { throw '순액 합계가 손익전표(대변-차변)와 다릅니다.' }
    $report.Add("분개장(작업)_수행 쓰기 방식: $how2")
    # 수식이 글자로 저장되지 않았는지
    $t = [string]$jw.Cells.Item(15, $colNet).Formula
    if (-not $t.StartsWith('=')) { throw '순액 수식이 글자로 저장되었습니다.' }
    $report.Add('수식 저장 확인: 순액 수식 정상, 범주 열은 비어 있음(다음 단계에서 분류)')
    # 틀의 다른 시트(CF 등)가 분개장(작업)_수행 (1) 영역을 참조하는 수식은 틀 기준 열(순액 I, 범주 O)이므로 실제 열로 다시 쓴다.
    $nL = ColL $colNet; $cL = ColL $colCat; $fixed = 0
    foreach ($s in $wb.Worksheets) {
        if ($s.Name -eq '분개장(작업)_수행' -or $s.Name -eq '사용법') { continue }
        $f = $s.UsedRange.Find("분개장(작업)_수행'!", [Type]::Missing, -4123, 2)
        if ($null -eq $f) { continue }
        $first = $f.Address($false, $false); $c = $f; $guard = 0
        do {
            $old = [string]$c.Formula
            $new = $old.Replace('$I$4:$I$11', ('$' + $nL + '$4:$' + $nL + '$11')).Replace('$O$4:$O$11', ('$' + $cL + '$4:$' + $cL + '$11'))
            if ($new -ne $old -and ($nL -ne 'I' -or $cL -ne 'O')) { $c.Formula = $new; $fixed++; $report.Add("참조 열 다시 쓰기: $($s.Name)!$($c.Address($false,$false))") }
            $c = $s.UsedRange.FindNext($c); $guard++
        } while ($null -ne $c -and $c.Address($false, $false) -ne $first -and $guard -lt 50)
    }
    $wb.Worksheets.Item('사용법').Activate()
    $wb.Save()
    $wb.Close($false)
}
catch { $report | ForEach-Object { Write-Output $_ }; Write-Output ("오류 위치: " + $_.InvocationInfo.PositionMessage); throw }
finally { Stop-Xl $xl }
$report | ForEach-Object { Write-Output $_ }
