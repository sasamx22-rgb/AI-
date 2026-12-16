# [가상 샘플 전용] 에이미가 직접 COM으로 쓰는 단계(분류·총괄표·계정벌·분류 시트·PL 상세내역)를 sample-ifrs18-journal.xlsx 에 대해 실행하는 회귀 시험용 스크립트다.
# Get-Rule 의 계정 코드·적요는 가상 샘플 전용이다. 실제 업무에서는 에이미가 회사 분개장을 읽고 규칙을 새로 만든다. 실제 회사 자료는 이 파일에 적지 않는다.
# 에이미 직접 작성(도구 없음): Step 2-1(이자원가구분 줄), Step 3~6(분류·분류 시트·총괄표·계정벌·PL 상세내역), 검증 칸 조건부 서식, 자료 매핑
param(
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [Parameter(Mandatory = $true)][string]$Root
)
$ErrorActionPreference = 'Stop'
. (Join-Path $Root 'tools\ifrs18-lib.ps1')
$report = New-Object System.Collections.Generic.List[string]
function W($ws, [int]$r, [int]$c, $v) { $ws.Cells.Item($r, $c).Value2 = (Get-RawValue $v) }
function WF($ws, [int]$r, [int]$c, [string]$f) { $ws.Cells.Item($r, $c).Formula = $f }
function Fmt($ws, [string]$src, [string]$dst) { $ws.Range($src).Copy() | Out-Null; $ws.Range($dst).PasteSpecial(-4122) | Out-Null }
function ColL([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int][math]::Floor(($n - 1) / 26) }; return $s }
$NUMF = '#,##0;[빨강](#,##0);-'

# ---- 계정 매핑(재무제표 계정명, 현행범주) : 비교자료가 없어 에이미가 매핑(확신도 중) ----
$acct = @{
    '40400' = @('매출액', '매출'); '41200' = @('매출액', '매출')
    '45500' = @('매출원가', '매출원가'); '50800' = @('매출원가', '매출원가'); '51800' = @('매출원가', '매출원가')
    '80100' = @('판매비와관리비', '판관비'); '80800' = @('판매비와관리비', '판관비'); '80900' = @('판매비와관리비', '판관비'); '81100' = @('판매비와관리비', '판관비')
    '90100' = @('금융수익', '영업외손익'); '92000' = @('기타수익', '영업외손익'); '93100' = @('금융비용', '영업외손익')
    '99900' = @('법인세비용', '법인세')
}
$catList = @('영업범주', '투자범주', '재무범주', '법인세범주')
$suffix = @{ '영업범주' = 1; '투자범주' = 2; '재무범주' = 3; '법인세범주' = 4 }

# ---- 분류 규칙(코드·적요 조합 단위) ----
function Get-Rule([string]$code, [string]$memo) {
    switch ($code) {
        { $_ -in '40400', '41200', '45500', '50800', '51800', '80100', '80800', '81100' } { return @{ cat = '영업범주'; basis = '기본 규칙: 일상 영업 손익은 영업 범주(문단 52)'; amb = $false } }
        '90100' {
            if ($memo -like '*임차보증금*') { return @{ cat = '영업범주'; basis = 'IFRS18이슈 4·42(임차보증금 현할차 이자수익 → 영업)'; amb = $false } }
            return @{ cat = '투자범주'; basis = '기본 규칙: 예금 이자수익은 투자 범주(문단 53⑵·54); IFRS18이슈 해당 거래 없음'; amb = $false }
        }
        '92000' {
            if ($memo -like '*외화예금*') { return @{ cat = '투자범주'; basis = 'IFRS18이슈 2(외화 보통예금 외환차손익 → 투자)'; amb = $false } }
            return @{ cat = '영업범주'; basis = ''; amb = $true; alt = '투자범주'; reason = '외환차익의 원천(외화예금 여부)을 적요로 알 수 없음' }
        }
        '93100' { return @{ cat = '재무범주'; basis = '기본 규칙: 자금조달 부채 이자비용은 재무 범주(문단 59⑴·60, B52⑴)'; amb = $false } }
        '99900' { return @{ cat = '법인세범주'; basis = '기본 규칙: 법인세비용은 법인세 범주(문단 67)'; amb = $false } }
        '80900' {
            if ($memo -like '*전환사채*') {
                return @{ cat = '영업범주'; basis = ''; amb = $true; alt = '재무범주'
                    reason = '전환사채 공정가치 평가 수수료: IFRS18이슈 10(발행 시 → 재무)과 10.1(발행 후 결산 시 → 영업)이 갈리는데 적요만으로 발행 시점을 알 수 없음. 발행 시이면 재무(문단 60⑵), 결산 시이면 영업. 확인 전까지 현재 범주(영업) 유지'
                    para = '문단 60⑵(부채의 발행과 직접 관련된 증분비용), B52, IFRS18이슈 10·10.1' }
            }
            return @{ cat = '영업범주'; basis = '기본 규칙: 일상 영업 비용(문단 52)'; amb = $false }
        }
    }
    throw "분류 규칙이 없는 계정: $code ($memo) - 사용자에게 확인 필요"
}

$xl = Start-Xl
try {
    $wb = $xl.Workbooks.Open($Work, 0, $false)
    $jw = $wb.Worksheets.Item('분개장(작업)_수행')
    $tb = $wb.Worksheets.Item('총괄표_별도_수행')
    $ab = $wb.Worksheets.Item('계정벌범주재분류_수행')
    $pl = $wb.Worksheets.Item('PL_재구분_수행')
    $cf = $wb.Worksheets.Item('CF_재구분_수행')
    $s1 = $wb.Worksheets.Item('판관비_투자재무분류_수행')
    $s2 = $wb.Worksheets.Item('영업외손익_영업분류_수행')
    $s3 = $wb.Worksheets.Item('애매한분류_수행')
    $ret = $wb.Worksheets.Item('퇴직급여')

    # 열 위치는 헤더 라벨로 찾는다
    function ColOf($ws, [int]$hr, [string]$label) { for ($c = 1; $c -le 30; $c++) { if ([string]$ws.Cells.Item($hr, $c).Value2 -eq $label) { return $c } }; throw "헤더 '$label' 없음($($ws.Name) 행 $hr)" }
    $hr2 = 14
    $cDate = ColOf $jw $hr2 '전표일자'; $cNo = ColOf $jw $hr2 '전표번호'; $cKind = ColOf $jw $hr2 '구분'; $cCode = ColOf $jw $hr2 'Code'
    $cName = ColOf $jw $hr2 '계정과목'; $cDr = ColOf $jw $hr2 '차변'; $cCr = ColOf $jw $hr2 '대변'; $cPart = ColOf $jw $hr2 '거래처'
    $cMemo = ColOf $jw $hr2 '적요'; $cNet = ColOf $jw $hr2 '순액'; $cCat = ColOf $jw $hr2 'K-IFRS 1118호(별도)'
    $L = @{}; foreach ($k in 'Date', 'No', 'Kind', 'Code', 'Name', 'Dr', 'Cr', 'Part', 'Memo', 'Net', 'Cat') { $L[$k] = ColL (Get-Variable "c$k").Value }
    $last2 = 15; while ([string]$jw.Cells.Item($last2 + 1, $cCode).Value2 -ne '') { $last2++ }
    $report.Add("분개장(작업)_수행 (2): 15~$last2 행, 열: 순액 $($L.Net), 범주 $($L.Cat)")

    # ---- Step 2-1: (1) 추가 회계처리 - 이자원가구분 줄(이자원가 구분 자료의 이자원가 행) ----
    $retCols = @(@('50800', 'C'), @('51800', 'D'), @('80800', 'E'))   # 퇴직급여 시트의 열(용역매출원가·제조인건비·판매관리비)과 퇴직급여 계정 코드
    $r = 4
    foreach ($rc in $retCols) {
        $code = $rc[0]; $src = $rc[1]
        for ($q = 0; $q -lt 2; $q++) {
            $jw.Cells.Item($r, $cDate).NumberFormat = 'G/표준'
            WF $jw $r $cDate '=TEXT(기준일,"yyyy-mm-dd")'
            W $jw $r $cKind 'IFRS조정'
            $jw.Cells.Item($r, $cCode).NumberFormat = '@'; W $jw $r $cCode $code
            W $jw $r $cName '퇴직급여'
            if ($q -eq 0) { WF $jw $r $cCr "='퇴직급여'!`$$src`$4"; W $jw $r $cMemo '퇴직급여 이자원가 구분 - 영업범주에서 차감'; W $jw $r $cCat '영업범주' }
            else { WF $jw $r $cDr "='퇴직급여'!`$$src`$4"; W $jw $r $cMemo '퇴직급여 이자원가 구분 - 재무범주로 이동'; W $jw $r $cCat '재무범주' }
            $r++
        }
    }
    $lastAdj = $r - 1
    $report.Add("(1) 추가 회계처리: 4~$lastAdj 행 이자원가구분 줄 $($lastAdj - 3)줄(3쌍), 금액은 퇴직급여 시트 이자원가 행 참조")

    # ---- Step 3: 범주 분류 (규칙을 (코드,적요) 단위로 만들어 일괄 적용) ----
    $ruleLog = New-Object System.Collections.Generic.List[string]
    $amb = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    for ($row = 15; $row -le $last2; $row++) {
        $code = ([string]$jw.Cells.Item($row, $cCode).Value2).Trim(); $memo = [string]$jw.Cells.Item($row, $cMemo).Value2
        $rule = Get-Rule $code $memo
        W $jw $row $cCat $rule.cat
        $key = "$code|$memo"
        if (-not $seen.ContainsKey($key)) { $seen[$key] = 1; $ruleLog.Add("$code $([string]$jw.Cells.Item($row,$cName).Value2) / 적요 '$memo' → $($rule.cat) / " + $(if ($rule.amb) { "애매: $($rule.reason)" } else { $rule.basis })) }
        if ($rule.amb) { $amb.Add(@{ row = $row; rule = $rule }) }
    }
    $jw.Range($jw.Cells.Item(4, $cCat), $jw.Cells.Item($last2, $cCat)).HorizontalAlignment = -4131
    $xl.Calculate()

    # 순액 읽기
    $lines = New-Object System.Collections.Generic.List[object]
    $rowsAll = @(4..$lastAdj) + @(15..$last2)
    foreach ($row in $rowsAll) {
        $lines.Add(@{ row = $row; code = ([string]$jw.Cells.Item($row, $cCode).Value2).Trim(); cat = [string]$jw.Cells.Item($row, $cCat).Value2; net = [double]$jw.Cells.Item($row, $cNet).Value2 })
    }
    # 계정·범주별 집계
    $codes = @($lines | ForEach-Object { $_.code } | Sort-Object -Unique)
    $nameOf = @{}; foreach ($row in 15..$last2) { $nameOf[([string]$jw.Cells.Item($row, $cCode).Value2).Trim()] = [string]$jw.Cells.Item($row, $cName).Value2 }
    $sumBy = @{}; foreach ($ln in $lines) { $k = $ln.code + '|' + $ln.cat; if (-not $sumBy.ContainsKey($k)) { $sumBy[$k] = 0.0 }; $sumBy[$k] += $ln.net }
    # 재무범주 행 사전 생성 대상: 퇴직급여·급여 계정 중 매출원가·판관비
    $pre = @{}
    foreach ($c in $codes) { if (($nameOf[$c] -like '*퇴직급여*' -or $nameOf[$c] -like '*급여*') -and $acct[$c][1] -in '매출원가', '판관비') { $pre[$c] = $true } }

    function Get-Disc([string]$code, [string]$cat, [double]$amt) {
        $cur = $acct[$code][1]
        switch ($cat) {
            '영업범주' { switch ($cur) { '매출' { return '매출액' } '매출원가' { return '매출원가' } '판관비' { return '판매비와관리비' } default { if ($amt -ge 0) { return '기타영업수익' } else { return '기타영업비용' } } } }
            '투자범주' { if ($amt -ge 0) { return '투자수익' } else { return '투자비용' } }
            '재무범주' { if ($amt -gt 0) { return '재무수익' } else { return '재무비용' } }
            '법인세범주' { return '법인세비용' }
        }
    }

    # ---- Step 5: 총괄표 / 계정벌 ----
    $JS = "'분개장(작업)_수행'!"
    $rngNet = "$JS`$$($L.Net)`$4:`$$($L.Net)`$2000"; $rngCode = "$JS`$$($L.Code)`$4:`$$($L.Code)`$2000"; $rngCat = "$JS`$$($L.Cat)`$4:`$$($L.Cat)`$2000"
    $tbRows = New-Object System.Collections.Generic.List[object]
    $rt = 7; $idx = 0; $acctRows = @{}
    foreach ($c in $codes) {
        $cats = @($catList | Where-Object { $sumBy.ContainsKey("$c|$_") -or ($_ -eq '재무범주' -and $pre.ContainsKey($c)) })
        $first = $rt
        $k = 0
        foreach ($cat in $cats) {
            $amt = 0.0; if ($sumBy.ContainsKey("$c|$cat")) { $amt = $sumBy["$c|$cat"] }
            $disc = Get-Disc $c $cat $amt
            if ($cat -eq '재무범주' -and $amt -eq 0) { $disc = '재무비용' }
            $tbRows.Add(@{ r = $rt; code = $c; cat = $cat; disc = $disc; name = $nameOf[$c]; first = ($k -eq 0); firstRow = $first; idx = $idx })
            $rt++; $k++
        }
        $acctRows[$c] = @($first, ($rt - 1)); $idx++
    }
    $sumRow = $rt
    $lastBody = $rt - 1
    # 서식: 7행 서식을 본문·합계 행에 복사(틀 서식 기준)
    Fmt $tb 'A7:N7' "A8:N$sumRow"
    Fmt $ab 'A7:L7' "A8:L$(6 + $codes.Count + 1)"
    $tb.Range("C7:C$sumRow").NumberFormat = '@'
    foreach ($e in $tbRows) {
        $r = $e.r; $c = $e.code
        if ($e.first) {
            W $tb $r 2 $e.name; W $tb $r 3 $c
            WF $tb $r 4 "=SUMIFS($rngNet,$rngCode,`$C`$$($e.firstRow))"
            W $tb $r 5 $acct[$c][0]; W $tb $r 6 $acct[$c][1]
        }
        W $tb $r 8 $e.disc; W $tb $r 9 $e.name; W $tb $r 10 $e.cat
        W $tb $r 11 ("$c-" + $suffix[$e.cat]); W $tb $r 12 ($e.name + '_' + $e.cat.Substring(0, 2))
        WF $tb $r 13 "=SUMIFS($rngNet,$rngCode,`$C`$$($e.firstRow),$rngCat,`$J$r)"
        if ($e.first) { $ar = $acctRows[$c]; WF $tb $r 14 "=ROUND(D$($ar[0])-SUM(M$($ar[0]):M$($ar[1])),0)=0" }
    }
    W $tb $sumRow 2 '합계'
    WF $tb $sumRow 4 "=SUM(D7:D$lastBody)"; WF $tb $sumRow 13 "=SUM(M7:M$lastBody)"; WF $tb $sumRow 14 "=ROUND(D$sumRow-M$sumRow,0)=0"
    $tb.Range("B${sumRow}:N$sumRow").Font.Bold = $true
    $tb.Range("B${sumRow}:N$sumRow").Borders.Item(8).LineStyle = 1
    # 번갈아 색 (G열 제외)
    foreach ($e in $tbRows) { if ($e.idx % 2 -eq 1) { foreach ($rg in "B$($e.r):F$($e.r)", "H$($e.r):N$($e.r)") { $tb.Range($rg).Interior.Color = (Get-ColorInt '#EAF1FB') } } }
    $tb.Range("D7:D$sumRow").NumberFormat = $NUMF; $tb.Range("M7:M$sumRow").NumberFormat = $NUMF
    $tb.Range("N7:N$sumRow").HorizontalAlignment = -4108
    $tb.Range("C7:C$sumRow").HorizontalAlignment = -4131
    # 계정벌
    $ra = 7; $i2 = 0
    foreach ($c in $codes) {
        W $ab $ra 2 $nameOf[$c]; $ab.Cells.Item($ra, 3).NumberFormat = '@'; W $ab $ra 3 $c
        WF $ab $ra 4 "=SUMIFS($rngNet,$rngCode,`$C$ra)"
        W $ab $ra 5 $acct[$c][0]; W $ab $ra 6 $acct[$c][1]
        for ($q = 0; $q -lt 4; $q++) { WF $ab $ra (8 + $q) "=SUMIFS($rngNet,$rngCode,`$C$ra,$rngCat,$(ColL (8 + $q))`$6)" }
        WF $ab $ra 12 "=ROUND(D$ra-SUM(H${ra}:K$ra),0)=0"
        if ($i2 % 2 -eq 1) { foreach ($rg in "B${ra}:F$ra", "H${ra}:L$ra") { $ab.Range($rg).Interior.Color = (Get-ColorInt '#EAF1FB') } }
        $ra++; $i2++
    }
    $absum = $ra; $ablast = $ra - 1
    W $ab $absum 2 '합계'
    WF $ab $absum 4 "=SUM(D7:D$ablast)"; for ($q = 0; $q -lt 4; $q++) { WF $ab $absum (8 + $q) "=SUM($(ColL (8 + $q))7:$(ColL (8 + $q))$ablast)" }
    WF $ab $absum 12 "=ROUND(D$absum-SUM(H${absum}:K$absum),0)=0"
    $ab.Range("B${absum}:L$absum").Font.Bold = $true; $ab.Range("B${absum}:L$absum").Borders.Item(8).LineStyle = 1
    $ab.Range("D7:D$absum").NumberFormat = $NUMF; $ab.Range("H7:K$absum").NumberFormat = $NUMF
    $ab.Range("L7:L$absum").HorizontalAlignment = -4108; $ab.Range("C7:C$absum").HorizontalAlignment = -4131
    foreach ($ws in $tb, $ab) { if ($ws.AutoFilterMode) { $ws.AutoFilterMode = $false }; $lc = $(if ($ws.Name -like '총괄표*') { 14 } else { 12 }); $ws.Range($ws.Cells.Item(6, 2), $ws.Cells.Item(6, $lc)).AutoFilter() | Out-Null }
    $xl.Calculate()
    $report.Add("총괄표 7~$lastBody 행 + 합계 $sumRow, 계정벌 7~$ablast 행 + 합계 $absum")

    # ---- Step 4: 분류 시트 3종 ----
    $JW = "'분개장(작업)_수행'!"
    function IdxF([string]$col, [int]$r, [bool]$text) { $f = "=INDEX($JW`$$col`:`$$col,`$A$r)"; if ($text) { $f += '&""' }; return $f }
    # (a) 판관비_투자재무분류: 현행 매출·매출원가·판관비 계정인데 투자·재무범주인 줄
    $a = @($lines | Where-Object { $acct[$_.code][1] -in '매출', '매출원가', '판관비' -and $_.cat -in '투자범주', '재무범주' })
    # (b) 영업외손익_영업분류: 현행 영업외손익 계정인데 영업범주인 줄
    $b = @($lines | Where-Object { $acct[$_.code][1] -eq '영업외손익' -and $_.cat -eq '영업범주' })
    function Fill-List($ws, $items, [int]$ncols, [bool]$withPartner, [string]$why) {
        $n = $items.Count
        if ($n -eq 0) { W $ws 4 1 '해당 없음'; return }
        if ($n -gt 1) { Fmt $ws "A4:$(ColL $ncols)4" "A5:$(ColL $ncols)$(3 + $n)" }
        for ($i = 0; $i -lt $n; $i++) {
            $r = 4 + $i; $it = $items[$i]
            W $ws $r 1 $it.row
            WF $ws $r 2 (IdxF $L.Date $r $true); WF $ws $r 3 (IdxF $L.No $r $true); WF $ws $r 4 (IdxF $L.Code $r $true); WF $ws $r 5 (IdxF $L.Name $r $true)
            WF $ws $r 6 (IdxF $L.Dr $r $false); WF $ws $r 7 (IdxF $L.Cr $r $false); WF $ws $r 8 (IdxF $L.Memo $r $true)
            if ($withPartner) { WF $ws $r 9 (IdxF $L.Part $r $true); WF $ws $r 10 (IdxF $L.Cat $r $true); W $ws $r 11 $why }
            else { WF $ws $r 9 (IdxF $L.Cat $r $true); W $ws $r 10 $why }
        }
        $ws.Range("F4:G$(3 + $n)").NumberFormat = $NUMF
    }
    Fill-List $s1 $a 10 $false '이자원가(연금부채 이자비용)는 자금조달에만 관련되지 않는 부채의 이자비용으로 재무 범주(문단 59⑵·61⑴, B53⑷; IFRS18이슈 1)'
    Fill-List $s2 $b 11 $true 'IFRS18이슈 4·42: 임차보증금 현재가치할인차금 이자수익은 영업 범주'
    function Fill-Summary($ws, $items, [int]$c0, [int]$listCols, [int]$n) {
        # 요약표: (계정코드, 범주) 단위
        $keys = @($items | ForEach-Object { $_.code + '|' + $_.cat } | Sort-Object -Unique)
        $m = $keys.Count
        if ($m -eq 0) { return }
        $lastList = 3 + $items.Count
        $cA = $(if ($listCols -eq 10) { 'D' } else { 'D' })
        $lc = @{ Code = 'D'; Name = 'E'; Dr = 'F'; Cr = 'G'; Cat = $(if ($listCols -eq 10) { 'I' } else { 'J' }) }
        $c1 = ColL $c0; $c2 = ColL ($c0 + 1); $c3 = ColL ($c0 + 2)
        if ($m -ge 1) { Fmt $ws "$c1`4:$(ColL ($c0 + 6))4" "$c1`5:$(ColL ($c0 + 6))$(4 + $m)" }
        for ($i = 0; $i -lt $m; $i++) {
            $r = 4 + $i; $kc, $kcat = $keys[$i] -split '\|'
            $ws.Cells.Item($r, $c0).NumberFormat = '@'; W $ws $r $c0 $kc
            W $ws $r ($c0 + 1) $nameOf[$kc]; W $ws $r ($c0 + 2) $kcat
            $crit = "`$$($lc.Code)`$4:`$$($lc.Code)`$$lastList,`$$c1$r,`$$($lc.Cat)`$4:`$$($lc.Cat)`$$lastList,`$$c3$r"
            WF $ws $r ($c0 + 3) "=COUNTIFS($crit)"
            WF $ws $r ($c0 + 4) "=SUMIFS(`$$($lc.Dr)`$4:`$$($lc.Dr)`$$lastList,$crit)"
            WF $ws $r ($c0 + 5) "=SUMIFS(`$$($lc.Cr)`$4:`$$($lc.Cr)`$$lastList,$crit)"
            WF $ws $r ($c0 + 6) "=$(ColL ($c0 + 5))$r-$(ColL ($c0 + 4))$r"
        }
        $sr = 4 + $m
        W $ws $sr ($c0 + 1) '합계'
        foreach ($q in 3, 4, 5, 6) { WF $ws $sr ($c0 + $q) "=SUM($(ColL ($c0 + $q))4:$(ColL ($c0 + $q))$($sr - 1))" }
        $ws.Range("$c1$sr`:$(ColL ($c0 + 6))$sr").Font.Bold = $true
        $ws.Range("$(ColL ($c0 + 4))4:$(ColL ($c0 + 6))$sr").NumberFormat = '#,##0;(#,##0);-'
    }
    Fill-Summary $s1 $a 12 10 0
    Fill-Summary $s2 $b 13 11 0
    # (c) 애매한분류_수행
    $s3.Cells.Item(3, 12).Value2 = '기준서 근거(문단)'
    Fmt $s3 'K3' 'L3'
    $nA = $amb.Count
    if ($nA -gt 1) { Fmt $s3 'A4:K4' "A5:K$(3 + $nA)" }
    if ($nA -gt 0) { Fmt $s3 'K4' "L4:L$(3 + $nA)" }
    for ($i = 0; $i -lt $nA; $i++) {
        $r = 4 + $i; $it = $amb[$i]
        W $s3 $r 1 $it.row
        WF $s3 $r 2 (IdxF $L.Date $r $true); WF $s3 $r 3 (IdxF $L.No $r $true); WF $s3 $r 4 (IdxF $L.Code $r $true); WF $s3 $r 5 (IdxF $L.Name $r $true)
        WF $s3 $r 6 (IdxF $L.Net $r $false); WF $s3 $r 7 (IdxF $L.Memo $r $true); WF $s3 $r 8 (IdxF $L.Part $r $true); WF $s3 $r 9 (IdxF $L.Cat $r $true)
        W $s3 $r 10 $it.rule.alt; W $s3 $r 11 $it.rule.reason; W $s3 $r 12 $it.rule.para
    }
    if ($nA -gt 0) { $s3.Range("F4:F$(3 + $nA)").NumberFormat = $NUMF; $s3.Columns.Item(12).ColumnWidth = 40 }
    else { W $s3 4 1 '해당 없음' }
    $xl.Calculate()
    $report.Add("분류 시트: 판관비_투자재무 $($a.Count)줄, 영업외손익_영업 $($b.Count)줄, 애매한분류 $nA 줄")

    # ---- Step 6: PL 상세내역 ----
    $blocks = @('기타영업수익', '기타영업비용', '투자수익', '투자비용', '재무수익', '재무비용')
    $tbVals = @{}
    foreach ($e in $tbRows) { $tbVals[$e.r] = [double]$tb.Cells.Item($e.r, 13).Value2 }
    $plRow = 38
    # 서식 견본(39~47행)을 먼저 보관할 임시 시트 없이, 블록 순서대로 같은 위치에서 복사하기 위해 견본 5개 행 형식을 기억
    $sampTitle = "B39:E39"; $sampHead = "B40:E40"; $sampItem = "B41:E41"; $sampSub = "B46:E46"; $sampChk = "B47:E47"
    # 견본 서식을 복사 원본으로 쓰려면 원본 행이 남아 있어야 하므로, 새 블록은 50행부터 아래로 만들고 마지막에 견본 영역(38~47)을 첫 블록으로 옮긴다.
    $r = 60; $detailPos = @()
    foreach ($bn in $blocks) {
        $items = @($tbRows | Where-Object { $_.disc -eq $bn -and [math]::Round($tbVals[$_.r], 0) -ne 0 })
        $titleR = $r
        Fmt $pl $sampTitle "B${r}:E$r"; W $pl $r 2 "($([array]::IndexOf($blocks, $bn) + 1)) $bn"; $r++
        Fmt $pl $sampHead "B${r}:E$r"; W $pl $r 2 '1118 계정과목'; W $pl $r 3 '금액'
        if ($bn -eq '재무비용') { W $pl $r 4 '비고'; Fmt $pl 'C40' "D$r" }
        $r++
        $itemFirst = $r
        if ($items.Count -eq 0) { Fmt $pl $sampItem "B${r}:E$r"; W $pl $r 2 '해당 없음'; $r++ }
        else {
            foreach ($it in $items) {
                Fmt $pl $sampItem "B${r}:E$r"
                W $pl $r 2 ($it.name + '_' + $it.cat.Substring(0, 2)); WF $pl $r 3 "=총괄표_별도_수행!M$($it.r)"
                if ($bn -eq '재무비용') {
                    $note = ''
                    if ($it.name -like '*이자비용*') { $note = '차입금 이자비용' } elseif ($it.name -like '*퇴직급여*') { $note = '연금부채 이자비용' } elseif ($it.name -like '*급여*') { $note = '급여성 이자원가' }
                    if ($note) { W $pl $r 4 $note }
                }
                $r++
            }
        }
        $itemLast = $r - 1
        Fmt $pl $sampSub "B${r}:E$r"; W $pl $r 2 '소계'
        if ($items.Count -eq 0) { W $pl $r 3 0 } else { WF $pl $r 3 "=SUM(C${itemFirst}:C$itemLast)" }
        $subR = $r; $r++
        $tgt = @{ '기타영업수익' = 12; '기타영업비용' = 13; '투자수익' = 15; '투자비용' = 16; '재무수익' = 18; '재무비용' = 19 }[$bn]
        Fmt $pl $sampChk "B${r}:E$r"; W $pl $r 2 '검증'; WF $pl $r 3 "=ROUND(C$subR-H$tgt,0)"
        $detailPos += $r
        $r += 2
    }
    # 견본 영역(38~47행)은 비우고 60행 이하 블록을 39행부터로 이동
    $endR = $r - 2
    $pl.Range("B38:E47").Clear() | Out-Null
    $pl.Range("B60:E$endR").Cut($pl.Range("B39")) | Out-Null
    $shift = 60 - 39
    $detailPos = $detailPos | ForEach-Object { $_ - $shift }
    $report.Add("PL 상세내역: 39~$($endR - $shift) 행 (0원 항목 제외, 검증 행 $($detailPos -join ','))")
    $xl.Calculate()

    # ---- 검증 칸 조건부 서식 ----
    $null = Set-VerifyCF $tb "N7:N$sumRow"
    $null = Set-VerifyCF $ab "L7:L$absum"
    $null = Set-VerifyCF $pl 'H28:H32'
    $null = Set-VerifyCF $pl 'C34'
    foreach ($dr in $detailPos) { $null = Add-VerifyCF $pl "C$dr" }
    foreach ($rg in 'D51', 'E60:F66', 'E117:F120') { $null = Set-VerifyCF $cf $rg }
    $report.Add("검증 칸 조건부 서식: 총괄표 N, 계정벌 L, PL 차이·검증·상세 검증, CF 기말·[주2]·[주3]")

    # ---- 자료 매핑 ----
    $bi = $wb.Worksheets.Item('기초정보')
    $map = @(
        @(15, '제출', 'sample-ifrs18-journal.xlsx', "분개장 A1:K29", '높음'),
        @(16, '건너뜀', '', '', ''),
        @(17, '건너뜀', '', '', ''),
        @(18, '건너뜀', '', '', ''),
        @(19, '제출', 'sample-ifrs18-journal.xlsx', '퇴직급여 B2:G5', '높음'),
        @(20, '건너뜀', '', '', ''))
    foreach ($m in $map) { for ($q = 1; $q -le 4; $q++) { if ($m[$q]) { $bi.Cells.Item($m[0], 2 + $q).Value2 = [string]$m[$q] } } }

    # ---- 산출물: classification.txt ----
    if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
    $txt = @('# 분류 규칙 (코드·적요 조합 단위)') + $ruleLog + @('', '# 재무제표 계정명·현행범주 매핑 (손익 비교자료 없음 → 에이미 매핑, 확신도 중)') +
        ($codes | ForEach-Object { "$_ $($nameOf[$_]) → 재무제표 계정명 '$($acct[$_][0])', 현행범주 '$($acct[$_][1])'" })
    [IO.File]::WriteAllText((Join-Path $OutDir 'classification.txt'), ($txt -join "`r`n"), (New-Object Text.UTF8Encoding($true)))

    $wb.Worksheets.Item('사용법').Activate()
    $wb.Save(); $wb.Close($false)
}
catch { $report | ForEach-Object { Write-Output $_ }; Write-Output ("오류 위치: " + $_.InvocationInfo.PositionMessage); throw }
finally { Stop-Xl $xl }
$report | ForEach-Object { Write-Output $_ }
