# 가상 샘플 전용: 에이미가 연결IS 링크를 쓰는 단계의 예시 스크립트 (실제 회사 자료용이 아니다).
# 실제 작업에서는 에이미가 자료의 라벨을 읽어 이 스크립트를 복사해 자료에 맞게 고쳐 쓴다(스킬 ifrs18-consol).
#   전제: tools\ifrs18-consol-init.ps1 로 만든 작업 파일(회사 열 수 조정·PBC 첨부·기준일 링크 완료)
#   쓰는 것: 연결IS 2번 표(회사별·Dr·Cr·검증), 3번 상세내역 6개, 1번 비교 표의 현재 금액·기준값, 검증 칸 조건부 서식
#   안 쓰는 것: 연결범주변경 칸(비움), 4번 섹션(헤더만), 연결CF(자료 없음 → 틀만)
param(
    [Parameter(Mandatory = $true)][string]$Work,
    [string]$OutDir = '',
    [string]$Root = ''
)
$ErrorActionPreference = 'Stop'
if (-not $Root) { $Root = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)) }
. (Join-Path $Root 'tools\ifrs18-lib.ps1')
$Work = (Resolve-Path -LiteralPath $Work).Path
function ColL([int]$n) { return (($script:is.Cells.Item(1, $n).Address($false, $false)) -replace '\d', '') }
$log = New-Object System.Collections.Generic.List[string]

$xl = Start-Xl
try {
    $wb = $xl.Workbooks.Open($Work, 0, $false)
    $script:is = $wb.Worksheets.Item('연결IS')
    $is = $script:is

    # ---- 회사 PBC 시트 (이름이 "<번호>.… PL") 와 정산표 시트 ----
    $plSheets = @(); foreach ($s in $wb.Worksheets) { if ($s.Name -match '^\d+\..*PL\s*$') { $plSheets += $s.Name } }
    $plSheets = @($plSheets | Sort-Object { [int](($_ -split '\.')[0]) })
    $jung = '연결PL정산표'
    $N = $plSheets.Count
    if ($N -lt 2) { throw '회사 PL 시트가 2개 미만입니다.' }

    # ---- 연결IS 2번 표 위치 (헤더 "목표 범주") ----
    $hdr = $null; for ($r = 30; $r -le 60; $r++) { if ([string]$is.Cells.Item($r, 2).Value2 -eq '목표 범주') { $hdr = $r; break } }
    $c1 = 4; $sumC = 4 + $N; $drC = $sumC + 1; $crC = $sumC + 2; $adjC = $sumC + 3; $isC = $sumC + 4
    # 연결IS 2번 표 행 (1118 계정과목 → 행)
    $rowOf = @{}; for ($r = $hdr + 1; $r -le $hdr + 20; $r++) { $lab = [string]$is.Cells.Item($r, 3).Value2; if ($lab) { $rowOf[$lab] = $r } }
    $niRow = $rowOf['당기순이익']
    $acct = '매출액', '매출원가', '판매비와관리비', '기타영업수익', '기타영업비용', '투자수익', '투자비용', '재무수익', '재무비용', '법인세비용'

    # ---- 회사별 금액: 각 PL 시트의 "1118 계정과목" 열에서 라벨을 찾아 오른쪽 금액 셀을 직접 링크 ----
    function Find-1118Cell($sheet, [string]$label) {
        $h = Find-Label $sheet '1118 계정과목' 30
        if ($null -eq $h) { throw "1118 계정과목 머리글을 찾지 못함: $($sheet.Name)" }
        $col = $h.Column
        $rg = $sheet.Range($sheet.Cells.Item($h.Row + 1, $col), $sheet.Cells.Item($h.Row + 20, $col))
        $f = $rg.Find($label, [Type]::Missing, -4163, 1)
        if ($null -eq $f) { return $null }
        return $f.Offset(0, 1)
    }
    $niCells = @()
    for ($i = 0; $i -lt $N; $i++) {
        $sn = $plSheets[$i]; $sh = $wb.Worksheets.Item($sn); $cl = ColL ($c1 + $i)
        foreach ($a in $acct) {
            $cell = Find-1118Cell $sh $a
            if ($null -eq $cell) { $log.Add("경고: $sn 에 '$a' 없음 -> 0"); $is.Cells.Item($rowOf[$a], $c1 + $i).Value2 = [double]0; continue }
            $is.Cells.Item($rowOf[$a], $c1 + $i).Formula = "='" + $sn + "'!" + $cell.Address($false, $false)
        }
        $ni = Find-1118Cell $sh '당기순이익'
        $niCells += ("'" + $sn + "'!" + $ni.Address($false, $false))
    }
    $log.Add("회사별 금액 링크: $N 개 회사 x $($acct.Count) 계정")

    # ---- 연결조정 Dr/Cr: 연결PL정산표의 차변·대변 열을 1118 범주에 맞게 직접 링크 ----
    $jws = $wb.Worksheets.Item($jung)
    $hd = Find-Label $jws '연결조정 차변' 12; $hc = Find-Label $jws '연결조정 대변' 12; $hf = Find-Label $jws '수정 후' 12
    $map = @{ '매출액' = '매출액'; '매출원가' = '매출원가'; '판매비와관리비' = '판매비와관리비'; '기타영업수익' = '기타수익'; '기타영업비용' = '기타비용'; '투자수익' = '금융수익'; '재무비용' = '금융비용'; '법인세비용' = '법인세비용' }
    $jRow = @{}; for ($r = $hd.Row + 1; $r -le $hd.Row + 15; $r++) { $l = [string]$jws.Cells.Item($r, 2).Value2; if ($l) { $jRow[$l] = $r } }
    foreach ($a in $acct) {
        $rr = $rowOf[$a]
        if ($map.ContainsKey($a)) {
            $jr = $jRow[$map[$a]]
            $is.Cells.Item($rr, $drC).Formula = "=" + $jung + "!" + $jws.Cells.Item($jr, $hd.Column).Address($false, $false)
            $is.Cells.Item($rr, $crC).Formula = "=" + $jung + "!" + $jws.Cells.Item($jr, $hc.Column).Address($false, $false)
        } else { $is.Cells.Item($rr, $drC).Value2 = [double]0; $is.Cells.Item($rr, $crC).Value2 = [double]0 }
    }
    $log.Add('연결조정 Dr/Cr: 연결PL정산표 차변·대변 직접 링크(투자비용·재무수익은 정산표에 대응 행 없음 -> 0). 금융수익->투자수익, 금융비용->재무비용, 기타수익->기타영업수익, 기타비용->기타영업비용으로 대응(가정, 앞의 3건만 사용자 승인)')
    # 2번 표 어디에도 연결하지 않은 정산표 행은 값과 함께 보고한다(값이 생기면 연결 당기순이익 검증이 어긋나므로)
    foreach ($lab in $jRow.Keys) {
        if ($lab -eq '당기순이익' -or $map.Values -contains $lab) { continue }
        $dv = [double]$jws.Cells.Item($jRow[$lab], $hd.Column).Value2; $cv = [double]$jws.Cells.Item($jRow[$lab], $hc.Column).Value2
        $log.Add("미연결 정산표 행: $lab (차변 $dv, 대변 $cv) - 0이 아니면 투자수익/투자비용 배분을 정해야 함")
    }

    # ---- 검증 행 (2번 표): 회사별 = 연결IS 당기순이익 - 각 별도 PL 당기순이익, 연결 = 연결IS - 정산표 수정 후 당기순이익 ----
    $verRow = $niRow + 1
    for ($i = 0; $i -lt $N; $i++) { $cl = ColL ($c1 + $i); $is.Cells.Item($verRow, $c1 + $i).Formula = "=ROUND(" + $cl + $niRow + "-" + $niCells[$i] + ",0)" }
    $is.Cells.Item($verRow, $sumC).Formula = "=SUM(" + (ColL $c1) + $verRow + ":" + (ColL ($c1 + $N - 1)) + $verRow + ")"
    $jni = $jws.Cells.Item($jRow['당기순이익'], $hf.Column).Address($false, $false)
    $is.Cells.Item($verRow, $isC).Formula = "=ROUND(" + (ColL $isC) + $niRow + "-" + $jung + "!" + $jni + ",0)"

    # ---- 3번 상세내역 6개 ----
    $blockNames = @{ '기타영업수익' = 1; '기타영업비용' = 2; '투자수익' = 3; '투자비용' = 4; '재무수익' = 5; '재무비용' = 6 }
    $blocks = @(); $lastRow = $is.UsedRange.Row + $is.UsedRange.Rows.Count - 1
    for ($r = $verRow + 1; $r -le $lastRow; $r++) { $b = [string]$is.Cells.Item($r, 2).Value2; if ($b -match '^\((\d)\)\s*(\S+)\s*상세내역') { $blocks += , @($Matches[1], $Matches[2], $r) } }
    # 회사 시트의 상세내역 읽기: "(n) 이름" 제목 아래 ~ "소계" 위
    function Read-Block($sheet, [string]$title) {
        $items = @(); $col = 2
        $ur = $sheet.UsedRange; $last = $ur.Row + $ur.Rows.Count - 1
        for ($r = 1; $r -le $last; $r++) {
            if (([string]$sheet.Cells.Item($r, $col).Value2) -match ('^\(\d\)\s*' + [regex]::Escape($title) + '\s*$')) {
                $q = $r + 2
                while (([string]$sheet.Cells.Item($q, $col).Value2) -ne '소계' -and $q -lt $last + 2) {
                    $nm = [string]$sheet.Cells.Item($q, $col).Value2
                    if ($nm -and $nm -ne '해당 없음') { $items += , @($nm, $sheet.Cells.Item($q, 3).Address($false, $false), $sheet.Cells.Item($q, 4).Address($false, $false)) }
                    $q++
                }
                break
            }
        }
        return , $items
    }
    # 상세내역 연결조정: 정산표 행 대응 (같은 성격 한 항목에만 연결)
    $detAdj = @{ '이자수익_투자' = '금융수익'; '이자비용_재무' = '금융비용' }
    foreach ($bk in $blocks) {
        $title = $bk[1]; $tr = $bk[2]
        $union = New-Object System.Collections.ArrayList
        $per = @()
        for ($i = 0; $i -lt $N; $i++) { $it = Read-Block ($wb.Worksheets.Item($plSheets[$i])) $title; $per += , $it; foreach ($x in $it) { if ($union -notcontains $x[0]) { [void]$union.Add($x[0]) } } }
        $ir = $tr + 2     # 첫 항목 행 (제목 행+1 = 머리글)
        if ($union.Count -gt 0) {
            # 항목 행 수 확인(소계 위까지)
            $cap = 0; while (([string]$is.Cells.Item($ir + $cap, 2).Value2) -ne '소계' -and $cap -lt 40) { $cap++ }
            if ($union.Count -gt $cap) { $log.Add("경고: $title 항목 $($union.Count) 개가 틀의 행 $cap 개보다 많음 - 행 삽입 필요"); }
        }
        $k = 0
        foreach ($nm in $union) {
            $rr = $ir + $k
            $is.Cells.Item($rr, 2).Value2 = [string]$nm
            $rem = @()
            for ($i = 0; $i -lt $N; $i++) {
                $hit = $null; foreach ($x in $per[$i]) { if ($x[0] -eq $nm) { $hit = $x } }
                if ($null -ne $hit) { $is.Cells.Item($rr, 3 + $i).Formula = "='" + $plSheets[$i] + "'!" + $hit[1]; $rem += ("'" + $plSheets[$i] + "'!" + $hit[2]) }
            }
            # 비고: 원본 비고 셀 링크(여러 개면 " / " 로 연결, 빈 비고는 건너뜀)
            $noteCol = 3 + $N + 5   # 회사 열들 + 단순합계 + Dr + Cr + 연결범주변경 + 연결IS 다음 열
            $noteCol = $noteCol
            if ($rem.Count -gt 0) {
                # 빈 비고는 건너뛰고 " / " 로 연결한다(TEXTJOIN 은 이 Excel 에서 #NAME? 이라 쓰지 않는다). 모두 비면 빈 칸.
                $parts = @(); foreach ($x in $rem) { $parts += ('IF(' + $x + '="","", " / "&' + $x + ')') }
                $is.Cells.Item($rr, $noteCol).Formula = '=MID(' + ($parts -join '&') + ',4,999)'
            }
            if ($detAdj.ContainsKey($nm)) {
                $jr = $jRow[$detAdj[$nm]]
                $is.Cells.Item($rr, 3 + $N + 1).Formula = "=" + $jung + "!" + $jws.Cells.Item($jr, $hd.Column).Address($false, $false)
                $is.Cells.Item($rr, 3 + $N + 2).Formula = "=" + $jung + "!" + $jws.Cells.Item($jr, $hc.Column).Address($false, $false)
            }
            $k++
        }
        $log.Add("상세내역 $title : 항목 $($union.Count) 개 (회사별 직접 링크, 비고 링크)")
    }

    # ---- 1번 비교 표: 현재(1001호) 금액 = 연결PL정산표 수정 후 열, 기준값 ----
    $fcol = $hf.Column
    function J-Addr([string]$lab) { return ($jung + "!" + $jws.Cells.Item($jRow[$lab], $fcol).Address($false, $false)) }
    $cur = @{ 8 = '매출액'; 9 = '매출원가'; 11 = '판매비와관리비'; 13 = '기타수익'; 14 = '기타비용'; 15 = '종속관계기업투자주식관련손익'; 16 = '금융수익'; 17 = '금융비용'; 19 = '법인세비용' }
    foreach ($r in $cur.Keys) { $is.Cells.Item($r, 3).Formula = '=' + (J-Addr $cur[$r]) }
    $is.Cells.Item(31, 6).Formula = '=' + $jung + '!' + $jws.Cells.Item($jRow['당기순이익'], $fcol).Address($false, $false)
    $log.Add('1번 비교 표: 현재 금액 = 연결PL정산표 수정 후 열 직접 링크, 총괄표 합계 기준값 = 정산표 당기순이익')

    # ---- 검증 칸 조건부 서식 ----
    $ranges = @(("{0}{1}:{2}{1}" -f (ColL $c1), $verRow, (ColL $isC)), 'G28:G32', 'C34')
    foreach ($bk in $blocks) { $r = $bk[2]; while (([string]$is.Cells.Item($r, 2).Value2) -ne '검증') { $r++ }; $ranges += ("C{0}:{1}{0}" -f $r, (ColL (3 + $N + 4))) }
    foreach ($a in $ranges) { [void](Set-VerifyCF $is $a) }
    $log.Add('검증 칸 조건부 서식 적용: ' + ($ranges -join ', '))

    $xl.Calculate()
    $is.Activate()
    $wb.Save(); $wb.Close($false)
}
finally { Stop-Xl $xl }
if ($OutDir) {
    if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
    [IO.File]::WriteAllText((Join-Path $OutDir 'consol-steps-log.txt'), ($log -join "`r`n"), (New-Object Text.UTF8Encoding($true)))
}
$log | ForEach-Object { Write-Output $_ }
