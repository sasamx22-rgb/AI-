# IFRS 1118호 검증 자료 묶음 만들기 (에이미가 작성 후 실행, 제임스가 이 폴더만 읽고 검토한다)
#
# 작업 파일을 읽기 전용으로 열어 -OutDir 에 다음을 쓴다. 작업 파일은 수정하지 않는다.
#   verify-summary.txt   점검 결과 요약 (항목별 PASS / FAIL / 미검증)
#   sheets.txt           시트 목록·사용 범위
#   dump-<시트>.txt      작업 시트 앞부분(A1:Z200) 값·수식 덤프 (excel-dump.ps1 사용)
#   format-diff.txt      마스터 양식 대비 서식 비교(작업 시트 1~12행, 글꼴·크기·굵기·채우기·숫자 서식)
#   image-<시트>.png     작업 시트 상단 화면 이미지 (만들지 못하면 summary 에 '미검증(화면)'으로 적는다)
# 점검: 오류값, FALSE, 글자로 저장된 수식, #REF!, 외부 링크, 기준일 날짜 글자 잔존, 조건부 서식 개수, 계산 상태.
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-verify.ps1 -Work <결과.xlsx> -OutDir <verify 폴더>
param(
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [string]$Master = '',
    [int]$DumpRows = 200,
    [ValidateSet('Auto', 'Separate', 'Consol')][string]$Kind = 'Auto',   # Auto: 파일 이름에 -consol- 이 있으면 연결
    [switch]$CfFrameOnly                                                       # 연결CF를 틀만 만든 경우(현금흐름 자료 없음): 연결CF의 FALSE는 정보로 분류
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if ($Kind -eq 'Auto') { if ([IO.Path]::GetFileName($Work) -match '-consol-') { $Kind = 'Consol' } else { $Kind = 'Separate' } }
$isConsol = ($Kind -eq 'Consol')
if (-not $Master) { $Master = Join-Path $root $(if ($isConsol) { 'templates\IFRS18_consol_master_v2.xlsx' } else { 'templates\IFRS18_master_v2.xlsx' }) }
if ($isConsol -and $DumpRows -eq 200) { $DumpRows = 260 }
if (-not (Test-Path -LiteralPath $Work)) { throw "작업 파일이 없습니다: $Work" }
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path   # Excel 내보내기는 상대 경로를 못 읽는다
$work = (Resolve-Path -LiteralPath $Work).Path
$sum = New-Object System.Collections.Generic.List[string]
function Add-Res([string]$status, [string]$item, [string]$detail = '') { $sum.Add(("{0,-6} {1}  {2}" -f $status, $item, $detail).TrimEnd()) }
function Safe([string]$n) { return ($n -replace '[\\/:*?"<>|]', '_') }
$frames = '기초정보', 'PL_재구분_수행', 'CF_재구분_수행', '총괄표_별도_수행', '계정벌범주재분류_수행', '분개장(작업)_수행',
          '판관비_투자재무분류_수행', '영업외손익_영업분류_수행', '애매한분류_수행', '손익전표', 'IFRS18이슈'
if ($isConsol) { $frames = '연결IS', '연결CF' }

$xl = Start-Xl
try {
    $wb = $xl.Workbooks.Open($work, 0, $true)
    $xl.Calculate()
    $state = $xl.CalculationState   # 0=xlDone
    if ($state -eq 0) { Add-Res 'PASS' '계산 상태' '완료' } else { Add-Res 'FAIL' '계산 상태' "완료 아님($state)" }

    $lines = @(); foreach ($s in $wb.Worksheets) { $lines += ("{0}  used={1}  visible={2}" -f $s.Name, $s.UsedRange.Address($false, $false), $s.Visible) }
    [IO.File]::WriteAllText((Join-Path $OutDir 'sheets.txt'), ($lines -join "`r`n"), (New-Object Text.UTF8Encoding($true)))

    $present = @(); foreach ($s in $wb.Worksheets) { $present += $s.Name }
    $missing = @($frames | Where-Object { $_ -ne '손익전표' -and $present -notcontains $_ })
    if ($isConsol) { $missing += @('사용법', 'PBC>>') | Where-Object { $present -notcontains $_ } }
    if ($missing.Count -eq 0) { Add-Res 'PASS' '필수 시트 존재' } else { Add-Res 'FAIL' '필수 시트 없음' ($missing -join ', ') }

    $cfFrameOnly = $false
    if ($present -contains '기초정보') { $bi = $wb.Worksheets.Item('기초정보'); for ($rr = 14; $rr -le 30; $rr++) { if ([string]$bi.Cells.Item($rr, 2).Value2 -eq '현금흐름 자료' -and [string]$bi.Cells.Item($rr, 3).Value2 -eq '건너뜀') { $cfFrameOnly = $true } } }
    if ($isConsol -and $CfFrameOnly) { $cfFrameOnly = $true }
    $dateRe ='\d{4}[\.\-]\d{2}[\.\-]\d{2}'
    foreach ($name in $frames) {
        if ($present -notcontains $name) { continue }
        $ws = $wb.Worksheets.Item($name)
        $ur = $ws.UsedRange
        # 오류값
        $err = 0; try { $err = $ws.UsedRange.SpecialCells(-4123, 16).Count } catch { }
        if ($err -eq 0) { Add-Res 'PASS' "오류값 없음: $name" } else { Add-Res 'FAIL' "오류값 $err 칸: $name" }
        # FALSE 값
        $fals = 0
        $f = $ur.Find('FALSE', [Type]::Missing, -4163, 1)
        if ($null -ne $f) { $first = $f.Address($false, $false); $fals = 1
            $cnt = 1; $nx = $ur.FindNext($f); while ($null -ne $nx -and $nx.Address($false, $false) -ne $first -and $cnt -lt 200) { $cnt++; $nx = $ur.FindNext($nx) }
            $fals = $cnt }
        if ($fals -eq 0) { Add-Res 'PASS' "FALSE 없음: $name" }
        elseif (($name -eq 'CF_재구분_수행' -or $name -eq '연결CF') -and $cfFrameOnly) { Add-Res 'INFO' "FALSE $fals 칸(첫 칸 $first): CF 틀만(현금흐름 자료 건너뜀) - 자료 제출 후 확정" }
        else { Add-Res 'FAIL' "FALSE $fals 칸 이상(첫 칸 $first): $name" }
        # 글자로 저장된 수식 ('='로 시작하는 문자열 상수)
        # 전체 일치(LookAt=1)로 '='로 시작하는 칸만 찾고(적요 중간의 '='는 제외), 수식 칸은 건너뛰며 끝까지 본다
        $txtF = 0
        $tf = $ur.Find('=*', [Type]::Missing, -4163, 1)
        if ($null -ne $tf) {
            $firstT = $tf.Address($false, $false); $c = $tf; $guard = 0
            do {
                if (-not $c.HasFormula) { $txtF = 1; Add-Res 'FAIL' "글자로 저장된 수식 의심: $name!$($c.Address($false,$false))"; break }
                $c = $ur.FindNext($c); $guard++
            } while ($null -ne $c -and $c.Address($false, $false) -ne $firstT -and $guard -lt 500)
        }
        if ($txtF -eq 0) { Add-Res 'PASS' "글자로 저장된 수식 없음: $name" }
        # 조건부 서식 개수
        $cf = $ws.Cells.FormatConditions.Count
        Add-Res 'INFO' "조건부 서식 규칙 수: $name" "$cf"
        # 기준일 날짜 글자 잔존(값으로 입력된 날짜 문자열)
        if ($name -ne '손익전표' -and $name -ne '분개장(작업)_수행') {
            $top = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item([Math]::Min($ur.Row + $ur.Rows.Count - 1, 60), [Math]::Min($ur.Column + $ur.Columns.Count - 1, 30)))
            $hit = @()
            foreach ($c in $top.Cells) { $v = $c.Value2; if (($v -is [string]) -and ($v -match $dateRe) -and -not $c.HasFormula) { $hit += $c.Address($false, $false) } }
            if ($hit.Count -eq 0) { Add-Res 'PASS' "날짜 글자 고정 없음: $name" } else { Add-Res 'FAIL' "날짜 글자가 값으로 있음: $name" ($hit -join ',') }
        }
    }
    # 외부 링크, #REF 이름
    $links = $wb.LinkSources(1)
    if ($null -ne $links) { Add-Res 'FAIL' '외부 링크 있음' ($links -join '; ') } else { Add-Res 'PASS' '외부 링크 없음' }
    $badNames = @(); foreach ($n in $wb.Names) { if ($n.RefersTo -match '#REF!|\[') { $badNames += $n.Name } }
    if ($badNames.Count -eq 0) { Add-Res 'PASS' '깨진·외부 이름 정의 없음' } else { Add-Res 'FAIL' '깨진·외부 이름 정의' ($badNames -join ',') }
    # 기준일 이름
    if (-not $isConsol) {
        $hasBase = $false; foreach ($n in $wb.Names) { if ($n.Name -eq '기준일') { $hasBase = $true } }
        if ($hasBase) { Add-Res 'PASS' '이름 정의 기준일 있음' } else { Add-Res 'FAIL' '이름 정의 기준일 없음' }
    } else {
        # 연결: 기준일 표시 셀은 PBC 별도 시트의 기준일 셀을 직접 링크해야 한다(글자 고정 금지)
        foreach ($sn in '연결IS', '연결CF') {
            $sh = $wb.Worksheets.Item($sn); $found = $false
            foreach ($cell in $sh.Range($sh.Cells.Item(1, 1), $sh.Cells.Item(5, 8)).Cells) {
                $cv = $cell.Text
                if (($cv -is [string]) -and $cv -match '기준일') { $found = $true
                    if ($cell.HasFormula -and $cell.Formula -match '!') { Add-Res 'PASS' ('기준일 링크: ' + $sn + '!' + $cell.Address($false, $false)) $cell.Text } else { Add-Res 'FAIL' ('기준일이 PBC 링크가 아님: ' + $sn + '!' + $cell.Address($false, $false)) $cv }
                }
            }
            if (-not $found) { Add-Res 'FAIL' ('기준일 표시 셀 없음: ' + $sn) }
        }
    }
    $exNames = @(); if (-not $isConsol) { $exNames = 'PL_재구분', 'CF_재구분', '총괄표_별도', '계정벌범주재분류', '분개장(작업)', '판관비_투자,재무분류', '영업외손익_영업분류' }
    $exLeft = @($present | Where-Object { $_ -eq '예시>>' -or $_ -like '*(예시)' -or $_ -in $exNames })
    if ($exLeft.Count -eq 0) { Add-Res 'PASS' '예시 시트 삭제됨' } else { Add-Res 'FAIL' '예시 시트가 남아 있음(tools\ifrs18-finish.ps1 실행 전)' ($exLeft -join ', ') }
    # PBC 첨부 위치: PBC>> 이후, IFRS18이슈 이전
    $iPbc = $present.IndexOf('PBC>>'); $iIss = $present.IndexOf('IFRS18이슈'); if ($isConsol) { $iIss = $present.IndexOf('예시>>'); if ($iIss -lt 0) { $iIss = $present.Count } }
    if ($iPbc -ge 0 -and $iIss -gt $iPbc + 1) { $att = @($present[($iPbc + 1)..($iIss - 1)]); Add-Res 'INFO' 'PBC 구역 시트' ($att -join ', ') }

    # ---- 서식 비교 (마스터 대비 1~12행) ----
    if (Test-Path -LiteralPath $Master) {
        $mw = $xl.Workbooks.Open((Resolve-Path -LiteralPath $Master).Path, 0, $true)
        $diff = New-Object System.Collections.Generic.List[string]; $tot = 0; $cmp = 0
        foreach ($name in $frames) {
            if ($name -in '기초정보', '손익전표', '분개장(작업)_수행') { continue }
            $a = $wb.Worksheets.Item($name); $b = $mw.Worksheets.Item($name)
            for ($r = 1; $r -le 12; $r++) { for ($c = 1; $c -le 20; $c++) {
                $x = $a.Cells.Item($r, $c); $y = $b.Cells.Item($r, $c); $cmp++
                $ka = "{0}|{1}|{2}|{3}|{4}" -f $x.Interior.Color, $x.Font.Name, $x.Font.Size, $x.Font.Bold, $x.NumberFormat
                $kb = "{0}|{1}|{2}|{3}|{4}" -f $y.Interior.Color, $y.Font.Name, $y.Font.Size, $y.Font.Bold, $y.NumberFormat
                if ($ka -ne $kb) { $tot++; if ($diff.Count -lt 500) { $diff.Add("$name!$($x.Address($false,$false))  결과=[$ka]  마스터=[$kb]") } }
            } }
        }
        $mw.Close($false)
        $hdr = "비교한 칸 $cmp, 다른 칸 $tot (분개장(작업)_수행·기초정보·손익전표 제외, 각 시트 1~12행 × 20열)"
        [IO.File]::WriteAllText((Join-Path $OutDir 'format-diff.txt'), ($hdr + "`r`n" + ($diff -join "`r`n")), (New-Object Text.UTF8Encoding($true)))
        if ($tot -eq 0) { Add-Res 'PASS' '마스터 대비 상단 서식' $hdr } else { Add-Res 'INFO' '마스터 대비 상단 서식 차이(의도한 변경인지 확인)' $hdr }
    } else { Add-Res '미검증' '마스터 대비 서식 비교' "마스터 없음: $Master" }

    # ---- 화면 이미지 ----
    $imgOk = 0; $imgFail = 0; $imgErr = ""
    $imgSheets = @('PL_재구분_수행', 'CF_재구분_수행', '총괄표_별도_수행', '계정벌범주재분류_수행', '분개장(작업)_수행', '판관비_투자재무분류_수행', '영업외손익_영업분류_수행', '애매한분류_수행', '기초정보'); if ($isConsol) { $imgSheets = @('연결IS', '연결CF') }
    foreach ($name in $imgSheets) {
        if ($present -notcontains $name) { continue }
        $maxRows = @{ 'PL_재구분_수행' = 100; 'CF_재구분_수행' = 125; '분개장(작업)_수행' = 45; '연결IS' = 145; '연결CF' = 160 }[$name]; if (-not $maxRows) { $maxRows = 50 }
        $done = $false; $lastErr = ''; Start-Sleep -Milliseconds 1500
        # 클립보드를 쓰는 작업이라 가끔 실패한다. 한 시트당 최대 4번 처음부터 다시 시도한다.
        for ($try = 1; $try -le 4 -and -not $done; $try++) {
            $co = $null
            try {
                $ws = $wb.Worksheets.Item($name); $ws.Activate()
                $ur = $ws.UsedRange
                $rg = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item([Math]::Min($ur.Row + $ur.Rows.Count - 1, $maxRows), [Math]::Min($ur.Column + $ur.Columns.Count - 1, 20)))
                $rg.CopyPicture(1, 2) | Out-Null
                $co = $ws.ChartObjects().Add(0, 0, $rg.Width, $rg.Height)
                $co.Chart.Paste() | Out-Null
                $png = Join-Path $OutDir ("image-" + (Safe $name) + ".png")
                if (Test-Path -LiteralPath $png) { Remove-Item -LiteralPath $png -Force }
                $co.Chart.Export($png) | Out-Null
                if (Test-Path -LiteralPath $png) { $done = $true }
            } catch { $lastErr = $_.Exception.Message; Start-Sleep -Milliseconds 1000 }
            finally { if ($null -ne $co) { try { $co.Delete() | Out-Null } catch { } } }
        }
        if (-not $done) {
            # 시트에서 직접 그림을 만들 수 없을 때(시트 상태에 따라 붙여넣기가 거부됨): 임시 통합문서에 서식째 복사해 그린다.
            $nb = $null
            try {
                $ws = $wb.Worksheets.Item($name); $ws.Activate(); $ur = $ws.UsedRange
                $lr = [Math]::Min($ur.Row + $ur.Rows.Count - 1, $maxRows); $lc = [Math]::Min($ur.Column + $ur.Columns.Count - 1, 20)
                $src = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lr, $lc)); $src.Copy() | Out-Null
                $nb = $xl.Workbooks.Add(); $nws = $nb.Worksheets.Item(1); $nws.Range('A1').PasteSpecial(-4163) | Out-Null; $nws.Range('A1').PasteSpecial(-4122) | Out-Null
                for ($cc = 1; $cc -le $lc; $cc++) { $nws.Columns.Item($cc).ColumnWidth = $ws.Columns.Item($cc).ColumnWidth }
                $r2 = $nws.Range($nws.Cells.Item(1, 1), $nws.Cells.Item($lr, $lc)); $r2.CopyPicture(1, 2) | Out-Null
                $co = $nws.ChartObjects().Add(0, 0, $r2.Width, $r2.Height); $co.Chart.Paste() | Out-Null
                $png = Join-Path $OutDir ("image-" + (Safe $name) + ".png"); if (Test-Path -LiteralPath $png) { Remove-Item -LiteralPath $png -Force }
                $co.Chart.Export($png) | Out-Null
                if (Test-Path -LiteralPath $png) { $done = $true }
            } catch { $lastErr += ' / 임시본: ' + $_.Exception.Message }
            finally { if ($null -ne $nb) { try { $nb.Close($false) } catch { } } }
        }
        if ($done) { $imgOk++ } else { $imgFail++; $imgErr += "$name`: $lastErr " }
    }
    if ($imgFail -eq 0 -and $imgOk -gt 0) { Add-Res 'PASS' '화면 이미지 생성' "$imgOk 장" } else { Add-Res '미검증' '화면 이미지' "생성 $imgOk, 실패 $imgFail $imgErr(화면 검증 미수행으로 보고)" }

    $wb.Close($false)
}
finally { Stop-Xl $xl }

# ---- 덤프 (별도 Excel 실행, 읽기 전용) ----
foreach ($name in $frames) {
    try {
        $out = Join-Path $OutDir ("dump-" + (Safe $name) + ".txt")
        $args2 = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $root 'tools\excel-dump.ps1'), '-File', $work, '-Sheet', $name, '-Formulas', '-OutFile', $out)
        if ($name -ne '기초정보') { $args2 += @('-Range', "A1:Z$DumpRows") }
        & powershell @args2 | Out-Null
        if (Test-Path -LiteralPath $out) { Add-Res 'INFO' "덤프 생성: dump-$(Safe $name).txt" } else { Add-Res '미검증' "덤프 실패: $name" }
    } catch { Add-Res '미검증' "덤프 실패: $name" $_.Exception.Message }
}
$wi = Get-Item -LiteralPath $work
$head = "대상 파일: $($wi.FullName)`r`n파일 크기/수정시각: $($wi.Length) bytes / $($wi.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'))`r`n점검 실행: $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))`r`n"
[IO.File]::WriteAllText((Join-Path $OutDir 'verify-summary.txt'), ($head + ($sum -join "`r`n")), (New-Object Text.UTF8Encoding($true)))
$sum | ForEach-Object { Write-Output $_ }
$fail = @($sum | Where-Object { $_ -like 'FAIL*' }).Count
Write-Output "== FAIL $fail 건 =="
if ($fail -gt 0) { exit 1 }
