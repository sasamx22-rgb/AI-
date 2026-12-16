# IFRS 1118호 예시 시트 삭제 도구 (에이미가 _수행 작성·검증을 끝낸 뒤, ifrs18-verify.ps1 앞에 실행)
#
# `예시>>` 와 그 뒤의 모든 시트를 지운다. 다음 중 하나라도 있으면 아무것도 저장하지 않고 멈춘다.
#   - 마스터의 예시 구역에 없는 시트가 `예시>>` 뒤에 있다 (새로 만든 시트를 잘못 지우는 것을 막는다)
#   - 남는 시트의 수식·조건부 서식, 또는 이름 정의가 지울 시트를 가리킨다
#   - 지운 뒤 다시 계산했을 때 남는 시트의 값이 하나라도 달라진다
#
# 사용: powershell -NoProfile -ExecutionPolicy Bypass -File tools\ifrs18-finish.ps1 -Work outputs\<약칭>\IFRS18_<약칭>_FY<연도>-v<N>.xlsx
# 연결(파일 이름에 -consol-)도 같은 명령이다. 마스터는 파일 이름으로 고른다.
param(
    [Parameter(Mandatory = $true)][string]$Work,
    [string]$Master = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if (-not $Master) { $Master = Join-Path $root $(if ([IO.Path]::GetFileName($Work) -match '-consol-') { 'templates\IFRS18_consol_master_v2.xlsx' } else { 'templates\IFRS18_master_v2.xlsx' }) }
if (-not (Test-Path -LiteralPath $Work)) { throw "작업 파일이 없습니다: $Work" }
if (-not (Test-Path -LiteralPath $Master)) { throw "마스터 양식이 없습니다: $Master" }
$work = (Resolve-Path -LiteralPath $Work).Path

function Test-Refers([string]$formula, [string[]]$sheets) {
    foreach ($e in $sheets) {
        if ($formula.Contains("'" + $e + "'!") -or $formula -match ('(^|[=+\-*/(,&])' + [regex]::Escape($e) + '!')) { return $e }
    }
    return $null
}
function Get-Snapshot($wb, [string[]]$sheets) {
    $snap = @{}
    foreach ($n in $sheets) {
        $ur = $wb.Worksheets.Item($n).UsedRange
        $sb = New-Object System.Text.StringBuilder
        $v = $ur.Value2
        if ($v -is [array]) { foreach ($x in $v) { if ($x -is [double]) { [void]$sb.Append([math]::Round($x, 2)) } else { [void]$sb.Append([string]$x) }; [void]$sb.Append([char]31) } }
        else { [void]$sb.Append([string]$v) }
        $snap[$n] = $sb.ToString()
    }
    return $snap
}

$xl = Start-Xl
$problems = New-Object System.Collections.Generic.List[string]
try {
    $mw = $xl.Workbooks.Open((Resolve-Path -LiteralPath $Master).Path, 0, $true)
    $known = @(); $on = $false
    foreach ($s in $mw.Worksheets) { if ($s.Name -eq '예시>>') { $on = $true }; if ($on) { $known += $s.Name } }
    $mw.Close($false)

    $wb = $xl.Workbooks.Open($work, 0, $false)
    $drop = @(); $keep = @(); $on = $false
    foreach ($s in $wb.Worksheets) { if ($s.Name -eq '예시>>') { $on = $true }; if ($on) { $drop += $s.Name } else { $keep += $s.Name } }
    if ($drop.Count -eq 0) { Write-Output "예시 시트가 없습니다(이미 삭제됨). 바꾼 것 없음."; $wb.Close($false); return }

    foreach ($n in $drop) { if ($known -notcontains $n) { $problems.Add("'$n' 는 예시 시트가 아닌데 예시>> 뒤에 있음 (예시>> 앞으로 옮긴 뒤 다시 실행)") } }
    foreach ($n in $keep) {
        $ws = $wb.Worksheets.Item($n)
        $cells = $null; try { $cells = $ws.UsedRange.SpecialCells(-4123) } catch { }
        if ($null -ne $cells) {
            foreach ($area in $cells.Areas) {
                $f = $area.Formula
                $list = if ($f -is [array]) { $f } else { @($f) }
                foreach ($fx in $list) {
                    $hit = Test-Refers ([string]$fx) $drop
                    if ($hit) { $problems.Add("$n ($($area.Address($false,$false))) 수식이 '$hit' 를 참조: $fx"); break }
                }
            }
        }
        $fcs = $ws.Cells.FormatConditions
        for ($i = 1; $i -le $fcs.Count; $i++) {
            $fx = ''; try { $fx = [string]$fcs.Item($i).Formula1 } catch { }
            if ($fx) { $hit = Test-Refers $fx $drop; if ($hit) { $problems.Add("$n 조건부 서식이 '$hit' 를 참조: $fx") } }
        }
    }
    $ext = $wb.LinkSources(1)
    if ($null -ne $ext) { foreach ($l in $ext) { $problems.Add("외부 통합문서 링크가 있음: $l") } }
    foreach ($nm in $wb.Names) {
        if ($nm.Name -match '_xlnm|_xlfn') { continue }
        $hit = Test-Refers ([string]$nm.RefersTo) $drop
        if ($hit) { $problems.Add("이름 정의 '$($nm.Name)' 가 '$hit' 를 참조") }
    }
    if ($problems.Count) {
        $wb.Close($false)
        Write-Output "중단: 아무것도 지우지 않았습니다. 문제 $($problems.Count)건"
        $problems | Select-Object -First 40 | ForEach-Object { Write-Output "  $_" }
        exit 1
    }

    $xl.Calculate()
    $before = Get-Snapshot $wb $keep
    for ($i = $drop.Count - 1; $i -ge 0; $i--) { $wb.Worksheets.Item($drop[$i]).Delete() }
    $xl.CalculateFull()
    $after = Get-Snapshot $wb $keep
    $changed = @($keep | Where-Object { $before[$_] -cne $after[$_] })
    if ($changed.Count) {
        $wb.Close($false)
        Write-Output "중단: 삭제 후 값이 달라진 시트가 있어 저장하지 않았습니다: $($changed -join ', ')"
        exit 1
    }
    $wb.Worksheets.Item('사용법').Activate()
    $wb.Save()
    $wb.Close($false)
    Write-Output "예시 시트 $($drop.Count)개 삭제: $($drop -join ', ')"
    Write-Output "남은 시트 $($keep.Count)개의 값이 삭제 전과 같음을 확인했습니다."
}
finally { Stop-Xl $xl }
