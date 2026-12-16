# IFRS 1118호 도구 공용 함수 (dot-source 해서 쓴다). 한글 리터럴이 있으므로 UTF-8 BOM 파일.

function Start-Xl {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 3   # 매크로 사용 안 함
    # PowerShell 5.1 COM 바인더는 Range.Value2 에 처음 쓴 값의 형(문자열·숫자)을 기억해 이후 다른 형(특히 2차원 배열)을 쓰면
    # 'Double→String 형 변환 오류'를 낸다. 2차원 배열을 먼저 한 번 써서 바인더가 일반 형으로 잡히게 한다.
    $tmp = $xl.Workbooks.Add()
    $prime = New-Object 'object[,]' 1, 1
    $prime[0, 0] = 'x'
    $tmp.Worksheets.Item(1).Range('A1').Value2 = $prime
    $tmp.Close($false)
    return $xl
}

function Stop-Xl($xl) {
    if ($xl) {
        try { $xl.Quit() } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    }
}

# '#RRGGBB' -> Excel 색 정수(BGR)
function Get-ColorInt([string]$hex) {
    $h = $hex.TrimStart('#')
    $r = [Convert]::ToInt32($h.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($h.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($h.Substring(4, 2), 16)
    return ($b * 65536) + ($g * 256) + $r
}

# 검증 칸 조건부 서식: 값이 TRUE이거나 숫자 0이거나 "일치"이면 배경 #BDD7EE, 글자 #1F4E79.
# 수식형 조건부 서식은 활성 셀 기준 상대 참조이므로 범위 첫 셀을 먼저 선택한다.
function Add-VerifyCF($ws, [string]$address) {
    $rng = $ws.Range($address)
    $ws.Activate()
    $rng.Cells.Item(1, 1).Select() | Out-Null
    $tl = $rng.Cells.Item(1, 1).Address($false, $false)
    $f = '=OR(AND(ISLOGICAL(' + $tl + '),' + $tl + '=TRUE),AND(ISNUMBER(' + $tl + '),' + $tl + '=0),' + $tl + '="일치")'
    $c = $rng.FormatConditions.Add(2, 0, $f)   # xlExpression
    $c.Interior.Color = Get-ColorInt '#BDD7EE'
    $c.Font.Color = Get-ColorInt '#1F4E79'
    return $c
}

# 이미 같은 수식의 조건부 서식이 있으면 지우고 다시 넣는다(중복 방지).
function Set-VerifyCF($ws, [string]$address) {
    $rng = $ws.Range($address)
    $null = $rng.FormatConditions.Delete()
    return (Add-VerifyCF $ws $address)
}

# 시트 UsedRange 상단에서 라벨(정확히 일치)을 가진 첫 셀을 찾는다. 없으면 $null.
function Find-Label($ws, [string]$label, [int]$maxRows = 60) {
    $ur = $ws.UsedRange
    $lastRow = [Math]::Min($ur.Row + $ur.Rows.Count - 1, $maxRows)
    $r = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lastRow, $ur.Column + $ur.Columns.Count - 1))
    $f = $r.Find($label, [Type]::Missing, -4163, 1)   # xlValues, xlWhole
    return $f
}

# 2차원 배열(행×열)을 범위에 쓴다. 일괄 쓰기가 형 변환 오류로 실패하면 열 단위로, 그래도 안 되면 칸 단위로 쓴다.
# 반환: 어떤 방식으로 썼는지('bulk'|'column'|'cell')
function Set-RangeValue($rng, $arr) {
    try { $rng.Value2 = $arr; return 'bulk' } catch { }
    $rows = $arr.GetLength(0); $cols = $arr.GetLength(1)
    $ws = $rng.Worksheet; $r0 = $rng.Row; $c0 = $rng.Column
    try {
        for ($c = 0; $c -lt $cols; $c++) {
            $a2 = New-Object 'object[,]' $rows, 1
            for ($k = 0; $k -lt $rows; $k++) { $a2[$k, 0] = $arr[$k, $c] }
            $ws.Range($ws.Cells.Item($r0, $c0 + $c), $ws.Cells.Item($r0 + $rows - 1, $c0 + $c)).Value2 = $a2
        }
        return 'column'
    } catch { }
    for ($k = 0; $k -lt $rows; $k++) { for ($c = 0; $c -lt $cols; $c++) {
        $v = Get-RawValue $arr[$k, $c]; if ($null -ne $v) { $ws.Cells.Item($r0 + $k, $c0 + $c).Value2 = $v } } }
    return 'cell'
}
# 이 환경(PowerShell 5.1 + Excel COM)에서는 변수에 담긴 값을 그대로 Value2 에 쓰면 'Double→String 형 변환 오류'가 나는 경우가 있어,
# 값을 형별로 다시 캐스팅한 새 값으로 만든다.
function Get-RawValue($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [double] -or $v -is [int] -or $v -is [long] -or $v -is [decimal] -or $v -is [single]) { return [double]$v }
    if ($v -is [bool]) { return [bool]$v }
    if ($v -is [datetime]) { return [double]$v.ToOADate() }
    return [string]$v
}