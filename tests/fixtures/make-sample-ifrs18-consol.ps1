# 가상 샘플 자료 생성 (IFRS 1118호 연결 도구 시험용). 실제 회사·거래 데이터가 아니다.
# 결과: tests\fixtures\sample-ifrs18-consol-pbc.xlsx
#   시트: 가상A PL, 가상B PL (회사별 별도 1118호 PL 결과), 연결PL정산표 (연결조정 차변·대변)
# 값 검산: A 당기순이익 655,000 / B 166,000 / 연결 821,000 (내부거래 매출 100,000, 내부 이자 5,000 제거)
param([string]$Out = '')
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path))
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if (-not $Out) { $Out = Join-Path $root 'tests\fixtures\sample-ifrs18-consol-pbc.xlsx' }
if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Force }

# 회사별 1118호 금액 (비용은 음수). 목표범주|1118 계정과목
$co = @{
  'A' = @{ 매출액 = 2000000; 매출원가 = -1000000; 판관비 = -300000; 기타영업수익 = 0; 기타영업비용 = 0; 투자수익 = 15000; 투자비용 = 0; 재무수익 = 0; 재무비용 = -20000; 법인세 = -40000
           detail = @{ 기타영업수익 = @(); 기타영업비용 = @(); 투자수익 = @(,@('이자수익_투자', 15000, '')); 투자비용 = @(); 재무수익 = @(); 재무비용 = @(,@('이자비용_재무', -20000, '차입금 이자비용')) } }
  'B' = @{ 매출액 = 1000000; 매출원가 = -600000; 판관비 = -200000; 기타영업수익 = 3000; 기타영업비용 = 0; 투자수익 = 2000; 투자비용 = 0; 재무수익 = 0; 재무비용 = -9000; 법인세 = -30000
           detail = @{ 기타영업수익 = @(,@('이자수익_영업', 3000, '')); 기타영업비용 = @(); 투자수익 = @(,@('이자수익_투자', 2000, '')); 투자비용 = @(); 재무수익 = @(); 재무비용 = @(@('이자비용_재무', -8000, '차입금 이자비용'), @('퇴직급여_재무', -1000, '연금부채 이자비용')) } }
}
$blocks = @(@('기타영업수익', '(1) 기타영업수익'), @('기타영업비용', '(2) 기타영업비용'), @('투자수익', '(3) 투자수익'), @('투자비용', '(4) 투자비용'), @('재무수익', '(5) 재무수익'), @('재무비용', '(6) 재무비용'))

$xl = Start-Xl
try {
  $wb = $xl.Workbooks.Add()
  while ($wb.Worksheets.Count -lt 3) { $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null }
  $fmtNum = '#,##0;[빨강](#,##0);-'   # 한글 Excel 은 [Red] 대신 [빨강] 이라야 COM 으로 설정된다
  $idx = 0
  foreach ($k in 'A', 'B') {
    $idx++
    $d = $co[$k]; $ws = $wb.Worksheets.Item($idx); $ws.Name = "가상$k PL"
    $ws.Cells.Font.Name = '맑은 고딕'; $ws.Cells.Font.Size = 10
    $ws.Range('B2').Value2 = 'IFRS 1118호 전환 검토  |  별도 손익계산서 (1118호)'
    $ws.Range('B3').Value2 = '별도 손익계산서 (1118호)'; $ws.Range('D3').Value2 = '기준일 2025.12.31'
    $ws.Range('B5').Value2 = '1. 손익계산서 (1118호 기준)'
    $h = '현재 계정과목', '금액', '', '목표 범주', '1118 계정과목', '금액'
    for ($i = 0; $i -lt 6; $i++) { if ($h[$i]) { $ws.Cells.Item(7, 2 + $i).Value2 = [string]$h[$i] } }
    # 현재(1001호) 표: 1118 영업이익 차이를 만들기 위해 기타영업수익 만큼 기타수익으로 본다(가상)
    $gross = $d.매출액 + $d.매출원가
    $opNow = $gross + $d.판관비
    $left = @(
      @('매출액', $d.매출액), @('매출원가', $d.매출원가), @('매출총이익', $gross), @('판매비와관리비', $d.판관비), @('영업이익', $opNow),
      @('기타수익', $d.기타영업수익), @('기타비용', $d.기타영업비용), @('종속관계기업투자주식관련손익', 0), @('금융수익', ($d.투자수익 + $d.재무수익)), @('금융비용', ($d.투자비용 + $d.재무비용)))
    $pre = $opNow + $d.기타영업수익 + $d.기타영업비용 + ($d.투자수익 + $d.재무수익) + ($d.투자비용 + $d.재무비용)
    $left += , @('법인세비용차감전순이익', $pre); $left += , @('법인세비용', $d.법인세); $left += , @('당기순이익', ($pre + $d.법인세))
    for ($i = 0; $i -lt $left.Count; $i++) { $ws.Cells.Item(8 + $i, 2).Value2 = [string]$left[$i][0]; $ws.Cells.Item(8 + $i, 3).Value2 = [double]$left[$i][1] }
    $op = $d.매출액 + $d.매출원가 + $d.판관비 + $d.기타영업수익 + $d.기타영업비용
    $right = @(
      @('영업범주', '매출액', $d.매출액), @('영업범주', '매출원가', $d.매출원가), @('', '매출총이익', $gross), @('영업범주', '판매비와관리비', $d.판관비),
      @('영업범주', '기타영업수익', $d.기타영업수익), @('영업범주', '기타영업비용', $d.기타영업비용), @('', '영업이익', $op),
      @('투자범주', '투자수익', $d.투자수익), @('투자범주', '투자비용', $d.투자비용), @('', '재무손익및법인세비용차감전이익', ($op + $d.투자수익 + $d.투자비용)),
      @('재무범주', '재무수익', $d.재무수익), @('재무범주', '재무비용', $d.재무비용), @('', '법인세비용차감전순이익', ($op + $d.투자수익 + $d.투자비용 + $d.재무수익 + $d.재무비용)),
      @('법인세범주', '법인세비용', $d.법인세), @('', '당기순이익', ($op + $d.투자수익 + $d.투자비용 + $d.재무수익 + $d.재무비용 + $d.법인세)))
    for ($i = 0; $i -lt $right.Count; $i++) { $ws.Cells.Item(8 + $i, 5).Value2 = [string]$right[$i][0]; $ws.Cells.Item(8 + $i, 6).Value2 = [string]$right[$i][1]; $ws.Cells.Item(8 + $i, 7).Value2 = [double]$right[$i][2] }
    $ws.Range('B25').Value2 = '2. 상세내역'
    $r = 27
    foreach ($b in $blocks) {
      $ws.Cells.Item($r, 2).Value2 = [string]$b[1]; $r++
      $ws.Cells.Item($r, 2).Value2 = '1118 계정과목'; $ws.Cells.Item($r, 3).Value2 = '금액'; $ws.Cells.Item($r, 4).Value2 = '비고'; $r++
      $items = $d.detail[$b[0]]; $first = $r
      if ($items.Count -eq 0) { $ws.Cells.Item($r, 2).Value2 = '해당 없음'; $r++ }
      else { foreach ($it in $items) { $ws.Cells.Item($r, 2).Value2 = [string]$it[0]; $ws.Cells.Item($r, 3).Value2 = [double]$it[1]; if ($it[2]) { $ws.Cells.Item($r, 4).Value2 = [string]$it[2] }; $r++ } }
      $ws.Cells.Item($r, 2).Value2 = '소계'; $ws.Cells.Item($r, 3).Formula = "=SUM(C${first}:C$($r - 1))"; $r++
      $ws.Cells.Item($r, 2).Value2 = '검증'; $ws.Cells.Item($r, 3).Formula = "=ROUND(C$($r - 1)-G$(@{ 기타영업수익 = 12; 기타영업비용 = 13; 투자수익 = 15; 투자비용 = 16; 재무수익 = 18; 재무비용 = 19 }[$b[0]]),0)"; $r += 2
    }
    $ws.Range('C8:C22').NumberFormat = $fmtNum; $ws.Range('G8:G22').NumberFormat = $fmtNum; $ws.Range("C27:C$r").NumberFormat = $fmtNum
    $ws.Columns.Item(2).ColumnWidth = 30; $ws.Columns.Item(3).ColumnWidth = 14; $ws.Columns.Item(5).ColumnWidth = 12; $ws.Columns.Item(6).ColumnWidth = 30; $ws.Columns.Item(7).ColumnWidth = 14; $ws.Columns.Item(4).ColumnWidth = 20
  }

  # 연결PL정산표: 계정과목 | 가상A | 가상B | 단순 합계 | 연결조정 차변 | 연결조정 대변 | 수정 후
  $ws = $wb.Worksheets.Item(3); $ws.Name = '연결PL정산표'
  $ws.Cells.Font.Name = '맑은 고딕'; $ws.Cells.Font.Size = 10
  $ws.Range('B2').Value2 = '연결 손익계산서 정산표 (1001호)'; $ws.Range('B3').Value2 = '기준일 2025.12.31'
  $hd = '계정과목', '가상A', '가상B', '단순 합계', '연결조정 차변', '연결조정 대변', '수정 후'
  for ($i = 0; $i -lt 7; $i++) { $ws.Cells.Item(5, 2 + $i).Value2 = [string]$hd[$i] }
  # 계정, A, B, 차변, 대변 (비용은 음수 표기, 수정 후 = 단순합계 − 차변 + 대변)
  $rows = @(
    @('매출액', 2000000, 1000000, 100000, 0), @('매출원가', -1000000, -600000, 0, 100000), @('판매비와관리비', -300000, -200000, 0, 0),
    @('기타수익', 0, 3000, 0, 0), @('기타비용', 0, 0, 0, 0), @('종속관계기업투자주식관련손익', 0, 0, 0, 0),
    @('금융수익', 15000, 2000, 5000, 0), @('금융비용', -20000, -9000, 0, 5000), @('법인세비용', -40000, -30000, 0, 0))
  $r = 6
  foreach ($x in $rows) {
    $ws.Cells.Item($r, 2).Value2 = [string]$x[0]; $ws.Cells.Item($r, 3).Value2 = [double]$x[1]; $ws.Cells.Item($r, 4).Value2 = [double]$x[2]
    $ws.Cells.Item($r, 5).Formula = "=C$r+D$r"; $ws.Cells.Item($r, 6).Value2 = [double]$x[3]; $ws.Cells.Item($r, 7).Value2 = [double]$x[4]
    $ws.Cells.Item($r, 8).Formula = "=E$r-F$r+G$r"; $r++
  }
  $ws.Cells.Item($r, 2).Value2 = '당기순이익'
  foreach ($c in 3, 4, 5, 6, 7, 8) { $col = $ws.Cells.Item(1, $c).Address($false, $false) -replace '\d', ''; $ws.Cells.Item($r, $c).Formula = "=SUM(${col}6:${col}$($r - 1))" }
  $ws.Range("C6:H$r").NumberFormat = $fmtNum
  $ws.Columns.Item(2).ColumnWidth = 30; foreach ($c in 3..8) { $ws.Columns.Item($c).ColumnWidth = 14 }
  $wb.RemoveDocumentInformation(99)   # 작성자 등 문서 속성 제거(공개 저장소에 커밋되는 샘플)
  $wb.SaveAs($Out, 51); $wb.Close($false)
}
finally { Stop-Xl $xl }
Write-Output "생성: $Out"
