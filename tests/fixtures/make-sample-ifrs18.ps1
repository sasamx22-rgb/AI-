# 가상 샘플 자료 생성 (IFRS 1118호 도구 시험용). 실제 회사·거래 데이터가 아니다.
# 결과: tests\fixtures\sample-ifrs18-journal.xlsx  (시트: 분개장, 퇴직급여)
param([string]$Out = '')
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path))
. (Join-Path $root 'tools\ifrs18-lib.ps1')
if (-not $Out) { $Out = Join-Path $root 'tests\fixtures\sample-ifrs18-journal.xlsx' }
if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Force }

# 전표: 날짜, 번호, 적요, 라인[(구분, Code, 계정과목, 금액, 거래처)]
$entries = @(
  @('2025-01-10','00001','제품 판매',            @(@('차변','103','보통예금',1000000,'가나상사'),@('대변','40400','제품매출',1000000,'가나상사'))),
  @('2025-02-05','00002','용역 제공',            @(@('차변','108','미수금',2000000,'다라전자'),@('대변','41200','용역매출',2000000,'다라전자'))),
  @('2025-02-20','00003','제품 매출원가',        @(@('차변','45500','제품매출원가',400000,''),@('대변','150','재고자산',400000,''))),
  @('2025-03-31','00004','3월 급여',             @(@('차변','80100','급여',300000,''),@('대변','103','보통예금',300000,''))),
  @('2025-03-31','00005','퇴직급여 설정(용역원가)', @(@('차변','50800','퇴직급여',73000,''),@('대변','295','퇴직급여충당부채',73000,''))),
  @('2025-03-31','00005','퇴직급여 설정(제조)',     @(@('차변','51800','퇴직급여',11000,''),@('대변','295','퇴직급여충당부채',11000,''))),
  @('2025-03-31','00005','퇴직급여 설정',        @(@('차변','80800','퇴직급여',22000,''),@('대변','295','퇴직급여충당부채',22000,''))),
  @('2025-04-30','00006','보통예금 이자',        @(@('차변','103','보통예금',5000,'마바은행'),@('대변','90100','이자수익',5000,'마바은행'))),
  @('2025-05-31','00007','임차보증금 현재가치할인차금 이자', @(@('차변','962','임차보증금',3000,''),@('대변','90100','이자수익',3000,''))),
  @('2025-06-30','00008','차입금 이자',          @(@('차변','93100','이자비용',20000,'마바은행'),@('대변','103','보통예금',20000,'마바은행'))),
  @('2025-07-15','00009','외화예금 환전',        @(@('차변','103','보통예금',7000,''),@('대변','92000','외환차익',7000,''))),
  @('2025-08-20','00010','전환사채 공정가치 평가 수수료', @(@('차변','80900','지급수수료',12000,'사아회계법인'),@('대변','253','미지급금',12000,'사아회계법인'))),
  @('2025-09-30','00011','경비 지급',            @(@('차변','81100','복리후생비',8000,''),@('대변','103','보통예금',8000,''))),
  @('2025-12-31','00012','법인세비용 계상',      @(@('차변','99900','법인세비용',50000,''),@('대변','261','미지급법인세',50000,'')))
)

$xl = Start-Xl
try {
  $wb = $xl.Workbooks.Add()
  while ($wb.Worksheets.Count -lt 2) { $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null }
  $ws = $wb.Worksheets.Item(1); $ws.Name = '분개장'
  $heads = '전표일자','전표번호','','구분','Code','계정과목','차변','대변','거래처','Code','적요'
  for ($i = 0; $i -lt $heads.Count; $i++) { $ws.Cells.Item(1, $i + 1).Value2 = $heads[$i] }
  $r = 2
  foreach ($e in $entries) {
    foreach ($ln in $e[3]) {
      $ws.Cells.Item($r, 1).NumberFormat = '@'; $ws.Cells.Item($r, 1).Value2 = $e[0]
      $ws.Cells.Item($r, 2).NumberFormat = '@'; $ws.Cells.Item($r, 2).Value2 = $e[1]
      $ws.Cells.Item($r, 3).NumberFormat = '@'; $ws.Cells.Item($r, 3).Value2 = $e[0] + $e[1]
      $ws.Cells.Item($r, 4).Value2 = $ln[0]
      $ws.Cells.Item($r, 5).NumberFormat = '@'; $ws.Cells.Item($r, 5).Value2 = $ln[1]
      $ws.Cells.Item($r, 6).Value2 = $ln[2]
      if ($ln[0] -eq '차변') { $ws.Cells.Item($r, 7).Value2 = [double]$ln[3]; $ws.Cells.Item($r, 8).Value2 = [double]0 }
      else { $ws.Cells.Item($r, 7).Value2 = [double]0; $ws.Cells.Item($r, 8).Value2 = [double]$ln[3] }
      $ws.Cells.Item($r, 9).Value2 = $ln[4]
      $ws.Cells.Item($r, 11).Value2 = $e[2]
      $r++
    }
  }
  $ws.Range('A1:K1').Font.Bold = $true
  $ws.Range('G:H').NumberFormat = '#,##0'
  $ws.Columns.AutoFit() | Out-Null

  $p = $wb.Worksheets.Item(2); $p.Name = '퇴직급여'
  $rows = @(
    @('구분','용역매출원가','제조인건비','판매관리비','합계','K-IFRS 1118호'),
    @('당기근무원가',70000,10000,20000,100000,'영업범주'),
    @('이자원가',3000,1000,2000,6000,'재무범주'),
    @('합계',73000,11000,22000,106000,'')
  )
  for ($i = 0; $i -lt $rows.Count; $i++) { for ($j = 0; $j -lt 6; $j++) {
    $v = $rows[$i][$j]
    $cell = $p.Cells.Item($i + 2, $j + 2)
    if ($v -is [int]) { $cell.Value2 = [double]$v } else { $cell.Value2 = [string]$v }
  } }
  $p.Range('B2:G2').Font.Bold = $true
  $p.Range('C3:F5').NumberFormat = '#,##0'
  $p.Columns.AutoFit() | Out-Null

  $wb.RemoveDocumentInformation(99)   # 작성자 등 문서 속성 제거(공개 저장소에 커밋되는 샘플)
  $wb.SaveAs($Out, 51)
  $wb.Close($false)
}
finally { Stop-Xl $xl }
Write-Output "생성: $Out"
