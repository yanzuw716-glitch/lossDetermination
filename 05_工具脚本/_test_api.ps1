$ErrorActionPreference = 'Stop'
$b = 'http://127.0.0.1:48095/admin-api'

Write-Output '=== 驾驶舱 ==='
$d = Invoke-RestMethod "$b/m5/loss/dashboard"
Write-Output ("code=" + $d.code)
Write-Output ("overallRate=" + [math]::Round($d.data.overallRate * 100, 4) + "%  weightedTarget=" + [math]::Round($d.data.weightedTarget * 100, 4) + "%")
Write-Output ("judged=" + $d.data.judgedCount + "  exceed=" + $d.data.exceedCount + "  pending=" + $d.data.pendingCount + "  validRows=" + $d.data.validRows + "  models=" + $d.data.modelCount + "  plants=" + $d.data.plantCount)
$mstr = ($d.data.months | ForEach-Object { $_.month + "=" + [math]::Round($_.rate * 100, 4) + "%" }) -join '  '
Write-Output ("months: " + $mstr)

Write-Output ''
Write-Output '=== 对比分析（前 5 条） ==='
$c = Invoke-RestMethod "$b/m5/loss/compare"
Write-Output ("code=" + $c.code + "  count=" + $c.data.Count)
$c.data | Select-Object -First 5 | ForEach-Object {
    $tg = if ($_.pending) { 'PENDING' } else { [string]([math]::Round($_.targetRate * 100, 3)) + '%' }
    Write-Output ($_.category + " | " + $_.size + " | " + $_.plant + " | " + $_.matnr + " | actual=" + [math]::Round($_.lossRate * 100, 3) + "% | target=" + $tg + " | exceed=" + $_.exceed)
}

Write-Output ''
Write-Output '=== 明细分类合计（前 5 条） ==='
$x = Invoke-RestMethod "$b/m5/loss/detail"
Write-Output ("code=" + $x.code + "  count=" + $x.data.Count)
$x.data | Select-Object -First 5 | ForEach-Object {
    Write-Output ($_.matnr + " | " + $_.matnr2 + " | " + $_.category + " | actual=" + [math]::Round($_.lossRate * 100, 3) + "% | exceed=" + $_.exceed)
}
