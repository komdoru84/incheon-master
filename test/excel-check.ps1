# 웹 결과 파일을 엑셀로 열어 (1) 복구 오류 없이 열리는지 (2) 열 때 피벗이 새로고침되는지 (3) PowerShell 도구 결과와 값이 같은지 확인
param([string]$WebDir, [string]$PsDir, [string]$Log, [string]$Prefix = "web_")
$ErrorActionPreference = 'Stop'
$out = @()
function Invoke-Retry([scriptblock]$sb) {
    # 엑셀이 열면서 새로고침 중이면 호출을 거부(0x80010001)하므로 잠시 후 재시도
    for ($k = 0; $k -lt 120; $k++) {
        try { return (& $sb) } catch { if ("$_" -match '0x8001010A|0x80010001') { Start-Sleep -Milliseconds 500 } else { throw } }
    }
    throw '엑셀이 1분 넘게 응답하지 않습니다.'
}
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
try {
    # [PowerShell 결과 이름, 요약 시트, 셀, 웹 결과 이름]
    foreach ($pair in @(@('내부공유_양품화_Master_v2.9_261201.xlsx', '요약', 'D14', '내부공유_양품화_Master_v3.0_261130.xlsx'), @('교육청보고_TGS_양품화_Master_261201.xlsx', '요약', 'J6', '교육청보고_TGS_양품화_Master_261130.xlsx'))) {
        $name = $pair[0]
        try { $w = Invoke-Retry { $x.Workbooks.Open((Join-Path $WebDir "$Prefix$($pair[3])"), 0, $true) } } catch { $out += "열기 실패 $($pair[3]) : $_"; continue }
        $p = Invoke-Retry { $x.Workbooks.Open((Join-Path $PsDir $name), 0, $true) }
        Invoke-Retry { $x.CalculateUntilAsyncQueriesDone() }; Start-Sleep 2; Invoke-Retry { $null = $w.Worksheets.Count }
        $out += "$name 열림, 시트: " + (@($w.Worksheets | % Name) -join ',')
        $out += "  피벗/요약 $($pair[2]) (웹) = " + $w.Worksheets.Item($pair[1]).Range($pair[2]).Text + " / (PS) = " + $p.Worksheets.Item($pair[1]).Range($pair[2]).Text
        foreach ($sn in @($p.Worksheets | % Name)) {
            if ($sn -eq '변경내역') { continue }
            $a = $w.Worksheets.Item($sn).UsedRange.Value2; $b = $p.Worksheets.Item($sn).UsedRange.Value2
            $diff = 0
            $ra = $a.GetLength(0); $ca = $a.GetLength(1); $rb = $b.GetLength(0); $cb = $b.GetLength(1)
            for ($i = 1; $i -le [Math]::Min($ra, $rb); $i++) { for ($j = 1; $j -le [Math]::Min($ca, $cb); $j++) {
                $va = $a[$i, $j]; $vb = $b[$i, $j]
                if ("$va" -ne "$vb" -and -not (($null -eq $va -or "$va" -eq '') -and ($null -eq $vb -or "$vb" -eq ''))) { $diff++; if ($diff -le 3) { $out += "    차이 $sn [$i,$j] 웹=$va PS=$vb" } }
            } }
            $out += "  $sn : 크기 웹 ${ra}x$ca / PS ${rb}x$cb, 다른 칸 $diff"
        }
        if ($name -like '내부*') {
            $l = $w.Worksheets.Item('변경내역')
            $out += "  변경내역 A1=" + $l.Range('A1').Text + " B3=" + $l.Range('B3').Text + " 필터=" + $l.AutoFilterMode + " 마지막행=" + $l.UsedRange.Rows.Count
        }
        $w.Close($false); $p.Close($false)
    }
} catch { $out += "오류: $_" }
finally { $x.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null }
$out | Out-File $Log -Encoding utf8
