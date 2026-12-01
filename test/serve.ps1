# 브라우저 검증용 임시 로컬 서버(127.0.0.1만). /data/<이름> → 작업 파일 읽기, POST /save/<이름> → 작업 폴더에 저장
param([int]$Port = 8765, [string]$Root = (Split-Path $PSScriptRoot), [string]$DataDir = 'G:\KSM_claude\incheon-master\작업', [string]$SaveDir = (Join-Path (Split-Path $PSScriptRoot) '작업'))
$types = @{ '.html' = 'text/html; charset=utf-8'; '.js' = 'text/javascript; charset=utf-8'; '.css' = 'text/css; charset=utf-8'; '.xlsx' = 'application/octet-stream'; '.txt' = 'text/plain; charset=utf-8' }
$l = [Net.HttpListener]::new(); $l.Prefixes.Add("http://127.0.0.1:$Port/"); $l.Start()
while ($l.IsListening) {
    $c = $l.GetContext(); $p = [Uri]::UnescapeDataString($c.Request.Url.AbsolutePath)
    try {
        if ($c.Request.HttpMethod -eq 'POST' -and $p -like '/save/*') {
            $f = Join-Path $SaveDir (Split-Path $p -Leaf); $ms = [IO.MemoryStream]::new(); $c.Request.InputStream.CopyTo($ms); [IO.File]::WriteAllBytes($f, $ms.ToArray())
            $c.Response.StatusCode = 200
        } else {
            $f = if ($p -like '/data/*') { Join-Path $DataDir (Split-Path $p -Leaf) } else { Join-Path $Root ($p.TrimStart('/') -replace '/', '\') }
            if ($p -eq '/') { $f = Join-Path $Root 'index.html' }
            if (Test-Path $f -PathType Leaf) {
                $b = [IO.File]::ReadAllBytes($f); $c.Response.ContentType = $types[[IO.Path]::GetExtension($f)] ?? 'application/octet-stream'
                $c.Response.OutputStream.Write($b, 0, $b.Length)
            } else { $c.Response.StatusCode = 404 }
        }
    } catch { $c.Response.StatusCode = 500 }
    $c.Response.Close()
}
