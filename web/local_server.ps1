# IchinosekiTimetable Local HTTP Server
param(
  [int]$Port = 8010,
  [string]$Root = $PSScriptRoot
)

$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$PdfRoot = [System.IO.Path]::GetFullPath((Join-Path $ProjectRoot "input\pdf"))
$DataRoot = [System.IO.Path]::GetFullPath((Join-Path $ProjectRoot "data"))

$prefix = "http://localhost:$Port/"
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add($prefix)
$listener.Start()

Write-Host "IchinosekiTimetable Inspector started: $prefix (Root: $Root)"

$mimeMap = @{
  ".html" = "text/html; charset=utf-8"
  ".htm"  = "text/html; charset=utf-8"
  ".js"   = "application/javascript; charset=utf-8"
  ".json" = "application/json; charset=utf-8"
  ".css"  = "text/css; charset=utf-8"
  ".pdf"  = "application/pdf"
  ".svg"  = "image/svg+xml"
  ".png"  = "image/png"
  ".ico"  = "image/x-icon"
  ".txt"  = "text/plain; charset=utf-8"
}

try {
  while ($listener.IsListening) {
    $ctx = $listener.GetContext()
    $req = $ctx.Request
    $res = $ctx.Response

    try {
      $relPath = [System.Uri]::UnescapeDataString($req.Url.AbsolutePath.TrimStart('/'))
      if ([string]::IsNullOrWhiteSpace($relPath)) { $relPath = "index.html" }

      if ($relPath.StartsWith("input/pdf/", [System.StringComparison]::OrdinalIgnoreCase)) {
        $subPath = $relPath.Substring("input/pdf/".Length)
        $fullPath = [System.IO.Path]::GetFullPath((Join-Path $PdfRoot $subPath))
        if (-not $fullPath.StartsWith($PdfRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
          $res.StatusCode = 403
          $res.Close()
          continue
        }
      } elseif ($relPath.StartsWith("data/", [System.StringComparison]::OrdinalIgnoreCase)) {
        $subPath = $relPath.Substring("data/".Length)
        $fullPath = [System.IO.Path]::GetFullPath((Join-Path $DataRoot $subPath))
        if (-not $fullPath.StartsWith($DataRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
          $res.StatusCode = 403
          $res.Close()
          continue
        }
      } else {
        $fullPath = [System.IO.Path]::GetFullPath((Join-Path $Root $relPath))
        if (-not $fullPath.StartsWith($Root, [System.StringComparison]::OrdinalIgnoreCase)) {
          $res.StatusCode = 403
          $res.Close()
          continue
        }
      }

      if (Test-Path -LiteralPath $fullPath -PathType Leaf) {
        $ext = [System.IO.Path]::GetExtension($fullPath).ToLowerInvariant()
        $res.ContentType = if ($mimeMap.ContainsKey($ext)) { $mimeMap[$ext] } else { "application/octet-stream" }
        $res.Headers["Cache-Control"] = "no-cache"
        $bytes = [System.IO.File]::ReadAllBytes($fullPath)
        $res.ContentLength64 = $bytes.Length
        $res.OutputStream.Write($bytes, 0, $bytes.Length)
      } else {
        $res.StatusCode = 404
        $msg = [System.Text.Encoding]::UTF8.GetBytes("404 Not Found")
        $res.OutputStream.Write($msg, 0, $msg.Length)
      }
    } catch {
      $res.StatusCode = 500
    } finally {
      $res.OutputStream.Close()
    }
  }
} finally {
  $listener.Stop()
}
