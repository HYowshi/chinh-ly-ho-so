@echo off
title CAU NOI MAY IN WINDOWS - CHINH LY HO SO (PORT 8765)
chcp 65001 >nul
echo ================================================================
echo   CAU NOI DRIVER MAY IN WINDOWS (KHONG CAN CAI PYTHON)
echo   Dang khoi dong dich vu ket noi may in tai http://127.0.0.1:8765
echo   Giu cua so nay mo khi dang in tren web chinh-ly-ho-so.vercel.app
echo ================================================================
powershell -NoProfile -ExecutionPolicy Bypass -Command "$lines = Get-Content -LiteralPath '%~f0' -Encoding UTF8; $idx = [Array]::IndexOf($lines, '###PS_START###'); $code = ($lines[($idx+1)..($lines.Length-1)] -join [Environment]::NewLine); & ([ScriptBlock]::Create($code))"
echo.
pause
exit /b %ERRORLEVEL%

###PS_START###
$ErrorActionPreference = 'Continue'
$tmpDir = Join-Path $env:TEMP 'ChinhLyPrintBridge'
New-Item -ItemType Directory -Force -Path $tmpDir | Out-Null

function Prune-TmpDir {
  Get-ChildItem -File -Path $tmpDir -ErrorAction SilentlyContinue |
    Sort-Object LastWriteTime -Descending |
    Select-Object -Skip 15 |
    Remove-Item -Force -ErrorAction SilentlyContinue
}

function Get-PrinterData {
  $plist = @(Get-CimInstance Win32_Printer)
  $def = ($plist | Where-Object { $_.Default } | Select-Object -First 1 -ExpandProperty Name)
  $details = @()
  foreach ($p in $plist) {
    $port = [string]$p.PortName
    $nm = [string]$p.Name
    $drv = [string]$p.DriverName
    $kind = 'local'
    $rank = 2
    if ($nm -match 'OneNote|XPS|Fax|Print to PDF|Adobe PDF|Foxit' -or $port -match 'NUL:|PORTPROMPT') {
      $kind = 'virtual'
      $rank = 3
    } elseif ($port -match 'USB|LPT|DOT4|COM') {
      $kind = 'usb'
      $rank = 0
    } elseif ($port -match '^\\\\|IP_|WSD|TCP|HTTP|\.') {
      $kind = 'network'
      $rank = 1
    }
    $details += [PSCustomObject]@{
      name       = $nm
      port       = $port
      driver     = $drv
      kind       = $kind
      rank       = $rank
      is_default = [bool]$p.Default
      offline    = [bool]$p.WorkOffline
    }
  }
  $details = @($details | Sort-Object @{ Expression = { if ($_.rank -lt 3) { 0 } else { 1 } } }, @{ Expression = { if ($_.is_default) { 0 } else { 1 } } }, rank, name)
  $names = @($details | ForEach-Object { $_.name })
  return @{
    default  = [string]$def
    printers = $names
    details  = $details
    bridge   = 'ps_standalone'
  }
}

$initP = Get-PrinterData
Write-Host ('Da tim thay ' + $initP.printers.Count + ' may in tren Windows:') -ForegroundColor Green
foreach ($d in $initP.details) {
  Write-Host ('  - ' + $d.name + ' [' + $d.port + ']')
}

$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add('http://127.0.0.1:8765/')
$listener.Prefixes.Add('http://localhost:8765/')
try {
  $listener.Start()
} catch {
  Write-Host 'LOI: Cong 8765 dang duoc su dung (co the tool da chay san)!' -ForegroundColor Yellow
  exit 1
}
Write-Host 'SAN SANG! Hay quay lai trang web va bam nut [Do lai may in].' -ForegroundColor Cyan

while ($listener.IsListening) {
  $ctx = $listener.GetContext()
  $req = $ctx.Request
  $res = $ctx.Response
  $origin = $req.Headers['Origin']
  if (-not $origin) { $origin = '*' }
  $res.Headers.Add('Access-Control-Allow-Origin', $origin)
  $res.Headers.Add('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
  $res.Headers.Add('Access-Control-Allow-Headers', 'Content-Type')
  $res.Headers.Add('Access-Control-Allow-Private-Network', 'true')
  $path = $req.Url.AbsolutePath

  try {
    if ($req.HttpMethod -eq 'OPTIONS') {
      $res.StatusCode = 204
      $res.Close()
      continue
    }

    if ($path -eq '/api/ping') {
      $b = [Text.Encoding]::UTF8.GetBytes('{"ok":true,"bridge":"ps_standalone"}')
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($b, 0, $b.Length)
      $res.Close()
      continue
    }

    if ($path -eq '/api/printers') {
      $json = (Get-PrinterData | ConvertTo-Json -Compress -Depth 4)
      $b = [Text.Encoding]::UTF8.GetBytes($json)
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($b, 0, $b.Length)
      $res.Close()
      continue
    }

    if ($path -match '^/api/preview_pdf/([A-Za-z0-9_\-]+\.pdf)$') {
      $fp = Join-Path $tmpDir $Matches[1]
      if (Test-Path $fp) {
        $b = [IO.File]::ReadAllBytes($fp)
        $res.ContentType = 'application/pdf'
        $res.OutputStream.Write($b, 0, $b.Length)
        $res.Close()
        continue
      } else {
        $res.StatusCode = 404
        $res.Close()
        continue
      }
    }

    if ($path -eq '/api/print_docx_raw' -and $req.HttpMethod -eq 'POST') {
      $sr = New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)
      $body = $sr.ReadToEnd() | ConvertFrom-Json
      $mode = if ($body.mode) { [string]$body.mode } elseif ($body.print_mode) { [string]$body.print_mode } else { 'single_page' }
      $step = [string]$body.print_step
      $printer = [string]$body.printer
      $copies = [Math]::Max(1, [int]($body.copies))
      $pageNum = [Math]::Max(1, [int]($body.page_num))
      $duplexMode = if ($body.duplex_mode) { ([string]$body.duplex_mode).ToLower() } else { 'simplex' }
      $rev = if ($null -ne $body.reverse_even) { [bool]$body.reverse_even } else { ($mode -eq 'page_range' -and $duplexMode -eq 'manual_duplex_even') }

      $docId = ''
      $docxPath = ''
      if ($body.docx_base64) {
        $b64 = [string]$body.docx_base64
        if ($b64.Contains(',')) { $b64 = $b64.Split(',', 2)[1] }
        $bytes = [Convert]::FromBase64String($b64)
        $sha = [Security.Cryptography.SHA256]::Create()
        $hex = ([BitConverter]::ToString($sha.ComputeHash($bytes)) -replace '-', '').ToLower().Substring(0, 12)
        $sha.Dispose()
        $docId = 'batch_' + $hex
        $docxPath = Join-Path $tmpDir ($docId + '.docx')
        [IO.File]::WriteAllBytes($docxPath, $bytes)
        Prune-TmpDir
      } elseif ($body.doc_id) {
        $docId = ([string]$body.doc_id).Trim()
        if ($docId -notmatch '^[a-zA-Z0-9_-]{1,64}$') {
          $b = [Text.Encoding]::UTF8.GetBytes('{"ok":false,"error":"doc_id khong hop le"}')
          $res.StatusCode = 400
          $res.ContentType = 'application/json; charset=utf-8'
          $res.OutputStream.Write($b, 0, $b.Length)
          $res.Close()
          continue
        }
        $docxPath = Join-Path $tmpDir ($docId + '.docx')
        if (-not (Test-Path $docxPath)) {
          $b = [Text.Encoding]::UTF8.GetBytes('{"ok":false,"error":"Khong tim thay tai lieu da luu"}')
          $res.StatusCode = 404
          $res.ContentType = 'application/json; charset=utf-8'
          $res.OutputStream.Write($b, 0, $b.Length)
          $res.Close()
          continue
        }
      } else {
        $b = [Text.Encoding]::UTF8.GetBytes('{"ok":false,"error":"Thieu docx_base64 hoac doc_id"}')
        $res.StatusCode = 400
        $res.ContentType = 'application/json; charset=utf-8'
        $res.OutputStream.Write($b, 0, $b.Length)
        $res.Close()
        continue
      }

      $pagesRange = ''
      if ($mode -eq 'page_range') {
        $pagesRange = ([string]$body.pages_range).Trim()
        if ($pagesRange -notmatch '^[0-9,\-\s]+$' -or $pagesRange -notmatch '\d') {
          $b = [Text.Encoding]::UTF8.GetBytes('{"ok":false,"error":"pages_range khong hop le"}')
          $res.StatusCode = 400
          $res.ContentType = 'application/json; charset=utf-8'
          $res.OutputStream.Write($b, 0, $b.Length)
          $res.Close()
          continue
        }
      }

      if ($mode -eq 'open') {
        Start-Process $docxPath
        $b = [Text.Encoding]::UTF8.GetBytes((@{ ok = $true; opened = $true; doc_id = $docId } | ConvertTo-Json -Compress))
        $res.ContentType = 'application/json; charset=utf-8'
        $res.OutputStream.Write($b, 0, $b.Length)
        $res.Close()
        continue
      }

      $word = $null
      $doc = $null
      $oldDuplex = $null
      $oldRev = $null
      $wantDuplex = ''
      $outObj = @{ ok = $false; error = 'Khong goi duoc Word' }
      if ($mode -eq 'auto_duplex' -or ($mode -eq 'page_range' -and $duplexMode -eq 'auto_duplex')) {
        $wantDuplex = 'TwoSidedLongEdge'
      } elseif ($mode -eq 'single_page' -or $mode -eq 'manual_duplex' -or $mode -eq 'page_range') {
        $wantDuplex = 'OneSided'
      }

      try {
        if ($printer -and $wantDuplex) {
          try { $oldDuplex = (Get-PrintConfiguration -PrinterName $printer -ErrorAction SilentlyContinue).DuplexingMode } catch {}
          try { Set-PrintConfiguration -PrinterName $printer -DuplexingMode $wantDuplex -ErrorAction SilentlyContinue } catch {}
        }
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        if ($printer) { try { $word.ActivePrinter = $printer } catch {} }
        $doc = $word.Documents.Open($docxPath, $false, $true)
        $doc.Fields.Update() | Out-Null
        foreach ($sec in $doc.Sections) {
          foreach ($ftr in $sec.Footers) { $ftr.Range.Fields.Update() | Out-Null }
        }
        $doc.Repaginate()
        $pages = [int]$doc.ComputeStatistics(2)

        if ($mode -eq 'count') {
          $genPrev = if ($null -ne $body.generate_preview) { [bool]$body.generate_preview } else { $true }
          $prevUrl = ''
          if ($genPrev) {
            $pdfName = $docId + '.pdf'
            $pdfPath = Join-Path $tmpDir $pdfName
            $doc.ExportAsFixedFormat($pdfPath, 17)
            $prevUrl = '/api/preview_pdf/' + $pdfName
          }
          $outObj = @{ ok = $true; doc_id = $docId; pages = $pages; total_pages = $pages; preview_url = $prevUrl; pdf_url = $prevUrl }
        } elseif ($mode -eq 'page_range') {
          $wdRange = 4
          $pagesArg = $pagesRange
          $pageType = if ($duplexMode -eq 'manual_duplex_odd') { 1 } elseif ($duplexMode -eq 'manual_duplex_even') { 2 } else { 0 }
          if ($pageType -eq 2 -and $pages -lt 2) {
            $outObj = @{ ok = $false; doc_id = $docId; pages = $pages; error = 'Tai lieu chi co 1 trang, khong co trang chan!' }
          } else {
            $oldRev = $word.Options.PrintReverse
            $word.Options.PrintReverse = (($duplexMode -eq 'manual_duplex_even' -or $duplexMode -eq 'manual_duplex_odd') -and $rev)
            $doc.PrintOut($false, $false, $wdRange, '', '', '', 0, $copies, $pagesArg, $pageType)
            $word.Options.PrintReverse = $oldRev
            $oldRev = $null
            $outObj = @{ ok = $true; doc_id = $docId; printed_range = $pagesRange; duplex_mode = $duplexMode; pages = $pages }
          }
        } else {
          $wdRange = 0
          $pagesArg = ''
          $pageType = 0
          if ($mode -eq 'single_page') { $wdRange = 4; $pagesArg = [string]$pageNum }
          elseif ($mode -eq 'manual_duplex') { $pageType = if ($step -eq 'odd') { 1 } else { 2 } }
          $oldRev = $word.Options.PrintReverse
          $word.Options.PrintReverse = ($mode -eq 'manual_duplex' -and $step -eq 'even' -and $rev)
          $doc.PrintOut($false, $false, $wdRange, '', '', '', 0, $copies, $pagesArg, $pageType)
          $word.Options.PrintReverse = $oldRev
          $oldRev = $null
          $outObj = @{ ok = $true; doc_id = $docId; pages = $pages }
        }
      } catch {
        $outObj = @{ ok = $false; error = $_.Exception.Message }
      } finally {
        if ($word -and $null -ne $oldRev) { try { $word.Options.PrintReverse = $oldRev } catch {} }
        if ($doc) { try { $doc.Close($false) } catch {} }
        if ($word) { try { $word.Quit() } catch {} }
        if ($printer -and $oldDuplex) { try { Set-PrintConfiguration -PrinterName $printer -DuplexingMode $oldDuplex -ErrorAction SilentlyContinue } catch {} }
      }

      $b = [Text.Encoding]::UTF8.GetBytes(($outObj | ConvertTo-Json -Compress))
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($b, 0, $b.Length)
      $res.Close()
      continue
    }

    $res.StatusCode = 404
    $res.Close()
  } catch {
    $res.StatusCode = 500
    $res.Close()
  }
}
