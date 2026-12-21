# Builds "InkFolio.html" from folio.src.html by embedding the logos and the two
# PDF libraries in vendor\ (pdf-lib 1.17.1 and pdf.js 4.10.38), so it runs as a single
# offline file. To run: right-click > Run with PowerShell.

$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$brand = Join-Path $here 'branding'
$vendor = Join-Path $here 'vendor'
function B64($p) { [Convert]::ToBase64String([IO.File]::ReadAllBytes($p)) }

$html = [IO.File]::ReadAllText((Join-Path $here 'folio.src.html'), [Text.Encoding]::UTF8)
$html = $html.Replace('LOGO_WHITE_DATA_URI', 'data:image/png;base64,' + (B64 (Join-Path $brand 'inkfolio-white.png')))
$html = $html.Replace('LOGO_DATA_URI', 'data:image/png;base64,' + (B64 (Join-Path $brand 'inkfolio-dark.png')))
# The pdf.js worker is an ES module (it starts itself when loaded in a worker). Drop its final
# export line so it also runs as a classic worker, which works from a file:// page.
$worker = [IO.File]::ReadAllText((Join-Path $vendor 'pdf.worker.min.mjs'), [Text.Encoding]::UTF8)
$worker = [regex]::Replace($worker, 'export\{\w+ as WorkerMessageHandler\};?\s*$', '')
if ($worker -match 'export\{') { throw 'pdf.worker.min.mjs has an unexpected ending; check the worker conversion.' }
$workerB64 = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($worker))
$html = $html.Replace('"PDFJS_WORKER_B64"', '"' + $workerB64 + '"')
$html = $html.Replace('"PDFJS_B64"', '"' + (B64 (Join-Path $vendor 'pdf.min.mjs')) + '"')
$html = $html.Replace('"PDFLIB_B64"', '"' + (B64 (Join-Path $vendor 'pdf-lib.min.js')) + '"')

$out = Join-Path $here '..\InkFolio.html'
[IO.File]::WriteAllText($out, $html, (New-Object Text.UTF8Encoding $false))
Write-Host "Built $((Resolve-Path $out).Path) ($([math]::Round((Get-Item $out).Length / 1MB, 1)) MB)"
