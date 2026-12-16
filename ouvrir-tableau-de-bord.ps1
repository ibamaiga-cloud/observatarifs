# Ouvre le tableau de bord avec les fichiers du dossier 1-donnees.
# Un navigateur ne lit pas les fichiers CSV d'une page ouverte par double-clic :
# ce script sert le dossier « Observatoire tarifaire » sur cet ordinateur seulement
# (http://localhost:8765), puis ouvre le tableau de bord. Fermez la fenêtre pour arrêter.

param([switch]$SansNavigateur)
$racine =(Resolve-Path $PSScriptRoot).Path.TrimEnd('\') + '\'
$port = 8765
$ecoute = New-Object System.Net.HttpListener
$ecoute.Prefixes.Add("http://localhost:$port/")
try { $ecoute.Start() } catch { Write-Host "Impossible d'ouvrir le port $port : $($_.Exception.Message)"; Read-Host "Entrée pour fermer"; exit 1 }

$types = @{ '.html'='text/html; charset=utf-8'; '.csv'='text/csv; charset=utf-8'; '.md'='text/plain; charset=utf-8'; '.js'='text/javascript'; '.css'='text/css'; '.svg'='image/svg+xml'; '.png'='image/png' }
Write-Host "Tableau de bord : http://localhost:$port/2-tableau-de-bord/index.html"
Write-Host "Fermez cette fenêtre pour arrêter."
if (-not $SansNavigateur) { Start-Process "http://localhost:$port/2-tableau-de-bord/index.html" }

while ($ecoute.IsListening) {
  $ctx = $ecoute.GetContext()
  $rep = $ctx.Response
  try {
    $chemin = [Uri]::UnescapeDataString($ctx.Request.Url.AbsolutePath).TrimStart('/')
    if ($chemin -eq '') { $chemin = '2-tableau-de-bord/index.html' }
    $complet = [IO.Path]::GetFullPath((Join-Path $racine $chemin))
    if (-not $complet.StartsWith($racine, [StringComparison]::OrdinalIgnoreCase) -or -not (Test-Path -LiteralPath $complet -PathType Leaf)) {
      $rep.StatusCode = 404
    } else {
      $octets = [IO.File]::ReadAllBytes($complet)
      $ext = [IO.Path]::GetExtension($complet).ToLower()
      $rep.ContentType = if ($types[$ext]) { $types[$ext] } else { 'application/octet-stream' }
      $rep.Headers.Add('Cache-Control', 'no-store')
      $rep.OutputStream.Write($octets, 0, $octets.Length)
    }
  } catch { $rep.StatusCode = 500 }
  $rep.Close()
}
