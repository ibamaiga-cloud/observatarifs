# Collecte automatique : lit chaque page de robots.csv et signale ce qui a changé
# depuis la collecte précédente. Elle n'écrit JAMAIS dans releves.csv : un changement
# signalé doit être vérifié puis saisi par un analyste (exigence F-34).
#
# Résultat : 1-donnees/collecte.csv (une ligne par robot et par passage)
# Mémoire entre deux passages : 4-collecte/etat/<robot>.txt
#
# Lancement : clic droit > Exécuter avec PowerShell, ou installer-collecte-hebdo.ps1.

param([string]$Seulement = '')

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$ici     = $PSScriptRoot
$racine  = Split-Path $ici -Parent
$etatDir = Join-Path $ici 'etat'
$journal = Join-Path $racine '1-donnees\collecte.csv'
$utf8Bom = New-Object Text.UTF8Encoding($true)
if (-not (Test-Path $etatDir)) { New-Item -ItemType Directory -Path $etatDir | Out-Null }

$robots = Import-Csv -Path (Join-Path $ici 'robots.csv') -Delimiter ';' -Encoding UTF8
if ($Seulement) { $robots = $robots | Where-Object { $_.robot -eq $Seulement } }

# Lecture du contenu des PDF : pdftotext, livré avec Git pour Windows
$pdftotext = (Get-Command pdftotext.exe -ErrorAction SilentlyContinue).Source
if (-not $pdftotext) { $pdftotext = @("$env:ProgramFiles\Git\ucrt64\bin\pdftotext.exe", "$env:ProgramFiles\Git\mingw64\bin\pdftotext.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1 }
if (-not $pdftotext) { Write-Host 'pdftotext introuvable : le contenu des PDF ne sera pas lu (installer Git pour Windows).' }

# Lignes chiffrées d'un PDF (tarifs, volumes, dates), préfixées par le nom du fichier
function Get-LignesPdf([string]$url) {
  $tmp = [IO.Path]::GetTempFileName(); $txt = "$tmp.txt"
  try {
    Invoke-WebRequest -Uri $url -OutFile $tmp -UseBasicParsing -TimeoutSec 90 -UserAgent 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) ObservatoireTarifs/1.0'
    & $pdftotext -layout -enc UTF-8 $tmp $txt
    if ($LASTEXITCODE) { throw "pdftotext a échoué ($LASTEXITCODE)" }
    $nom = [Uri]::UnescapeDataString(([Uri]$url).Segments[-1])
    $brut = [IO.File]::ReadAllLines($txt, [Text.Encoding]::UTF8)
    # Moins de 3 lignes chiffrées : sans doute un scan, lu par la reconnaissance de caractères de Windows
    if (@($brut | Where-Object { $_ -match '\d' }).Count -lt 3) { $brut = @(Get-LignesOcr $tmp); $nom += ' (scan)' }
    $brut | ForEach-Object { ($_ -replace '\s+', ' ').Trim() } | Where-Object { $_ -match '\d' } |
      ForEach-Object { $l = "PDF $nom · $_"; if ($l.Length -gt 200) { $l.Substring(0,200) } else { $l } } | Select-Object -Unique
  } finally { Remove-Item $tmp, $txt -ErrorAction SilentlyContinue }
}

# Reconnaissance de caractères (PDF scannés) : celle de Windows 10/11, en français, sans rien installer.
# Chaque page est rendue en image (Windows.Data.Pdf) puis lue (Windows.Media.Ocr). Lignes rendues dans l'ordre lu.
# shortcut: 20 premières pages seulement, augmenter si un rapport scanné surveillé est plus long
function Get-LignesOcr([string]$chemin) {
  if (-not $script:ocr) {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
    $m = [WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
    $moteur = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage([Windows.Globalization.Language]::new('fr-FR'))
    if (-not $moteur) { throw 'reconnaissance de caractères en français absente de Windows' }
    $script:ocr = @{
      op = $m | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
      ac = $m | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
      moteur = $moteur
    }
  }
  $o = $script:ocr
  $attendre = { param($tache, $type) $k = $o.op.MakeGenericMethod($type).Invoke($null, @($tache)); $k.Wait() | Out-Null; $k.Result }
  $fic = & $attendre ([Windows.Storage.StorageFile]::GetFileFromPathAsync($chemin)) ([Windows.Storage.StorageFile])
  $doc = & $attendre ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($fic)) ([Windows.Data.Pdf.PdfDocument])
  for ($i = 0; $i -lt [Math]::Min($doc.PageCount, 20); $i++) {
    $flux = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    $rendu = New-Object Windows.Data.Pdf.PdfPageRenderOptions; $rendu.DestinationWidth = 2400
    $k = $o.ac.Invoke($null, @($doc.GetPage($i).RenderToStreamAsync($flux, $rendu))); $k.Wait() | Out-Null
    $dec = & $attendre ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($flux)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp = & $attendre ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    (& $attendre ($o.moteur.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])).Lines | ForEach-Object { $_.Text }
  }
}

function Get-Texte([string]$html) {
  $t = $html -replace '(?s)<script.*?</script>', ' ' -replace '(?s)<style.*?</style>', ' ' -replace '(?s)<!--.*?-->', ' '
  $t = $t -replace '(?i)<br\s*/?>|</(p|div|li|tr|td|th|h\d|span|a)>', "`n"
  $t = $t -replace '<[^>]+>', ' '
  $t = [Net.WebUtility]::HtmlDecode($t)
  $t = $t -replace '[ \t ]+', ' '
  ($t -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join "`n"
}

# Empreinte d'une page : les montants en FCFA avec leur contexte s'il y en a au moins 3,
# sinon le texte visible ; plus, dans tous les cas, la liste des documents PDF publiés.
# Sites du catalogue Orange (orangemali.com…) : les prix ne sont pas dans la page,
# elle les demande à /2/calls/getvariantprices.jsp. On fait la même demande.
function Get-PrixCatalogue([string]$html, [string]$url) {
  $out = @()
  $vus = @{}
  foreach ($m in [regex]::Matches($html, 'catalog_id=(\d+)&product_id=(\d+)')) {
    $cle = $m.Groups[1].Value + '/' + $m.Groups[2].Value
    if ($vus[$cle]) { continue }; $vus[$cle] = 1
    $u = ([Uri]$url).GetLeftPart('Authority') + '/2/calls/getvariantprices.jsp'
    $corps = "catalog_id=$($m.Groups[1].Value)&product_id=$($m.Groups[2].Value)&lang=fr&menu_uuid="
    $rep = Invoke-WebRequest -Uri $u -Method Post -Body $corps -ContentType 'application/x-www-form-urlencoded; charset=UTF-8' -UseBasicParsing -TimeoutSec 45 -UserAgent 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) ObservatoireTarifs/1.0'
    $j = [Text.Encoding]::UTF8.GetString($rep.RawContentStream.ToArray()) | ConvertFrom-Json
    foreach ($v in $j.variants) {
      if ($v.isActive -ne '1') { continue }
      $p = [double]::Parse($v.price, [Globalization.CultureInfo]::InvariantCulture)
      $out += 'PRIX ' + ($v.variantName + ' · ' + $v.sku + ' · ' + $p + ' FCFA' -replace '\s+', ' ')
    }
  }
  $out
}

# Publications Facebook : illisibles par simple requête, lues par Agent Reach (agent-reach read).
# Le fil d'une page n'est pas lisible sans compte : un robot vise une publication précise.
$agentReach = (Get-Command agent-reach.exe -ErrorAction SilentlyContinue).Source
if (-not $agentReach) { $agentReach = @("$env:USERPROFILE\.local\bin\agent-reach.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1 }
function Get-TexteFacebook([string]$url) {
  if (-not $agentReach) { throw 'Agent Reach introuvable, publication Facebook non lue' }
  $enc = [Console]::OutputEncoding; [Console]::OutputEncoding = [Text.Encoding]::UTF8
  try { $o = & $agentReach read $url | Out-String } finally { [Console]::OutputEncoding = $enc }
  $j = $o | ConvertFrom-Json
  if (-not $j.ok) { throw "Agent Reach : $($j.error.code) $($j.error.message)" }
  # Images et adresses des liens retirées : elles changent à chaque lecture.
  # Les commentaires des internautes (après « All reactions: ») sont écartés : leurs prix ne sont pas ceux de l'opérateur.
  $t = ($j.items | ForEach-Object { $_.text }) -join "`n" -replace '!\[[^\]]*\]\([^)]*\)', '' -replace '\]\([^)]*\)', ']'
  $t -replace '(?s)\n\s*(All reactions|Toutes les réactions)\s*:.*$', ''
}

function Get-Empreinte([string]$html, [string[]]$prixExtra = @(), [switch]$prixSeuls) {
  $texte  = Get-Texte $html
  $lignes = $texte -split "`n"
  $prix = @($prixExtra | Where-Object { $_ })
  for ($i = 0; $i -lt $lignes.Count; $i++) {
    if ($lignes[$i] -match '(?i)\d[\d\s.,]*\s*(F\s?CFA|FCFA|XOF)\b') {
      $avant = if ($i -gt 0) { $lignes[$i-1] } else { '' }
      $l = ($avant + ' · ' + $lignes[$i]).Trim(' ·')
      if ($l.Length -gt 160) { $l = $l.Substring(0,160) }
      $prix += 'PRIX ' + $l
    }
  }
  $pdf = [regex]::Matches($html, '(?i)(?:href|src)="([^"]+\.pdf)"') | ForEach-Object { 'DOC ' + [Uri]::UnescapeDataString($_.Groups[1].Value) }
  if (@($prix).Count -ge 3 -or $prixSeuls) { $mode = 'prix'; $corps = $prix }
  else { $mode = 'texte'; $corps = $lignes | Where-Object { $_.Length -ge 4 } | ForEach-Object { 'TXT ' + $(if ($_.Length -gt 160) { $_.Substring(0,160) } else { $_ }) } }
  [pscustomobject]@{ mode = $mode; lignes = @(@($corps) + @($pdf) | Select-Object -Unique) ; nprix = @($prix).Count; npdf = @($pdf).Count }
}

function Format-Liste($l) { (@($l) | Select-Object -First 6 | ForEach-Object { $_ -replace '^(PRIX|DOC|TXT|PDF) ', '' -replace '[;\r\n"]', ' ' }) -join ' | ' }

$sorties = @()
foreach ($r in $robots) {
  $quand = Get-Date -Format 'yyyy-MM-dd HH:mm'
  $f = Join-Path $etatDir ($r.robot + '.txt')
  $ligne = [ordered]@{ date = $quand; robot = $r.robot; nom = $r.nom; code_pays = $r.code_pays; operateur = $r.operateur; statut = ''; message = ''; apparus = ''; disparus = ''; url = $r.url }
  try {
    if ($r.url -match '(?i)\.pdf$') {
      # Robot pointé directement sur un PDF : son contenu est lu plus bas
      $e = [pscustomobject]@{ mode = 'pdf'; lignes = @(); nprix = 0; npdf = 1 }
    } elseif ($r.url -match '(?i)^https?://(www\.|web\.|m\.)?facebook\.com/') {
      # Le reste de la page (commentaires, réactions) bouge sans cesse : seuls les montants comptent
      $e = Get-Empreinte (Get-TexteFacebook $r.url) -prixSeuls
    } else {
    # Certains serveurs (Orange Mali) ne répondent pas toujours : 3 essais espacés avant de déclarer la page non lue
    $rep = $null; $essai = 0
    while (-not $rep) {
      $essai++
      try { $rep = Invoke-WebRequest -Uri $r.url -UseBasicParsing -TimeoutSec 45 -MaximumRedirection 5 -UserAgent 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) ObservatoireTarifs/1.0' }
      catch { if ($essai -ge 3 -or $_.Exception.Response) { throw }; Start-Sleep -Seconds (30 * $essai) }
    }
    $extra = @()
    if ($rep.Content -match 'getvariantprices|initializeOfferDetail') {
      try { $extra = @(Get-PrixCatalogue $rep.Content $r.url) }
      catch { $extra = @(); Write-Host "  (prix du catalogue non lus : $($_.Exception.Message))" }
    }
    $e = Get-Empreinte $rep.Content $extra
    }
    # Contenu des PDF : celui du robot, ou les PDF publiés sur la page
    # shortcut: 5 premiers PDF de la page seulement, augmenter si une page surveillée en publie davantage
    $nlpdf = 0
    if ($e.mode -eq 'pdf' -and -not $pdftotext) { throw 'pdftotext introuvable, PDF non lu' }
    if ($pdftotext) {
      $docs = if ($e.mode -eq 'pdf') { @($r.url) } else { @($e.lignes | Where-Object { $_ -like 'DOC *' } | Select-Object -First 5 | ForEach-Object { ([Uri]::new([Uri]$r.url, $_.Substring(4))).AbsoluteUri }) }
      foreach ($d in $docs) {
        try { $lp = @(Get-LignesPdf $d); $nlpdf += $lp.Count; $e.lignes = @(@($e.lignes) + $lp | Select-Object -Unique) }
        catch { if ($e.mode -eq 'pdf') { throw }; Write-Host "  (PDF non lu : $d : $($_.Exception.Message))" }
      }
    }
    $avant = if (Test-Path $f) { [IO.File]::ReadAllLines($f, [Text.Encoding]::UTF8) } else { $null }
    [IO.File]::WriteAllLines($f, [string[]]$e.lignes, $utf8Bom)
    $quoi = if ($e.mode -eq 'prix') { "$($e.nprix) montants en FCFA" } elseif ($e.mode -eq 'pdf') { "$nlpdf lignes chiffrées du PDF" } else { 'texte de la page (aucun montant lisible)' }
    if ($e.mode -ne 'pdf' -and $e.npdf) { $quoi += ", $($e.npdf) PDF ($nlpdf lignes chiffrées lues)" }
    if ($null -eq $avant) {
      $ligne.statut = 'premiere'; $ligne.message = "Première lecture : $quoi enregistrés comme référence"
    } else {
      $plus  = @($e.lignes | Where-Object { $avant -notcontains $_ })
      $moins = @($avant | Where-Object { $e.lignes -notcontains $_ })
      if (-not $plus.Count -and -not $moins.Count) {
        $ligne.statut = 'identique'; $ligne.message = "Aucun changement ($quoi)"
      } else {
        $ligne.statut = 'modifie'
        $ligne.message = "Page modifiée : $($plus.Count) élément(s) apparu(s), $($moins.Count) disparu(s). À vérifier avant toute saisie dans releves.csv"
        $ligne.apparus = Format-Liste $plus; $ligne.disparus = Format-Liste $moins
      }
    }
  } catch {
    $ligne.statut = 'erreur'; $ligne.message = 'Page non lue : ' + ($_.Exception.Message -replace '[;\r\n]', ' ')
  }
  $sorties += [pscustomobject]$ligne
  Write-Host ("{0,-5} {1,-10} {2}" -f $r.robot, $ligne.statut, $ligne.message)
}

# Ajout au journal (créé avec son en-tête au premier passage)
$csv = $sorties | ConvertTo-Csv -Delimiter ';' -NoTypeInformation
if (Test-Path $journal) { $csv = $csv | Select-Object -Skip 1; [IO.File]::AppendAllText($journal, (($csv -join "`r`n") + "`r`n"), $utf8Bom) }
else { [IO.File]::WriteAllText($journal, (($csv -join "`r`n") + "`r`n"), $utf8Bom) }
Write-Host "Journal : $journal"
