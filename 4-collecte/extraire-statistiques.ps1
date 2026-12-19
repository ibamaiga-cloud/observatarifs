# Extraction des statistiques trimestrielles des opérateurs (Mali)
# Lit les classeurs « Données Opérateur Tn_aa.xlsx » de 1-donnees\statistiques\<année> (un par trimestre,
# préparés par le régulateur) et écrit 1-donnees\indicateurs.csv, une ligne par opérateur,
# segment, indicateur et trimestre. Lancement : powershell -File extraire-statistiques.ps1
# Nécessite Excel (lecture par automatisation, fichiers ouverts en lecture seule).
#
# Chaque feuille compare le trimestre précédent et le trimestre du fichier : on garde le
# trimestre du fichier, et on se sert du précédent pour signaler les chiffres révisés.

$ErrorActionPreference = 'Stop'
$racine = Split-Path $PSScriptRoot -Parent
$dossier = Join-Path $racine '1-donnees\statistiques'
$sortie = Join-Path $racine '1-donnees\indicateurs.csv'

# feuille => indicateur, unité, tableau à deux niveaux (opérateur puis segment) ou non
$feuilles = [ordered]@{
  "Chiffre d'affaires" = @('ca', 'FCFA', $true)
  'Investissements'    = @('investissements', 'FCFA', $true)
  'Parc fixe'          = @('parc_fixe', 'abonnes', $false)
  'Parc mobile'        = @('parc_mobile', 'abonnes', $false)
  'Internet fixe'      = @('internet_fixe', 'abonnes', $false)
  'Internet mobile'    = @('internet_mobile', 'abonnes', $false)
  'Mobile Money'       = @('mobile_money', 'abonnes', $false)
  'Effectifs'          = @('effectifs', 'personnes', $false)
}

function Get-Operateur([string]$t) {
  switch -Regex ($t) {
    '(?i)moov|sotelma'  { 'moov'; break }   # SOTELMA : ancien nom de Moov Africa Malitel
    '(?i)orange'        { 'orange'; break }
    '(?i)telecel|atel'  { 'telecel'; break }
    default             { $null }
  }
}

$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
$lignes = New-Object System.Collections.Generic.List[object]
$alertes = New-Object System.Collections.Generic.List[string]
try {
  $fichiers = Get-ChildItem $dossier -Recurse -File -Filter 'Donn*Op*rateur T?_??.xlsx'
  foreach ($f in $fichiers) {
    $m = [regex]::Match($f.BaseName, 'T(\d)_(\d\d)$')
    $tri = "T$($m.Groups[1].Value)_$($m.Groups[2].Value)"
    $annee = 2000 + [int]$m.Groups[2].Value
    $wb = $x.Workbooks.Open($f.FullName, 0, $true)
    try {
      foreach ($nom in $feuilles.Keys) {
        $ind, $unite, $deuxNiveaux = $feuilles[$nom]
        $ws = $null; foreach ($w in $wb.Worksheets) { if ($w.Name.Trim() -eq $nom) { $ws = $w } }
        if (-not $ws) { $alertes.Add("$tri : feuille « $nom » absente"); continue }
        $v = $ws.UsedRange.Value2
        $nr = $v.GetLength(0); $nc = $v.GetLength(1)
        # En-tête : première cellule portant le trimestre du fichier ; la colonne de gauche est le précédent
        $hr = 0; $hc = 0
        for ($r = 1; $r -le [Math]::Min($nr, 6) -and -not $hr; $r++) { for ($c = 1; $c -le $nc; $c++) { if ("$($v[$r,$c])".Trim() -eq $tri) { $hr = $r; $hc = $c; break } } }
        if (-not $hr) { $alertes.Add("$tri : feuille « $nom », en-tête du trimestre introuvable (fichier non mis à jour ?)"); continue }
        $op = $null
        for ($r = $hr + 1; $r -le $nr; $r++) {
          $etiq = for ($c = 1; $c -lt $hc - 1; $c++) { "$($v[$r,$c])".Trim() }
          $tout = ($etiq -join ' ').Trim()
          if ($tout -match '(?i)^TOTAUX|^TOTAL$') { break }
          if ($tout -match '(?i)^Total') { continue }
          $o = Get-Operateur $tout
          if ($o) { $op = $o }
          if (-not $op) { continue }
          $seg = if ($deuxNiveaux) { $etiq[-1] } else { 'Total' }
          if (-not $seg) { continue }
          $val = $v[$r,$hc]; $prec = $v[$r,($hc-1)]
          if ($val -isnot [double]) { continue }
          $lignes.Add([pscustomobject]@{ operateur = $op; segment = $seg; indicateur = $ind; annee = $annee; trimestre = "T$($m.Groups[1].Value)"; valeur = $val; unite = $unite; precedent = $prec; fichier = $f.Name })
        }
      }
    } finally { $wb.Close($false) }
  }
} finally { $x.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null }

# Révisions : la valeur d'un trimestre lue dans son fichier et rappelée dans le fichier suivant
$cle = { param($l) "$($l.operateur)|$($l.segment)|$($l.indicateur)|$($l.annee)$($l.trimestre)" }
$parCle = @{}; foreach ($l in $lignes) { $parCle[(& $cle $l)] = $l }
foreach ($l in $lignes) {
  if ($l.precedent -isnot [double]) { continue }
  $t = [int]$l.trimestre.Substring(1); $a = $l.annee
  if ($t -eq 1) { $t = 4; $a-- } else { $t-- }
  $p = $parCle["$($l.operateur)|$($l.segment)|$($l.indicateur)|${a}T$t"]
  if ($p -and [Math]::Abs($p.valeur - $l.precedent) -gt [Math]::Max(1, [Math]::Abs($p.valeur) * 0.001)) {
    $alertes.Add(("{0}T{1} {2} {3} {4} : {5:N0} dans son fichier, {6:N0} rappelé dans {7}" -f $a, $t, $l.operateur, $l.indicateur, $l.segment, $p.valeur, $l.precedent, $l.fichier))
  }
}
# Valeur inchangée d'un trimestre à l'autre (souvent un chiffre non mis à jour)
foreach ($l in $lignes) {
  if ($l.precedent -is [double] -and $l.valeur -eq $l.precedent -and $l.valeur -gt 1000) {
    $alertes.Add(("{0}{1} {2} {3} {4} : même valeur qu'au trimestre précédent ({5:N0})" -f $l.annee, $l.trimestre, $l.operateur, $l.indicateur, $l.segment, $l.valeur))
  }
}

$utf8Bom = New-Object Text.UTF8Encoding($true)
$csv = $lignes | Sort-Object indicateur, annee, trimestre, operateur, segment |
  Select-Object operateur, segment, indicateur, annee, trimestre, @{ n = 'valeur'; e = { [string]$_.valeur } }, unite, fichier |
  ConvertTo-Csv -Delimiter ';' -NoTypeInformation
[IO.File]::WriteAllText($sortie, (($csv -join "`r`n") + "`r`n"), $utf8Bom)
"$($lignes.Count) valeurs écrites dans $sortie"
"$($alertes.Count) points à vérifier :"
$alertes | ForEach-Object { "  - $_" }
