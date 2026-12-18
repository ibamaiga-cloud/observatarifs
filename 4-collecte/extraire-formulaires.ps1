param([string]$Lignes, [string]$Sortie)
# Lit les formulaires mis en lignes (lignes.ps1) et en tire les indicateurs hors trafic.
$num = '^(?:-|N/?A|Néant|néant|\d[\d .,]*%?|\d+[.,]\d+)$'
function Get-Cellules([string]$l) { @($l -split '\s{3,}|\t|(?<=:)\s*(?=\d)' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
function ConvertTo-Nombre([string]$c) {
  if ($c -match '^(-|N/?A|[Nn]éant)$') { return 'vide' }
  $p = $c -match '%$'; $c = ($c -replace '[%\s]', '')
  if ($c -match '^\d{1,3}(\.\d{3})+$') { $c = $c -replace '\.', '' }   # 1.234.567
  $c = $c -replace ',', '.'; $v = 0.0
  if (-not [double]::TryParse($c, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $null }
  if ($p) { return [pscustomobject]@{ v = $v; pc = $true } } else { return [pscustomobject]@{ v = $v; pc = $false } }
}
# sections du formulaire (titres en capitales)
$TITRES = [ordered]@{ fixe = 'RESEAU FIXE'; mobile = 'RESEAU MOBILE'; internet = 'INTERNET ET DONN'; couv = 'COUVERTURE'; ca = "CHIFFRE D.AFFAIRES"; inv = 'INVESTISSEMENTS'; eff = 'EFFECTIF DU PERSONNEL'; autres = 'AUTRES INFORMATIONS' }
# champs : section, motif du libellé, code (ou {n} = rang d'apparition dans la section)
$CH = @(
  @{ s = 'fixe'; m = '(?i)total lignes? fixes'; c = 'fixe_lignes' }
  @{ s = 'mobile'; m = '(?i)total sim pr[ée]pa'; c = 'mobile_prepaye' }
  @{ s = 'mobile'; m = '(?i)total lignes? post'; c = 'mobile_postpaye' }
  @{ s = 'internet'; m = '(?i)nombre de clients? internet mobile'; c = 'internet_mobile_clients' }
  @{ s = 'internet'; m = '(?i)smartphones'; c = 'internet_mobile_smartphones' }
  @{ s = 'couv'; m = '(?i)taux de couverture.*2G'; c = 'couverture_2g' }
  @{ s = 'couv'; m = '(?i)taux de couverture.*3G'; c = 'couverture_3g' }
  @{ s = 'couv'; m = '(?i)taux de couverture.*4G'; c = 'couverture_4g' }
  @{ s = 'couv'; m = '(?i)taux de couverture internet'; c = 'couverture_internet' }
  @{ s = 'ca'; m = "(?i)chiffre d.affaires global"; c = 'ca_global_{n}' }
  @{ s = 'ca'; m = '(?i)^\W*ARPU'; c = 'arpu_{n}' }
  @{ s = 'inv'; m = '(?i)investissement.*fixe'; c = 'investissement_fixe' }
  @{ s = 'inv'; m = '(?i)investissement.*mobile'; c = 'investissement_mobile' }
  @{ s = 'inv'; m = '(?i)investissement.*internet'; c = 'investissement_internet' }
  @{ s = 'inv'; m = '(?i)autres investissements'; c = 'investissement_autres' }
  @{ s = 'eff'; m = '(?i)effectif total'; c = 'effectif_total' }
  @{ s = 'autres'; m = '(?i)nombre de clients? .*money'; c = 'mm_clients' }
  @{ s = 'autres'; m = '(?i)recettes per.ues sur les d[ée]p[ôo]ts'; c = 'mm_recettes_depots' }
  @{ s = 'autres'; m = '(?i)recettes per.ues sur les retraits'; c = 'mm_recettes_retraits' }
  @{ s = 'autres'; m = '(?i)recettes per.ues sur les transferts'; c = 'mm_recettes_transferts' }
  @{ s = 'autres'; m = '(?i)recettes per.ues sur paiements'; c = 'mm_recettes_paiements' }
)
$RANG = @{ 'ca_global' = @('fixe', 'mobile', 'internet'); 'arpu' = @('fixe', 'mobile', 'internet') }
$res = New-Object System.Collections.Generic.List[object]; $journal = New-Object System.Collections.Generic.List[string]
foreach ($f in Get-ChildItem $Lignes -Filter *.txt) {
  $n = $f.BaseName; $L = [IO.File]::ReadAllLines($f.FullName)
  $tete = ($L | Select-Object -First 25) -join ' '
  $op = if ($n -match '(?i)moov|sotelma') { 'moov' } elseif ($n -match '(?i)orange') { 'orange' } elseif ($n -match '(?i)telecel|atel') { 'telecel' } elseif ($tete -match '(?i)sotelma|malitel|moov') { 'moov' } elseif ($tete -match '(?i)orange') { 'orange' } elseif ($tete -match '(?i)\batel\b|telecel') { 'telecel' } else { $null }
  $q = if ($n -match 'T\s*(\d)[_\s]*(?:20)?(\d{2})(?!\d)') { "20$($Matches[2])T$($Matches[1])" } elseif ($n -match '(\d)\s*[èe]me\s*(?:T|Trimestre)\s*(?:20)?(\d{2})(?!\d)') { "20$($Matches[2])T$($Matches[1])" } else { $null }
  if (-not $op -or -not $q -or $n -match '(?i)corrige|complement') { $journal.Add("$n : ignoré (opérateur ou trimestre introuvable, ou tableau particulier)"); continue }
  # 1) découpe en sections et lignes { libellé, valeurs }
  $sec = $null; $items = @()
  foreach ($l in ($L -replace '[\u00A0\u202F\u2007\u2009]', ' ')) {
    $lc = $l -replace '\s+', ' '; foreach ($k in $TITRES.Keys) { if ($lc -cmatch $TITRES[$k]) { $sec = $k } }
    $cs = Get-Cellules $l; $lab = (($cs | Where-Object { $_ -notmatch $num }) -join ' ') -replace '\s+', ' '; $vals = @($cs | Where-Object { $_ -match $num } | ForEach-Object { ConvertTo-Nombre $_ } | Where-Object { $_ })
    $items += [pscustomobject]@{ sec = $sec; lab = $lab; vals = $vals; l = $l }
  }
  $sansTitres = -not @($items | Where-Object sec).Count
  if ($sansTitres) { $journal.Add("$n : pas de titres de section, champs repérés par libellé seul"); foreach ($it in $items) { $it.sec = 'tout' } }
  # 2) repère les champs ; une valeur seule sur sa ligne (PDF décalé) est rattachée dans l'ordre aux champs restés sans valeur de la même section
  $vu = @{}; $att = @{}; $orph = @{}
  for ($i = 0; $i -lt $items.Count; $i++) {
    $it = $items[$i]; if (-not $it.sec) { continue }
    if (-not $it.lab -and $it.vals.Count) { if (-not $orph[$it.sec]) { $orph[$it.sec] = New-Object System.Collections.ArrayList }; [void]$orph[$it.sec].Add($it); continue }
    foreach ($c in $CH) {
      if (($c.s -ne $it.sec -and $it.sec -ne 'tout') -or $it.lab -notmatch $c.m) { continue }
      $code = $c.c
      if ($code -match '\{n\}') { $b = $code -replace '_\{n\}', ''; $vu[$b] = 1 + [int]$vu[$b]; $suf = if ($it.lab -match '(?i)fixe') { 'fixe' } elseif ($it.lab -match '(?i)mobile') { 'mobile' } elseif ($it.lab -match '(?i)internet|donn') { 'internet' } else { $RANG[$b][$vu[$b] - 1] }; $code = "${b}_$suf" }
      if ($res | Where-Object { $_.fichier -eq $n -and $_.code -eq $code }) { break }
      $vv = $it.vals; if (-not $vv.Count -and $it.lab -match '(?<=\D)(\d{1,3}(?: \d{3})+)\s*$') { $vv = @(ConvertTo-Nombre $Matches[1]) }   # « Total lignes fixes : IMS 12 345 »
      $e = [pscustomobject]@{ fichier = $n; op = $op; q = $q; code = $code; vals = $vv; mode = 'ligne' }
      if (-not $vv.Count) { $e.mode = 'apparié'; if (-not $att[$it.sec]) { $att[$it.sec] = New-Object System.Collections.ArrayList }; [void]$att[$it.sec].Add($e) }
      # Orange : le total des hommes est imprimé une ligne plus haut que celui des femmes
      if ($code -eq 'effectif_total' -and $it.vals.Count -eq 1 -and $i -gt 0 -and -not $items[$i - 1].lab -and $items[$i - 1].vals.Count -eq 1) { $e.vals = @($it.vals[0], $items[$i - 1].vals[0]) }
      $res.Add($e); break
    }
  }
  foreach ($s in $att.Keys) {
    $a = $att[$s]; $o = $orph[$s]
    if ($o -and $o.Count -eq $a.Count) { for ($k = 0; $k -lt $a.Count; $k++) { $a[$k].vals = $o[$k].vals } }
    else { $journal.Add("$n : section $s, $($a.Count) champ(s) sans valeur et $([int]$o.Count) valeur(s) isolée(s) : non appariés ($(($a | ForEach-Object code) -join ', '))") }
  }
}
# 3) valeur retenue : la plus utile selon le champ ; Moov déclare ses montants en millions
$donnees = foreach ($e in $res) {
  $vs = @($e.vals | Where-Object { $_ -ne 'vide' -and $_.v -ne $null })
  if (-not $vs.Count) { continue }
  $v = switch -regex ($e.code) {
    '^fixe_lignes$' { if ($vs.Count -ge 3) { $vs[2].v } elseif ($vs.Count -eq 2) { $vs[0].v + $vs[1].v } else { $vs[0].v } }
    '^effectif_total$' { if ($vs.Count -ge 3) { $vs[2].v } elseif ($vs.Count -eq 2) { $vs[0].v + $vs[1].v } else { $vs[0].v } }
    '^couverture' { if ($vs[0].pc) { $vs[0].v } elseif ($vs[0].v -le 1) { $vs[0].v * 100 } else { $vs[0].v } }
    default { $vs[0].v }
  }
  $u = if ($e.code -match '^couverture') { '%' } elseif ($e.code -match '^(ca_|investissement|mm_recettes)') { 'FCFA' } elseif ($e.code -match '^arpu') { 'FCFA/mois' } else { 'nombre' }
  [pscustomobject]@{ operateur = $e.op; indicateur = $e.code; trimestre = $e.q; valeur = $v; unite = $u; fichier = $e.fichier; mode = $e.mode }
}
# montants en millions : chiffre d'affaires mobile du fichier inférieur à 10 millions
foreach ($g in $donnees | Group-Object fichier) {
  $cm = ($g.Group | Where-Object indicateur -eq 'ca_global_mobile').valeur
  if ($cm -and $cm -lt 1e7) { foreach ($r in $g.Group | Where-Object { $_.unite -eq 'FCFA' -and $_.indicateur -notmatch '^mm_' }) { $r.valeur = $r.valeur * 1e6 }; $journal.Add("$($g.Name) : montants déclarés en millions de FCFA, convertis") }
}
$donnees | Sort-Object trimestre, operateur, indicateur | ForEach-Object { $_.valeur = [Math]::Round($_.valeur, 2); $_ } | ConvertTo-Csv -Delimiter ';' -NoTypeInformation | ForEach-Object { $_ -replace '"', '' } | Set-Content $Sortie -Encoding UTF8
$journal
"{0} valeurs écrites" -f @($donnees).Count
