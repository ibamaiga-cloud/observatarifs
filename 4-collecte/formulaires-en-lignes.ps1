param([string]$Dossier, [string]$Sortie, [string]$Nom = "*")
# Une ligne de texte par ligne de formulaire, quel que soit le format ; cellules séparées par 3 espaces
New-Item -ItemType Directory -Force $Sortie | Out-Null
$pdftotext = 'C:\Program Files\Git\ucrt64\bin\pdftotext.exe'
$xl = $null; $wd = $null
try {
  foreach ($f in Get-ChildItem $Dossier -Recurse -File -Filter $Nom | Where-Object { $_.Extension -match '^\.(xlsx|docx?|pdf)$' -and $_.Name -notlike 'Donn*Op*rateur T?_??.xlsx' }) {
    $L = New-Object System.Collections.Generic.List[string]
    switch -regex ($f.Extension) {
      '\.xlsx$' {
        if (-not $xl) { $xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false }
        $wb = $xl.Workbooks.Open($f.FullName, 0, $true)
        foreach ($ws in $wb.Worksheets) {
          $L.Add("##FEUILLE $($ws.Name)")
          $v = $ws.UsedRange.Value2; if ($v -isnot [Array]) { continue }
          for ($r = 1; $r -le $v.GetLength(0); $r++) {
            $c = for ($k = 1; $k -le $v.GetLength(1); $k++) {
              $x = $v[$r,$k]
              if ($x -is [double]) { if ($x -eq [Math]::Floor($x)) { '{0:0}' -f $x } else { ([string]$x).Replace('.', ',') } } else { ("$x" -replace '\s+', ' ').Trim() }
            }
            $t = ($c | Where-Object { $_ -ne '' }) -join '   '; if ($t) { $L.Add($t) }
          }
        }
        $wb.Close($false)
      }
      '\.docx?$' {
        # Word n'aligne libellés et valeurs que visuellement : on regroupe les paragraphes des tableaux par position sur la page
        if (-not $wd) { $wd = New-Object -ComObject Word.Application; $wd.Visible = $true; $wd.DisplayAlerts = 0 }
        $doc = $wd.Documents.Open($f.FullName, $false, $true, $false); $mots = New-Object System.Collections.ArrayList
        foreach ($p in $doc.Paragraphs) {
          $t = ($p.Range.Text -replace '[\a\x07\r\v\n]', '' -replace '[\s\u00a0\u202f]+', ' ').Trim(); if (-not $t) { continue }
          [void]$mots.Add([pscustomobject]@{ pg = [int]$p.Range.Information(3); y = [double]$p.Range.Information(6); x = [double]$p.Range.Information(5); t = $t })
        }
        $doc.Close(0)
        $cle = $null; $ligne = @()
        foreach ($m in ($mots | Sort-Object pg, y, x)) {
          if ($cle -and $m.pg -eq $cle.pg -and [Math]::Abs($m.y - $cle.y) -le 4) { $ligne += $m; continue }
          if ($ligne) { $L.Add((($ligne | Sort-Object x | ForEach-Object t) -join '   ')) }
          $cle = $m; $ligne = @($m)
        }
        if ($ligne) { $L.Add((($ligne | Sort-Object x | ForEach-Object t) -join '   ')) }
      }
      '\.pdf$' { foreach ($x in (& $pdftotext -q -table -enc UTF-8 $f.FullName -)) { if ($x.Trim()) { $L.Add($x) } } }
    }
    [IO.File]::WriteAllLines((Join-Path $Sortie ($f.BaseName + '.txt')), $L, (New-Object Text.UTF8Encoding $true))
  }
} finally {
  if ($xl) { $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
  if ($wd) { $wd.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($wd) | Out-Null }
}

