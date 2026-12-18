param([string]$Fichier, [string]$Sortie)
# Lit un .docx sans Word : chaque ligne de tableau devient une ligne (cellules séparées par 3 espaces), chaque paragraphe hors tableau aussi.
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($Fichier)
try { $r = New-Object IO.StreamReader(($z.Entries | Where-Object FullName -eq 'word/document.xml').Open()); [xml]$x = $r.ReadToEnd(); $r.Close() } finally { $z.Dispose() }
$ns = New-Object Xml.XmlNamespaceManager $x.NameTable; $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
function Get-Texte($n) { ($n.SelectNodes('.//w:p', $ns) | ForEach-Object { ($_.SelectNodes('.//w:t', $ns) | ForEach-Object { $_.InnerText }) -join '' }) -join ' ' }
$out = New-Object System.Collections.Generic.List[string]
function Read-Bloc($parent) {
  foreach ($e in $parent.ChildNodes) {
    if ($e.LocalName -eq 'p') { $t = Get-Texte $e; if ($t.Trim()) { $out.Add($t) } }
    elseif ($e.LocalName -eq 'tbl') {
      # une cellule à plusieurs paragraphes (cellules fusionnées) est dépliée : le paragraphe k de chaque cellule va sur la ligne k
      foreach ($tr in $e.SelectNodes('w:tr', $ns)) {
        $cel = @($tr.SelectNodes('w:tc', $ns) | ForEach-Object { ,@($_.SelectNodes('.//w:p', $ns) | ForEach-Object { ((($_.SelectNodes('.//w:t', $ns) | ForEach-Object { $_.InnerText }) -join '')).Trim() }) })
        $h = ($cel | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum
        for ($k = 0; $k -lt $h; $k++) { $l = (($cel | ForEach-Object { if ($k -lt $_.Count) { $_[$k] } else { '' } }) | Where-Object { $_ }) -join '   '; if ($l) { $out.Add($l) } }
      }
    }
    elseif ($e.LocalName -eq 'sdt') { Read-Bloc $e.SelectSingleNode('w:sdtContent', $ns) }
  }
}
Read-Bloc $x.SelectSingleNode('//w:body', $ns)
[IO.File]::WriteAllLines($Sortie, $out, (New-Object Text.UTF8Encoding $true))
