# Programme la collecte automatique chaque lundi à 8 h, dans le Planificateur de tâches
# de Windows, pour l'utilisateur connecté (pas besoin d'être administrateur).
# Si l'ordinateur est éteint à cette heure, la collecte se lance au démarrage suivant.
#
# Pour l'enlever : .\installer-collecte-hebdo.ps1 -Retirer

param([switch]$Retirer)

$nom = 'Observatoire tarifaire - collecte hebdomadaire'

if ($Retirer) {
  Unregister-ScheduledTask -TaskName $nom -Confirm:$false
  Write-Host "Tâche « $nom » retirée."
  exit 0
}

$script = Join-Path $PSScriptRoot 'collecter.ps1'
$action = New-ScheduledTaskAction -Execute 'powershell.exe' `
  -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$script`"" `
  -WorkingDirectory $PSScriptRoot
$quand  = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday -At 8am
$regles = New-ScheduledTaskSettingsSet -StartWhenAvailable -RunOnlyIfNetworkAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 30)
Register-ScheduledTask -TaskName $nom -Action $action -Trigger $quand -Settings $regles `
  -Description 'Lit les pages officielles de 4-collecte\robots.csv et note les changements dans 1-donnees\collecte.csv' -Force | Out-Null
Write-Host "Tâche « $nom » programmée : chaque lundi à 8 h."
