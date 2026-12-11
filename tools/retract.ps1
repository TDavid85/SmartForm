<#
.SYNOPSIS
  Retract and remove SmartForm from the local SharePoint Server SE / 2019 farm.
  NOTE: deactivate the site feature first; the feature receiver restores original list forms.
#>
param(
    [string]$SolutionName = "SmartForm.wsp"
)
Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue

$sol = Get-SPSolution -Identity $SolutionName -ErrorAction SilentlyContinue
if (-not $sol) { Write-Host "Solution not present."; exit }

if ($sol.Deployed) {
    Uninstall-SPSolution -Identity $SolutionName -AllWebApps -Confirm:$false
    $deadline = (Get-Date).AddMinutes(2)
    do { Start-Sleep 3 } while ((Get-SPSolution -Identity $SolutionName).DeployStatus -ne 'Retract' -and (Get-Date) -lt $deadline)
}
Remove-SPSolution -Identity $SolutionName -Confirm:$false
Write-Host "SmartForm retracted. The 'SmartForm Designs' library is NOT deleted automatically." -ForegroundColor Yellow
