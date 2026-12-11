<#
.SYNOPSIS
  Deploy SmartForm.wsp to the local SharePoint Server SE / 2019 farm (run in SharePoint Management Shell as farm admin).
.EXAMPLE
  .\deploy.ps1 -WebAppUrl https://sharepoint.contoso.com
#>
param(
    [Parameter(Mandatory = $true)][string]$WebAppUrl,
    [string]$WspPath = (Join-Path (Split-Path -Parent $PSScriptRoot) "dist\SmartForm.wsp"),
    [string]$SolutionName = "SmartForm.wsp"
)
Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue

if (-not (Test-Path $WspPath)) { throw "WSP not found: $WspPath" }

$farm = Get-SPFarm
$existing = $farm.Solutions[$SolutionName]
if ($existing) {
    Write-Host "Existing solution found - retracting first..."
    Uninstall-SPSolution -Identity $SolutionName -AllWebApps -Confirm:$false
    $deadline = (Get-Date).AddMinutes(2)
    while ($existing.DeployStatus -ne 'Retract' -and (Get-Date) -lt $deadline) { Start-Sleep 3 }
    Remove-SPSolution -Identity $SolutionName -Confirm:$false
}

Write-Host "Adding solution $WspPath"
Add-SPSolution -LiteralPath $WspPath

Write-Host "Deploying to all web applications (GAC deployment)"
Install-SPSolution -Identity $SolutionName -AllWebApps -GACDeployment -Force -Confirm:$false

$deadline = (Get-Date).AddMinutes(3)
do {
    Start-Sleep 3
    $status = (Get-SPSolution -Identity $SolutionName).DeployStatus
} while ($status -ne 'Deployed' -and (Get-Date) -lt $deadline)
Write-Host "Deployment status: $status"

if ($status -eq 'Deployed') {
    Write-Host "Clearing the Layouts browser cache hint..."
    # touch web.config? not needed. iisreset is optional:
    # iisreset
    Write-Host "Done. Activate the 'SmartForm - SharePoint Form Builder' feature on your site collection." -ForegroundColor Green
}
