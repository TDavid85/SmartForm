<#
.SYNOPSIS
  Builds SmartForm.Core.dll + SmartForm.SharePoint.dll and packages dist\SmartForm.wsp.
.DESCRIPTION
  Run on a machine with the SharePoint Server SE / 2019 assemblies (a farm server or a
  build box with the ISAPI\GAC folder copied) and Visual Studio / Build Tools (MSBuild).
  - copies the engine (app\dist\smartform.js/.css) into Layouts\SmartForm\assets\app
  - creates lib\SmartForm.snk on first run (strong-name key, never committed to git)
  - compiles the solution (.NET Framework 4.7.2, strong named)
  - injects the public key token into manifest.xml / aspx / ashx (__SF_KEY_TOKEN__)
  - writes dist\SmartForm.wsp (CAB) ready for Add-SPSolution
.EXAMPLE
  .\build-wsp.ps1
  .\build-wsp.ps1 -SharePointRoot "D:\SP\16"
#>
param(
    [string]$Configuration = "Release",
    [string]$SharePointRoot = "$env:ProgramFiles\Common Files\microsoft shared\Web Server Extensions\16"
)
$ErrorActionPreference = "Stop"
$root  = Split-Path -Parent $PSScriptRoot
$dist  = Join-Path $root "dist"
$stage = Join-Path $dist "stage"

# ---- tools ----
function Find-Tool([string]$name, [string[]]$candidates) {
    foreach ($c in $candidates) { if ($c -and (Test-Path $c)) { return $c } }
    $cmd = Get-Command $name -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$vsMsbuild = $null
if (Test-Path $vswhere) {
    $vsMsbuild = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -find "MSBuild\**\Bin\MSBuild.exe" | Select-Object -First 1
}
$msbuild = Find-Tool "msbuild.exe" @($vsMsbuild)
if (-not $msbuild) { throw "MSBuild not found: install Visual Studio or the Build Tools (.NET desktop build)." }

$spDll = Join-Path $SharePointRoot "ISAPI\GAC\Microsoft.SharePoint.dll"
if (-not (Test-Path $spDll)) {
    throw "Microsoft.SharePoint.dll not found at $spDll. Build on a SharePoint server or pass -SharePointRoot."
}

# ---- strong-name key (kept out of source control) ----
$snk = Join-Path $root "lib\SmartForm.snk"
if (-not (Test-Path $snk)) {
    $sn = Find-Tool "sn.exe" @(Get-ChildItem "${env:ProgramFiles(x86)}\Microsoft SDKs\Windows" -Recurse -Filter sn.exe -ErrorAction SilentlyContinue |
        Sort-Object FullName -Descending | Select-Object -ExpandProperty FullName -First 1)
    if (-not $sn) { throw "lib\SmartForm.snk is missing and sn.exe was not found. Create it with: sn.exe -k lib\SmartForm.snk" }
    & $sn -k $snk | Out-Null
    Write-Host "Created strong-name key $snk (keep it: upgrades need the same key)." -ForegroundColor Yellow
}

# ---- engine (React + KendoReact bundle) ----
$appDist = Join-Path $root "app\dist"
$appDest = Join-Path $root "SmartForm.SharePoint\Layouts\SmartForm\assets\app"
if (-not (Test-Path (Join-Path $appDist "smartform.js"))) {
    throw "app\dist\smartform.js not found: run 'npm install --legacy-peer-deps' and 'npm run build' in the app folder first."
}
New-Item -ItemType Directory -Force -Path $appDest | Out-Null
Copy-Item (Join-Path $appDist "smartform.*") $appDest -Force

# ---- compile ----
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force -Path $stage | Out-Null
& $msbuild (Join-Path $root "SmartForm.sln") /t:Rebuild /p:Configuration=$Configuration "/p:SharePointRoot=$SharePointRoot" /v:minimal
if ($LASTEXITCODE -ne 0) { throw "MSBuild failed" }

$coreBin = Join-Path $root "SmartForm.Core\bin\$Configuration"
$spBin   = Join-Path $root "SmartForm.SharePoint\bin\$Configuration"

# ---- public key token ----
$asmName = [System.Reflection.AssemblyName]::GetAssemblyName((Join-Path $spBin "SmartForm.SharePoint.dll"))
$tokenHex = (($asmName.GetPublicKeyToken() | ForEach-Object { $_.ToString("x2") }) -join "")
if (-not $tokenHex) { throw "SmartForm.SharePoint.dll is not strong named." }
Write-Host "SmartForm.SharePoint public key token: $tokenHex"

# ---- staging layout (WSP root) ----
New-Item -ItemType Directory -Force -Path (Join-Path $stage "Template\Layouts") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stage "SmartForm") | Out-Null
Copy-Item (Join-Path $spBin "SmartForm.SharePoint.dll") $stage
Copy-Item (Join-Path $coreBin "SmartForm.Core.dll") $stage
Copy-Item (Join-Path $root "lib\Newtonsoft.Json.dll") $stage
Copy-Item (Join-Path $root "SmartForm.SharePoint\Layouts\*") (Join-Path $stage "Template\Layouts") -Recurse -Force
Copy-Item (Join-Path $root "SmartForm.SharePoint\Features\SmartForm\*") (Join-Path $stage "SmartForm") -Recurse -Force

# ---- manifest (TemplateFiles regenerated from the staged Layouts tree) ----
$manifest = Get-Content (Join-Path $root "deploy\manifest.xml") -Raw
$layoutFiles = Get-ChildItem -Recurse -File -Path (Join-Path $stage "Template\Layouts") | ForEach-Object {
    $rel = $_.FullName.Substring((Join-Path $stage "Template").Length + 1)
    "    <TemplateFile Location=`"$rel`" />"
}
$manifest = $manifest -replace "(?s)<TemplateFiles>.*?</TemplateFiles>",
    ("<TemplateFiles>`r`n" + ($layoutFiles -join "`r`n") + "`r`n  </TemplateFiles>")
$manifest.Replace("__SF_KEY_TOKEN__", $tokenHex) | Set-Content (Join-Path $stage "manifest.xml") -Encoding UTF8

Get-ChildItem -Recurse -Path $stage -Include *.aspx, *.ashx, *.xml | ForEach-Object {
    $t = Get-Content $_.FullName -Raw
    if ($t.Contains("__SF_KEY_TOKEN__")) { $t.Replace("__SF_KEY_TOKEN__", $tokenHex) | Set-Content $_.FullName -Encoding UTF8 }
}

# ---- pack: makecab keeps folders only through .Set DestinationDir ----
$wsp = Join-Path $dist "SmartForm.wsp"
if (Test-Path $wsp) { Remove-Item $wsp -Force }
$directive = Join-Path $dist "build.ddf"
$lines = @(
    ".OPTION EXPLICIT",
    ".Set CabinetNameTemplate=SmartForm.wsp",
    ".Set DiskDirectory1=`"$dist`"",
    ".Set Cabinet=on",
    ".Set Compress=on",
    ".Set CompressionType=MSZIP",
    ".Set MaxDiskSize=0",
    ".Set UniqueFiles=off",
    ".Set RptFileName=NUL",
    ".Set InfFileName=NUL"
)
Get-ChildItem -Recurse -File -Path $stage | Group-Object { $_.DirectoryName } | ForEach-Object {
    $dir = $_.Name.Substring($stage.Length).TrimStart('\')
    $lines += ".Set DestinationDir=`"$dir`""
    $_.Group | ForEach-Object { $lines += "`"$($_.FullName)`"" }
}
$lines | Set-Content $directive -Encoding ASCII
makecab.exe /F $directive | Out-Null
Remove-Item $directive -Force
if (-not (Test-Path $wsp)) { throw "makecab did not produce $wsp" }

Write-Host ""
Write-Host "WSP created: $wsp" -ForegroundColor Green
Write-Host "Next: .\deploy.ps1 -WebAppUrl https://your-sharepoint"
