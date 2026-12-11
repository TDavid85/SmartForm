<#
.SYNOPSIS
  Collega (o scollega) le form SmartForm ai pulsanti standard di una lista SharePoint SE/2019
  (Nuovo, Modifica, clic sull'elemento) impostando NewFormUrl / EditFormUrl / DisplayFormUrl
  dei tipi di contenuto della lista. Normalmente lo fa da solo "Salva e pubblica" del designer
  (archiviazione "Raccolta SmartForms"): lo script serve come alternativa manuale o per ripristinare.

.EXAMPLE
  # collega
  .\set-smartform.ps1 -WebUrl https://kms.local/siti/comlog -List "test1" `
      -FormPage "SmartForms/form.aspx" -DisplayPage "SmartForms/display.aspx"

  # ripristina le form standard
  .\set-smartform.ps1 -WebUrl https://kms.local/siti/comlog -List "test1" -Restore

.NOTES
  Eseguire nella SharePoint Management Shell, come utente con permessi di gestione sulla lista.
  Le pagine sono relative al sito (senza / iniziale). SharePoint aggiunge ?List=...&ID=...&Source=...
  Le pagine devono essere CLASSICHE (una pagina moderna che riceve ?List=&ID= va in errore NoComponentId):
  - FormPage:    pagina che apre la form in nuovo/modifica (es. quella generata da "Pubblica")
  - DisplayPage: pagina in sola visualizzazione (se omessa resta la visualizzazione standard)
#>
param(
    [Parameter(Mandatory = $true)] [string] $WebUrl,
    [Parameter(Mandatory = $true)] [string] $List,
    [string] $FormPage = "SmartForms/form.aspx",
    [string] $DisplayPage = "",
    [switch] $Restore
)

if (-not (Get-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue)) {
    Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue
}

$web = Get-SPWeb $WebUrl
try {
    $spList = $web.Lists.TryGetList($List)
    if (-not $spList) { throw "Lista '$List' non trovata in $WebUrl" }

    if (-not $Restore) {
        foreach ($p in @($FormPage, $DisplayPage) | Where-Object { $_ }) {
            $f = $web.GetFile($p)
            if (-not $f.Exists) { throw "La pagina '$p' non esiste nel sito." }
        }
    }

    foreach ($ct in $spList.ContentTypes) {
        if ($ct.Name -eq "Cartella" -or $ct.Name -eq "Folder" -or $ct.Id.ToString().StartsWith("0x0120")) { continue }
        if ($Restore) {
            # stringa vuota = form standard di SharePoint
            $ct.NewFormUrl = ""
            $ct.EditFormUrl = ""
            $ct.DisplayFormUrl = ""
        } else {
            $ct.NewFormUrl = $FormPage
            $ct.EditFormUrl = $FormPage
            if ($DisplayPage) { $ct.DisplayFormUrl = $DisplayPage }
        }
        $ct.Update()
        Write-Host ("{0,-25} New='{1}' Edit='{2}' Display='{3}'" -f $ct.Name, $ct.NewFormUrl, $ct.EditFormUrl, $ct.DisplayFormUrl)
    }
    Write-Host ($(if ($Restore) { "Ripristinate le form standard." } else { "Form SmartForm collegate. Ricarica la lista (Ctrl+F5)." })) -ForegroundColor Green
}
finally {
    $web.Dispose()
}
