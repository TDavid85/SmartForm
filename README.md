# SmartForm

Form designer drag & drop e runtime per le liste di **SharePoint Server Subscription Edition**
(compatibile con SharePoint Server 2019). Sostituisce le form standard *Nuovo / Modifica / Visualizza*
delle liste con form progettate visualmente, senza codice.

Costruito con **React 18 + KendoReact** usando **solo componenti KendoReact Free**: non serve una
licenza Telerik.

## Funzionalità

- **Designer drag & drop**: colonne della lista, campi, controlli (titoli, testo, HTML, immagini,
  pulsanti) e contenitori (griglie, schede, accordion, wizard).
- **Tre viste per lista** (Nuovo, Modifica, Visualizza), con copia tra viste e anteprima
  desktop / tablet / smartphone.
- **Form del sito**: una sola pagina designer per tutte le liste del sito, ognuna con la sua form.
- **Regole senza codice**: visibile / obbligatorio / sola lettura quando (E/O, uguale, diverso,
  contiene, vuoto, maggiore, minore).
- **Validazione**: lunghezza, minimo e massimo, espressioni regolari, messaggi personalizzati;
  JavaScript opzionale per campo e per form.
- **Campi**: testo, testo multiriga, numero, valuta, scelta, sì/no, data, data e ora, ora,
  collegamento, valutazione, lookup, persona o gruppo, allegati, tabella dati.
- **Verifica prima della pubblicazione**, con «Vai a» sul componente da correggere, e pulizia
  automatica delle regole non più valide.
- **Aggancio ai pulsanti standard della lista**: Nuovo, Modifica e apertura elemento usano la form.
- Interfaccia e formati italiani (date `gg/mm/aaaa`, numeri `1.234,56 €`), undo/redo,
  bozza automatica, import/export JSON, tema colore e CSS personalizzato.

## Struttura del repository

| Cartella | Contenuto | Toolchain |
|---|---|---|
| `app/` | Motore: designer + runtime (React 18, TypeScript, KendoReact Free). Produce `dist/smartform.js` e `dist/smartform.css` (`window.SmartForm`) | Node 18+ (consigliato 22), Vite |
| `spfx/` | Web part SPFx 1.4.1 *SmartForm - Form* e *SmartForm - Designer*, che caricano il motore | Node 8, gulp |
| `SmartForm.Core/`, `SmartForm.SharePoint/`, `deploy/`, `lib/` | Farm solution (opzionale): API `_layouts/15/SmartForm/api.ashx`, pagine designer/form, compilatore server, pulsante «Design Form» nella barra multifunzione | Visual Studio / MSBuild, .NET 4.7.2 |
| `tools/` | Script PowerShell: build e deploy della WSP, collegamento manuale delle form | SharePoint Management Shell |

**Perché due toolchain.** SharePoint SE supporta solo SPFx 1.4.1 (1.5.1 dal feature update 23H1),
con TypeScript 2.4 e React 15. KendoReact richiede React 18 o superiore. Il motore si compila quindi a
parte con Vite, e la web part SPFx è un host minimale che lo carica a runtime.

## Requisiti

- SharePoint Server Subscription Edition (oppure 2019) con un **App Catalog**.
- Per compilare il motore: **Node.js 18 o superiore** (consigliato 22).
- Per compilare la web part: **Node.js 8.17** con `gulp-cli@2`.
- Solo per la farm solution: un server SharePoint (o una macchina con le DLL di SharePoint) con
  Visual Studio 2019/2022 o Build Tools.

Per tenere più versioni di Node usa [nvm-windows](https://github.com/coreybutler/nvm-windows/releases):

```powershell
nvm install 22
nvm install 8.17.0
```

## 1. Compilare il motore

```powershell
nvm use 22
cd app
npm install
npm run build          # -> app\dist\smartform.js + smartform.css
```

Per provarlo senza SharePoint: `npm run dev`, poi apri http://localhost:5173. È una demo con dati
simulati.

## 2. Installazione con la sola web part SPFx (consigliata)

Non richiede codice sul server. Le definizioni delle form e le pagine generate stanno nella raccolta
documenti **SmartForms** di ogni sito, creata automaticamente al primo salvataggio.

1. **Scegli dove ospitare i file** del motore e della web part. Serve una cartella leggibile da tutti
   gli utenti, ad esempio `https://intranet/sites/appcatalog/SiteAssets/smartform/`. Scrivila in
   `spfx/config/write-manifests.json` → `cdnBasePath` (va bene anche il percorso relativo
   `/sites/appcatalog/SiteAssets/smartform/`).
2. **Compila e crea il pacchetto**. Il motore del passo 1 deve essere già compilato:
   ```powershell
   nvm use 8.17.0
   npm install -g gulp-cli@2
   cd spfx
   npm install
   gulp clean
   gulp bundle --ship          # copia anche smartform.js/.css in temp\deploy
   gulp package-solution --ship
   ```
   Se il motore non è stato compilato, `gulp bundle` si ferma con l'errore *SmartForm engine not found*:
   torna al passo 1 (con Node 22), poi ripeti questo passo (con Node 8).
3. **Pubblica i file**: carica **tutto** il contenuto di `spfx\temp\deploy\` nella cartella del punto 1.
   Controlla che ci siano anche `smartform.js` e `smartform.css`, oltre ai file della web part.
4. **Installa l'app**: carica `spfx\sharepoint\solution\smartform.sppkg` nell'App Catalog e premi
   *Distribuisci*. Poi, nel sito: *Contenuto del sito → Aggiungi un'app → SmartForm*.
5. **Crea la pagina del designer**: una pagina del sito con la web part **SmartForm - Designer**,
   categoria *Other*.
   - **Lista**: lascia vuoto per vedere tutte le liste del sito.
   - **Archiviazione**: *Raccolta "SmartForms"*.
6. **Disegna e pubblica**: scegli una lista, componi la form e premi **Salva e pubblica**.
   SmartForm genera due pagine classiche (`SmartForms/form.aspx`, `SmartForms/display.aspx`) e imposta
   su di esse le URL delle form dei tipi di contenuto della lista. Da quel momento i pulsanti
   **Nuovo**, **Modifica** e l'apertura di un elemento usano la form SmartForm.
   **Annulla pubblicazione** (pulsante ⊘ nel designer) ripristina le form standard.

Ripeti il punto 6 per ogni lista: la pagina designer e le pagine generate sono condivise.

> Per inserire una form in una pagina qualsiasi usa la web part **SmartForm - Form**
> (Lista, Modalità *Automatica* = nuovo senza `?ID=`, modifica con `?ID=`).

## 3. Installazione con la farm solution (opzionale)

Aggiunge l'API lato server (compilazione e verifica delle form), le pagine in `_layouts/15/SmartForm`,
il pulsante **Design Form** nella barra multifunzione della lista e la voce nelle Impostazioni lista.
Nella SharePoint Management Shell, come amministratore della farm:

```powershell
# sul server, dopo aver compilato il motore (passo 1)
cd tools
.\build-wsp.ps1                                  # crea lib\SmartForm.snk al primo avvio e dist\SmartForm.wsp
.\deploy.ps1 -WebAppUrl https://intranet
```

Poi:
1. attiva la feature di site collection **SmartForm - SharePoint Form Builder**;
2. apri il designer dalla lista (*Design Form*) o da
   `https://intranet/sito/_layouts/15/SmartForm/designer.aspx` (senza `?list=` mostra tutte le liste);
3. con archiviazione **Farm solution** il pulsante **Salva e pubblica** reindirizza le form della lista
   a `_layouts/15/SmartForm/redirect.aspx`.

Conserva `lib\SmartForm.snk`: gli aggiornamenti della WSP vanno firmati con la stessa chiave. Il file è
escluso da git di proposito.

Disinstallazione: disattiva la feature (ripristina le form delle liste), poi `.\retract.ps1`.

## Aggiornare

1. Ricompila il motore (`app`) e la web part (`spfx`). Se cambia la web part, aumenta prima
   `version` in `spfx/config/package-solution.json`.
2. Ricarica il contenuto di `spfx\temp\deploy\` nella cartella del `cdnBasePath` e il `.sppkg` nell'App
   Catalog.
3. Le form già pubblicate usano subito il nuovo motore: le pagine generate lo caricano da quella
   cartella. Svuota la cache del browser (Ctrl+F5).

## Note tecniche

- **Pagine classiche.** Su SharePoint SE una pagina *moderna* che riceve `?List=&ID=` va in errore
  `NoComponentId`. Per questo le pagine collegate ai pulsanti della lista sono classiche e vengono
  generate da «Pubblica».
- **Collegamento manuale.** Se SharePoint rifiuta l'impostazione delle URL via REST, il designer lo
  segnala: usa `tools\set-smartform-forms.ps1` (anche con `-Restore` per tornare alle form standard).
- **Permessi.** Il designer e la pubblicazione richiedono «Gestione elenchi» sulla lista. Chi compila
  la form ha bisogno solo dei normali permessi di aggiunta e modifica sulla lista.
- **Modifica rapida e API.** «Modifica rapida» e le chiamate REST dirette non passano dalla form:
  regole e validazioni valgono solo nella form.
- **Componenti KendoReact.** Sono usati solo componenti della versione Free. Form, Upload, Editor,
  TimePicker e Drag & Drop (Premium) sono sostituiti da implementazioni proprie.

## Sviluppi futuri

Vedi [ROADMAP.md](ROADMAP.md).

## Crediti

Alcune idee del designer (verifica prima della pubblicazione, pulizia automatica delle regole) sono
ispirate a [SharePoint Smart Forms](https://github.com/sregan1/SharePoint-Smart-Forms) di Sean Regan
(licenza MIT).
