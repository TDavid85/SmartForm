# SmartForm – Sviluppi futuri

Funzionalità individuate confrontando SmartForm con il progetto *FormBuilder* (ricostruzione di
Infowise ClientForms, dicembre 2026), da realizzare in seguito.

## 1. Permessi per gruppo su campi e schede (priorità alta)

Per ogni campo e ogni scheda (o contenitore) un livello per gruppo o utente SharePoint:
**modificabile / sola lettura / nascosto**. Se un utente appartiene a più gruppi vale il livello più
restrittivo; chi ha «Gestione elenchi» vede tutto.

- **Designer**: nuova sezione «Permessi» nel pannello proprietà (scelta del gruppo con il people picker in
  modalità gruppi, più il livello).
- **Runtime**: gruppi dell'utente corrente da `/_api/web/currentuser/groups`, applicati insieme alle regole
  condizionali (il livello più restrittivo vince).
- **Lato server (farm solution)**: event receiver `ItemAdding` / `ItemUpdating` che rilegge la form
  compilata e rifiuta le modifiche a campi in sola lettura o nascosti per l'utente. Senza questo controllo
  i permessi si aggirano con «Modifica rapida» o con chiamate REST dirette.
- **Verifica prima della pubblicazione**: segnalare permessi su gruppi che non esistono più.

## 2. Valori predefiniti dall'URL

Precompilare i campi dai parametri dell'indirizzo (`form.aspx?List=…&Reparto=IT`), utile per link
mirati da altre pagine o da mail.

- Nuova opzione del valore predefinito: «da parametro URL», con il nome del parametro.
- Opzione «in sola lettura se precompilato».
- Conversione del valore secondo il tipo del campo (data, numero, scelta, lookup per ID, persona per login).

## 3. Pulsante «Salva e nuovo»

Nuova azione per i pulsanti e per la barra della form: salva l'elemento e riapre una form vuota in
modalità *Nuovo*, mantenendo `?Source=`. Opzionale: conferma prima dell'azione (come per «Apri URL»).

## 4. Voci nelle Impostazioni elenco (modalità solo SPFx)

Collegamento «SmartForm – Designer» nella pagina *Impostazioni elenco* anche senza farm solution:
azione personalizzata (`Location="Microsoft.SharePoint.ListEdit"`) inserita nel pacchetto SPFx, che apre la
pagina designer con `?List={ListId}`. Con la farm solution il collegamento esiste già (barra multifunzione e
Impostazioni elenco).

## Note

- Ordine consigliato: 3 → 2 → 1 (lato browser) → 1 (lato server) → 4.
- Prima di iniziare il punto 4, verificare su SharePoint SE che le azioni personalizzate di un pacchetto
  SPFx 1.4.1 compaiano nelle Impostazioni elenco.
