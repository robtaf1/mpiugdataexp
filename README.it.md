<p align="center"><img src="assets/mpiug-logo.png" alt="MPIUG logo" width="120"></p>

# MPIUG - Data Explorer

[🇬🇧 English](README.md) | 🇮🇹 Italiano

Progetto della community **Microsoft Purview Italian User Group**.

## Schermate

### 1. Catalogs

![MPIUG - Data Explorer: scheda Catalogs](docs/images/catalogs-v2.png)

Dopo l'accesso elenca Sensitive Information Types, sensitivity label, retention
label e retention policy del tenant. Si puo filtrare per **Type**, cercare in
tempo reale per nome o descrizione, spuntare uno o piu elementi e inviarli
all'analisi o al riepilogo.

### 2. Analysis / export

![MPIUG - Data Explorer: scheda Analysis / export](docs/images/analysis-export-v2.png)

Si sceglie tag, workload (SharePoint, OneDrive, Exchange Online, Teams o All),
eventuale sito/UPN e confidenza, quindi si esportano tutte le pagine dei
risultati di Content Explorer in una cartella locale, con avanzamento, stop tra
le pagine e ripresa.

### 3. Report

![MPIUG - Data Explorer: scheda Report](docs/images/report-v2.png)

Mostra il report generato dall'export: totali per workload, posizioni e file,
con output CSV e HTML rigenerabile offline.

### 4. Summary Information Protection

![MPIUG - Data Explorer: scheda Summary Information Protection](docs/images/summary-information-protection-v2.png)

Per i SIT spuntati mostra i conteggi per workload e le sensitivity label trovate
su un campione di record, salvando il risultato in CSV/HTML.

> **Nota:** l'interfaccia dell'applicazione è ora in inglese. Corrispondenza
> etichette: Accedi / MFA = *Sign in / MFA*; Disconnetti = *Disconnect*;
> Stop tra le pagine = *Stop between pages*; Leggi cataloghi = *Reload SITs*;
> Esporta cataloghi = *Export catalogs*; Usa selezione per analisi = *Use checked
> items for analysis*; Nuova analisi / export = *New analysis / export*; Riprendi da
> cartella export = *Resume from export folder*; Apri / rigenera report offline =
> *Open / regenerate offline report*; Disabilita WAM = *Disable WAM*;
> Max pagine = *Max pages per run*.

Applicazione desktop Windows, in sola lettura, per analizzare i metadati di
Microsoft Purview Content/Data Explorer ed esportare report senza il limite
della singola pagina della GUI. Usa esclusivamente cmdlet Microsoft documentati
di Security & Compliance PowerShell, non API private o automazione del portale.
Non e un connettore Azure Purview Data Map.

## Avvio rapido

Windows PowerShell 5.1, desktop interattivo e modulo ExchangeOnlineManagement
3.9.0 o successivo. PowerShell 7 su Windows richiede una versione del modulo
compatibile con il runtime. Se manca il modulo, installarlo esplicitamente:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser -Repository PSGallery
```

Aprire un processo dedicato, senza altre sessioni Exchange:

```powershell
powershell.exe -STA -NoProfile -File ".\MPIUG-DataExplorer.ps1"
```

Lo script **non è firmato digitalmente**: dove la ExecutionPolicy è restrittiva
può essere bloccato. Se la vostra organizzazione lo consente, sbloccare i file
scaricati e consentire gli script locali solo per l'utente corrente:

```powershell
Get-ChildItem .\*.ps1 | Unblock-File
Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
```

oppure aggirare la policy per il solo processo, senza modificare impostazioni:

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File ".\MPIUG-DataExplorer.ps1"
```

Verificare il codice prima dell'esecuzione. Se una Group Policy impone la
ExecutionPolicy, queste opzioni possono non avere effetto: usare firma/approvazione aziendale.

Lo script stesso non cambia ExecutionPolicy, non richiede amministratore locale,
non installa dipendenze automaticamente e non salva password o token.
Usare firma/approvazione aziendale se l'esecuzione di script e limitata.
Autenticazione interattiva Microsoft con MFA/Conditional Access: non inserire
password nel tool. `Disabilita WAM` e un'opzione esplicita per problemi di login.
Questa versione supporta Microsoft 365 **Commercial**, accesso diretto al tenant
dell'account, non scenari guest/GDAP o cloud sovrani.

## Autorizzazioni e licenze

- Account con accesso alle funzionalita Purview e ruolo **Content Explorer List
  Viewer** (data classification list viewer) per elenchi e posizioni.
- I nomi degli elementi possono richiedere anche **Content Explorer Content
  Viewer** secondo Microsoft. Non assegnarlo se non necessario/approvato:
  concede privilegi piu ampi anche se questo tool non scarica i contenuti.
- Permessi RBAC di lettura per SIT, sensitivity labels, retention labels e
  retention policy. Le sezioni non accessibili vengono marcate `Failed`, non vuote.
- Licenze Microsoft 365/Purview appropriate e classificazione/indicizzazione
  gia configurate. Il tool non verifica licenze e non abilita funzionalita.
- Le unita amministrative e ogni altro limite RBAC restano applicati.

Il Tenant ID viene ricavato automaticamente dal risultato dell'autenticazione
(non si inserisce piu manualmente) ed e mostrato nella barra di stato e
nell'intestazione del riepilogo. Anche la ripresa verifica tenant e sessione.

## Utilizzo

1. Inserire l'UPN e scegliere **Accedi / MFA**. Dopo l'accesso la scheda
   **Catalogs** carica automaticamente **Sensitive Information Types**,
   **sensitivity label**, **retention label** e **retention policy** del tenant
   (le policy sono solo informative: Content Explorer non puo interrogarle).
2. Scrivere nella casella **Search** (accanto al filtro **Type**) per filtrare in
   tempo reale per nome, nome visualizzato o descrizione tra i tipi mostrati;
   **Type** limita l'elenco a un solo tipo. Spuntare uno
   o piu elementi (un clic su una riga ne inverte la selezione) oppure usare **Check
   all shown** / **Uncheck all**. Il contatore indica quanti elementi sono spuntati e
   quanti mostrati. I pulsanti sono abilitati solo quando applicabili. **Reload
   SITs** rilegge il catalogo; **Esporta cataloghi** salva configurazioni
   originali, tabella e stati. Le griglie Catalogs e Summary riempiono la scheda
   e si ridimensionano con la finestra, con barre di scorrimento e righe
   auto-dimensionate.
3. **Use checked items for analysis** copia SIT, sensitivity label e retention
   label spuntati nella scheda 2 (**Run summary for checked SITs** usa solo i SIT
   spuntati): ogni
   tag viene esportato in sequenza, ciascuno nella propria cartella (il report
   mostrato alla fine e l'ultimo; **Stop** salta i tag rimanenti). In alternativa
   selezionare un tag a mano; nome e tipo si possono inserire manualmente, anche
   per un `TrainableClassifier` noto dal portale. Scegliere workload (`SPO`,
   `ODB`, `EXO`, `Teams`, oppure `All`), eventuale sito o UPN e confidenza SIT.
4. Scegliere una cartella locale protetta e **Nuova analisi / export**.
   Viene creata una sottocartella univoca: nessun export precedente sovrascritto.
5. Esaminare riepilogo, repository e report HTML filtrabile offline; usare
   i CSV per Excel/Power BI. Il JSON conserva anche campi non normalizzati.
   I workload sono scritti per esteso in CSV/HTML (SharePoint, OneDrive,
   Exchange Online, Teams).
6. `Max pagine` limita **la singola esecuzione**, non il totale esportabile.
   Al raggiungimento lo stato diventa `Paused`. **Riprendi da cartella export**
   continua con query originale e ultimo cursore, senza ripartire dalla prima pagina.
   I filtri correnti della GUI non cambiano la query salvata.
7. **Run summary for checked SITs** compila la scheda 4 (vedi sotto).
8. **Stop tra le pagine** mantiene le pagine confermate e genera il report
   parziale (`Cancelled`). La chiamata remota corrente deve terminare;
   le altre operazioni della GUI restano disabilitate mentre il worker lavora.
9. **Disconnetti**, oppure chiudere la GUI: viene chiusa solo la sessione posseduta.
   Se un'operazione e in corso, la chiusura richiede stop; richiudere al termine.

Microsoft raccomanda di esportare un SIT/label per volta e riusare l'export
per altri tag/workload: non vengono lanciati centinaia di export paralleli.
I report possono essere caricati in Power BI come cartella di CSV. Non sommare
record di tag diversi aspettandosi il numero di documenti univoci.

## Summary Information Protection

La scheda **4. Summary Information Protection** si compila solo per i SIT
spuntati, per evitare tempi molto lunghi sull'intero catalogo. L'intestazione
mostra `Mail` (UPN usato per l'accesso) e `Tenant`; la tabella ha le colonne
**Sit Name**, **Sit Detail** e **Labels Detail**, una riga per SIT spuntato, con
celle su piu righe (una per workload e per label). Le label sono mostrate con il
display name (risolto dal catalogo label; l'id appare solo se non risolvibile).
Ad esempio:

| Sit Name | Sit Detail | Labels Detail |
|---|---|---|
| All Full Names | 100 files - 10% SharePoint, 90% OneDrive, 0% Exchange Online, 0% Teams | 10 labels - 70% Confidential, 30% none |

- **Sit Detail**: totale elementi e percentuale per workload, dal `TotalCount`
  dichiarato da Purview per ciascun workload.
- **Labels Detail**: percentuale di elementi per etichetta di riservatezza, con
  `none` per gli elementi senza etichetta. Le percentuali sono calcolate sui
  record effettivamente letti (al massimo 3 pagine da 1000 per SIT) e possono
  differire dalla popolazione completa.
- Gli errori per SIT/workload non fermano il riepilogo: lo stato diventa
  `Partial` e l'errore resta nei file esportati. **Stop tra le pagine** lo annulla.
- **Export summary** salva `summary-information-protection.json`, `.csv` e
  `.html` in una nuova cartella; possono contenere dati riservati.

Il riepilogo esegue una query di conteggio per ogni SIT e workload piu il
campionamento delle etichette: con molti SIT puo richiedere tempo ed essere
soggetto a throttling (con nuovi tentativi).

## File prodotti

| File | Contenuto |
|---|---|
| `manifest.json` | Tenant, query immutabile, inizio export, ultimo stato/errore |
| `pages\page-00000001.json`, ... | Metadati originali di ogni record, riepilogo e cursori |
| `items.csv` | Tutti i record letti, in streaming, separatore `;`, UTF-8 BOM |
| `repositories.csv` | Conteggi per workload e repository effettivamente esposto |
| `report.json` | Riepilogo, copertura, query e totali dichiarati dal servizio |
| `report.html` | Riepilogo repository e dettaglio completo degli stessi record di `items.csv`, con filtri separati, senza CDN/server |
| `catalog.json`, `catalog.csv`, `catalog-status.csv` | Export cataloghi separato, inclusi errori e copertura |
| `summary-information-protection.json/.csv/.html` | Summary Information Protection esportato (scheda 4) |

`Complete` nei **dati** significa che il servizio non ha indicato altre pagine,
non che sia stato censito tutto Microsoft 365. `Partial` compare quando mancano
pagine, anche dopo errori o un'interruzione. Il report riporta separatamente
l'ultimo stato di esecuzione e i totali dichiarati in momenti diversi dal servizio.

I CSV neutralizzano prefissi di formula Excel con un apostrofo: il testo originale
rimane nei JSON e viene visualizzato come testo nell'HTML. I campi normalizzati
dipendono dallo schema restituito dal tenant: campi mancanti non vengono inventati.
Nello schema Purview `Location` puo contenere il workload (`SPO`, `ODB`, `EXO`,
`Teams`, `Copilot`): non viene usato come nome di repository. `FileSourceUrl`
fornisce l'origine (ad esempio URL sito o UPN), mostrata come **Origine indicata
da Purview** quando non sono presenti campi espliciti `SiteUrl` o UPN.
**Posizione indicata da Purview (dettaglio non disponibile)** indica invece un
riferimento generico senza URL sito, UPN o `FileSourceUrl`: non e un sito accertato.
`Non esposto` non significa assenza di repository o di contenuti.
Il numero di gruppi nella tabella repository non e il numero di record:
la somma della colonna `Record` corrisponde al dettaglio e a `items.csv`.
Per aggiornare report precedenti usare **Apri / rigenera report offline**:
HTML, CSV e riepilogo vengono ricalcolati dalle pagine originali, senza login.

### Esempi

Esempi sanificati (tenant, utenti e siti fittizi) si trovano in
[`samples`](samples): [`repositories.csv`](samples/repositories.csv),
[`items.csv`](samples/items.csv) e [`report.html`](samples/report.html).

## Copertura reale e limiti

- **Repository rilevati da Purview**, non inventario amministrativo di tutti
  i siti, mailbox, Teams o OneDrive. Non include siti senza classificazioni.
  Nessuna esplorazione ricorsiva Graph/SharePoint, ricerca di permessi/condivisioni,
  scansione di file, discovery di repository esterni o analisi del contenuto.
- Inventario completo dei **trainable classifiers non implementato**: il tool
  permette l'export dei match per nome noto con il parametro documentato
  `TagType TrainableClassifier`. Non dichiara di enumerare tutti i modelli.
  I SIT comprendono quelli esposti da `Get-DlpSensitiveInformationType`; non viene
  certificata l'enumerazione separata di ogni schema EDM o modello del tenant.
- `Aggregate` non e usato: Microsoft lo documenta come **private preview**.
  I conteggi per repository sono calcolati sui record realmente esportati.
- Nessun bypass di limiti, throttling o indicizzazione Purview. Microsoft segnala
  possibili ritardi fino a 7 giorni per i conteggi e 14 per file SharePoint.
  Non viene avviata una riclassificazione.
- Una paginazione lunga non costituisce uno snapshot atomico: dati e conteggi
  possono cambiare; non si promettono deduplicazione o consistenza transazionale.
- Pagina predefinita 100, configurabile 1-10000. Pagine piccole possono essere
  lente; il servizio puo restituire meno record del limite pur avendo altre pagine.

## Errori e recupero

Le pagine sono confermate solo dopo validazione di schema/conteggio/cursore e
scrittura locale. La ripresa ricostruisce il cursore dalle pagine confermate,
anche se il processo si e interrotto prima dell'aggiornamento del manifest.
Non modificare manualmente manifest o pagine; evitare due istanze sullo stesso
export. Non sono previsti lock multi-processo o rilevamento manomissioni.
Un file `.pending` non e una pagina confermata e viene ignorato durante la ripresa.

Solo errori riconosciuti come throttling/429/503/temporanei vengono ritentati,
al massimo tre volte con attesa crescente. Altri errori fermano l'export e
restano espliciti. Dopo scadenza token (Microsoft indica circa un'ora),
disconnettere, rifare login e riprendere la stessa cartella.
La validita del cursore dipende dal servizio; se non e piu accettato, conservare
l'export parziale e avviarne uno nuovo: non viene ricominciato silenziosamente.

Dopo un errore, **Apri / rigenera report offline** costruisce i report dalle
pagine valide senza login. Pagine mancanti, schema sconosciuto o catena incoerente
producono errore, non un report apparentemente completo.

## Sicurezza dei report

I report contengono nomi file, URL, UPN e configurazioni potenzialmente riservati,
oltre ai cursori di paginazione. Non sono anonimizzati o cifrati dal tool.
Scegliere storage locale con ACL appropriate e cifratura aziendale; non salvarli
in OneDrive, cartelle condivise o repository Git senza autorizzazione.
Il percorso iniziale e LocalAppData per evitare Documents sincronizzato.
Nessuna telemetria applicativa o invio a servizi terzi; l'autenticazione e le
chiamate di acquisizione avvengono tramite il modulo Microsoft.
Distribuire report e originali solo ai destinatari autorizzati e applicare
le regole aziendali di conservazione/cancellazione.

## Verifiche locali

Non richiedono credenziali o accesso a Microsoft 365:

```powershell
Invoke-Pester -Script .\MPIUG-DataExplorer.Tests.ps1
powershell.exe -STA -NoProfile -File .\MPIUG-DataExplorer.ps1 -SmokeTest
```

Test Pester compatibili con 3.4: query, schema, zero risultati, paginazione,
limite/ripresa, errori, stop, isolamento tenant, report e protezione CSV/HTML.
Il test GUI apre/chiude una finestra invisibile, verifica il worker e la
visualizzazione di un report sintetico offline, poi rimuove i soli file temporanei
creati dal test. Non effettua login.
L'acquisizione live richiede collaudo nel proprio tenant: confrontare un tag/sito
noto con Purview, poi verificare export multipagina, ripresa e autorizzazioni.

## Licenza e note legali

Distribuito con licenza [MIT](LICENSE), copyright (c) 2026 **Microsoft Purview
Italian User Group**, per l'utilizzo della community. Il software e fornito "così com'è",
senza garanzie. Progetto indipendente della community, non affiliato né
approvato da Microsoft. Microsoft, Microsoft 365, Purview e PowerShell sono
marchi dei rispettivi proprietari. I report esportati possono contenere dati
sensibili del tenant: l'utente è responsabile di conservarli e condividerli nel
rispetto delle policy aziendali e delle norme applicabili (es. GDPR).

## Fonti Microsoft

- [Export-ContentExplorerData: parametri, paginazione e raccomandazioni](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/export-contentexplorerdata)
- [Connessione interattiva Security & Compliance](https://learn.microsoft.com/en-us/powershell/exchange/connect-to-scc-powershell)
- [Content Explorer: ruoli, copertura e ritardi](https://learn.microsoft.com/en-us/purview/data-classification-content-explorer)
- [Get-DlpSensitiveInformationType](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-dlpsensitiveinformationtype)
- [Get-DlpSensitiveInformationTypeRulePackage](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-dlpsensitiveinformationtyperulepackage)
- [Get-Label](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-label)
- [Get-ComplianceTag](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-compliancetag)
