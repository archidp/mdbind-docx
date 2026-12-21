# MDBind

Scrivi in Markdown, impagina con Word. MDBind collega i tuoi testi alle sezioni di un modello DOCX, mostra l’anteprima e genera documenti Word e PDF. L’interfaccia è in italiano.

[Scarica MDBind 1.0.1 per Windows](https://github.com/archidp/mdbind-docx/releases/download/v1.0.1/MDBind-1.0.1-Portable.zip) · [Guida](cam_editor/primi_passi.html) · [Licenza](LICENSE)

![MDBind con la relazione dimostrativa e l’anteprima Word](docs/editor0.png)

## Avvio rapido

1. Scarica lo ZIP portatile dalla [pagina delle versioni](https://github.com/archidp/mdbind-docx/releases). Scegli MDBind-1.0.1-Portable.zip, non l’archivio automatico dei sorgenti.
2. Verifica l’impronta indicata sotto ed estrai l’intera cartella in una posizione scrivibile. Lascia `_internal` accanto a `MDBind.exe`.
3. Avvia `MDBind.exe`. Scegli **Progetto → Apri** e seleziona `esempio/Relazione dimostrativa.mdbind`. La demo contiene dati fittizi.
4. Usa **Esporta Word + PDF** e scegli la cartella di destinazione. Premi **F1** per la guida.

Windows 11 x64. L’anteprima impaginata e l’esportazione PDF richiedono Microsoft Word desktop configurato per l’utente corrente. Per gli schemi Excalidraw usa Chrome. Se Chrome manca, il programma cerca Edge, ma il rendering con Edge non è garantito.

I progetti nuovi e duplicati usano `.mdbind`. Aprendo e salvando un vecchio file `.cam.json` mantieni nome e formato. Per una copia con la nuova estensione scegli **Progetto → Duplica**.

## English · Download and run

MDBind combines Markdown files with a Word template to produce DOCX and PDF documents. The interface is in Italian. Install desktop Word for print preview and PDF export. Use Chrome for Excalidraw diagrams.

[Download the portable ZIP](https://github.com/archidp/mdbind-docx/releases/download/v1.0.1/MDBind-1.0.1-Portable.zip), compare its SHA-256 below, extract the full folder and run `MDBind.exe`. Choose **Progetto → Apri** and open `esempio/Relazione dimostrativa.mdbind`. Keep the project, template and source files together.

## Verifica del download · Verify your download

L’eseguibile PyInstaller non è firmato. SmartScreen o l’antivirus possono mostrare avvisi. Scarica solo dalla release ufficiale e confronta l’impronta dello ZIP prima di estrarlo. In caso di discordanza o segnalazione non risolta, interrompi l’avvio senza disattivare le protezioni.

The unsigned executable may trigger Windows SmartScreen or antivirus warnings. Use the official release. Stop if the hash differs or a warning remains unresolved.

```powershell
Get-FileHash .\MDBind-1.0.1-Portable.zip -Algorithm SHA256
```

SHA-256 · v1.0.1

```text
62e7adde9e2bf274dcb6c3477e27c306ac515c4a7297c2c46b10dc6f706084c9
```

![Modifica del Markdown nella sezione di riepilogo](docs/editor1.png)

## Skill per Codex e Claude

Apri **Aiuto → Skill per Codex e Claude…**. Puoi copiare le istruzioni nella chat oppure esportare la cartella `mdbind-authoring` con il file `SKILL.md`.

Per installarla nel progetto di lavoro, inserisci la cartella in `.agents/skills` per Codex oppure in `.claude/skills` per Claude Code. La skill guida la preparazione dei Markdown e dei modelli DOCX, con esempi di segnaposto e associazioni tra sezioni e file.

## Sviluppo

Il pacchetto Python mantiene il nome interno `cam_editor` per compatibilità con gli import. Per ricostruire il renderer servono Node.js e npm. Da PowerShell nella cartella del repository esegui i comandi seguenti.

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m cam_editor.demo esempio
npm.cmd ci --prefix renderer
node renderer/build.mjs
.\.venv\Scripts\python.exe -m cam_editor
```

Ambiente verificato con Python 3.14, Windows 11 e Microsoft Word 16.

## Comandi CLI per PowerShell

Dopo aver seguito la sezione [Sviluppo](#sviluppo), apri PowerShell nella cartella del repository e imposta il percorso del progetto. Puoi usare la demo oppure indicare un tuo file `.mdbind` o `.cam.json`.

```powershell
$progetto = ".\esempio\Relazione dimostrativa.mdbind"
```

| Comando PowerShell | Descrizione |
| --- | --- |
| `.\relazioni-cam.cmd` | Avvia l’interfaccia grafica di MDBind. |
| `.\relazioni-cam.cmd $progetto` | Apre il progetto nell’editor. |
| `.\relazioni-cam.cmd export $progetto` | Genera Word e PDF. Equivale a specificare `-f both`. |
| `.\relazioni-cam.cmd export $progetto -f word` | Genera solo il documento Word modificabile (`.docx`). |
| `.\relazioni-cam.cmd export $progetto -f pdf` | Genera solo il PDF. |
| `.\relazioni-cam.cmd export $progetto -o ".\Consegne"` | Salva entrambi i formati in una nuova sottocartella di `Consegne`. |
| `.\relazioni-cam.cmd export $progetto --format pdf --out ".\Consegne"` | Combina formato e destinazione usando le forme estese di `-f` e `-o`. |
| `.\relazioni-cam.cmd export --help` | Mostra la sintassi e le opzioni di esportazione. Accetta anche `-h`. |

Salva le modifiche prima di eseguire `export`. Il comando legge i file su disco e crea una sottocartella univoca per ogni esportazione. Se ometti `-o`, trovi i risultati in `Export` accanto al progetto. La generazione del PDF richiede Microsoft Word desktop.

Per gli script puoi usare anche `.\.venv\Scripts\python.exe -m cam_editor export` con gli stessi argomenti. Il comando stampa un percorso per riga e restituisce codice zero in caso di successo. In caso di errore, controlla il messaggio su stderr e `$LASTEXITCODE`.

## Prova guidata

In MDBind, premi **F1** oppure scegli **Aiuto → Primi passi**. La stessa guida si può aprire nel browser dal file [Primi passi](cam_editor/primi_passi.html).

1. Apri **Progetto → Apri** e seleziona `esempio\Relazione dimostrativa.mdbind`.
2. Scorri i quattro criteri. La premessa include testo protetto e una nota Word. Gli altri criteri mostrano tabella, immagine e collegamenti Obsidian.
3. Usa **Affiancata** per modificare il sorgente mentre leggi l'anteprima. In **Visuale**, i blocchi semplici offrono **Modifica testo** e le tabelle semplici offrono una griglia di modifica.
4. Attendi l'aggiornamento dell'anteprima impaginata o usa **Aggiorna anteprima**. Usa **Esporta Word + PDF** per ottenere i due file.

Lo ZIP contiene la demo. Se parti dai sorgenti generala con il comando sopra. Per generare un altro esempio, esegui `python -m cam_editor.demo nome-cartella` indicando una cartella nuova.

## Utilizzo con un template proprio

- In Word, inserisci `{{MD}}` in ogni paragrafo dedicato, anche in una cella. Crea un progetto e seleziona il DOCX. I codici vengono assegnati alla copia di lavoro e restano stabili quando ricolleghi un file. Per sostituire il template conservando le associazioni, parti dalla copia di lavoro con gli identificativi già presenti. Un nuovo template con marcatori generici richiede di associare nuovamente i file.
- Per compilare un valore direttamente in MDBind, inserisci `{{CAMPO}}` dopo l'etichetta, per esempio `Committente: {{CAMPO}}`, oppure in un paragrafo sotto l'etichetta. Usa un marcatore per paragrafo. In una tabella, scrivi l'etichetta nella cella a sinistra e `{{CAMPO}}` nella cella del valore. Selezionando uno dei campi nell'albero si apre l'intera tabella. **Salva campo** o **Salva campi tabella** registra i valori nel progetto. I campi vuoti restano vuoti nell'esportazione.
- Per uno schema modificabile, inserisci `{{SCHEMA}}` da solo in un paragrafo e associa il file `.excalidraw`, oppure incorporalo nel Markdown con `![[schema.excalidraw|460]]` o `![Schema](schema.excalidraw)`. MDBind usa Google Chrome per renderizzare in locale lo schema nell'anteprima Word e negli esportati. Salva il file sorgente nello stesso percorso per aggiornare lo schema. La prima compilazione del renderer richiede Node.js e npm.
- Seleziona un criterio e usa **Associa o ricollega Markdown**. La vista mostra il contesto precedente e successivo, lo stato e il file. Il menu **Progetto** permette di impostare la cartella principale del vault. Per un wikilink ambiguo inserisci il percorso della nota o dell'allegato indicato nella segnalazione.
- Usa **Impaginazione** per modificare gli stili Word e le opzioni delle tabelle e delle immagini. Per numerare le pagine nelle righe aggiunte a intestazioni e piè di pagina, inserisci `{PAGE}` e `{NUMPAGES}`. Il DOCX conserva le intestazioni e i piè di pagina del template.
- Tieni insieme il manifest `.mdbind`, il template di lavoro e i Markdown con i loro allegati. **Duplica** crea una copia indipendente dei Markdown collegati e delle risorse risolte, mantenendo i percorsi relativi tra i file.

## Note di lavoro, link e titoli

**Impaginazione → Note di lavoro, link e controlli** regola cosa entra nel Word:

- I callout Obsidian (`> [!todo]`, `> [!note]`…) e i commenti `%% … %%` restano visibili nell'editor ma sono esclusi dal Word e dal PDF. I tipi elencati in «Callout da stampare» (predefiniti `quote, cite`) escono come citazione senza il marcatore.
- I link a file del vault diventano testo semplice, così il documento consegnato non contiene percorsi `file:///` del PC. Scegli «collegamento» per mantenerli. I link web restano attivi.
- «Togli i numeri scritti a mano nei titoli» elimina `1.`, `2.3` ecc. quando la numerazione la fa il template.
- «Testi vietati in esportazione» (separati da `;`, per esempio `⟦DA COMPLETARE; da verificare`) compaiono tra le segnalazioni dell'anteprima e bloccano l'esportazione.

**Markdown → Livello dei titoli del segnaposto**, con un segnaposto selezionato, sceglie lo stile Word del `#` (con livello 3, `#` diventa Titolo 3 e `##` Titolo 4) e può omettere il primo titolo del file, utile quando il titolo è già scritto nel template.

## Protezione e scambio con ChatGPT

Usa **Markdown → Protezione normativa** per bloccare il file intero o registrare le sezioni protette. Delimita esplicitamente queste sezioni nel Markdown:

```markdown
<!-- cam:protetto -->
Testo della sezione da proteggere.
<!-- /cam:protetto -->
```

I salvataggi e le importazioni verificano le sezioni delimitate. Registrare la protezione aggiunge un controllo di integrità anche contro variazioni esterne. Il salvataggio crea una copia `.md.bak`. Se il file cambia mentre hai modifiche locali, **Risolvi modifica esterna** mostra il confronto e consente di caricare la copia su disco mantenendo il testo locale in `.conflitto.bak`.

**Copia Markdown per ChatGPT** include il titolo del criterio e il suo testo. Il menu **Markdown** consente anche di esportare un singolo criterio o creare un archivio ZIP con più criteri, indice, metadati e riferimenti locali risolti. Per il pacchetto multiplo, seleziona i criteri con Ctrl o Maiusc. **Importa Markdown aggiornato** mostra il confronto prima di applicare il testo e conserva la revisione precedente. Il trasferimento avviene tramite appunti e file locali.

## Architettura e stato

| Modulo | Responsabilità |
| --- | --- |
| `project.py` | Manifest JSON, copia del template, rilevamento OOXML, duplicazione, salvataggio, backup e controlli d'integrità |
| `markdown.py` | Parsing, HTML e risoluzione di note e immagini Obsidian |
| `word.py` | Stili, composizione DOCX, controlli preliminari e rendering Word in un processo dedicato |
| `window.py` | Editor Qt, navigazione, conflitti, attività in background e visualizzatore PDF |

**Operativo nell'MVP** — Creazione e riapertura progetti, associazioni anche in celle Word e con run divisi, editor sorgente e anteprima Markdown, salvataggio manuale o automatico, backup, ricerca e stati, Word/PDF, tabelle Word editabili, immagini incorporate, note a piè di pagina, scambio di file e appunti.

**Parziale** — L'editing visuale copre singole righe semplici e tabelle regolari. Usa **Sorgente** per i blocchi complessi. Gli incorporamenti di note richiedono un paragrafo dedicato. L'editor segnala le ambiguità e mostra i percorsi da specificare nel Markdown. I link Obsidian esportati possono puntare ai file locali, quindi la portabilità di quei link dipende dal vault. Le immagini dipendono dai formati incorporabili da Word tramite il compositore. Le intestazioni e i piè di pagina si personalizzano con testo, logo e campi nelle varianti di sezione. Font e geometria delle tabelle sono configurabili, mentre bordi e riempimenti provengono dallo stile tabella del template. Il controllo dei conflitti riguarda il Markdown aperto.

**Da sviluppare** — Editor visuale a pagina intera, scelta interattiva di riferimenti ambigui, navigazione dal criterio alla pagina PDF, metadati CAM strutturati e campi dedicati alla distinzione tra verifica ed evidenze, controlli grafici separati per bordi e colori delle tabelle, installatore con firma digitale e collaudo con template reali.

## Test e compilazione

```powershell
.\.venv\Scripts\python.exe -m pip install pytest pyinstaller
$env:CAM_TEST_WORD = '1'
.\.venv\Scripts\python.exe -m pytest -q
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

Il test PDF è attivo con `CAM_TEST_WORD=1`. I test verificano i segnaposto, le associazioni, il rendering Markdown, l'integrità dei file, la duplicazione e il contenuto OOXML. La compilazione produce una cartella distribuibile con PyInstaller.

## Licenza

Copyright © 2026 archidp · [GNU GPL v3](LICENSE) · [Componenti di terzi](THIRD_PARTY.md)
