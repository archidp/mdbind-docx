---
name: mdbind-authoring
description: Crea, adatta o verifica relazioni Markdown e modelli Word DOCX per MDBind. Usa questa skill per scegliere i segnaposto, suddividere una relazione in file, associare immagini e schemi o mantenere compatibile un modello esistente.
---

# Preparare relazioni e modelli per MDBind

## Prima di scrivere

- Individua l'output richiesto, il modello DOCX disponibile e l'ordine delle sezioni. Se esiste già un progetto, leggi i file collegati e la struttura prima di proporre modifiche.
- Usa i dati forniti. Segnala a parte i dati e i riferimenti da verificare. Negli esempi usa dati fittizi.
- Fornisci i file richiesti e una mappa delle associazioni tra sezioni del DOCX e file Markdown. Mantieni i nomi e i percorsi esistenti quando il progetto li usa già.

## Sorgenti Markdown

- Usa un file UTF-8 per ciascuna sezione da associare a un segnaposto Markdown. Se una sezione è già intitolata nel DOCX, inizia dal testo o da un sottotitolo. Se serve mantenere il primo titolo nel Markdown, usa in MDBind l'opzione per ometterlo in esportazione.
- Separa i paragrafi con righe vuote. Usa titoli ATX (`#`, `##`), elenchi e tabelle con una riga di intestazione e una riga di separazione. Il livello Word del primo titolo Markdown si imposta per ciascun segnaposto.
- Usa percorsi relativi per immagini e allegati. Per esempio, da `02-metodo.md` puoi inserire `![Schema del processo](allegati/schema.png)`. Con Obsidian, in caso di nomi duplicati specifica il percorso nel vault. Metti gli inserimenti di note come `![[note/Metodo]]` in un paragrafo dedicato.
- I commenti Obsidian `%% … %%` e i callout di lavoro sono normalmente esclusi dall'esportazione. Verifica le impostazioni del progetto per i callout da stampare. Quando modifichi una sorgente esistente, mantieni invariato il contenuto protetto da `<!-- cam:protetto -->` e `<!-- /cam:protetto -->`.
- Evita di cambiare manualmente le associazioni e gli identificativi nel manifest `.mdbind` o `.cam.json`. Usa le funzioni del programma per associare o ricollegare i file.

## Modello Word DOCX

- Usa stili Word coerenti per titoli, paragrafi e tabelle. Mantieni nel modello il testo fisso, le intestazioni e i piè di pagina.
- Inserisci `{{MD}}` da solo in un paragrafo dedicato a ciascun blocco Markdown. Funziona anche in un paragrafo di una cella. Lascia il titolo della sezione in un paragrafo separato.
- Usa `{{CAMPO}}` per un valore breve compilabile nell'app, per esempio `Committente: {{CAMPO}}`. Inserisci un solo marcatore nel paragrafo. Se usi una tabella, metti l'etichetta nella cella a sinistra e il marcatore in quella del valore.
- Inserisci `{{SCHEMA}}` da solo in un paragrafo dedicato per associare direttamente un file `.excalidraw`. Se lo schema appartiene a un blocco Markdown, incorporalo con `![Schema](allegati/processo.excalidraw)` nello stesso file Markdown.
- Lavora su una copia se modifichi un modello in uso. Conserva gli identificativi che MDBind ha già assegnato ai marcatori nella copia di lavoro. Se il modello sostitutivo ha marcatori generici, controlla il riepilogo di **Cambia template** e ricollega le associazioni mancanti.

## Esempio di corrispondenza

| Nel DOCX | Associazione o valore |
| --- | --- |
| Titolo «Premessa», seguito da un paragrafo con `{{MD}}` | `01-premessa.md` |
| Titolo «Metodo», seguito da un paragrafo con `{{MD}}` | `02-metodo.md` |
| Cella «Committente» accanto a una cella con `{{CAMPO}}` | Valore inserito nell'app |
| Titolo «Schema», seguito da un paragrafo con `{{SCHEMA}}` | `allegati/processo.excalidraw` |

## Esportazione da terminale

Se hai i sorgenti configurati e il progetto è già associato, esegui dalla radice del repository
`.\relazioni-cam.cmd export "percorso del progetto.mdbind"` per Word e PDF. Sono supportati anche i file `.cam.json`.
Usa `-f word` o `-f pdf` per un solo formato e `-o "cartella"` per la destinazione.
Il comando legge i file salvati su disco. Controlla `$LASTEXITCODE`, verifica i file indicati in uscita e comunica i percorsi.
Se il comando fallisce, segnala la causa e rispetta i controlli di esportazione.

## Verifica prima della consegna

1. Controlla che il DOCX contenga i marcatori previsti, che ciascun blocco abbia una sorgente e che le risorse relative esistano nella cartella del progetto.
2. Quando hai accesso a MDBind, apri una copia di prova, associa i file, controlla l'anteprima e verifica un'esportazione DOCX e PDF. L'anteprima impaginata e l'esportazione PDF richiedono Word desktop. Per Excalidraw usa Chrome.
3. Dichiara quali verifiche hai realmente eseguito. Se hai potuto verificare solo i file sorgente, indica il passaggio da fare in MDBind.
