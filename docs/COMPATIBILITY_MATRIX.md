# Matrice di Compatibilità — ExcelGuard v0.1

ExcelGuard privilegia la **sicurezza e preservazione dei dati**: quando una funzionalità non è supportata in modo affidabile nel percorso attivo, l'operazione fallisce in sicurezza verso `REVISIONE_MANUALE` senza mai alterare il file originale.

## 1. Formati File

| Estensione | Analisi | Correzione | Note |
|---|---|---|---|
| `.xlsx` | Piena | Piena (COM o OpenPyXL per file semplici) | Formato primario supportato |
| `.xlsm` | Piena | Piena tramite Microsoft Excel COM (`keep_vba`) | Macro preservate; se COM assente passa a `REVISIONE_MANUALE` |
| `.xls` (BIFF/OLE2) | Segnalato come `ERRORE` | Non supportato | Richiede conversione preventiva in `.xlsx` |
| `.xlsb` | Segnalato come `ERRORE` | Non supportato | Richiede conversione preventiva in `.xlsx` |
| `.xlsx` crittografato (OLE2) | Rilevato (`ENCRYPTED_FILE`) | Non supportato | Rifiutato in sicurezza senza tentativi di bypass |
| ZIP/XML corrotto | Rilevato (`CORRUPTED_FILE`) | Non supportato | Nessun file corrotto viene marcato `VALIDATO` |

## 2. Motore di Correzione e Preservazione Funzionalità

| Funzionalità Workbook | Windows + Excel COM (Raccomandato) | Fallback OpenPyXL (`--no-com` / Linux) |
|---|---|---|
| Formule standard e riparazione colonne | Applicata + ricalcolo completo + verifica cache | Applicata solo su `.xlsx` semplici; marcato `DA_VERIFICARE` senza cache Excel |
| Valori testuali (trim spazi, case) | Applicata + validazione | Applicata solo su `.xlsx` semplici |
| Tabelle Pivot (filtri pagina, espansione sorgente, refresh) | Applicata nativamente e verificata su `pivotTable*.xml` | Bloccato in sicurezza (`REVISIONE_MANUALE`) |
| Grafici (`xl/charts/`) e Disegni (`xl/drawings/`) | Preservati intatti | Bloccato in sicurezza (`REVISIONE_MANUALE`) |
| Macro VBA (`xl/vbaProject.bin`) | Preservate intatte | Bloccato in sicurezza (`REVISIONE_MANUALE`) |
| Workbook già conforme | Copia identica byte-per-byte (`GIA_CORRETTO`) | Copia identica byte-per-byte (`GIA_CORRETTO`) |

## 3. Stati Finali di Validazione

- `GIA_CORRETTO`: nessuna anomalia rilevata; copia di output identica byte-per-byte (`SHA-256` uguale all'originale).
- `VALIDATO`: tutte le correzioni applicate, ricalcolate e confermate dal validatore indipendente su componenti modificati e non modificati.
- `REVISIONE_MANUALE`: permangono anomalie non auto-correggibili (es. incoerenze logiche, `#REF!` non deducibili, violazioni di soglia, collegamenti esterni) oppure workbook complessi senza Excel COM.
- `DA_VERIFICARE`: il validatore indipendente ha rilevato una discrepanza post-correzione o manca il ricalcolo Excel dei valori cache.
- `ERRORE`: file illeggibile/corrotto/non supportato oppure errore durante l'esecuzione con rollback eseguito.
