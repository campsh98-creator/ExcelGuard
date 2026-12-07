# Privacy e pianificazione AI

ExcelGuard modifica e verifica i workbook localmente. Prima e dopo ogni esecuzione controlla gli SHA-256 dei file originali. Il provider selezionato riguarda la pianificazione del Copilot.

| Provider | Dati consultati |
|---|---|
| Deterministico · Python | ExcelGuard interpreta ed esegue le istruzioni nel processo locale. |
| Offline · Ollama | Il modello locale `gpt-oss:20b` riceve istruzioni e struttura del workbook tramite HTTP su loopback, senza proxy o reindirizzamenti. I modelli locali di compatibilità restano selezionabili. |
| Online · Groq | `openai/gpt-oss-120b` riceve il JSON pseudonimizzato mostrato in anteprima. Ogni richiesta, revisione e correzione richiede un'approvazione autonoma. |

## Cosa può vedere Groq

- **Solo schema** è l'impostazione predefinita. Il payload contiene istruzioni filtrate, tipi di colonna e segnaposto per fogli, colonne, categorie citate e altri termini specifici. Le date, i limiti numerici e i moltiplicatori espressamente richiesti restano leggibili quando servono a definire la regola.
- **Dati sintetici** aggiunge fino a tre righe fittizie per foglio incluso nel campione per mostrare tipi e ripetizioni. I valori sono costruiti localmente.
- **Campione pseudonimizzato** richiede un foglio identificato, l'autorizzazione del campione e la conferma del payload. Include fino a tre righe e sei colonne. Le celle testuali usano alias, quelle numeriche e di data usano valori sostitutivi, le formule vengono omesse. Le ripetizioni e la struttura possono rendere il campione riconoscibile. La pseudonimizzazione non garantisce anonimato.

ExcelGuard elabora il documento allegato in locale e invia solo il testo rielaborato. Il file Excel, il documento originale, le formule delle celle, i percorsi, le credenziali e la mappa degli alias restano locali. Il filtro blocca schemi riconoscibili di credenziali, indirizzi, contatti e identificativi. Controlla il JSON esatto prima di inviarlo e usa un provider locale se il contenuto o le relazioni sono riservati. Per i dati aziendali serve l'autorizzazione alla condivisione con Groq.

## Chiave Free e verifica

**Configura chiave Groq** salva la chiave in Gestione credenziali di Windows. In alternativa l'app legge `GROQ_API_KEY` dall'ambiente. Usa una chiave di un'organizzazione sul piano Free e confermalo in anteprima. Groq non espone un indicatore affidabile del piano tramite questo endpoint. In caso di limite raggiunto l'app mostra `HTTP 429`. [Limiti Groq](https://console.groq.com/docs/rate-limits) · [Piani Groq](https://console.groq.com/docs/billing-faqs)

Il compilatore ammette operazioni e parametri definiti. Una seconda chiamata verifica la copertura semantica. Il validatore locale controlla file, tabelle, formule e risultati riletti. I report strutturati lavorano su un foglio sorgente selezionato da un workbook. Per unire più workbook, usa il planner Python o la compatibilità Ollama v0.3. Per ricalcolare e convalidare formule Excel in vivo è richiesto Excel COM.

ExcelGuard usa lo schema stretto di Groq con GPT-OSS 120B. Se Groq rifiuta lo schema o produce una risposta strutturata non valida, ExcelGuard può presentare una sola nuova anteprima in modalità oggetto JSON. Anche il risultato di questo tentativo deve superare la validazione locale dello schema e del piano. Le richieste restano soggette alla conferma individuale. [Groq Structured Outputs](https://console.groq.com/docs/structured-outputs)

Per ogni pianificazione online, ExcelGuard salva gli esiti delle chiamate sotto `ExcelGuard_Workflows/.diagnostics`. Il registro include fase, modalità, esito e i campi sanificati degli errori HTTP. La scheda **Validazione e Log** offre **Copia diagnostica Groq sanificata** per condividere quel registro. La copia manuale della diagnostica completa continua a includere le informazioni locali del piano.

La cache in `ExcelGuard_Workflows/.verified` riusa un piano verificato per gli stessi dati e istruzioni. Cache, workflow e diagnostiche locali possono includere le regole originali, nomi e percorsi. Conserva questi file in una cartella privata. Per disattivare anche le funzioni cloud del servizio Ollama, configura `OLLAMA_NO_CLOUD=1`. [FAQ Ollama](https://docs.ollama.com/faq#how-do-i-disable-ollamas-cloud-features)

---

## Assistente AI Excel v0.6

A partire da **v0.6**, la scheda principale **Assistente AI Excel** utilizza un LLM general-purpose per comprendere istruzioni libere (uno o più workbook, fogli multipli, formule Excel, grafici, documenti allegati), generare codice Python (`openpyxl` + `excelguard.copilot.script_helpers`), eseguirlo localmente in una sandbox isolata (`sandbox.py`), leggere eventuali errori reali e verificarne semanticamente il risultato prima della pubblicazione.

### Provider supportati in v0.6

- **Online · Groq (Free)**: predefinito `openai/gpt-oss-120b` (selezionabili anche `openai/gpt-oss-20b`, `qwen/qwen3.8-27b`). Richiede consenso esplicito per ogni esecuzione e usa sempre la schermatura `AssistantPrivacyShield`.
- **Offline · Ollama**: predefinito `gpt-oss:20b` su `http://127.0.0.1:11434` (rileva dinamicamente i modelli installati via `/api/tags`). Zero dati verso l'esterno.
- **Endpoint OpenAI-compat**: compatibile con preset gratuiti o locali (OpenRouter Free, Google Gemini OpenAI-compat, Cerebras, LM Studio su loopback). Richiede HTTPS per host esterni.

### Garanzie di privacy e isolamento in v0.6

1. **Pseudonimizzazione bidirezionale (`AssistantPrivacyShield`)**: prima di qualsiasi chiamata verso provider esterni, nomi di file (`input_1.xlsx`), fogli (`EG_S1`), intestazioni (`EG_C1`) e valori citati (`EG_V1`) vengono sostituiti con segnaposto locali. Il blocco PII (`_PRIVATE`) ferma preventivamente percorsi locali, email, chiavi API, URL e identificativi.
2. **Ripristino sicuro via AST/Tokenize**: il codice Python ricevuto dal modello viene de-aliasato sui soli token stringa e commenti mediante `tokenize` + `ast.literal_eval`, così nomi con apostrofi o accenti non corrompono la sintassi e nessun alias sconosciuto può essere eseguito.
3. **Digest di verifica mascherato**: durante la verifica semantica indipendente verso provider esterni, le celle testuali non riconosciute del workbook generato vengono sostituite con `<TEXT_CELL>`, esponendo al verificatore solo struttura, conteggi, date, numeri, formule e alias noti.
4. **Sandbox subprocess isolata (`python -I`)**: gli script generati girano in una directory temporanea con copie read-only degli input, ambiente privo di segreti (`GROQ_API_KEY` rimossa), allowlist AST degli import/chiamate, `openpyxl` vincolato al solo `OUTPUT_PATH` e timeout OS reale.
5. **Cache verificata v0.6 (`ExcelGuard_Workflows/.verified_v06`)**: gli script verificati vengono salvati con firma SHA-256 (`code_sha256`) e chiave `exact_cache_key` per il riutilizzo locale a 0 token.
