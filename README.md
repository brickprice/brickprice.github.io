# BrickLink Minifigures → Excel

Programma locale che scarica dall'**API ufficiale di BrickLink** i prezzi delle
minifigure collezionabili LEGO e li scrive in un file Excel, **un foglio per serie**
(serie numerate 1–29 + serie a tema).

Per ogni minifigure, le colonne sono:

| Colonna | Significato |
|---|---|
| **Item No** | codice identificativo BrickLink (es. `col001`) |
| **Nome personaggio** | nome della minifigure |
| **Prezzo medio NUOVO (in vendita)** | media degli annunci attualmente in vendita, Nuovo |
| **Prezzo medio USATO (in vendita)** | media degli annunci attualmente in vendita, Usato |
| **Ultimi 6 mesi - media NUOVO (venduto)** | media del venduto negli ultimi 6 mesi, Nuovo |
| **Ultimi 6 mesi - media USATO (venduto)** | media del venduto negli ultimi 6 mesi, Usato |


I prezzi sono quelli della **Price Guide** di BrickLink (valore *Avg Price*), filtrati per
**regione dei venditori** e nella **valuta** che scegli (EUR, USD, …), come sul sito.
Si impostano in `config.json`. I dati provengono **solo ed esclusivamente** da BrickLink.

> Perché l'API e non lo scraping delle pagine? Lo scraping del sito è contro i termini
> di servizio di BrickLink, è fragile e viene bloccato. L'API ufficiale è gratuita e legittima.

---

## Requisiti

- **Python 3.8+** installato (su Windows, durante l'installazione spunta *"Add Python to PATH"*).
- Un **account BrickLink venditore** (serve per ottenere le credenziali API).

Le librerie necessarie vengono installate **da sole** al primo avvio di `run.bat`.

---

## Passo 1 — Ottenere le 4 credenziali API (una tantum, gratis)

1. Accedi a BrickLink (con l'account LEGO) e diventa venditore da:
   <https://www.bricklink.com/v2/register/seller_upgrade.page>
   - Il negozio può restare **chiuso**: serve solo per abilitare le API.
   - Se la pagina resta **bianca**: prova in finestra in incognito, disattiva adblock /
     antitracciamento per bricklink.com e lego.com, consenti i cookie di terze parti.
2. Fatto l'upgrade, apri <https://www.bricklink.com/v3/api/register_consumer.page> e
   registra un **Consumer**: otterrai **Consumer Key** e **Consumer Secret**.
3. Nella stessa pagina, crea un **Access Token**: ti verrà chiesto un **indirizzo IP**.
   - Metti il tuo IP pubblico (cercalo su Google con *"what is my ip"*), **oppure**
     metti `0.0.0.0` sia come **IP Address** sia come **IP Mask** per consentire le
     chiamate da qualsiasi IP (più comodo se il tuo IP cambia spesso). Attenzione: la
     maschera di default `255.255.255.255` con IP `0.0.0.0` non funziona
     (errore `TOKEN_IP_MISMATCHED`).
   - Otterrai **Token Value** e **Token Secret**.

> Se in futuro le chiamate danno errore di autenticazione (`code 401`), quasi sempre è
> perché il tuo IP è cambiato: torna in quella pagina e aggiorna l'IP del token (o usa IP e maschera `0.0.0.0`).

---

## Passo 2 — Inserire le credenziali in `config.json`

Apri **`config.json`** con un editor di testo (per esempio Blocco note). All'inizio trovi
il blocco `credentials` con 4 segnaposto:

```json
"credentials": {
  "consumer_key": "${BRICKLINK_CONSUMER_KEY}",
  "consumer_secret": "${BRICKLINK_CONSUMER_SECRET}",
  "token_value": "${BRICKLINK_TOKEN_VALUE}",
  "token_secret": "${BRICKLINK_TOKEN_SECRET}"
},
```

Sostituisci ogni segnaposto `${...}` con la tua chiave, lasciando le virgolette:

```json
"credentials": {
  "consumer_key": "la-tua-consumer-key",
  "consumer_secret": "il-tuo-consumer-secret",
  "token_value": "il-tuo-token-value",
  "token_secret": "il-tuo-token-secret"
},
```

> Non condividere `config.json` dopo averci messo le chiavi: sono personali.

---

## Passo 3 — Aggiornare l'Excel

```
run.bat
```

Il file **`bricklink_minifigures.xlsx`** viene creato/aggiornato nella stessa cartella.
Rilancialo quando vuoi i prezzi aggiornati. Chiudi l'Excel prima di rilanciare.

Se vuoi controllare prima che i numeri di set siano giusti: `run.bat --verify` stampa il
nome ufficiale di ogni set e quante minifigure contiene, senza scaricare prezzi.

---

## Comandi utili

| Comando | Cosa fa |
|---|---|
| `run.bat` | aggiorna tutti i fogli |
| `run.bat --only "01,Disney 1"` | aggiorna solo i fogli indicati (per nome foglio) |
| `run.bat --only numerate` / `--only tematiche` | solo le serie 01-29 / solo le serie a tema |
| `run.bat --verify` | controlla i numeri di set (nome + n. minifigure), non scarica prezzi |
| `run.bat --list` | elenca le serie configurate |
| `run.bat --discover` | cerca su BrickLink le serie CMF che mancano nella config (~110 chiamate) |
| `run.bat --solo-foto` | aggiunge le foto ai fogli esistenti, senza chiamate API |
| `run.bat --output "C:\percorso\mio.xlsx"` | salva in un percorso diverso |
| `run.bat --format json` | invece dell'Excel scrive i dati per il sito in `data/web/` |
| `run.bat --format all` | Excel e dati per il sito, con una sola raccolta dati |

(Su macOS/Linux usa `./run.sh` al posto di `run.bat`.)

`--format` si combina con gli altri comandi, per esempio `run.bat --format json --only "01"`.

---

## Filtro prezzi (blocco `settings` di `config.json`)

| chiave | default | significato |
|---|---|---|
| `region` | `"europe"` | regione dei venditori: `europe`, `eu`, `north_america`, `south_america`, `asia`, `africa`, `middle_east`, `oceania`; `""` = tutto il mondo |
| `country_code` | `""` | un solo paese dei venditori (es. `"IT"`); se valorizzato sostituisce `region` |
| `currency_code` | `"EUR"` | valuta dei prezzi, per esempio `"EUR"` o `"USD"` (BrickLink converte) |
| `vat` | `"N"` | `"Y"` = prezzi con IVA, `"N"` = senza |
| `images` | `true` | colonna Foto in ogni foglio (`false` per disattivarla) |
| `daily_call_budget` | `4800` | il programma si ferma prima di superare queste chiamate |

Esempio per il mercato americano in dollari: `"region": "north_america"`, `"currency_code": "USD"`.

---

## Aggiungere / correggere una serie

Ogni serie è una riga nell'elenco `series` di `config.json`:

```json
{ "sheet": "27", "label": "Series 27 (2025)", "set": "71047-1" }
```

- `sheet` = nome del foglio Excel (max 31 caratteri, deve essere unico).
- `set` = numero del set CMF su BrickLink, con il suffisso `-1` (es. `71045-1`).
  Metti `null` per saltare la serie.
- In alternativa a `set`: `"prefix": "col27"` prova col27-1, col27-2, … finché esistono.
- `label` = descrizione mostrata nel titolo del foglio.
- `"verify": true` (facoltativo) = promemoria per ricontrollare quel set con `--verify`.

---

## Note e limiti

- **Limite API**: BrickLink consente ~5000 chiamate al giorno. Il programma ne usa
  **4 per minifigure** (nuovo/usato × in vendita/venduto) più 1 per serie: tutte le serie
  stanno in un'unica esecuzione. Se il limite venisse raggiunto, il programma si ferma e
  stampa il comando `--only` per completare le serie mancanti il giorno dopo.
- **Salvataggio dopo ogni serie**: se l'esecuzione si interrompe non perdi i fogli già fatti.
- **Cella vuota** = nessun annuncio/vendita con il filtro scelto (non significa prezzo zero).
- **Foto**: scaricate da img.bricklink.com (non consumano chiamate API) e salvate nella
  cartella `immagini`, così non si riscaricano.

---

---

## -- format json

Con `--format json` (o `all`) il programma scrive in `data/web/`:

| File | Contenuto |
|---|---|
| `metadata.json` | versione dello schema e del dataset, data, filtro prezzi, conteggi, serie mancanti |
| `series.json` | le serie, ognuna con la data del suo ultimo aggiornamento |
| `minifigures.json` | le minifigure, con le 4 statistiche della Price Guide |

Per ogni minifigure, `prices` ha 4 voci (`stock_new`, `stock_used`, `sold_new`, `sold_used`,
le stesse 4 colonne dell'Excel). Ognuna è `null` se non ci sono annunci/vendite, altrimenti:
`avg` (il valore dell'Excel), `min`, `max`, `qty_avg`, `unit_quantity`, `total_quantity`.
Arrivano tutti nella stessa risposta dell'API: **nessuna chiamata in più** rispetto all'Excel.

- Le serie non aggiornate (`--only`, errori, limite giornaliero) **mantengono i dati precedenti**.
- I file nuovi vengono scritti in una cartella temporanea e **validati**; solo dopo
  sostituiscono i vecchi. Se qualcosa va storto `data/web/` resta com'era.

---

## File del progetto

```
bricklink-minifigs/
├─ bricklink_minifigs.py   # il programma
├─ config.json             # credenziali + elenco serie + filtri prezzi  <-- da compilare
├─ requirements.txt        # librerie Python
├─ run.bat                 # aggiorna l'Excel (Windows)
├─ run.sh                  # idem per macOS/Linux
└─ README.md               # questo file
```

---

## Licenza

- **Programma Excel/JSON** (script Python, `config.json`, `run.bat`, `run.sh`): licenza MIT, puoi usarlo e modificarlo liberamente. Vedi [LICENSE](LICENSE).
- **Sito** (cartella `site/`, nome e logo BrickPrice): tutti i diritti riservati. Puoi guardare il codice e avviarlo in locale, ma non pubblicarlo. Vedi [site/LICENSE.txt](site/LICENSE.txt).
- **Dati e foto di BrickLink**: appartengono ai rispettivi proprietari e non sono coperti da queste licenze.
