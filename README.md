# ⚽ FantaQuant

**Motore quantitativo mobile-first (PWA) per l'asta e la gestione del Fantacalcio Classic (Serie A 2026/27).**

🔗 **App online:** [https://bonna03.github.io/fantaquant/](https://bonna03.github.io/fantaquant/)

FantaQuant tratta la rosa del Fantacalcio come un portafoglio da ottimizzare sotto vincolo di bilancio: unisce un modello di pricing basato su **VORP** (Value Over Replacement Player), tracciamento live dell'inflazione d'asta, gestione multi-rosa con campo interattivo e una pipeline Python completamente gratuita e automatizzata tramite GitHub Actions.

---

## Funzionalità principali

* **Listone completo & Pricing configurabile**
  * Intero listone Serie A 2026/27 con ricerca istantanea e filtri per ruolo, squadra, fascia (`Top`, `Semitop`, `Titolare`, `Scommessa`, `Riserva`) e preferiti.
  * Ricalcolo in tempo reale di **Prezzo Equo**, **Prezzo Dinamico** e **VORP** in base alle regole della tua lega: numero partecipanti (`6 / 8 / 10 / 12`), budget (`300 / 500 / 1000`), **Modificatore Difesa**, **Imbattibilità Portiere**, **Bonus MVP** e **Bonus Capitano**.
* **Asta Live con modalità "Crediti Segreti"**
  * Modalità **Crediti Segreti** (predefinita): registri gli acquisti come *"Preso da ME"* o *"Preso da ALTRI"* per calcolare l'inflazione reale globale e per reparto senza dover tracciare o sbirciare i budget degli avversari.
  * Modalità **Lega Completa** opzionale, ricalcolo dinamico dei prezzi degli svincolati e tasto **Reset Asta** per riutilizzare lo strumento su più leghe.
* **Scheda Giocatore a 3 livelli**
  * **KPI in evidenza:** presenze (`PG`), gol/gol subiti, assist/parate, **BM/PG** e **FMV\*** stimata.
  * **`📊 Stagioni`:** andamento grafico e tabella storica multi-stagione (inclusi campionati esteri per i nuovi arrivi).
  * **`🎯 Tiri & Impatto`:** tiri totali, tiri in porta, precisione %, conversione %, `G+A / 90'`, statistiche portieri (`% Parate`, `GS/90'`) e calendario delle prossime 5 giornate con indice di difficoltà (`1–5`).
  * **`🟨 Disciplinare & Info`:** minutaggio, titolarità, ammonizioni/espulsioni, malus netto e breakdown dell'impatto delle regole sul prezzo stimato.
* **Formazioni & Calendario**
  * Calendario Serie A integrato, probabili formazioni, ballottaggi percentuali, indisponibili e gerarchia tiratori (rigori, punizioni, corner).
* **La Mia Rosa (Multi-Rosa) & Analisi Scambi**
  * Gestione di più rose indipendenti con parametri di lega sincronizzati.
  * Campo da calcio interattivo con moduli Classic, **Auto-Schiera Miglior XI** e **Indice di Schierabilità** per giornata.
  * Simulatore **Analisi Scambi** (1–4 giocatori, anche multi-reparto) con valutazione su **Δ Miglior XI** e **Δ VORP netto**.
* **PWA, Offline & Tema Chiaro/Scuro**
  * Single-file web app senza dipendenze esterne sul frontend, installabile su schermata Home (iOS/Android), con salvataggio locale in `localStorage` e toggle **Tema Chiaro / Scuro**.

---

## Nota metodologica sulle metriche

Per mantenere il progetto **100% gratuito e automatizzato** senza dipendere da voti redazionali proprietari o dataset a pagamento, FantaQuant utilizza esclusivamente statistiche oggettive di campo:

* **BM totale e BM/PG:** somma e media per presenza dei bonus/malus matematici del Fantacalcio (`+3` Gol, `+1` Assist, `-0,5` Ammonizione, `-1` Espulsione, `-1` Gol subito per i portieri).
* **FMV\* (Fantamedia stimata):** calcolata come `6.0 + BM/PG`, chiaramente distinta con asterisco rispetto alla fantamedia redazionale.
* **Prezzo Dinamico Live:** aggiorna il prezzo equo VORP degli svincolati incorporando l'inflazione osservata durante l'asta (con stabilizzazione sui reparti con pochi acquisti iniziali).

---

## Architettura e Automazione

Il repository è interamente statico lato frontend e si aggiorna da solo tramite **GitHub Actions**:

```text
fantaquant/
├── index.html                        # Web app SPA / PWA self-contained (HTML/CSS/JS)
├── requirements.txt                  # Dipendenze Python per GitHub Actions
├── data/
│   ├── listone.json                  # Anagrafica listone generata da build_listone.py
│   └── stats_calendar.json           # Calendario, classifica e stats generati in automatico
├── scripts/
│   ├── build_listone.py              # Converte Excel/CSV quotazioni -> data/listone.json
│   └── fetch_stats_calendar.py       # Scarica calendario, classifica, stats live e storico
└── .github/
    └── workflows/
        └── update_data.yml           # Pipeline schedulata (9 run/settimana + trigger manuale)
```

### Fonti dati gratuite integrate
1. **`football-data.org` (API v4 Free Tier):** calendario 38 giornate Serie A, risultati, classifica, difficoltà match e top scorers.
2. **ESPN Soccer Public JSON API:** presenze, minuti, gol, assist, cartellini, tiri, parate e storico multi-stagione (con cache automatica a 30 giorni).

Il workflow `.github/workflows/update_data.yml` gira **9 volte a settimana** (ogni mattina e domenica/lunedì sera dopo i posticipi) ed esegue commit solo quando rileva variazioni reali nei dati.

---

## Esecuzione in locale

### 1. Aggiornare il listone (inizio stagione / mercato di riparazione)
Richiede Python 3.10+ e `openpyxl` per leggere file `.xlsx`:

```bash
pip install openpyxl
python scripts/build_listone.py Quotazioni_Fantacalcio_Stagione_2026_27.xlsx -o data/listone.json
```

### 2. Aggiornare calendario e statistiche
Imposta la tua API key gratuita di `football-data.org` come variabile d'ambiente (`FOOTBALL_DATA_API_KEY`) oppure nei **Repository Secrets** di GitHub per l'esecuzione automatica:

```bash
pip install -r requirements.txt
python scripts/fetch_stats_calendar.py
```

---

## Disclaimer

Progetto open-source sviluppato a scopo personale, analitico e didattico. FantaQuant non è affiliato né sponsorizzato da Fantacalcio.it, Lega Serie A o dalle fonti dati integrate.
