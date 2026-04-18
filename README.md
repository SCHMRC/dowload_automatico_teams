# 📥 Teams Verifica Downloader

Strumento per scaricare automaticamente gli elaborati degli studenti da **Microsoft Teams Assignments / SharePoint** in una cartella locale, con un'interfaccia grafica semplice e riutilizzabile per ogni verifica.

---

## Caratteristiche

- Interfaccia grafica (GUI) — nessun terminale necessario
- Usa il profilo Chrome esistente (già loggato a Office 365)
- Naviga automaticamente nelle cartelle degli studenti, anche con sottocartelle annidate
- Rinomina i file aggiungendo il nome dello studente come prefisso
- Salta automaticamente gli studenti che non hanno consegnato
- Apre la cartella di destinazione al termine del download
- Salva le impostazioni tra un utilizzo e l'altro

---

## Requisiti

- **Windows** con [Python 3.9+](https://www.python.org/downloads/) installato
  - Durante l'installazione spuntare **"Add Python to PATH"**
- **Google Chrome** installato
- Accesso a Microsoft Teams / SharePoint con il proprio account scolastico

---

## Installazione (prima volta)

1. Metti tutti i file in una stessa cartella sul tuo computer
2. Doppio clic su **`1_SETUP_prima_volta.bat`**
3. Attendi il completamento (scarica ~170 MB di browser Chromium)

Da questo momento in poi non è più necessario ripetere il setup.

---

## Utilizzo

### 1. Avvia il programma

Doppio clic su **`2_AVVIA.bat`**

### 2. Compila i campi

| Campo | Descrizione |
|---|---|
| **URL cartella** | URL della cartella `Submitted files` copiato da SharePoint (vedi sotto) |
| **Nome cartella verifica** | Nome esatto della sottocartella dentro ogni studente (es. `Verifica 15_04_2026`) |
| **Cartella di destinazione** | Cartella locale dove salvare i file scaricati |

### 3. Clicca **⬇ SCARICA VERIFICHE**

Se richiesto, completa il login nella finestra Chrome e poi clicca OK nella finestra di dialogo.

---

## Come ottenere l'URL della cartella

**Da Teams:**
1. Apri il compito in Teams
2. Vai alla scheda **Lavoro studenti**
3. Clicca i tre puntini `···` → **Apri in SharePoint**
4. In SharePoint, entra nella cartella `Submitted files`
5. Copia l'URL dalla barra del browser

**Da SharePoint direttamente:**
Naviga fino alla cartella `Submitted files` del compito e copia l'URL.

L'URL avrà una forma simile a:
```
https://tuoscuola.sharepoint.com/sites/NomeClasse/Student Work/Forms/AllItems.aspx?id=%2Fsites%2F...%2FSubmitted%20files&viewid=...
```

---

## Struttura cartelle SharePoint attesa

```
Student Work/
└── Submitted files/
    ├── Mario Rossi/
    │   └── Verifica 15_04_2026/
    │       └── elaborato.docx          ← scaricato come "Mario Rossi - elaborato.docx"
    ├── Giulia Bianchi/
    │   └── Verifica 15_04_2026/
    │       └── compito.pdf             ← scaricato come "Giulia Bianchi - compito.pdf"
    └── ...
```

Lo script entra ricorsivamente nelle sottocartelle (fino a 6 livelli) per trovare i file, indipendentemente dalla struttura esatta.

---

## File del progetto

| File | Descrizione |
|---|---|
| `teams_downloader.py` | Programma principale (GUI Python) |
| `1_SETUP_prima_volta.bat` | Setup iniziale — da eseguire una sola volta |
| `2_AVVIA.bat` | Avvia il programma |
| `README.md` | Questo file |

---

## Risoluzione problemi

**Chrome si chiude subito / errore profilo**
Chiudi tutte le finestre di Chrome aperte prima di avviare il download.

**"Spiacenti! Si è verificato un problema"**
La cartella della verifica non esiste per quello studente — probabilmente non ha consegnato. Lo script lo salta automaticamente e continua con gli altri.

**Nessun nome studente trovato**
Assicurati che l'URL punti esattamente alla cartella `Submitted files` e non a una cartella superiore o inferiore.

**0 file scaricati**
Verifica che il campo "Nome cartella verifica" corrisponda esattamente al nome della cartella che vedi in SharePoint (maiuscole, spazi e caratteri speciali compresi).

**Python non trovato**
Reinstalla Python da [python.org](https://www.python.org/downloads/) ricordando di spuntare **"Add Python to PATH"** durante l'installazione.

---

## Riutilizzo per verifiche future

Per ogni nuova verifica è sufficiente:
1. Aprire **`2_AVVIA.bat`**
2. Aggiornare l'URL e il nome della cartella verifica
3. Scegliere la nuova cartella di destinazione
4. Cliccare **⬇ SCARICA VERIFICHE**

Le impostazioni vengono salvate automaticamente e ricaricate all'avvio successivo.
