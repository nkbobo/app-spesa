# Spesa Casa

Web app per iPhone: fotografi lo scontrino, l'OCR precompila **totale, data e ticket**, scegli chi ha pagato e la spesa viene scritta nella prima riga libera del mese giusto del foglio **"Spese Cibo e altro"** nel file Excel su Dropbox.

- Non serve un server: è un sito statico (GitHub Pages) e il file resta su Dropbox.
- L'OCR (Tesseract.js) gira sul telefono, quindi la foto non viene mandata da nessuna parte.
- Il file viene modificato cella per cella, così stili, celle unite e formule restano identici. Excel ricalcola i totali all'apertura.
- **Anno nuovo:** al primo scontrino del 2027 l'app chiede conferma e crea il file del 2027 (stesso nome, anno nuovo):
  - copia il file del 2026;
  - svuota spese, condominio, bollette, TARI e le voci del Bilancio;
  - aggiorna le date dei mesi e l'anno della TARI.
- Se salvate in due nello stesso momento, l'app se ne accorge (revisione Dropbox), ricarica il file e riprova. Nessuna spesa viene persa.

## Setup (una volta sola)

### 1. Pubblica su GitHub Pages
1. Crea un repository su GitHub, ad esempio `app-spesa`, e carica questi file.
2. Vai in **Settings → Pages**, scegli *Deploy from a branch*, branch `main`, cartella `/ (root)`.
3. L'app sarà su `https://<tuo-utente>.github.io/app-spesa/`.

Nel repo non ci sono segreti: il codice può anche essere pubblico.

### 2. Crea l'app Dropbox
1. Vai su https://www.dropbox.com/developers/apps e scegli **Create app**.
2. Scegli **Scoped access** e poi **Full Dropbox**, così l'app può scrivere nella cartella dove già tieni il file.
3. Nella scheda **Permissions** spunta `files.content.read` e `files.content.write`, poi premi **Submit**.
4. Nella scheda **Settings**, in *OAuth 2 → Redirect URIs*, aggiungi l'URL esatto dell'app: `https://<tuo-utente>.github.io/app-spesa/`.
5. Copia la **App key**. Non serve l'App secret.

### 3. Collega Dropbox (dal computer)
1. Apri l'URL dell'app.
2. Inserisci App key, cartella (es. `/Casa/Spese`, il percorso come lo vedi su dropbox.com) e nome del file.
3. Premi **Collega Dropbox** e autorizza.

### 4. Collega i due iPhone
1. Nelle impostazioni dell'app (⚙︎) premi **Condividi link di accesso** e manda il link a te e a Claudia.
2. Su ogni iPhone apri il link in Safari: il telefono si collega.
3. In Safari premi **Condividi → Aggiungi alla schermata Home**.
4. Se aprendo l'app dalla Home ti chiede di nuovo il collegamento, copia il codice (*Copia solo il codice*) e incollalo nel campo *Hai ricevuto un link o un codice?*. iOS a volte separa i dati della web app da quelli di Safari.

**Attenzione:** il link è una chiave. Chi lo ha può scrivere nel file delle spese, quindi non metterlo in chat di gruppo. Se finisce in mani sbagliate, revoca l'accesso da Dropbox (*Impostazioni → App collegate*) e rifai il passo 3.

## Uso
- **Scansiona scontrino:** scatta o scegli la foto, controlla i valori, scegli Nico o Claudia e premi **Aggiungi al foglio**. La scelta di chi ha pagato resta memorizzata su ogni telefono.
- **Inserisci a mano:** come sopra, ma senza foto.
- Le frecce ‹ › mostrano le spese già registrate negli altri mesi.

Consigli:
- Chiudi il file in Excel sul computer prima di usare l'app, altrimenti Dropbox può creare una "copia in conflitto".
- Correzioni e cancellazioni si fanno in Excel.

## Limiti noti
- Ogni mese ha 24 righe (S1…S24). Se sono tutte piene l'app te lo dice: aggiungi righe nel foglio.
- L'OCR è buono sugli scontrini stampati bene, meno su quelli sbiaditi o stropicciati. Il testo letto si vede sotto il modulo, i valori vanno sempre controllati.

## Struttura
- `index.html`, `css/style.css`: interfaccia
- `js/app.js`: logica dell'app
- `js/xlsx.js`: lettura e scrittura del file Excel
- `js/dropbox.js`: API Dropbox e collegamento OAuth PKCE
- `js/ocr.js`: OCR e lettura di totale, data e ticket
- `sw.js`, `manifest.webmanifest`, `icons/`: installazione su iPhone e funzionamento offline
