# Storico Alberi in Cera — Beta Windows 0.1.0

## Schermata operatore (semplificata)
La schermata operatore è stata ridotta ai soli elementi operativi:
- logo SILVER SPA;
- codice operatore attivo;
- contatore delle fusioni registrate nella giornata;
- campi NR. FUSIONE, NR. CILINDRO e PESO CERA (g), con possibilità di aggiungere altri campi dal pannello protetto;
- anteprima webcam USB;
- pulsanti SCATTA FOTO e SVUOTA CAMPI;
- anteprima congelata dello scatto con CONFERMA / ANNULLA.

Non sono mostrati all'operatore: codice lega, note, pulsante di stampa, percentuale di scarto, peso totale cera e ultima foto. La stampa DYMO viene avviata automaticamente dopo il salvataggio riuscito della registrazione e della fotografia, se la stampante è configurata.

## Funzioni presenti nella Beta
- Login con solo COD. UTENTE; lista codici gestita nelle impostazioni.
- Impostazioni protette dalla password iniziale `123_CERE`.
- Campi dinamici configurabili, obbligatori o facoltativi, testo o numerici.
- Fotocamera USB con anteprima live, scatto, conferma o annullamento.
- Salvataggio delle fotografie in cartella configurabile, organizzata per anno/mese/numero fusione.
- Registrazione Excel locale oppure append tramite Microsoft Graph su workbook OneDrive.
- Contatore giornaliero: legge il workbook locale oppure le righe della tabella Excel tramite Graph.
- Stampa automatica DYMO configurabile, selezione campi, dimensioni, font, grassetto e QR Code.
- Logo SILVER SPA incluso nel pacchetto; titolo e footer personalizzabili.
- Installer Windows con collegamento desktop e disinstallazione.

## Limiti da conoscere prima del test
Questa è una Beta tecnica, non una versione produttiva certificata. Il codice è stato controllato per la sintassi Python, ma non è stato eseguito su Windows né collaudato con la specifica webcam, stampante DYMO e tenant Microsoft aziendale.

Per scrivere su OneDrive da più postazioni è necessario configurare Microsoft Graph con il supporto IT: app Microsoft Entra ID client pubblico, flusso Device Code e permessi `Files.ReadWrite` e `User.Read`; il workbook deve contenere una tabella denominata `Storico` (o il nome configurato) con intestazioni nell'ordine `ID_RECORD`, `DATA`, `ORA`, `COD_UTENTE`, campi configurati e `PERCORSO_FOTO`.

Il fallback Excel locale usa un lock file locale: **non è una soluzione multi-PC sicura su cartelle OneDrive sincronizzate**. Per l'uso simultaneo su più postazioni usare Graph e verificare con IT la configurazione. La coda offline e la sincronizzazione automatica delle fotografie via Graph non sono ancora implementate: se la registrazione Excel fallisce, la Beta non conferma la registrazione.

Il contatore Graph richiede la lettura delle righe della tabella e può risentire dei limiti/paginazione del servizio. Da verificare sul workbook aziendale.

## Generazione dell'installer Windows
Il pacchetto include `.github/workflows/build-windows.yml`. Per generare il vero `Setup_Storico_Alberi_Cera.exe`:
1. caricare il contenuto del progetto in un repository GitHub;
2. aprire la scheda **Actions**;
3. avviare **Build Windows Beta Installer** con **Run workflow**;
4. scaricare l'artifact `Setup_Storico_Alberi_Cera_Beta` quando il job termina con esito positivo.

Il file ZIP consegnato da ChatGPT contiene il sorgente e la configurazione di build, **non** il Setup Windows già compilato. La compilazione richiede un runner Windows. Non sono state aggirate policy di sicurezza: eventuale firma Authenticode/whitelist va gestita con IT.
