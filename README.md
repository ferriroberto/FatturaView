# FatturaView

Visualizzatore gratuito di fatture elettroniche (FatturaPA) per Windows e Linux. Sito: <https://www.fatturaview.it>

## Funzioni

- Apre file `.xml`, `.p7m` e `.zip` (anche annidati), cartelle intere, file trascinati nella finestra
- Mostra le fatture con i fogli di stile Ministero e Assosoftware, o con quello dedicato per le semplificate
- Cerca, ordina e raggruppa; caselle di spunta per scegliere le fatture
- Stampa, salva un PDF unico o un PDF per fattura
- Apre e salva gli allegati
- Avvisa quando esce una versione nuova e la installa
- Le fatture non vengono mai inviate in rete. La firma dei P7M non viene verificata

Le istruzioni per l'uso sono in [GUIDA_USO.md](GUIDA_USO.md). Per la versione Linux vedi [linux/README.md](linux/README.md).

## Requisiti Windows

Windows 10 o 11 a 64 bit. Per salvare in PDF serve un browser come Edge, Chrome, Brave o Vivaldi; senza, resta la stampa di Windows.

## Da riga di comando

```
FatturaView.exe --pdf uscita.pdf file_o_cartelle...
FatturaView.exe --elenco uscita.txt file_o_cartelle...
```

Il codice di uscita è 0 se l'operazione riesce, 1 altrimenti.

## Sviluppo

- **Windows**: `FatturaView.vcxproj`, Visual Studio 2026 (C++20, Win32, MSXML6). Installer: `Installer\Build-Installer.ps1`, con Inno Setup 6
- **Linux**: cartella `linux/` (C++20, Qt 6)
- **Prove**: cartella `prove/`, eseguite da GitHub a ogni modifica

### Pubblicare una versione

1. Cambia il numero in `APP_VERSION` (`FatturaView.cpp`), in `FatturaView.rc`, `Installer/FatturaView.iss` e in `linux/CMakeLists.txt`, e aggiorna `NOTE_RILASCIO.md`.
2. Unisci in `main`: GitHub compila, prova e prepara la release in bozza con tutti i pacchetti.
3. Prova i pacchetti della bozza e pubblicala. Da quel momento il programma propone l'aggiornamento agli utenti.

Licenza MIT.
