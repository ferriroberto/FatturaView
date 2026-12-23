# FatturaView per Linux

Versione Linux di FatturaView, scritta in C++20 con Qt 6. Stesse funzioni della versione Windows:

- apre file `.xml`, `.p7m` (DER, PEM, Base64, firma multipla), archivi `.zip` anche annidati e cartelle intere; accetta il trascinamento
- elenco con ricerca, ordinamento e caselle di spunta
- fogli di stile Ministero e Assosoftware, più fogli personalizzati; foglio dedicato per le fatture semplificate
- anteprima e salvataggio degli allegati
- stampa massiva, un PDF unico oppure un PDF per fattura

La firma dei `.p7m` non viene verificata: il file viene solo letto.

## Installazione

| Distribuzione | File | Comando |
|---|---|---|
| Ubuntu 22.04+, Debian 12+, Mint 21+ | `.deb` | `sudo apt install ./fatturaview_*_amd64.deb` |
| Fedora 36+ | `.rpm` | `sudo dnf install ./fatturaview-*.x86_64.rpm` |
| openSUSE | `.rpm` | `sudo zypper install --allow-unsigned-rpm ./fatturaview-*.x86_64.rpm` |
| Tutte, senza installare | `.AppImage` | `chmod +x FatturaView-*.AppImage`, poi doppio clic |

Requisiti: PC a 64 bit (x86_64), glibc 2.35 o successiva.

Da terminale: `fatturaview file.xml cartella/` oppure `fatturaview --pdf uscita.pdf cartella/`.

## Aggiornamenti

All'avvio il programma chiede a GitHub qual è l'ultima versione e, se è nuova, propone di installarla. Le fatture non vengono mai inviate.
AppImage si aggiorna da sola se la sua cartella è scrivibile; per `.deb` e `.rpm` serve la password di amministratore.

## Compilazione

```bash
sudo apt install cmake ninja-build g++ pkg-config qt6-base-dev qt6-webengine-dev \
     libxml2-dev libxslt1-dev libzip-dev libssl-dev
./build-linux.sh            # oppure: ./build-linux.sh --install  (in ~/.local)
```

## Pacchetti

`packaging/crea-pacchetti.sh` produce AppImage, `.deb` e `.rpm` con Qt incluso. Va eseguito su
Ubuntu 22.04, come fa il workflow GitHub: compilando su un sistema più recente i pacchetti non
partirebbero sulle distribuzioni meno aggiornate. La versione si cambia in `CMakeLists.txt`.
