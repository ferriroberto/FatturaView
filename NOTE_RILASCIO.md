### Novità per Linux
- All'avvio il programma controlla se c'è una versione nuova, come su Windows
- L'aggiornamento si scarica e si installa dal programma, per AppImage, `.deb` e `.rpm`; per gli ultimi due il sistema chiede la password di amministratore
- Il file scaricato viene confrontato con l'impronta pubblicata prima di essere installato

Chi usa una versione Linux precedente deve installare questa a mano: dalla prossima l'avviso arriva da solo.

La versione Windows è uguale alla 1.4.1.

### Download
- **Windows 10/11**: `FatturaView_Setup_v1.4.2_x64.exe`
- **Ubuntu 22.04+, Debian 12+, Mint 21+**: file `.deb`, poi `sudo apt install ./fatturaview_1.4.2_amd64.deb`
- **Fedora 36+**: file `.rpm`, poi `sudo dnf install ./fatturaview-1.4.2-1.x86_64.rpm`
- **openSUSE recente**: file `.rpm`, poi `sudo zypper install --allow-unsigned-rpm ./fatturaview-1.4.2-1.x86_64.rpm`
- **Altre distribuzioni Linux**: `.AppImage`, da rendere eseguibile e aprire con doppio clic
