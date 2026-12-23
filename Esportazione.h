#pragma once
#include <windows.h>
#include <functional>
#include <string>
#include <vector>

// Creazione di PDF e stampa tramite un browser della famiglia Chromium: Edge, Chrome, Brave, Vivaldi...
namespace Esportazione
{
    // Un solo HTML con ogni fattura su una pagina nuova, pronto per il formato A4
    std::wstring UnisciHtml(const std::vector<std::wstring>& html);

    // "continua" viene chiamata durante l'attesa: restituisce false per annullare
    bool CreaPdf(const std::wstring& htmlPath, const std::wstring& pdfPath, const std::wstring& cartellaTemp,
                 const std::function<bool()>& continua = {});

    // Apre la finestra di stampa del browser sul file indicato
    bool ApriStampa(const std::wstring& htmlPath);

    // Primo percorso libero: "nome.pdf", "nome (2).pdf", ...
    std::wstring PercorsoLibero(const std::wstring& cartella, const std::wstring& nome);

    // Browser utilizzabili, in ordine di preferenza. Vuoto se non ce ne sono: resta la stampa di Windows.
    // La variabile FATTURAVIEW_BROWSER impone un eseguibile preciso, oppure "nessuno" (serve alle prove).
    std::vector<std::wstring> TrovaBrowser();
}
