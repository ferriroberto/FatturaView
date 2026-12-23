#pragma once
#include <windows.h>
#include <functional>
#include <string>
#include <vector>

// Creazione di PDF e stampa tramite Microsoft Edge, presente in Windows 10 e 11
namespace Esportazione
{
    // Un solo HTML con ogni fattura su una pagina nuova, pronto per il formato A4
    std::wstring UnisciHtml(const std::vector<std::wstring>& html);

    // "continua" viene chiamata durante l'attesa: restituisce false per annullare
    bool CreaPdf(const std::wstring& htmlPath, const std::wstring& pdfPath, const std::wstring& cartellaTemp,
                 const std::function<bool()>& continua = {});

    // Apre la finestra di stampa di Edge sul file indicato
    bool ApriStampa(const std::wstring& htmlPath);

    // Primo percorso libero: "nome.pdf", "nome (2).pdf", ...
    std::wstring PercorsoLibero(const std::wstring& cartella, const std::wstring& nome);

    std::wstring TrovaEdge();
}
