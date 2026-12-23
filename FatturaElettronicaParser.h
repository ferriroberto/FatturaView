#pragma once
#include <windows.h>
#include <functional>
#include <map>
#include <string>
#include <vector>
#include <msxml6.h>
#include <comdef.h>

#pragma comment(lib, "msxml6.lib")

// Puntatore COM con rilascio automatico
template <class T>
class Com
{
public:
    Com() = default;
    Com(const Com& o) : p(o.p) { if (p) p->AddRef(); }
    Com(Com&& o) noexcept : p(o.p) { o.p = nullptr; }
    Com& operator=(Com o) noexcept { std::swap(p, o.p); return *this; }
    ~Com() { if (p) p->Release(); }
    T*  operator->() const { return p; }
    T*  Get() const { return p; }
    T** Out() { if (p) { p->Release(); p = nullptr; } return &p; }
    explicit operator bool() const { return p != nullptr; }
private:
    T* p = nullptr;
};

// Dati riassuntivi di una fattura, mostrati nell'elenco
struct FatturaInfo
{
    std::wstring filePath;                   // XML leggibile (per P7M e ZIP è la copia temporanea)
    std::wstring nomeOriginale;              // Nome del file di partenza
    std::wstring cedenteDenominazione;       // Emittente/fornitore
    std::wstring cessionarioDenominazione;   // Cliente/committente
    std::wstring numero;
    std::wstring data;                       // Formato ISO aaaa-mm-gg
    std::wstring tipoDocumento;              // TD01, TD04, ecc.
    std::wstring divisa;
    double importo = 0;                      // Per i lotti è la somma dei documenti
    bool   haImporto = false;
    bool   semplificata = false;
    int    documenti = 1;                    // Numero di FatturaElettronicaBody
    int    allegati = 0;
    bool   spuntata = false;                 // Casella di spunta nell'elenco

    std::wstring DataItaliana() const;       // gg/mm/aaaa
    std::wstring ImportoItaliano() const;    // "€ 1.220,00" oppure "USD 1.220,00"
};

struct AllegatoInfo
{
    std::wstring      nome;          // Nome di file già ripulito e con estensione
    std::wstring      descrizione;
    std::wstring      formato;
    std::vector<BYTE> dati;
};

struct EsitoCaricamento
{
    std::vector<FatturaInfo>  fatture;
    std::vector<std::wstring> errori;       // File che non si riescono a leggere
    int                       ignorati = 0; // XML validi che non sono fatture (metadati, notifiche SdI)
};

std::wstring NumeroItaliano(double valore);           // 1.220,00
bool         LeggiFile(const std::wstring& percorso, std::vector<BYTE>& dati);
bool         ScriviFile(const std::wstring& percorso, const void* dati, size_t lunghezza);
std::wstring NomeFileSicuro(std::wstring nome);       // Toglie caratteri vietati e nomi riservati di Windows

class FatturaElettronicaParser
{
public:
    // La cartella temporanea deve esistere e terminare con la barra
    explicit FatturaElettronicaParser(const std::wstring& cartellaTemp);
    ~FatturaElettronicaParser();
    FatturaElettronicaParser(const FatturaElettronicaParser&) = delete;
    FatturaElettronicaParser& operator=(const FatturaElettronicaParser&) = delete;

    // Carica file .xml, .p7m, .zip e cartelle. "avanzamento" restituisce false per interrompere.
    EsitoCaricamento Carica(const std::vector<std::wstring>& percorsi,
                            const std::function<bool(size_t, size_t)>& avanzamento = {});
    bool Trasforma(const std::wstring& xmlPath, const std::wstring& xsltPath, std::wstring& html);
    std::vector<AllegatoInfo> EstraiAllegati(const std::wstring& xmlPath);

    static std::vector<BYTE> DecodificaP7M(std::vector<BYTE> dati);

private:
    typedef Com<IXMLDOMDocument2> Documento;

    Documento NuovoDocumento();
    Documento CaricaXml(const std::vector<BYTE>& dati);
    Documento ApriFattura(const std::vector<BYTE>& dati, bool* valido = nullptr);
    Documento Normalizza(const Documento& doc, bool semplificata);
    void CaricaFile(const std::wstring& percorso, const std::wstring& nome, EsitoCaricamento& esito);
    void CaricaDati(const std::vector<BYTE>& dati, const std::wstring& percorso, const std::wstring& nome,
                    EsitoCaricamento& esito, int livello);
    std::wstring SalvaTemporaneo(const std::vector<BYTE>& dati);

    std::wstring                      m_temp;
    int                               m_contatore = 0;
    bool                              m_comInizializzato = false;
    std::map<std::wstring, Documento> m_fogli;   // Fogli di stile già caricati
};
