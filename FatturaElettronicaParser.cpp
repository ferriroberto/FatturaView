#include "FatturaElettronicaParser.h"
#include "ArchivioZip.h"
#include <algorithm>
#include <cwctype>
#include <cstdlib>
#include <set>
#include <wincrypt.h>

#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "oleaut32.lib")
#pragma comment(lib, "crypt32.lib")

namespace
{
    const int MAX_ZIP_ANNIDATI = 4;
    const int MAX_GIRI_P7M = 6;

    typedef Com<IXMLDOMNode>     Nodo;
    typedef Com<IXMLDOMNodeList> Lista;

    std::wstring Prendi(BSTR b)
    {
        std::wstring s = b ? std::wstring(b, SysStringLen(b)) : std::wstring();
        SysFreeString(b);
        return s;
    }

    std::wstring NomeBase(IXMLDOMNode* n) { BSTR b = nullptr; n->get_baseName(&b); return Prendi(b); }
    std::wstring Spazio(IXMLDOMNode* n) { BSTR b = nullptr; n->get_namespaceURI(&b); return Prendi(b); }
    std::wstring TestoNodo(IXMLDOMNode* n) { BSTR b = nullptr; n->get_text(&b); return Prendi(b); }

    Nodo Primo(IXMLDOMNode* base, const wchar_t* xpath)
    {
        Nodo n;
        if (base) base->selectSingleNode(_bstr_t(xpath), n.Out());
        return n;
    }

    std::vector<Nodo> Tutti(IXMLDOMNode* base, const wchar_t* xpath)
    {
        std::vector<Nodo> v;
        Lista l;
        if (!base || FAILED(base->selectNodes(_bstr_t(xpath), l.Out())) || !l) return v;
        for (;;)
        {
            Nodo n;
            if (l->nextNode(n.Out()) != S_OK || !n) break;
            v.push_back(n);
        }
        return v;
    }

    // Testo senza spazi e ritorni a capo superflui
    std::wstring Testo(IXMLDOMNode* base, const wchar_t* xpath)
    {
        Nodo n = Primo(base, xpath);
        if (!n) return L"";
        std::wstring out;
        for (wchar_t c : TestoNodo(n.Get()))
        {
            const bool spazio = c == L' ' || c == L'\t' || c == L'\r' || c == L'\n';
            if (!spazio) out += c;
            else if (!out.empty() && out.back() != L' ') out += L' ';
        }
        while (!out.empty() && out.back() == L' ') out.pop_back();
        return out;
    }

    // Il programma non cambia mai la "locale" del C, quindi il separatore decimale è sempre il punto
    double Numero(const std::wstring& s) { return wcstod(s.c_str(), nullptr); }

    std::wstring Minuscolo(std::wstring s)
    {
        if (!s.empty()) CharLowerBuffW(&s[0], (DWORD)s.size());
        return s;
    }

    bool Termina(const std::wstring& s, const wchar_t* fine)
    {
        const size_t n = wcslen(fine);
        return s.size() >= n && s.compare(s.size() - n, n, fine) == 0;
    }

    bool Supportato(const std::wstring& nome)
    {
        const std::wstring n = Minuscolo(nome);
        return Termina(n, L".xml") || Termina(n, L".p7m") || Termina(n, L".zip");
    }

    std::wstring SoloNome(const std::wstring& p)
    {
        const size_t i = p.find_last_of(L"\\/");
        return i == std::wstring::npos ? p : p.substr(i + 1);
    }

    std::wstring DaCodepage(const std::string& s, UINT cp)
    {
        if (s.empty()) return L"";
        const int n = MultiByteToWideChar(cp, 0, s.data(), (int)s.size(), nullptr, 0);
        std::wstring w((size_t)n, L'\0');
        MultiByteToWideChar(cp, 0, s.data(), (int)s.size(), &w[0], n);
        return w;
    }

    void ElencaCartella(const std::wstring& cartella, std::vector<std::wstring>& out)
    {
        WIN32_FIND_DATAW fd;
        HANDLE h = FindFirstFileW((cartella + L"\\*").c_str(), &fd);
        if (h == INVALID_HANDLE_VALUE) return;
        std::vector<std::wstring> sotto;
        do
        {
            const std::wstring nome = fd.cFileName;
            if (nome == L"." || nome == L"..") continue;
            if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)
            {
                // I collegamenti a cartelle potrebbero creare un giro infinito; le cartelle nel cloud no
                const bool collegamento = (fd.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT) &&
                    (fd.dwReserved0 == IO_REPARSE_TAG_SYMLINK || fd.dwReserved0 == IO_REPARSE_TAG_MOUNT_POINT);
                if (!collegamento) sotto.push_back(cartella + L"\\" + nome);
            }
            else if (Supportato(nome)) out.push_back(cartella + L"\\" + nome);
        } while (FindNextFileW(h, &fd));
        FindClose(h);
        for (const auto& s : sotto) ElencaCartella(s, out);
    }

    bool Base64(const char* testo, size_t n, std::vector<BYTE>& out)
    {
        DWORD dim = 0;
        if (n == 0 || !CryptStringToBinaryA(testo, (DWORD)n, CRYPT_STRING_BASE64_ANY, nullptr, &dim, nullptr, nullptr) || dim == 0)
            return false;
        out.resize(dim);
        if (!CryptStringToBinaryA(testo, (DWORD)n, CRYPT_STRING_BASE64_ANY, out.data(), &dim, nullptr, nullptr))
            return false;
        out.resize(dim);
        return true;
    }

    bool SembraXml(const std::vector<BYTE>& d)
    {
        size_t i = 0;
        if (d.size() >= 2 && ((d[0] == 0xFF && d[1] == 0xFE) || (d[0] == 0xFE && d[1] == 0xFF))) return true;
        if (d.size() >= 3 && d[0] == 0xEF && d[1] == 0xBB && d[2] == 0xBF) i = 3;
        while (i < d.size() && (d[i] == ' ' || d[i] == '\t' || d[i] == '\r' || d[i] == '\n')) ++i;
        return i < d.size() && d[i] == '<';
    }

    std::vector<BYTE> ContenutoFirmato(const std::vector<BYTE>& d)
    {
        std::vector<BYTE> out;
        HCRYPTMSG m = CryptMsgOpenToDecode(X509_ASN_ENCODING | PKCS_7_ASN_ENCODING, 0, 0, 0, nullptr, nullptr);
        if (!m) return out;
        DWORD n = 0;
        if (CryptMsgUpdate(m, d.data(), (DWORD)d.size(), TRUE) &&
            CryptMsgGetParam(m, CMSG_CONTENT_PARAM, 0, nullptr, &n) && n)
        {
            out.resize(n);
            if (CryptMsgGetParam(m, CMSG_CONTENT_PARAM, 0, out.data(), &n)) out.resize(n);
            else out.clear();
        }
        CryptMsgClose(m);
        return out;
    }

    // Rimedio per file sporchi: caratteri di controllo e "<" isolati
    std::vector<BYTE> Ripulisci(std::vector<BYTE> b)
    {
        b.erase(std::remove(b.begin(), b.end(), (BYTE)0), b.end());
        for (BYTE& c : b)
            if (c < 0x20 && c != 0x09 && c != 0x0A && c != 0x0D) c = ' ';
        for (size_t i = 0; i + 1 < b.size(); ++i)
        {
            const BYTE n = b[i + 1];
            if (b[i] == '<' && n != '/' && n != '?' && n != '!' && n != '_' && n != ':' &&
                !((n >= 'A' && n <= 'Z') || (n >= 'a' && n <= 'z')))
                b[i] = ' ';
        }
        return b;
    }

    // File che dichiarano UTF-8 ma sono salvati in Windows-1252
    std::vector<BYTE> DaWindows1252(const std::vector<BYTE>& b)
    {
        std::string s(b.begin(), b.end());
        if (s.compare(0, 5, "<?xml") == 0)
        {
            const size_t fine = s.find("?>");
            if (fine != std::string::npos) s.erase(0, fine + 2);
        }
        const std::wstring w = DaCodepage(s, 1252);
        const int n = WideCharToMultiByte(CP_UTF8, 0, w.data(), (int)w.size(), nullptr, 0, nullptr, nullptr);
        std::vector<BYTE> out((size_t)n);
        if (n) WideCharToMultiByte(CP_UTF8, 0, w.data(), (int)w.size(), (char*)out.data(), n, nullptr, nullptr);
        return out;
    }

    bool CaricaByte(IXMLDOMDocument2* doc, const std::vector<BYTE>& dati)
    {
        if (dati.empty()) return false;
        SAFEARRAY* sa = SafeArrayCreateVector(VT_UI1, 0, (ULONG)dati.size());
        if (!sa) return false;
        void* p = nullptr;
        SafeArrayAccessData(sa, &p);
        memcpy(p, dati.data(), dati.size());
        SafeArrayUnaccessData(sa);
        VARIANT v;
        VariantInit(&v);
        v.vt = VT_ARRAY | VT_UI1;
        v.parray = sa;
        VARIANT_BOOL ok = VARIANT_FALSE;
        const HRESULT hr = doc->load(v, &ok);
        VariantClear(&v);
        return SUCCEEDED(hr) && ok == VARIANT_TRUE;
    }

    std::wstring Denominazione(IXMLDOMNode* doc, const wchar_t* chi)
    {
        const std::wstring b = std::wstring(L"//FatturaElettronicaHeader/") + chi;
        std::wstring s = Testo(doc, (b + L"//Denominazione").c_str());
        if (!s.empty()) return s;
        const std::wstring cognome = Testo(doc, (b + L"//Cognome").c_str());
        const std::wstring nome = Testo(doc, (b + L"//Nome").c_str());
        return cognome + (cognome.empty() || nome.empty() ? L"" : L" ") + nome;
    }
}

// ---------------------------------------------------------------------------
// Funzioni di uso generale
// ---------------------------------------------------------------------------
std::wstring NumeroItaliano(double v)
{
    wchar_t b[64];
    swprintf_s(b, 64, L"%.2f", v);
    std::wstring n = b;
    const size_t punto = n.find(L'.');
    if (punto == std::wstring::npos) return n;
    n[punto] = L',';
    for (int i = (int)punto - 3; i > (v < 0 ? 1 : 0); i -= 3) n.insert((size_t)i, L".");
    return n;
}

std::wstring FatturaInfo::DataItaliana() const
{
    if (data.size() < 10 || data[4] != L'-' || data[7] != L'-') return data;
    return data.substr(8, 2) + L"/" + data.substr(5, 2) + L"/" + data.substr(0, 4);
}

std::wstring FatturaInfo::ImportoItaliano() const
{
    if (!haImporto) return L"";
    return (divisa.empty() || divisa == L"EUR" ? std::wstring(L"\x20AC") : divisa) + L" " + NumeroItaliano(importo);
}

bool LeggiFile(const std::wstring& p, std::vector<BYTE>& dati)
{
    dati.clear();
    HANDLE h = CreateFileW(p.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                           nullptr, OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN, nullptr);
    if (h == INVALID_HANDLE_VALUE) return false;
    LARGE_INTEGER dim = {};
    bool ok = GetFileSizeEx(h, &dim) && dim.QuadPart < 0x7FFFFFFF;
    if (ok)
    {
        dati.resize((size_t)dim.QuadPart);
        DWORD letti = 0;
        ok = dati.empty() || (ReadFile(h, dati.data(), (DWORD)dati.size(), &letti, nullptr) && letti == dati.size());
    }
    CloseHandle(h);
    return ok;
}

bool ScriviFile(const std::wstring& p, const void* dati, size_t n)
{
    HANDLE h = CreateFileW(p.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (h == INVALID_HANDLE_VALUE) return false;
    DWORD scritti = 0;
    const bool ok = n == 0 || (WriteFile(h, dati, (DWORD)n, &scritti, nullptr) && scritti == n);
    CloseHandle(h);
    if (!ok) DeleteFileW(p.c_str());
    return ok;
}

std::wstring NomeFileSicuro(std::wstring s)
{
    for (wchar_t& c : s)
        if (c < 0x20 || wcschr(L"\\/:*?\"<>|", c)) c = L'-';
    // Caratteri di direzione del testo: servono a mascherare l'estensione vera
    s.erase(std::remove_if(s.begin(), s.end(), [](wchar_t c) {
        return (c >= 0x200B && c <= 0x200F) || (c >= 0x202A && c <= 0x202E) || (c >= 0x2066 && c <= 0x2069);
    }), s.end());
    if (s.size() > 120)
    {
        const size_t punto = s.find_last_of(L'.');
        const std::wstring est = punto != std::wstring::npos && s.size() - punto <= 10 ? s.substr(punto) : L"";
        s = s.substr(0, 120 - est.size()) + est;
    }
    while (!s.empty() && (s.back() == L'.' || s.back() == L' ')) s.pop_back();
    while (!s.empty() && s.front() == L' ') s.erase(0, 1);
    static const std::set<std::wstring> riservati = {
        L"con", L"prn", L"aux", L"nul", L"com1", L"com2", L"com3", L"com4", L"com5", L"com6", L"com7", L"com8", L"com9",
        L"lpt1", L"lpt2", L"lpt3", L"lpt4", L"lpt5", L"lpt6", L"lpt7", L"lpt8", L"lpt9" };
    if (riservati.count(Minuscolo(s.substr(0, s.find(L'.'))))) s = L"_" + s;
    return s;
}

// ---------------------------------------------------------------------------
// Documenti XML
// ---------------------------------------------------------------------------
FatturaElettronicaParser::FatturaElettronicaParser(const std::wstring& temp) : m_temp(temp)
{
    m_comInizializzato = SUCCEEDED(CoInitialize(nullptr));
}

FatturaElettronicaParser::~FatturaElettronicaParser()
{
    m_fogli.clear();
    if (m_comInizializzato) CoUninitialize();
}

FatturaElettronicaParser::Documento FatturaElettronicaParser::NuovoDocumento()
{
    Documento d;
    if (FAILED(CoCreateInstance(__uuidof(DOMDocument60), nullptr, CLSCTX_INPROC_SERVER,
                                __uuidof(IXMLDOMDocument2), (void**)d.Out())) || !d)
        return Documento();
    d->put_async(VARIANT_FALSE);
    d->put_validateOnParse(VARIANT_FALSE);
    d->put_resolveExternals(VARIANT_FALSE);
    return d;
}

FatturaElettronicaParser::Documento FatturaElettronicaParser::CaricaXml(const std::vector<BYTE>& dati)
{
    Documento d = NuovoDocumento();
    if (!d) return d;
    // Prima il file com'è, poi i rimedi. Un XML troncato fallisce sempre: meglio un errore
    // che una fattura mostrata a metà.
    if (CaricaByte(d.Get(), dati)) return d;
    const std::vector<BYTE> pulito = Ripulisci(dati);
    if (CaricaByte(d.Get(), pulito) || CaricaByte(d.Get(), DaWindows1252(pulito))) return d;
    return Documento();
}

// Restituisce il documento normalizzato, oppure vuoto. "valido" dice se era almeno un XML leggibile.
FatturaElettronicaParser::Documento FatturaElettronicaParser::ApriFattura(const std::vector<BYTE>& dati, bool* valido)
{
    Documento d = CaricaXml(dati);
    if (valido) *valido = (bool)d;
    if (!d) return d;
    Com<IXMLDOMElement> r;
    d->get_documentElement(r.Out());
    const std::wstring nome = r ? NomeBase(r.Get()) : L"";
    if (nome.compare(0, 18, L"FatturaElettronica") != 0) return Documento();

    VARIANT v;
    VariantInit(&v);
    r->getAttribute(_bstr_t(L"versione"), &v);
    const bool semplificata = nome.find(L"Semplificata") != std::wstring::npos ||
                              (v.vt == VT_BSTR && v.bstrVal && wcsncmp(v.bstrVal, L"FSM", 3) == 0);
    VariantClear(&v);
    return Normalizza(d, semplificata);
}

static void CopiaFigli(IXMLDOMDocument2* doc, IXMLDOMNode* da, IXMLDOMNode* a)
{
    const _variant_t elemento((long)NODE_ELEMENT);
    Nodo f;
    da->get_firstChild(f.Out());
    while (f)
    {
        DOMNodeType tipo = NODE_INVALID;
        f->get_nodeType(&tipo);
        Nodo nuovo, messo;
        if (tipo == NODE_ELEMENT)
        {
            doc->createNode(elemento, _bstr_t(NomeBase(f.Get()).c_str()), _bstr_t(L""), nuovo.Out());
            if (nuovo)
            {
                CopiaFigli(doc, f.Get(), nuovo.Get());
                a->appendChild(nuovo.Get(), messo.Out());
            }
        }
        else if (tipo == NODE_TEXT || tipo == NODE_CDATA_SECTION)
        {
            Com<IXMLDOMText> t;
            doc->createTextNode(_bstr_t(TestoNodo(f.Get()).c_str()), t.Out());
            if (t) a->appendChild(t.Get(), messo.Out());
        }
        Nodo s;
        f->get_nextSibling(s.Out());
        f = s;
    }
}

// I fogli di stile vogliono la radice nel namespace ufficiale e gli elementi interni senza.
// Alcuni gestionali lo omettono o lo dichiarano come predefinito: in quei casi si ricostruisce il documento.
FatturaElettronicaParser::Documento FatturaElettronicaParser::Normalizza(const Documento& d, bool semplificata)
{
    const std::wstring uri = semplificata ? L"http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.0"
                                          : L"http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.2";
    Com<IXMLDOMElement> r;
    d->get_documentElement(r.Out());
    const std::wstring nome = semplificata ? L"FatturaElettronicaSemplificata" : L"FatturaElettronica";
    if (Spazio(r.Get()) == uri && NomeBase(r.Get()) == nome &&
        !Primo(d.Get(), L"/*/*[starts-with(local-name(),'FatturaElettronica') and namespace-uri()!='']"))
        return d;

    Documento n = NuovoDocumento();
    if (!n) return n;
    Nodo radice, messa;
    n->createNode(_variant_t((long)NODE_ELEMENT), _bstr_t((L"p:" + nome).c_str()), _bstr_t(uri.c_str()), radice.Out());
    if (!radice) return Documento();
    Com<IXMLDOMElement> e;
    radice->QueryInterface(__uuidof(IXMLDOMElement), (void**)e.Out());
    VARIANT v;
    VariantInit(&v);
    if (e && r->getAttribute(_bstr_t(L"versione"), &v) == S_OK && v.vt == VT_BSTR) e->setAttribute(_bstr_t(L"versione"), v);
    VariantClear(&v);
    CopiaFigli(n.Get(), r.Get(), radice.Get());
    n->appendChild(radice.Get(), messa.Out());
    return n;
}

// ---------------------------------------------------------------------------
// P7M: DER, PEM o Base64; il contenuto può essere a sua volta in Base64 o firmato di nuovo.
// La firma non viene verificata: serve solo a leggere la fattura.
// ---------------------------------------------------------------------------
std::vector<BYTE> FatturaElettronicaParser::DecodificaP7M(std::vector<BYTE> d)
{
    for (int giro = 0; giro < MAX_GIRI_P7M && !d.empty(); ++giro)
    {
        if (SembraXml(d)) return d;
        std::vector<BYTE> nuovo;
        if (d[0] == 0x30) nuovo = ContenutoFirmato(d);
        // Anche un testo Base64 può cominciare con il carattere '0' (0x30)
        if (nuovo.empty() && !Base64((const char*)d.data(), d.size(), nuovo)) return {};
        d.swap(nuovo);
    }
    return {};
}

// ---------------------------------------------------------------------------
// Caricamento
// ---------------------------------------------------------------------------
std::wstring FatturaElettronicaParser::SalvaTemporaneo(const std::vector<BYTE>& dati)
{
    const std::wstring p = m_temp + L"f" + std::to_wstring(++m_contatore) + L".xml";
    return ScriviFile(p, dati.data(), dati.size()) ? p : L"";
}

EsitoCaricamento FatturaElettronicaParser::Carica(const std::vector<std::wstring>& percorsi,
                                                  const std::function<bool(size_t, size_t)>& avanzamento)
{
    std::vector<std::wstring> file;
    for (std::wstring p : percorsi)
    {
        const DWORD a = GetFileAttributesW(p.c_str());
        if (a == INVALID_FILE_ATTRIBUTES || !(a & FILE_ATTRIBUTE_DIRECTORY)) { file.push_back(p); continue; }
        while (p.size() > 3 && (p.back() == L'\\' || p.back() == L'/')) p.pop_back();
        std::vector<std::wstring> trovati;
        ElencaCartella(p, trovati);
        file.insert(file.end(), trovati.begin(), trovati.end());
    }
    std::set<std::wstring> visti;
    file.erase(std::remove_if(file.begin(), file.end(), [&](const std::wstring& f) {
        return !visti.insert(Minuscolo(f)).second;
    }), file.end());

    EsitoCaricamento e;
    for (size_t i = 0; i < file.size(); ++i)
    {
        if (avanzamento && !avanzamento(i, file.size())) break;
        CaricaFile(file[i], SoloNome(file[i]), e);
    }
    return e;
}

void FatturaElettronicaParser::CaricaFile(const std::wstring& p, const std::wstring& nome, EsitoCaricamento& e)
{
    std::vector<BYTE> dati;
    if (!LeggiFile(p, dati) || dati.empty()) { e.errori.push_back(nome); return; }
    CaricaDati(dati, p, nome, e, 0);
}

// "percorso" è vuoto per i file che si trovano dentro un archivio
void FatturaElettronicaParser::CaricaDati(const std::vector<BYTE>& dati, const std::wstring& percorso,
                                          const std::wstring& nome, EsitoCaricamento& e, int livello)
{
    const std::wstring n = Minuscolo(nome);
    if (Termina(n, L".zip"))
    {
        ArchivioZip z;
        if (livello >= MAX_ZIP_ANNIDATI || !z.Apri(dati.data(), dati.size())) { e.errori.push_back(nome); return; }
        for (const VoceZip& v : z.Voci())
        {
            const std::wstring interno = DaCodepage(v.nome, v.utf8 ? CP_UTF8 : CP_OEMCP);
            if (!Supportato(interno) || interno.compare(0, 9, L"__MACOSX/") == 0) continue;
            std::vector<BYTE> contenuto;
            if (z.Estrai(v, contenuto) && !contenuto.empty()) CaricaDati(contenuto, L"", SoloNome(interno), e, livello + 1);
            else e.errori.push_back(SoloNome(interno));
        }
        return;
    }

    std::vector<BYTE> decodificati;
    const bool p7m = Termina(n, L".p7m");
    if (p7m) decodificati = DecodificaP7M(dati);
    const std::vector<BYTE>& xml = p7m ? decodificati : dati;

    bool valido = false;
    Documento d = ApriFattura(xml, &valido);
    if (!valido) { e.errori.push_back(nome); return; }
    if (!d) { ++e.ignorati; return; }

    FatturaInfo f;
    f.nomeOriginale = nome;
    f.filePath = percorso.empty() || p7m ? SalvaTemporaneo(xml) : percorso;
    if (f.filePath.empty()) { e.errori.push_back(nome); return; }

    Com<IXMLDOMElement> r;
    d->get_documentElement(r.Out());
    IXMLDOMNode* doc = d.Get();
    f.semplificata             = NomeBase(r.Get()) == L"FatturaElettronicaSemplificata";
    f.cedenteDenominazione     = Denominazione(doc, L"CedentePrestatore");
    f.cessionarioDenominazione = Denominazione(doc, L"CessionarioCommittente");
    f.numero                   = Testo(doc, L"//DatiGeneraliDocumento/Numero");
    f.data                     = Testo(doc, L"//DatiGeneraliDocumento/Data").substr(0, 10);
    f.tipoDocumento            = Testo(doc, L"//DatiGeneraliDocumento/TipoDocumento");
    f.divisa                   = Testo(doc, L"//DatiGeneraliDocumento/Divisa");
    f.allegati                 = (int)Tutti(doc, L"/*/FatturaElettronicaBody/Allegati").size();
    if (f.cedenteDenominazione.empty()) f.cedenteDenominazione = nome;

    const std::vector<Nodo> corpi = Tutti(doc, L"/*/FatturaElettronicaBody");
    f.documenti = (int)corpi.size();
    for (const Nodo& c : corpi)
    {
        const std::wstring totale = Testo(c.Get(), L"DatiGenerali/DatiGeneraliDocumento/ImportoTotaleDocumento");
        if (!totale.empty()) { f.importo += Numero(totale); f.haImporto = true; continue; }
        for (const Nodo& v : Tutti(c.Get(), L"DatiBeniServizi/DatiRiepilogo/ImponibileImporto | "
                                            L"DatiBeniServizi/DatiRiepilogo/Imposta | DatiBeniServizi/Importo"))
        {
            f.importo += Numero(TestoNodo(v.Get()));
            f.haImporto = true;
        }
    }
    e.fatture.push_back(std::move(f));
}

// ---------------------------------------------------------------------------
// Fogli di stile
// ---------------------------------------------------------------------------
bool FatturaElettronicaParser::Trasforma(const std::wstring& xmlPath, const std::wstring& xsltPath, std::wstring& html)
{
    html.clear();
    std::vector<BYTE> dati;
    auto it = m_fogli.find(xsltPath);
    if (it == m_fogli.end())
    {
        Documento foglio = LeggiFile(xsltPath, dati) ? CaricaXml(dati) : Documento();
        if (!foglio) return false;
        it = m_fogli.emplace(xsltPath, foglio).first;
    }
    if (!LeggiFile(xmlPath, dati)) return false;
    Documento d = ApriFattura(dati);
    if (!d) return false;
    BSTR b = nullptr;
    if (FAILED(d->transformNode(it->second.Get(), &b))) return false;
    html = Prendi(b);
    return !html.empty();
}

// ---------------------------------------------------------------------------
// Allegati
// ---------------------------------------------------------------------------
std::vector<AllegatoInfo> FatturaElettronicaParser::EstraiAllegati(const std::wstring& xmlPath)
{
    std::vector<AllegatoInfo> out;
    std::vector<BYTE> dati;
    if (!LeggiFile(xmlPath, dati)) return out;
    Documento d = ApriFattura(dati);
    if (!d) return out;

    std::set<std::wstring> usati;
    for (const Nodo& n : Tutti(d.Get(), L"/*/FatturaElettronicaBody/Allegati"))
    {
        AllegatoInfo a;
        a.descrizione = Testo(n.Get(), L"DescrizioneAttachment");
        a.formato     = Testo(n.Get(), L"FormatoAttachment");
        if (Nodo b = Primo(n.Get(), L"Attachment"))
        {
            const std::wstring t = TestoNodo(b.Get());
            std::string s;
            s.reserve(t.size());
            for (wchar_t c : t) if (c > L' ' && c < 0x7F) s += (char)c;
            Base64(s.data(), s.size(), a.dati);
        }

        std::wstring nome = NomeFileSicuro(SoloNome(Testo(n.Get(), L"NomeAttachment")));
        if (nome.empty()) nome = L"allegato";

        // Allegato compresso: se contiene un solo file si mostra direttamente quello
        if (Minuscolo(Testo(n.Get(), L"AlgoritmoCompressione")) == L"zip" && !Termina(Minuscolo(nome), L".zip"))
        {
            ArchivioZip z;
            std::vector<BYTE> c;
            if (z.Apri(a.dati.data(), a.dati.size()) && z.Voci().size() == 1 && z.Estrai(z.Voci()[0], c)) a.dati.swap(c);
        }

        // Spesso manca l'estensione: la si ricava dal contenuto o dal formato dichiarato
        auto inizia = [&](const char* firma, size_t q) { return a.dati.size() >= q && memcmp(a.dati.data(), firma, q) == 0; };
        std::wstring est = Minuscolo(a.formato);
        est.erase(std::remove(est.begin(), est.end(), L'.'), est.end());
        if (inizia("%PDF", 4)) est = L"pdf";
        else if (inizia("\x89PNG", 4)) est = L"png";
        else if (inizia("\xFF\xD8\xFF", 3)) est = L"jpg";
        const bool estOk = !est.empty() && est.size() <= 5 &&
            std::all_of(est.begin(), est.end(), [](wchar_t c) { return (c >= L'a' && c <= L'z') || (c >= L'0' && c <= L'9'); });
        const bool senzaEst = nome.find(L'.') == std::wstring::npos;
        if (estOk && (senzaEst || (est == L"pdf" && !Termina(Minuscolo(nome), L".pdf")))) nome += L"." + est;

        const size_t punto = nome.find_last_of(L'.');
        const std::wstring base = nome.substr(0, punto), fine = punto == std::wstring::npos ? L"" : nome.substr(punto);
        for (int i = 2; !usati.insert(Minuscolo(nome)).second; ++i) nome = base + L" (" + std::to_wstring(i) + L")" + fine;
        a.nome = nome;
        out.push_back(std::move(a));
    }
    return out;
}
