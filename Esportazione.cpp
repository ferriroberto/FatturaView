#include "Esportazione.h"
#include "FatturaElettronicaParser.h"
#include <algorithm>
#include <cwctype>
#include <shellapi.h>
#include <shlwapi.h>

#pragma comment(lib, "shlwapi.lib")
#pragma comment(lib, "shell32.lib")

namespace
{
    // Ricerca senza distinguere maiuscole e minuscole (solo per nomi di tag)
    size_t Trova(const std::wstring& s, const wchar_t* cosa, size_t da = 0)
    {
        const std::wstring c = cosa;
        if (da > s.size()) return std::wstring::npos;
        auto it = std::search(s.begin() + (ptrdiff_t)da, s.end(), c.begin(), c.end(),
                              [](wchar_t a, wchar_t b) { return towlower(a) == b; });
        return it == s.end() ? std::wstring::npos : (size_t)(it - s.begin());
    }

    std::wstring Url(const std::wstring& percorso)
    {
        wchar_t b[4096];
        DWORD n = 4096;
        return SUCCEEDED(UrlCreateFromPathW(percorso.c_str(), b, &n, 0)) ? std::wstring(b, n) : L"file:///" + percorso;
    }

    // Il PDF è completo solo quando termina con %%EOF
    bool PdfCompleto(const std::wstring& p)
    {
        HANDLE h = CreateFileW(p.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, 0, nullptr);
        if (h == INVALID_HANDLE_VALUE) return false;
        char b[32] = {};
        DWORD letti = 0;
        LARGE_INTEGER dim = {};
        bool ok = GetFileSizeEx(h, &dim) && dim.QuadPart > 100;
        if (ok)
        {
            LARGE_INTEGER pos;
            pos.QuadPart = dim.QuadPart - 31;
            ok = SetFilePointerEx(h, pos, nullptr, FILE_BEGIN) && ReadFile(h, b, 31, &letti, nullptr) &&
                 std::string(b, letti).find("%%EOF") != std::string::npos;
        }
        CloseHandle(h);
        return ok;
    }
}

std::vector<std::wstring> Esportazione::TrovaBrowser()
{
    std::vector<std::wstring> trovati;
    auto aggiungi = [&](std::wstring p) {
        if (p.size() > 1 && p.front() == L'"') p = p.substr(1, p.find(L'"', 1) - 1);
        const DWORD a = p.empty() ? INVALID_FILE_ATTRIBUTES : GetFileAttributesW(p.c_str());
        if (a == INVALID_FILE_ATTRIBUTES || (a & FILE_ATTRIBUTE_DIRECTORY)) return;
        for (const auto& t : trovati) if (_wcsicmp(t.c_str(), p.c_str()) == 0) return;
        trovati.push_back(p);
    };
    auto espandi = [](const wchar_t* p) {
        wchar_t b[1024];
        const DWORD n = ExpandEnvironmentStringsW(p, b, 1024);
        return n && n <= 1024 ? std::wstring(b) : std::wstring();
    };

    wchar_t imposto[1024];
    const DWORD n = GetEnvironmentVariableW(L"FATTURAVIEW_BROWSER", imposto, 1024);
    if (n && n < 1024) { aggiungi(imposto); return trovati; }

    struct Browser { const wchar_t* exe; const wchar_t* cartella; };
    const Browser noti[] = {
        { L"msedge.exe",  L"Microsoft\\Edge\\Application" },
        { L"chrome.exe",  L"Google\\Chrome\\Application" },
        { L"brave.exe",   L"BraveSoftware\\Brave-Browser\\Application" },
        { L"vivaldi.exe", L"Vivaldi\\Application" },
        { L"chrome.exe",  L"Chromium\\Application" } };
    for (const Browser& b : noti)
    {
        // Prima il percorso registrato in Windows, poi le cartelle abituali
        for (HKEY radice : { HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE })
        {
            wchar_t v[1024];
            DWORD dim = sizeof(v);
            const std::wstring chiave = std::wstring(L"Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\") + b.exe;
            if (RegGetValueW(radice, chiave.c_str(), nullptr, RRF_RT_REG_SZ, nullptr, v, &dim) == ERROR_SUCCESS) aggiungi(v);
        }
        for (const wchar_t* base : { L"%ProgramFiles(x86)%", L"%ProgramFiles%", L"%LocalAppData%" })
            aggiungi(espandi(base) + L"\\" + b.cartella + L"\\" + b.exe);
    }

    // Dopo un aggiornamento incompleto Edge puo' restare solo in EdgeCore\<versione>
    const std::wstring core = espandi(L"%ProgramFiles(x86)%\\Microsoft\\EdgeCore\\");
    WIN32_FIND_DATAW fd;
    HANDLE h = FindFirstFileW((core + L"*").c_str(), &fd);
    if (h != INVALID_HANDLE_VALUE)
    {
        std::vector<std::wstring> versioni;
        do
            if ((fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) && fd.cFileName[0] != L'.') versioni.push_back(fd.cFileName);
        while (FindNextFileW(h, &fd));
        FindClose(h);
        std::sort(versioni.begin(), versioni.end(), [](const std::wstring& a, const std::wstring& b) {
            return StrCmpLogicalW(a.c_str(), b.c_str()) > 0;
        });
        for (const auto& v : versioni) aggiungi(core + v + L"\\msedge.exe");
    }
    return trovati;
}

std::wstring Esportazione::PercorsoLibero(const std::wstring& cartella, const std::wstring& nome)
{
    std::wstring dir = cartella;
    if (!dir.empty() && dir.back() != L'\\') dir += L'\\';
    const size_t punto = nome.find_last_of(L'.');
    const std::wstring base = nome.substr(0, punto), est = punto == std::wstring::npos ? L"" : nome.substr(punto);
    std::wstring p = dir + nome;
    for (int i = 2; GetFileAttributesW(p.c_str()) != INVALID_FILE_ATTRIBUTES; ++i)
        p = dir + base + L" (" + std::to_wstring(i) + L")" + est;
    return p;
}

std::wstring Esportazione::UnisciHtml(const std::vector<std::wstring>& html)
{
    std::vector<std::wstring> stili;
    std::wstring corpo;
    for (std::wstring h : html)
    {
        for (size_t i; (i = Trova(h, L"<style")) != std::wstring::npos;)
        {
            size_t f = Trova(h, L"</style>", i);
            f = f == std::wstring::npos ? h.size() : f + 8;
            const std::wstring s = h.substr(i, f - i);
            if (std::find(stili.begin(), stili.end(), s) == stili.end()) stili.push_back(s);
            h.erase(i, f - i);
        }
        const size_t b = Trova(h, L"<body");
        if (b != std::wstring::npos)
        {
            const size_t inizio = h.find(L'>', b);
            const size_t fine = Trova(h, L"</body>", b);
            if (inizio != std::wstring::npos)
                h = h.substr(inizio + 1, fine == std::wstring::npos ? std::wstring::npos : fine - inizio - 1);
        }
        corpo += corpo.empty() ? L"<div>" : L"<div style=\"break-before:page\">";
        corpo += h + L"</div>";
    }
    std::wstring out = L"<!DOCTYPE html><html lang=\"it\"><head><meta charset=\"utf-8\"><title>Fatture</title>";
    for (const auto& s : stili) out += s;
    // I fogli ministeriali hanno larghezze fisse e ombre che uscirebbero dal foglio
    out += L"<style>@page{size:A4 portrait;margin:10mm}@media print{body{margin:0}"
           L"#fattura-elettronica{width:auto!important;max-width:100%!important}"
           L".page{width:auto!important;max-width:none!important;margin:0 0 5mm!important;box-shadow:none!important;"
           L"-webkit-box-shadow:none!important;box-sizing:border-box}table{max-width:100%}}</style>";
    return out + L"</head><body>" + corpo + L"</body></html>";
}

static bool CreaPdfCon(const std::wstring& browser, const std::wstring& htmlPath, const std::wstring& provvisorio,
                       const std::wstring& profilo, const std::function<bool()>& continua, bool& annullato)
{
    DeleteFileW(provvisorio.c_str());

    // Un profilo dedicato evita che un browser già aperto prenda in carico la richiesta e la ignori
    std::wstring cmd = L"\"" + browser + L"\" --headless=new --disable-gpu --no-first-run --disable-extensions"
        L" --no-pdf-header-footer --user-data-dir=\"" + profilo + L"\" --print-to-pdf=\"" + provvisorio +
        L"\" \"" + Url(htmlPath) + L"\"";

    HANDLE job = CreateJobObjectW(nullptr, nullptr);
    if (job)
    {
        JOBOBJECT_EXTENDED_LIMIT_INFORMATION lim = {};
        lim.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
        SetInformationJobObject(job, JobObjectExtendedLimitInformation, &lim, sizeof(lim));
    }
    STARTUPINFOW si = { sizeof(si) };
    PROCESS_INFORMATION pi = {};
    if (!CreateProcessW(browser.c_str(), &cmd[0], nullptr, nullptr, FALSE, CREATE_SUSPENDED | CREATE_NO_WINDOW,
                        nullptr, nullptr, &si, &pi))
    {
        if (job) CloseHandle(job);
        return false;
    }
    if (job) AssignProcessToJobObject(job, pi.hProcess);
    ResumeThread(pi.hThread);
    CloseHandle(pi.hThread);

    const ULONGLONG inizio = GetTickCount64();
    ULONGLONG finito = 0;
    bool ok = false;
    for (;;)
    {
        ok = PdfCompleto(provvisorio);
        if (ok) break;
        if (continua && !continua()) { annullato = true; break; }
        const ULONGLONG ora = GetTickCount64();
        if (!finito && WaitForSingleObject(pi.hProcess, 0) == WAIT_OBJECT_0) finito = ora;
        // Il primo processo del browser può chiudersi poco prima che il file sia scritto
        if ((finito && ora - finito > 10000) || ora - inizio > 180000) break;
        Sleep(50);
    }
    if (job) CloseHandle(job);   // chiude anche tutti i processi figli del browser
    else TerminateProcess(pi.hProcess, 0);
    WaitForSingleObject(pi.hProcess, 3000);
    CloseHandle(pi.hProcess);
    return ok;
}

bool Esportazione::CreaPdf(const std::wstring& htmlPath, const std::wstring& pdfPath, const std::wstring& temp,
                           const std::function<bool()>& continua)
{
    // Si scrive prima nella cartella temporanea: a destinazione arriva solo un PDF completo
    const std::wstring provvisorio = temp + L"uscita.pdf";
    bool ok = false, annullato = false;
    int n = 0;
    for (const std::wstring& b : TrovaBrowser())
    {
        // Ogni browser ha il suo profilo; se uno non funziona si passa al successivo
        ok = CreaPdfCon(b, htmlPath, provvisorio, temp + L"browser" + std::to_wstring(++n), continua, annullato);
        if (ok || annullato) break;
    }
    if (ok)
        ok = MoveFileExW(provvisorio.c_str(), pdfPath.c_str(), MOVEFILE_COPY_ALLOWED | MOVEFILE_REPLACE_EXISTING) != 0;
    DeleteFileW(provvisorio.c_str());
    return ok;
}

bool Esportazione::ApriStampa(const std::wstring& htmlPath)
{
    const std::wstring par = L"--no-first-run --app=\"" + Url(htmlPath) + L"\"";
    for (const std::wstring& b : TrovaBrowser())
        if ((INT_PTR)ShellExecuteW(nullptr, L"open", b.c_str(), par.c_str(), nullptr, SW_SHOWNORMAL) > 32) return true;
    return false;
}
