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

std::wstring Esportazione::TrovaEdge()
{
    const wchar_t* percorsi[] = {
        L"%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe",
        L"%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe",
        L"%LocalAppData%\\Microsoft\\Edge\\Application\\msedge.exe" };
    for (const wchar_t* p : percorsi)
    {
        wchar_t b[MAX_PATH];
        ExpandEnvironmentStringsW(p, b, MAX_PATH);
        if (GetFileAttributesW(b) != INVALID_FILE_ATTRIBUTES) return b;
    }
    return L"";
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

bool Esportazione::CreaPdf(const std::wstring& htmlPath, const std::wstring& pdfPath, const std::wstring& temp,
                           const std::function<bool()>& continua)
{
    const std::wstring edge = TrovaEdge();
    if (edge.empty()) return false;

    // Si scrive prima nella cartella temporanea: a destinazione arriva solo un PDF completo
    const std::wstring provvisorio = temp + L"uscita.pdf";
    DeleteFileW(provvisorio.c_str());

    // Un profilo dedicato evita che un Edge già aperto prenda in carico la richiesta e la ignori
    std::wstring cmd = L"\"" + edge + L"\" --headless=new --disable-gpu --no-first-run --disable-extensions"
        L" --no-pdf-header-footer --user-data-dir=\"" + temp + L"edge\" --print-to-pdf=\"" + provvisorio +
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
    if (!CreateProcessW(edge.c_str(), &cmd[0], nullptr, nullptr, FALSE, CREATE_SUSPENDED | CREATE_NO_WINDOW,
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
        if (ok || (continua && !continua())) break;
        const ULONGLONG ora = GetTickCount64();
        if (!finito && WaitForSingleObject(pi.hProcess, 0) == WAIT_OBJECT_0) finito = ora;
        // Il primo processo di Edge può chiudersi poco prima che il file sia scritto
        if ((finito && ora - finito > 10000) || ora - inizio > 180000) break;
        Sleep(50);
    }
    if (job) CloseHandle(job);   // chiude anche tutti i processi figli di Edge
    else TerminateProcess(pi.hProcess, 0);
    WaitForSingleObject(pi.hProcess, 3000);
    CloseHandle(pi.hProcess);

    if (ok)
        ok = MoveFileExW(provvisorio.c_str(), pdfPath.c_str(), MOVEFILE_COPY_ALLOWED | MOVEFILE_REPLACE_EXISTING) != 0;
    DeleteFileW(provvisorio.c_str());
    return ok;
}

bool Esportazione::ApriStampa(const std::wstring& htmlPath)
{
    const std::wstring edge = TrovaEdge();
    if (edge.empty()) return false;
    const std::wstring par = L"--no-first-run --app=\"" + Url(htmlPath) + L"\"";
    return (INT_PTR)ShellExecuteW(nullptr, L"open", edge.c_str(), par.c_str(), nullptr, SW_SHOWNORMAL) > 32;
}
