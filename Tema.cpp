#include "Tema.h"
#include <commctrl.h>
#include <dwmapi.h>
#include <string>
#include <uxtheme.h>
#include <vssym32.h>
#include <windowsx.h>

#pragma comment(lib, "uxtheme.lib")
#pragma comment(lib, "dwmapi.lib")
#pragma comment(lib, "comctl32.lib")

namespace
{
    Tema::Scelta g_scelta = Tema::SISTEMA;
    bool         g_scuro = false;
    HBRUSH       g_sfondo = NULL, g_campo = NULL;
    const wchar_t* CHIAVE = L"Software\\FatturaElettronicaViewer";

    // Funzioni di uxtheme senza nome pubblico, usate dalle app di Windows per i menu scuri.
    // Esistono dalla 1903 (build 18362): se mancano si rinuncia solo ai menu scuri.
    typedef int  (WINAPI* FnModo)(int);
    typedef void (WINAPI* FnRinfresca)();
    typedef BOOL (WINAPI* FnConsenti)(HWND, BOOL);
    FnModo      g_modo = nullptr;
    FnRinfresca g_rinfresca = nullptr;
    FnConsenti  g_consenti = nullptr;

    DWORD BuildDiWindows()
    {
        typedef LONG (WINAPI* Fn)(OSVERSIONINFOW*);
        OSVERSIONINFOW v = { sizeof(v) };
        HMODULE m = GetModuleHandleW(L"ntdll.dll");
        Fn f = m ? (Fn)(void*)GetProcAddress(m, "RtlGetVersion") : nullptr;
        return f && f(&v) == 0 ? v.dwBuildNumber : 0;
    }

    bool ContrastoElevato()
    {
        HIGHCONTRASTW hc = { sizeof(hc) };
        return SystemParametersInfoW(SPI_GETHIGHCONTRAST, sizeof(hc), &hc, 0) && (hc.dwFlags & HCF_HIGHCONTRASTON);
    }

    bool SistemaScuro()
    {
        DWORD v = 1, n = sizeof(v);
        RegGetValueW(HKEY_CURRENT_USER, L"Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize",
                     L"AppsUseLightTheme", RRF_RT_REG_DWORD, nullptr, &v, &n);
        return v == 0;
    }

    BOOL CALLBACK ApplicaAlControllo(HWND h, LPARAM)
    {
        wchar_t classe[64] = L"";
        GetClassNameW(h, classe, 64);
        if (g_consenti) g_consenti(h, g_scuro);
        const LONG_PTR stile = GetWindowLongPtrW(h, GWL_STYLE) & BS_TYPEMASK;
        if (_wcsicmp(classe, WC_BUTTONW) == 0 && (stile == BS_AUTOCHECKBOX || stile == BS_CHECKBOX || stile == BS_GROUPBOX))
        {
            // Con il tema attivo il testo resterebbe nero: senza, vale il colore di WM_CTLCOLORSTATIC
            if (g_scuro) SetWindowTheme(h, L"", L"");
            else SetWindowTheme(h, nullptr, nullptr);
        }
        else if (_wcsicmp(classe, WC_COMBOBOXW) == 0)
        {
            SetWindowTheme(h, g_scuro ? L"DarkMode_CFD" : nullptr, nullptr);
            COMBOBOXINFO ci = { sizeof(ci) };
            if (GetComboBoxInfo(h, &ci) && ci.hwndList) SetWindowTheme(ci.hwndList, g_scuro ? L"DarkMode_Explorer" : nullptr, nullptr);
        }
        else if (_wcsicmp(classe, WC_BUTTONW) == 0 || _wcsicmp(classe, WC_LISTBOXW) == 0 || _wcsicmp(classe, WC_EDITW) == 0)
            SetWindowTheme(h, g_scuro ? L"DarkMode_Explorer" : nullptr, nullptr);
        else if (_wcsicmp(classe, L"SysLink") == 0)
        {
            LITEM it = {};
            it.mask = LIF_ITEMINDEX | LIF_STATE;
            it.stateMask = LIS_DEFAULTCOLORS;
            it.state = g_scuro ? LIS_DEFAULTCOLORS : 0;
            SendMessageW(h, LM_SETITEM, 0, (LPARAM)&it);
        }
        InvalidateRect(h, nullptr, TRUE);
        return TRUE;
    }

    LRESULT CALLBACK BarraDiStatoProc(HWND h, UINT m, WPARAM w, LPARAM l, UINT_PTR, DWORD_PTR)
    {
        if (!g_scuro) return DefSubclassProc(h, m, w, l);
        if (m == WM_ERASEBKGND) return 1;
        if (m != WM_PAINT) return DefSubclassProc(h, m, w, l);

        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        FillRect(dc, &rc, Tema::Sfondo());
        HPEN penna = CreatePen(PS_SOLID, 1, Tema::C(RGB(226, 232, 240)));
        HPEN vecchia = (HPEN)SelectObject(dc, penna);
        MoveToEx(dc, rc.left, rc.top, nullptr);
        LineTo(dc, rc.right, rc.top);
        HFONT font = (HFONT)SendMessageW(h, WM_GETFONT, 0, 0);
        HFONT fOld = font ? (HFONT)SelectObject(dc, font) : NULL;
        SetBkMode(dc, TRANSPARENT);
        SetTextColor(dc, Tema::C(RGB(30, 41, 59)));
        const int parti = (int)SendMessageW(h, SB_GETPARTS, 0, 0);
        for (int i = 0; i < parti; ++i)
        {
            RECT r;
            if (!SendMessageW(h, SB_GETRECT, i, (LPARAM)&r)) continue;
            std::wstring t(LOWORD(SendMessageW(h, SB_GETTEXTLENGTHW, i, 0)) + 1, L'\0');
            SendMessageW(h, SB_GETTEXTW, i, (LPARAM)&t[0]);
            if (i)
            {
                MoveToEx(dc, r.left - 1, r.top + 3, nullptr);
                LineTo(dc, r.left - 1, r.bottom - 3);
            }
            r.left += 6;
            DrawTextW(dc, t.c_str(), -1, &r, DT_SINGLELINE | DT_VCENTER | DT_END_ELLIPSIS | DT_NOPREFIX);
        }
        if (fOld) SelectObject(dc, fOld);
        SelectObject(dc, vecchia);
        DeleteObject(penna);
        EndPaint(h, &ps);
        return 0;
    }

    // Il suggerimento di una casella vuota ha un grigio fisso, illeggibile sullo scuro: lo si ridisegna
    LRESULT CALLBACK SuggerimentoProc(HWND h, UINT m, WPARAM w, LPARAM l, UINT_PTR, DWORD_PTR)
    {
        const LRESULT r = DefSubclassProc(h, m, w, l);
        if (m != WM_PAINT || !g_scuro || GetWindowTextLengthW(h)) return r;
        wchar_t testo[128] = L"";
        if (!SendMessageW(h, EM_GETCUEBANNER, (WPARAM)testo, 128)) return r;
        HideCaret(h);
        HDC dc = GetDC(h);
        RECT rc;
        GetClientRect(h, &rc);
        FillRect(dc, &rc, g_campo);
        SendMessageW(h, EM_GETRECT, 0, (LPARAM)&rc);
        HFONT font = (HFONT)SendMessageW(h, WM_GETFONT, 0, 0);
        HFONT prima = font ? (HFONT)SelectObject(dc, font) : NULL;
        SetBkMode(dc, TRANSPARENT);
        SetTextColor(dc, RGB(148, 163, 184));
        DrawTextW(dc, testo, -1, &rc, DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
        if (prima) SelectObject(dc, prima);
        ReleaseDC(h, dc);
        ShowCaret(h);
        return r;
    }

    // Messaggi con cui Windows chiede di disegnare la barra dei menu (non documentati, stabili da Vista in poi)
    const UINT WM_UAHDRAWMENU_ = 0x0091, WM_UAHDRAWMENUITEM_ = 0x0092;
    struct UahMenu { HMENU menu; HDC dc; DWORD flag; };
    struct UahVoce { int posizione; DWORD misure[8]; DWORD popup[5]; };
    struct UahDisegnaVoce { DRAWITEMSTRUCT dis; UahMenu um; UahVoce voce; };

    // Sotto la barra dei menu Windows lascia una riga chiara
    void CopriRiga(HWND h)
    {
        MENUBARINFO mbi = { sizeof(mbi) };
        if (!GetMenuBarInfo(h, OBJID_MENU, 0, &mbi)) return;
        RECT cli, fin;
        GetClientRect(h, &cli);
        MapWindowPoints(h, nullptr, (POINT*)&cli, 2);
        GetWindowRect(h, &fin);
        OffsetRect(&cli, -fin.left, -fin.top);
        RECT riga = { cli.left, cli.top - 1, cli.right, cli.top };
        HDC dc = GetWindowDC(h);
        FillRect(dc, &riga, Tema::Sfondo());
        ReleaseDC(h, dc);
    }
}

void Tema::Inizializza()
{
    DWORD v = 0, n = sizeof(v);
    if (RegGetValueW(HKEY_CURRENT_USER, CHIAVE, L"Tema", RRF_RT_REG_DWORD, nullptr, &v, &n) == ERROR_SUCCESS && v <= SCURO)
        g_scelta = (Scelta)v;
    if (BuildDiWindows() >= 18362)
        if (HMODULE m = LoadLibraryExW(L"uxtheme.dll", nullptr, LOAD_LIBRARY_SEARCH_SYSTEM32))
        {
            g_consenti = (FnConsenti)(void*)GetProcAddress(m, MAKEINTRESOURCEA(133));
            g_modo = (FnModo)(void*)GetProcAddress(m, MAKEINTRESOURCEA(135));
            g_rinfresca = (FnRinfresca)(void*)GetProcAddress(m, MAKEINTRESOURCEA(136));
        }
    g_scuro = true;   // costringe Aggiorna a creare i pennelli
    Aggiorna();
}

Tema::Scelta Tema::Scelto() { return g_scelta; }

void Tema::Imposta(Scelta s)
{
    g_scelta = s;
    const DWORD v = s;
    RegSetKeyValueW(HKEY_CURRENT_USER, CHIAVE, L"Tema", REG_DWORD, &v, sizeof(v));
}

bool Tema::Aggiorna()
{
    // Con il contrasto elevato di Windows si lascia il tema chiaro, che ne rispetta i colori nei controlli standard
    const bool nuovo = !ContrastoElevato() && (g_scelta == SCURO || (g_scelta == SISTEMA && SistemaScuro()));
    const bool cambiato = nuovo != g_scuro;
    if (!cambiato && g_sfondo) return false;
    g_scuro = nuovo;
    HBRUSH s = g_sfondo, c = g_campo;
    g_sfondo = CreateSolidBrush(C(RGB(248, 250, 252)));
    g_campo = CreateSolidBrush(C(RGB(255, 255, 255)));
    if (s) DeleteObject(s);
    if (c) DeleteObject(c);
    if (g_modo) g_modo(g_scuro ? 2 : 3);   // 2 = scuro, 3 = chiaro
    if (g_rinfresca) g_rinfresca();
    return cambiato;
}

bool Tema::Scuro() { return g_scuro; }
HBRUSH Tema::Sfondo() { return g_sfondo; }
HBRUSH Tema::Campo() { return g_campo; }

COLORREF Tema::C(COLORREF c)
{
    if (!g_scuro) return c;
    switch (c)
    {
    case RGB(248, 250, 252): return RGB(15, 23, 42);      // sfondo
    case RGB(255, 255, 255): return RGB(30, 41, 59);      // campi, righe
    case RGB(241, 245, 249): return RGB(51, 65, 85);      // pulsanti
    case RGB(226, 232, 240): return RGB(51, 65, 85);      // linee
    case RGB(203, 213, 225): return RGB(71, 85, 105);     // bordi
    case RGB(191, 219, 254): return RGB(51, 65, 85);      // cornice dei riquadri
    case RGB(219, 234, 254): return RGB(30, 58, 138);     // riga selezionata
    case RGB(30, 41, 59):    return RGB(226, 232, 240);   // testo
    case RGB(71, 85, 105):   return RGB(203, 213, 225);   // testo secondario
    case RGB(148, 163, 184): return RGB(148, 163, 184);   // testo disattivato, leggibile su entrambi
    }
    return c;
}

void Tema::ApplicaA(HWND h)
{
    const BOOL scuro = g_scuro;
    if (g_consenti) g_consenti(h, scuro);
    // 20 è DWMWA_USE_IMMERSIVE_DARK_MODE; nelle build di Windows 10 fino alla 1909 era 19
    if (FAILED(DwmSetWindowAttribute(h, 20, &scuro, sizeof(scuro)))) DwmSetWindowAttribute(h, 19, &scuro, sizeof(scuro));
    EnumChildWindows(h, ApplicaAlControllo, 0);
    // Ridisegna anche la barra del titolo
    SetWindowPos(h, nullptr, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
    RedrawWindow(h, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_ALLCHILDREN);
}

void Tema::ApplicaBarraDiStato(HWND b) { SetWindowSubclass(b, BarraDiStatoProc, 1, 0); }

void Tema::ApplicaSuggerimento(HWND h) { SetWindowSubclass(h, SuggerimentoProc, 2, 0); }

INT_PTR Tema::Dialogo(HWND h, UINT m, WPARAM w, LPARAM)
{
    switch (m)
    {
    case WM_INITDIALOG:
        ApplicaA(h);
        return 0;   // il dialogo prosegue con la propria inizializzazione
    case WM_CTLCOLORDLG:
    case WM_CTLCOLORSTATIC:
    case WM_CTLCOLORBTN:
        SetTextColor((HDC)w, C(RGB(30, 41, 59)));
        SetBkColor((HDC)w, C(RGB(248, 250, 252)));
        return (INT_PTR)g_sfondo;
    case WM_CTLCOLOREDIT:
    case WM_CTLCOLORLISTBOX:
        SetTextColor((HDC)w, C(RGB(30, 41, 59)));
        SetBkColor((HDC)w, C(RGB(255, 255, 255)));
        return (INT_PTR)g_campo;
    }
    return 0;
}

bool Tema::BarraMenu(HWND h, UINT m, WPARAM w, LPARAM l, LRESULT& esito)
{
    if (!g_scuro) return false;
    if (m == WM_UAHDRAWMENU_)
    {
        const UahMenu* u = (const UahMenu*)l;
        MENUBARINFO mbi = { sizeof(mbi) };
        RECT fin;
        if (!GetMenuBarInfo(h, OBJID_MENU, 0, &mbi) || !GetWindowRect(h, &fin)) return false;
        RECT r = mbi.rcBar;
        OffsetRect(&r, -fin.left, -fin.top);
        r.top -= 1;
        FillRect(u->dc, &r, g_sfondo);
        esito = 0;
        return true;
    }
    if (m == WM_UAHDRAWMENUITEM_)
    {
        UahDisegnaVoce* u = (UahDisegnaVoce*)l;
        wchar_t testo[128] = L"";
        MENUITEMINFOW mi = { sizeof(mi) };
        mi.fMask = MIIM_STRING;
        mi.dwTypeData = testo;
        mi.cch = 127;
        GetMenuItemInfoW(u->um.menu, u->voce.posizione, TRUE, &mi);
        const UINT s = u->dis.itemState;
        const bool evidenziata = (s & (ODS_HOTLIGHT | ODS_SELECTED)) != 0;
        HBRUSH b = CreateSolidBrush(evidenziata ? RGB(51, 65, 85) : C(RGB(248, 250, 252)));
        FillRect(u->um.dc, &u->dis.rcItem, b);
        DeleteObject(b);
        SetBkMode(u->um.dc, TRANSPARENT);
        SetTextColor(u->um.dc, (s & (ODS_INACTIVE | ODS_GRAYED | ODS_DISABLED)) ? RGB(148, 163, 184) : RGB(226, 232, 240));
        DrawTextW(u->um.dc, testo, -1, &u->dis.rcItem, DT_CENTER | DT_SINGLELINE | DT_VCENTER | ((s & ODS_NOACCEL) ? DT_HIDEPREFIX : 0));
        esito = 0;
        return true;
    }
    if (m == WM_NCPAINT || m == WM_NCACTIVATE)
    {
        esito = DefWindowProcW(h, m, w, l);
        CopriRiga(h);
        return true;
    }
    return false;
}
