// xmlRead.cpp : Definisce il punto di ingresso dell'applicazione.
//

#include "framework.h"
#include "FatturaView.h"
#include "FatturaElettronicaParser.h"
#include "FatturaViewer.h"
#include "PdfSigner.h"
#include "AutoUpdater.h"
#include "Esportazione.h"
#include "Tema.h"
#include <commdlg.h>
#include <shellapi.h>
#include <vector>
#include <string>
#include <algorithm>
#include <numeric>
#include <set>
#include <sstream>
#include <shlobj.h>
#include <shobjidl.h>
#include <shlwapi.h>
#include <commctrl.h>
#include <windowsx.h>  // Per GET_X_LPARAM e GET_Y_LPARAM
#include <wincrypt.h>  // Per le funzioni di decodifica P7M

// Helper to get last error message as a string
static std::wstring GetLastErrorAsString()
{
    DWORD errorMessageID = ::GetLastError();
    if (errorMessageID == 0) {
        return L"No error";
    }

    LPWSTR messageBuffer = nullptr;
    size_t size = FormatMessageW(
        FORMAT_MESSAGE_ALLOCATE_BUFFER | FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS,
        NULL, errorMessageID, MAKELANGID(LANG_NEUTRAL, SUBLANG_DEFAULT), (LPWSTR)&messageBuffer, 0, NULL);

    if (size == 0) {
        return L"Failed to format error message.";
    }

    std::wstring message(messageBuffer, size);
    LocalFree(messageBuffer);

    return message;
}

#pragma comment(lib, "crypt32.lib")
#pragma comment(lib, "comctl32.lib")
#pragma comment(lib, "shlwapi.lib")
#pragma comment(lib, "msimg32.lib")  // Per GradientFill

#define MAX_LOADSTRING 100
#define TOOLBAR_HEIGHT 60  // Aumentato per pulsanti più grandi

// Variabili globali:
HINSTANCE hInst;                                // istanza corrente
WCHAR szTitle[MAX_LOADSTRING];                  // Testo della barra del titolo
WCHAR szWindowClass[MAX_LOADSTRING];            // nome della classe della finestra principale
std::vector<FatturaInfo> g_fattureInfo;         // Informazioni dettagliate delle fatture
std::vector<int> g_listBoxToFatturaIndex;       // Mappa indice ListBox -> indice g_fattureInfo (-1 = intestazione)
int                 g_corrente = -1;            // Fattura mostrata (indice in g_fattureInfo)
std::vector<AllegatoInfo> g_allegati;           // Allegati della fattura mostrata
std::vector<std::wstring> g_daAprire;           // File ricevuti all'avvio
bool                g_occupato = false;         // Un'operazione lunga e' in corso
std::wstring g_extractPath;                     // Percorso di estrazione
std::wstring g_lastXsltPath;                    // Foglio di stile corrente
std::wstring g_appPath;                         // Percorso della cartella dell'applicazione
FatturaElettronicaParser* g_pParser = nullptr;  // Parser fatture
HWND g_hListBox = NULL;                         // ListBox per le fatture
HWND g_hMainWnd = NULL;                         // Finestra principale
HWND g_hBrowserWnd = NULL;                      // Finestra browser per visualizzazione
HWND g_hToolbar = NULL;                         // Toolbar
HWND g_hStatusBar = NULL;                       // Status bar
HWND g_hBtnPrev = NULL;                         // Pulsante navigazione precedente
HWND g_hBtnNext = NULL;                         // Pulsante navigazione successivo
HWND g_hBtnZoomIn = NULL;                       // Pulsante zoom in
HWND g_hBtnZoomOut = NULL;                      // Pulsante zoom out
HWND g_hLabelZoom = NULL;                       // Etichetta percentuale zoom
int  g_zoomLevel = 100;                         // Livello zoom corrente (50-200)
#define NAV_BAR_HEIGHT 40                        // Altezza barra navigazione sotto il browser
#define SEARCH_BAR_HEIGHT 36                     // Altezza casella di ricerca (più visibile)
HFONT g_hFontNormal = NULL;                     // Font normale per ListBox
HFONT g_hFontBold = NULL;                       // Font grassetto per intestazioni
HWND g_hOrdina = NULL;                          // Ordinamento dell'elenco
HWND g_hRiepilogo = NULL;                       // Conteggi sotto l'elenco
HFONT g_hFontEmoji = NULL;                      // Font per la graffetta degli allegati
HWND g_hSearchEdit = NULL;                      // Casella di ricerca per filtrare le fatture
std::wstring g_searchFilter;                    // Testo del filtro di ricerca corrente
HFONT g_hFontSearch = NULL;                     // Font più grande per la barra di ricerca

#define LARGHEZZA_SPUNTA 40                     // Zona sensibile della casella di spunta
#define LARGHEZZA_ORDINA 150
#define ALTEZZA_RIEPILOGO 24

#define APP_VERSION L"1.5.0"
#define APP_AUTHOR L"Roberto Ferri"

// Costanti per temi Windows 11 (alcune potrebbero non essere definite in vecchie versioni SDK)
#ifndef DWMWA_USE_IMMERSIVE_DARK_MODE
#define DWMWA_USE_IMMERSIVE_DARK_MODE 20
#endif

#ifndef DWMWA_WINDOW_CORNER_PREFERENCE
#define DWMWA_WINDOW_CORNER_PREFERENCE 33
#endif

#ifndef DWMWA_BORDER_COLOR
#define DWMWA_BORDER_COLOR 34
#endif

#ifndef DWMWA_CAPTION_COLOR
#define DWMWA_CAPTION_COLOR 35
#endif

#ifndef DWMWA_TEXT_COLOR
#define DWMWA_TEXT_COLOR 36
#endif

#ifndef DWMWA_MICA_EFFECT
#define DWMWA_MICA_EFFECT 1029
#endif


// Dichiarazioni con prototipo di funzioni incluse in questo modulo di codice:
ATOM                MyRegisterClass(HINSTANCE hInstance);
BOOL                InitInstance(HINSTANCE, int);
LRESULT CALLBACK    WndProc(HWND, UINT, WPARAM, LPARAM);
HICON CreateIconWithTransparentBackground(HINSTANCE hInst, int resId, COLORREF bgColor);
INT_PTR CALLBACK    About(HWND, UINT, WPARAM, LPARAM);
INT_PTR CALLBACK    StylesheetSelector(HWND, UINT, WPARAM, LPARAM);
INT_PTR CALLBACK    PdfSignConfigDialog(HWND, UINT, WPARAM, LPARAM);
INT_PTR CALLBACK    LicenseDialogProc(HWND, UINT, WPARAM, LPARAM);
void                OnOpenFile(HWND hWnd);
void                OnOpenPaths(HWND hWnd, const std::vector<std::wstring>& paths);
void                OnOpenFolder(HWND hWnd);
void                OnApplySpecificStylesheet(HWND hWnd, const std::wstring& nomeFile);
void                OnStampa(HWND hWnd);
void                OnSalvaPdfUnico(HWND hWnd);
void                OnSalvaPdfSeparati(HWND hWnd);
void                OnSalvaAllegati(HWND hWnd);
void                RiempiElenco();
void                AggiornaRiepilogo();
void                MostraRiga(int riga);
void                MostraFattura(int indice);
std::vector<int>    FattureScelte();
static int          FatturaDellaRiga(int riga);
static void         DisegnaRigaFattura(const DRAWITEMSTRUCT* d, const FatturaInfo& f);
static LRESULT CALLBACK ElencoProc(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
static void         SpuntaTutte(bool si);
static std::wstring DialogoFoglio(HWND hWnd);
static void         Sposta(int passo);
static void         ImpostaZoom(int livello);
static void         OnDropFiles(HWND hWnd, HDROP drop);
static void         OnApriAllegato(HWND hWnd, size_t indice);
static void         OnSalvaAllegato(HWND hWnd, size_t indice);
static int          EseguiDaRigaDiComando(const std::vector<std::wstring>& argomenti);
void                UpdateNavButtons();
std::wstring        GetTempExtractionPath();
std::wstring        OpenFileDialog(HWND hWnd, const WCHAR* filter, const WCHAR* title);
HWND                CreateToolbar(HWND hParent, HINSTANCE hInst);
std::wstring        GetApplicationPath();
void                LoadStylesheetPreference();
void                SaveStylesheetPreference(const std::wstring& path);
std::vector<std::wstring> GetStylesheetsFromResources();
std::wstring        GetResourcesPath();
void                ApplyModernWindowTheme(HWND hWnd);
void                ApplicaTema(HWND hWnd);
void                ClearFolderContents(const std::wstring& folderPath);
HICON               CreateIconWithTransparentBackground(HINSTANCE hInst, int resId, COLORREF bgColor);

int APIENTRY wWinMain(_In_ HINSTANCE hInstance,
                     _In_opt_ HINSTANCE hPrevInstance,
                     _In_ LPWSTR    lpCmdLine,
                     _In_ int       nCmdShow)
{
    UNREFERENCED_PARAMETER(hPrevInstance);
    UNREFERENCED_PARAMETER(lpCmdLine);

    // Inizializza il parser
    OleInitialize(NULL);
    g_extractPath = GetTempExtractionPath();
    g_appPath = GetApplicationPath();
    g_pParser = new FatturaElettronicaParser(g_extractPath);

    // Pre-crea il file welcome direttamente in %TEMP% (non in g_extractPath che viene svuotata ad ogni apertura ZIP)
    {
        WCHAR tempDir[MAX_PATH];
        GetTempPathW(MAX_PATH, tempDir);
        // Rimuovi eventuali file welcome residui da versioni precedenti
        std::wstring oldWelcome = std::wstring(tempDir) + L"FatturaView_welcome.html";
        DeleteFileW(oldWelcome.c_str());
    }




    // Carica la preferenza del foglio di stile
    LoadStylesheetPreference();
    Tema::Inizializza();

    // Inizializza Common Controls per la toolbar
    INITCOMMONCONTROLSEX icex;
    icex.dwSize = sizeof(INITCOMMONCONTROLSEX);
    icex.dwICC = ICC_BAR_CLASSES | ICC_PROGRESS_CLASS | ICC_STANDARD_CLASSES | ICC_LINK_CLASS;
    InitCommonControlsEx(&icex);

    // Inizializzare le stringhe globali
    LoadStringW(hInstance, IDS_APP_TITLE, szTitle, MAX_LOADSTRING);
    LoadStringW(hInstance, IDC_XMLREAD, szWindowClass, MAX_LOADSTRING);
    MyRegisterClass(hInstance);

    std::vector<std::wstring> argomenti;
    {
        int argc = 0;
        LPWSTR* argv = CommandLineToArgvW(GetCommandLineW(), &argc);
        for (int i = 1; argv && i < argc; i++) argomenti.push_back(argv[i]);
        LocalFree(argv);
    }
    auto chiudi = [] {
        delete g_pParser;
        g_pParser = nullptr;
        ClearFolderContents(g_extractPath);
        RemoveDirectoryW(g_extractPath.c_str());
        OleUninitialize();
    };
    if (!argomenti.empty() && (argomenti[0] == L"--pdf" || argomenti[0] == L"--elenco"))
    {
        const int esito = EseguiDaRigaDiComando(argomenti);
        chiudi();
        return esito;
    }

    // Eseguire l'inizializzazione dall'applicazione:
    if (!InitInstance (hInstance, nCmdShow))
    {
        return FALSE;
    }

    HACCEL hAccelTable = LoadAccelerators(hInstance, MAKEINTRESOURCE(IDC_XMLREAD));

    {
        // Converte subito un'eventuale password salvata in chiaro dalle versioni precedenti
        PdfSignConfig firma;
        PdfSigner::LoadConfig(firma);
    }

    // File passati all'avvio (per esempio con "Apri con"): si aprono a finestra pronta
    if (!argomenti.empty())
    {
        g_daAprire = argomenti;
        PostMessage(g_hMainWnd, WM_APP_APRI, 0, 0);
    }

    MSG msg;

    // Ciclo di messaggi principale:
    while (GetMessage(&msg, nullptr, 0, 0))
    {
        if (!TranslateAccelerator(g_hMainWnd, hAccelTable, &msg))
        {
            TranslateMessage(&msg);
            DispatchMessage(&msg);
        }
    }

    chiudi();

    return (int) msg.wParam;
}

//
//  FUNZIONE: MyRegisterClass()
//
//  SCOPO: Registra la classe di finestre.
//
ATOM MyRegisterClass(HINSTANCE hInstance)
{
    WNDCLASSEXW wcex;

    wcex.cbSize = sizeof(WNDCLASSEX);

    wcex.style          = CS_HREDRAW | CS_VREDRAW;
    wcex.lpfnWndProc    = WndProc;
    wcex.cbClsExtra     = 0;
    wcex.cbWndExtra     = 0;
    wcex.hInstance      = hInstance;
    wcex.hIcon          = LoadIcon(hInstance, MAKEINTRESOURCE(IDI_XMLREAD));
    wcex.hCursor        = LoadCursor(nullptr, IDC_ARROW);
    wcex.hbrBackground  = Tema::Sfondo(); // Sfondo Slate 50
    wcex.lpszMenuName   = MAKEINTRESOURCEW(IDC_XMLREAD);
    wcex.lpszClassName  = szWindowClass;
    wcex.hIconSm        = LoadIcon(wcex.hInstance, MAKEINTRESOURCE(IDI_SMALL));

    return RegisterClassExW(&wcex);
}

//
//   FUNZIONE: InitInstance(HINSTANCE, int)
//
//   SCOPO: Salva l'handle di istanza e crea la finestra principale
//
//   COMMENTI:
//
//        In questa funzione l'handle di istanza viene salvato in una variabile globale e
//        viene creata e visualizzata la finestra principale del programma.
//
BOOL InitInstance(HINSTANCE hInstance, int nCmdShow)
{
   hInst = hInstance; // Archivia l'handle di istanza nella variabile globale

   HWND hWnd = CreateWindowW(szWindowClass, szTitle, WS_OVERLAPPEDWINDOW,
      CW_USEDEFAULT, 0, 1200, 700, nullptr, nullptr, hInstance, nullptr);

   if (!hWnd)
   {
      return FALSE;
   }

   g_hMainWnd = hWnd;

   // Crea font per la ListBox (owner-drawn) - Più grande per migliore leggibilità
   g_hFontNormal = CreateFont(
      18, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
      DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
      CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
      L"Segoe UI");

   g_hFontBold = CreateFont(
      19, 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
      DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
      CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
      L"Segoe UI");

   // Font più grande per la barra di ricerca
   g_hFontSearch = CreateFont(
      22, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
      DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
      CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
      L"Segoe UI");

   g_hFontEmoji = CreateFont(
      16, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
      DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
      CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
      L"Segoe UI Emoji");


   // Crea la toolbar
   g_hToolbar = CreateToolbar(hWnd, hInstance);

   // Replace application icon with transparent background version if possible
   // The actual implementation is in a separate helper to avoid defining functions inside wWinMain
   HICON hAppIcon = CreateIconWithTransparentBackground(hInstance, IDI_XMLREAD, RGB(59, 130, 246));
   if (hAppIcon)
   {
       SendMessageW(hWnd, WM_SETICON, ICON_BIG, (LPARAM)hAppIcon);
       SendMessageW(hWnd, WM_SETICON, ICON_SMALL, (LPARAM)hAppIcon);
   }

   // Icona allegato disegnata dinamicamente nel WM_DRAWITEM (no bitmap creata qui)

   // Crea la status bar
   g_hStatusBar = CreateWindowEx(0, STATUSCLASSNAME, NULL,
       WS_CHILD | WS_VISIBLE | SBARS_SIZEGRIP,
       0, 0, 0, 0,
       hWnd, (HMENU)IDC_STATUSBAR, hInstance, NULL);

   if (g_hStatusBar)
   {
       // Configura le parti della status bar (3 sezioni)
       int parts[] = { 570, 760, -1 };
       SendMessage(g_hStatusBar, SB_SETPARTS, 3, (LPARAM)parts);

       // Testo nelle sezioni
       SendMessage(g_hStatusBar, SB_SETTEXT, 0, (LPARAM)L"Pronto");
        std::wstring authorInfo = std::wstring(L"Autore: ") + APP_AUTHOR;
        SendMessage(g_hStatusBar, SB_SETTEXT, 1, (LPARAM)authorInfo.c_str());
        std::wstring versionInfo = std::wstring(L"Versione ") + APP_VERSION + L"  -  www.fatturaview.it";
        SendMessage(g_hStatusBar, SB_SETTEXT, 2, (LPARAM)versionInfo.c_str());
   }

   // Ottieni dimensioni area client
   RECT rcClient;
   GetClientRect(hWnd, &rcClient);

   // Ottieni altezza status bar
   RECT rcStatus;
   GetWindowRect(g_hStatusBar, &rcStatus);
   int statusHeight = rcStatus.bottom - rcStatus.top;

   int leftPanelWidth = 550;
   int margin = 20;  // Margine uniforme per design allineato
   int topOffset = TOOLBAR_HEIGHT + margin;

   // Crea la casella di ricerca per filtrare le fatture (stile web, senza bordo 3D)
   g_hSearchEdit = CreateWindowExW(0, L"EDIT", NULL,
      WS_CHILD | WS_VISIBLE | ES_LEFT | ES_AUTOHSCROLL,
      margin + 1, topOffset + 1,
      leftPanelWidth - LARGHEZZA_ORDINA - 10, SEARCH_BAR_HEIGHT - 2,
      hWnd, (HMENU)IDC_SEARCH_EDIT, hInstance, NULL);
   if (g_hSearchEdit)
   {
      if (g_hFontSearch)
          SendMessage(g_hSearchEdit, WM_SETFONT, (WPARAM)g_hFontSearch, TRUE);
      SendMessage(g_hSearchEdit, EM_SETCUEBANNER, TRUE, (LPARAM)L"\U0001F50D  Cerca nome, numero, data, importo...");
   }

   g_hOrdina = CreateWindowExW(0, L"COMBOBOX", NULL,
      WS_CHILD | WS_VISIBLE | WS_TABSTOP | CBS_DROPDOWNLIST,
      margin + leftPanelWidth - LARGHEZZA_ORDINA, topOffset + 4, LARGHEZZA_ORDINA, 240,
      hWnd, (HMENU)IDC_ORDINA, hInstance, NULL);
   SendMessage(g_hOrdina, WM_SETFONT, (WPARAM)g_hFontNormal, TRUE);
   for (const wchar_t* t : { L"Per fornitore", L"Per data", L"Per numero", L"Per importo", L"Per cliente" })
       SendMessageW(g_hOrdina, CB_ADDSTRING, 0, (LPARAM)t);
   SendMessage(g_hOrdina, CB_SETCURSEL, 0, 0);

   g_hRiepilogo = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_VISIBLE | SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX,
      margin, 0, leftPanelWidth, ALTEZZA_RIEPILOGO, hWnd, NULL, hInstance, NULL);
   SendMessage(g_hRiepilogo, WM_SETFONT, (WPARAM)g_hFontNormal, TRUE);

   int listTopOffset = topOffset + SEARCH_BAR_HEIGHT + 4;

   // Crea una ListBox per mostrare le fatture (pannello sinistro) - stile web piatto
   g_hListBox = CreateWindowExW(0, L"LISTBOX", NULL,
      WS_CHILD | WS_VISIBLE | WS_VSCROLL | LBS_NOTIFY | LBS_EXTENDEDSEL | LBS_OWNERDRAWVARIABLE | LBS_HASSTRINGS | LBS_NOINTEGRALHEIGHT | WS_TABSTOP,
      margin + 1, listTopOffset + 1,
      leftPanelWidth - 2, 
      rcClient.bottom - listTopOffset - margin - statusHeight - 2,
      hWnd, (HMENU)IDC_LISTBOX_FATTURE, hInstance, NULL);

   // Per owner-draw variabile impostiamo altezza per singolo elemento dinamicamente

   if (g_hListBox)
       SetWindowSubclass(g_hListBox, ElencoProc, 0, 0);

   // Crea il controllo browser per visualizzazione (pannello destro, ridotto per la nav bar)
   int browserWidth = rcClient.right - leftPanelWidth - 3 * margin;
   int browserHeight = rcClient.bottom - topOffset - margin - statusHeight - NAV_BAR_HEIGHT;
   g_hBrowserWnd = FatturaViewer::CreateBrowserControl(hWnd, hInstance,
      leftPanelWidth + 2 * margin, topOffset,
      browserWidth, browserHeight);

   // Crea i pulsanti di navigazione e zoom a piè di pagina del browser
   // Layout: [◄ Prec] [Succ ►]  [−] [100%] [+]
   // Larghezza totale: 125 + 10 + 125 + 15 + 28 + 5 + 55 + 5 + 28 = 396px
   int navY = topOffset + browserHeight + (NAV_BAR_HEIGHT - 30) / 2;
   int navBaseX = leftPanelWidth + 2 * margin + (browserWidth - 396) / 2;
   g_hBtnPrev = CreateWindowExW(0, L"BUTTON", L"\u25C4 Fattura Prec",
      WS_CHILD | WS_VISIBLE | BS_OWNERDRAW | WS_DISABLED,
      navBaseX, navY, 125, 30,
      hWnd, (HMENU)IDM_PREV_FATTURA, hInstance, NULL);
   g_hBtnNext = CreateWindowExW(0, L"BUTTON", L"Fattura Succ \u25BA",
      WS_CHILD | WS_VISIBLE | BS_OWNERDRAW | WS_DISABLED,
      navBaseX + 135, navY, 125, 30,
      hWnd, (HMENU)IDM_NEXT_FATTURA, hInstance, NULL);
   g_hBtnZoomOut = CreateWindowExW(0, L"BUTTON", L"\u2212",
      WS_CHILD | WS_VISIBLE | BS_OWNERDRAW,
      navBaseX + 275, navY, 28, 30,
      hWnd, (HMENU)IDM_ZOOM_OUT, hInstance, NULL);
   g_hLabelZoom = CreateWindowExW(0, L"STATIC", L"100%",
      WS_CHILD | WS_VISIBLE | SS_CENTER | SS_CENTERIMAGE,
      navBaseX + 308, navY, 55, 30,
      hWnd, (HMENU)IDC_ZOOM_LABEL, hInstance, NULL);
   g_hBtnZoomIn = CreateWindowExW(0, L"BUTTON", L"+",
      WS_CHILD | WS_VISIBLE | BS_OWNERDRAW,
      navBaseX + 368, navY, 28, 30,
      hWnd, (HMENU)IDM_ZOOM_IN, hInstance, NULL);

   // Imposta font moderno sui pulsanti di navigazione e zoom
   if (g_hFontNormal)
   {
      SendMessage(g_hBtnPrev, WM_SETFONT, (WPARAM)g_hFontNormal, TRUE);
      SendMessage(g_hBtnNext, WM_SETFONT, (WPARAM)g_hFontNormal, TRUE);
      SendMessage(g_hBtnZoomIn, WM_SETFONT, (WPARAM)g_hFontNormal, TRUE);
      SendMessage(g_hBtnZoomOut, WM_SETFONT, (WPARAM)g_hFontNormal, TRUE);
      SendMessage(g_hLabelZoom, WM_SETFONT, (WPARAM)g_hFontNormal, TRUE);
   }

   // Verifica che il browser sia stato creato
   if (!g_hBrowserWnd)
   {
       MessageBoxW(hWnd, L"Impossibile creare il controllo browser!", L"Errore", MB_OK | MB_ICONERROR);
   }
   else
   {
       // Usa un timer per navigare dopo che la finestra è completamente inizializzata
       SetTimer(hWnd, 1, 100, NULL); // Timer ID 1, 100ms delay
   }

   // Il trascinamento vale su tutta la finestra, elenco e anteprima compresi
   DragAcceptFiles(hWnd, TRUE);

   // Applica tema moderno Windows 11
   Tema::ApplicaBarraDiStato(g_hStatusBar);
   Tema::ApplicaA(hWnd);
   ApplyModernWindowTheme(hWnd);
   AggiornaRiepilogo();

   // Controlla aggiornamenti in background all'avvio
   AutoUpdater::CheckInBackground(hWnd, APP_VERSION);

   ShowWindow(hWnd, SW_SHOWMAXIMIZED);
   UpdateWindow(hWnd);

   return TRUE;
}

//
//  FUNZIONE: WndProc(HWND, UINT, WPARAM, LPARAM)
//
//  SCOPO: Elabora i messaggi per la finestra principale.
//
//  WM_COMMAND  - elabora il menu dell'applicazione
//  WM_PAINT    - Disegna la finestra principale
//  WM_DESTROY  - inserisce un messaggio di uscita e restituisce un risultato
//
//
LRESULT CALLBACK WndProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam)
{
    if (LRESULT esito = 0; Tema::BarraMenu(hWnd, message, wParam, lParam, esito))
        return esito;

    switch (message)
    {
    case WM_DRAWITEM:
        {
            // Disegna gli elementi della ListBox con colori personalizzati
            LPDRAWITEMSTRUCT pDIS = (LPDRAWITEMSTRUCT)lParam;

            if (pDIS->CtlID == IDC_LISTBOX_FATTURE)
            {
                if (pDIS->itemID == (UINT)-1)
                    return TRUE;
                const int indiceFattura = FatturaDellaRiga((int)pDIS->itemID);
                if (indiceFattura >= 0 && indiceFattura < (int)g_fattureInfo.size())
                {
                    DisegnaRigaFattura(pDIS, g_fattureInfo[indiceFattura]);
                    return TRUE;
                }

                // Intestazione del gruppo: sfumatura blu
                const int textLen = (int)SendMessageW(pDIS->hwndItem, LB_GETTEXTLEN, pDIS->itemID, 0);
                if (textLen == LB_ERR)
                    return TRUE;
                std::wstring itemText(textLen + 1, L'\0');
                SendMessageW(pDIS->hwndItem, LB_GETTEXT, pDIS->itemID, (LPARAM)itemText.data());
                TRIVERTEX vertex[2] = {
                    { pDIS->rcItem.left, pDIS->rcItem.top, 0x3B00, 0x8200, 0xF600, 0 },       // RGB(59, 130, 246)
                    { pDIS->rcItem.right, pDIS->rcItem.bottom, 0x1D00, 0x4E00, 0xD800, 0 } };  // RGB(29, 78, 216)
                GRADIENT_RECT gRect = { 0, 1 };
                GradientFill(pDIS->hDC, vertex, 2, &gRect, 1, GRADIENT_FILL_RECT_H);
                RECT rcText = pDIS->rcItem;
                rcText.left += 10;
                rcText.right -= 8;
                SetBkMode(pDIS->hDC, TRANSPARENT);
                SetTextColor(pDIS->hDC, RGB(255, 255, 255));
                HFONT hOldFont = (HFONT)SelectObject(pDIS->hDC, g_hFontBold);
                DrawTextW(pDIS->hDC, itemText.c_str(), -1, &rcText, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
                SelectObject(pDIS->hDC, hOldFont);
                return TRUE;
            }

            // Owner-draw per pulsanti navigazione/zoom stile web
            if (pDIS->CtlType == ODT_BUTTON)
            {
                bool isDisabled = (pDIS->itemState & ODS_DISABLED) != 0;
                bool isPressed = (pDIS->itemState & ODS_SELECTED) != 0;
                bool isFocused = (pDIS->itemState & ODS_FOCUS) != 0;

                COLORREF bgColor, textColor, borderColor;
                int btnId = pDIS->CtlID;

                if (btnId == IDM_PREV_FATTURA || btnId == IDM_NEXT_FATTURA)
                {
                    // Pulsanti navigazione: pillola blue
                    if (isDisabled)
                    {
                        bgColor = Tema::C(RGB(226, 232, 240));    // Slate 200
                        textColor = Tema::C(RGB(148, 163, 184));  // Slate 400
                        borderColor = Tema::C(RGB(203, 213, 225));
                    }
                    else if (isPressed)
                    {
                        bgColor = RGB(29, 78, 216);      // Blue 700
                        textColor = RGB(255, 255, 255);
                        borderColor = RGB(30, 64, 175);
                    }
                    else
                    {
                        bgColor = RGB(59, 130, 246);     // Blue 500
                        textColor = RGB(255, 255, 255);
                        borderColor = RGB(37, 99, 235);
                    }
                }
                else
                {
                    // Pulsanti zoom: pillola grigia
                    if (isDisabled)
                    {
                        bgColor = Tema::C(RGB(241, 245, 249));
                        textColor = Tema::C(RGB(148, 163, 184));
                        borderColor = Tema::C(RGB(226, 232, 240));
                    }
                    else if (isPressed)
                    {
                        bgColor = Tema::C(RGB(203, 213, 225));
                        textColor = Tema::C(RGB(30, 41, 59));
                        borderColor = Tema::C(RGB(148, 163, 184));
                    }
                    else
                    {
                        bgColor = Tema::C(RGB(241, 245, 249));    // Slate 100
                        textColor = Tema::C(RGB(30, 41, 59));
                        borderColor = Tema::C(RGB(203, 213, 225)); // Slate 300
                    }
                }

                // Sfondo con angoli arrotondati
                HBRUSH hBg = CreateSolidBrush(bgColor);
                HPEN hBorder = CreatePen(PS_SOLID, 1, borderColor);
                HBRUSH hOldBr = (HBRUSH)SelectObject(pDIS->hDC, hBg);
                HPEN hOldPn = (HPEN)SelectObject(pDIS->hDC, hBorder);
                RoundRect(pDIS->hDC, pDIS->rcItem.left, pDIS->rcItem.top,
                    pDIS->rcItem.right, pDIS->rcItem.bottom, 12, 12);
                SelectObject(pDIS->hDC, hOldPn);
                SelectObject(pDIS->hDC, hOldBr);
                DeleteObject(hBorder);
                DeleteObject(hBg);

                // Testo centrato
                SetBkMode(pDIS->hDC, TRANSPARENT);
                SetTextColor(pDIS->hDC, textColor);
                HFONT hOldFont = (HFONT)SelectObject(pDIS->hDC, g_hFontNormal);
                WCHAR btnText[64] = {};
                GetWindowTextW(pDIS->hwndItem, btnText, 64);
                DrawTextW(pDIS->hDC, btnText, -1, &pDIS->rcItem,
                    DT_CENTER | DT_VCENTER | DT_SINGLELINE);
                SelectObject(pDIS->hDC, hOldFont);

                return TRUE;
            }
        }
        break;
    case WM_MEASUREITEM:
        {
            MEASUREITEMSTRUCT* m = (MEASUREITEMSTRUCT*)lParam;
            if (m->CtlID == IDC_LISTBOX_FATTURE)
            {
                m->itemHeight = FatturaDellaRiga((int)m->itemID) >= 0 ? 58 : 32;
                return TRUE;
            }
        }
        break;
    case WM_SETTINGCHANGE:
        // Windows ha cambiato tema (o contrasto): vale subito, senza riavviare
        if (Tema::Aggiorna())
            ApplicaTema(hWnd);
        break;
    case WM_CTLCOLORLISTBOX:
        if (Tema::Scuro())
            return (LRESULT)Tema::Dialogo(hWnd, message, wParam, lParam);
        break;
    case WM_INITMENUPOPUP:
        CheckMenuRadioItem(GetMenu(hWnd), IDM_TEMA_SISTEMA, IDM_TEMA_SCURO, IDM_TEMA_SISTEMA + Tema::Scelto(), MF_BYCOMMAND);
        break;
    case WM_DROPFILES:
        OnDropFiles(hWnd, (HDROP)wParam);
        break;
    case WM_APP_APRI:
        {
            const std::vector<std::wstring> p = std::move(g_daAprire);
            g_daAprire.clear();
            OnOpenPaths(hWnd, p);
        }
        break;
    case WM_APP_ALLEGATO:
        if (wParam) OnSalvaAllegato(hWnd, (size_t)lParam);
        else OnApriAllegato(hWnd, (size_t)lParam);
        break;
    case WM_NOTIFY:
        {
            LPNMHDR pnmh = (LPNMHDR)lParam;
            // Toolbar custom draw: sfondo piatto stile web
            if (pnmh->hwndFrom == g_hToolbar && pnmh->code == NM_CUSTOMDRAW)
            {
                LPNMTBCUSTOMDRAW pcd = (LPNMTBCUSTOMDRAW)lParam;
                switch (pcd->nmcd.dwDrawStage)
                {
                case CDDS_PREPAINT:
                    {
                        // Disegna sfondo toolbar personalizzato
                        RECT rc;
                        GetClientRect(g_hToolbar, &rc);
                        HBRUSH hBr = CreateSolidBrush(Tema::C(RGB(248, 250, 252)));
                        FillRect(pcd->nmcd.hdc, &rc, hBr);
                        DeleteObject(hBr);
                        // Linea sottile di separazione inferiore
                        HPEN hPen = CreatePen(PS_SOLID, 1, Tema::C(RGB(226, 232, 240)));
                        HPEN hOld = (HPEN)SelectObject(pcd->nmcd.hdc, hPen);
                        MoveToEx(pcd->nmcd.hdc, rc.left, rc.bottom - 1, NULL);
                        LineTo(pcd->nmcd.hdc, rc.right, rc.bottom - 1);
                        SelectObject(pcd->nmcd.hdc, hOld);
                        DeleteObject(hPen);
                        return CDRF_NOTIFYITEMDRAW;
                    }
                case CDDS_ITEMPREPAINT:
                    {
                        // Sfondo trasparente per i singoli bottoni
                        pcd->clrBtnFace = Tema::C(RGB(248, 250, 252));
                        pcd->clrText = (pcd->nmcd.uItemState & CDIS_DISABLED) ? RGB(148, 163, 184) : Tema::C(RGB(30, 41, 59));
                        if (Tema::Scuro())
                        {
                            // L'evidenziazione standard e' chiara: la si sostituisce
                            if (pcd->nmcd.uItemState & (CDIS_HOT | CDIS_SELECTED))
                            {
                                HBRUSH b = CreateSolidBrush(RGB(51, 65, 85));
                                FillRect(pcd->nmcd.hdc, &pcd->nmcd.rc, b);
                                DeleteObject(b);
                            }
                            return TBCDRF_USECDCOLORS | TBCDRF_NOBACKGROUND | TBCDRF_NOEDGES | TBCDRF_NOOFFSET;
                        }
                        return TBCDRF_USECDCOLORS;
                    }
                }
                return CDRF_DODEFAULT;
            }
        }
        break;
    case WM_MOUSEWHEEL:
        {
            // Forward mouse wheel to the left listbox when cursor is over it
            if (g_hListBox)
            {
                // lParam contains screen coordinates of the cursor
                POINT pt;
                pt.x = GET_X_LPARAM(lParam);
                pt.y = GET_Y_LPARAM(lParam);

                // Convert listbox rect to screen coordinates and test
                RECT rcLB;
                GetWindowRect(g_hListBox, &rcLB);

                if (PtInRect(&rcLB, pt))
                {
                    int z = GET_WHEEL_DELTA_WPARAM(wParam);
                    int lines = abs(z) / WHEEL_DELTA;
                    if (lines < 1) lines = 1;
                    WPARAM action = (z > 0) ? SB_LINEUP : SB_LINEDOWN;
                    for (int i = 0; i < lines; ++i)
                    {
                        SendMessage(g_hListBox, WM_VSCROLL, MAKELONG(action, 0), 0);
                    }
                    return 0;
                }
            }
        }
        break;
    case WM_TIMER:
        {
            if (wParam == 1) // Timer per il caricamento del welcome
            {
                KillTimer(hWnd, 1);

                if (g_hBrowserWnd && g_corrente < 0)
                {
                    FatturaViewer::ShowWelcomePage(g_hBrowserWnd);
                }
            }
        }
        break;
    case WM_COMMAND:
        {
            int wmId = LOWORD(wParam);
            switch (wmId)
            {
            case IDM_ABOUT:
                DialogBox(hInst, MAKEINTRESOURCE(IDD_ABOUTBOX), hWnd, About);
                break;
            case IDM_SHOW_LICENSE:
                DialogBox(hInst, MAKEINTRESOURCE(IDD_LICENSE_DIALOG), hWnd, LicenseDialogProc);
                break;
            case IDM_CHECK_UPDATES:
                {
                    HCURSOR hOld = SetCursor(LoadCursor(NULL, IDC_WAIT));
                    UpdateInfo info;
                    bool ok = AutoUpdater::CheckForUpdates(APP_VERSION, info);
                    SetCursor(hOld);
                    if (ok && info.updateAvailable)
                        AutoUpdater::ShowUpdateDialog(hWnd, info, APP_VERSION);
                    else if (ok)
                        AutoUpdater::ShowNoUpdateDialog(hWnd, APP_VERSION);
                    else
                        MessageBoxW(hWnd, L"Impossibile contattare il server.\nVerifica la connessione internet.", L"Errore", MB_OK | MB_ICONWARNING);
                }
                break;
            case IDM_EXIT:
                DestroyWindow(hWnd);
                break;
            case IDM_OPEN_ZIP:
                OnOpenFile(hWnd);
                break;
            case IDM_APRI_CARTELLA:
                OnOpenFolder(hWnd);
                break;
            case IDM_PREV_FATTURA:
                Sposta(-1);
                break;
            case IDM_NEXT_FATTURA:
                Sposta(1);
                break;
            case IDM_ZOOM_IN:
                ImpostaZoom(g_zoomLevel + 10);
                break;
            case IDM_ZOOM_OUT:
                ImpostaZoom(g_zoomLevel - 10);
                break;
            case IDM_ZOOM_NORMALE:
                ImpostaZoom(100);
                break;
            case IDM_APPLY_MINISTERO:
                OnApplySpecificStylesheet(hWnd, L"FoglioStileMinistero.xsl");
                break;
            case IDM_APPLY_ASSOSOFTWARE:
                OnApplySpecificStylesheet(hWnd, L"FoglioStileAssoSoftware.xsl");
                break;
            case IDM_PRINT_SELECTED:
                OnStampa(hWnd);
                break;
            case IDM_PDF_UNICO:
                OnSalvaPdfUnico(hWnd);
                break;
            case IDM_PDF_SEPARATI:
                OnSalvaPdfSeparati(hWnd);
                break;
            case IDM_SALVA_ALLEGATI:
                OnSalvaAllegati(hWnd);
                break;
            case IDM_SPUNTA_TUTTE:
                SpuntaTutte(true);
                break;
            case IDM_SPUNTA_NESSUNA:
                SpuntaTutte(false);
                break;
            case IDM_PDF_SIGN_CONFIG:
                DialogBox(hInst, MAKEINTRESOURCE(IDD_PDF_SIGN_CONFIG), hWnd, PdfSignConfigDialog);
                break;
            case IDM_TEMA_SISTEMA:
            case IDM_TEMA_CHIARO:
            case IDM_TEMA_SCURO:
                Tema::Imposta((Tema::Scelta)(LOWORD(wParam) - IDM_TEMA_SISTEMA));
                if (Tema::Aggiorna())
                    ApplicaTema(hWnd);
                break;
            case IDM_CERCA:
                SetFocus(g_hSearchEdit);
                SendMessage(g_hSearchEdit, EM_SETSEL, 0, -1);
                break;
            case IDC_ORDINA:
                if (HIWORD(wParam) == CBN_SELCHANGE)
                    RiempiElenco();
                break;
            case IDM_SETTINGS_SELECT_STYLESHEET:
            {
                const std::wstring foglio = DialogoFoglio(hWnd);
                if (!foglio.empty())
                {
                    g_lastXsltPath = foglio;
                    SaveStylesheetPreference(foglio);
                    MostraFattura(g_corrente);
                }
                break;
            }
            case IDC_SEARCH_EDIT:
                if (HIWORD(wParam) == EN_CHANGE)
                {
                    // L'utente ha digitato nella casella di ricerca: aggiorna il filtro
                    WCHAR buf[256] = {};
                    GetWindowTextW(g_hSearchEdit, buf, 256);
                    g_searchFilter = buf;
                    RiempiElenco();
                }
                break;
            case IDC_LISTBOX_FATTURE:
                if (HIWORD(wParam) == LBN_SELCHANGE)
                {
                    // Si mostra l'ultima riga toccata, anche con piu' fatture selezionate
                    const int riga = (int)SendMessage(g_hListBox, LB_GETCARETINDEX, 0, 0);
                    if (SendMessage(g_hListBox, LB_GETSEL, riga, 0) > 0 && FatturaDellaRiga(riga) != g_corrente)
                        MostraRiga(riga);
                    AggiornaRiepilogo();
                }
                break;
            default:
                return DefWindowProc(hWnd, message, wParam, lParam);
            }
        }
        break;
    case WM_CONTEXTMENU:
        {
            // Gestisce il menu contestuale sulla ListBox
            HWND hWndContext = (HWND)wParam;
            int xPos = GET_X_LPARAM(lParam);
            int yPos = GET_Y_LPARAM(lParam);

            // Verifica se il click è sulla ListBox delle fatture
            if (hWndContext == g_hListBox)
            {
                if (xPos == -1 && yPos == -1) // aperto da tastiera
                {
                    RECT r;
                    SendMessage(g_hListBox, LB_GETITEMRECT, SendMessage(g_hListBox, LB_GETCARETINDEX, 0, 0), (LPARAM)&r);
                    POINT p = { r.left + LARGHEZZA_SPUNTA, r.bottom };
                    ClientToScreen(g_hListBox, &p);
                    xPos = p.x;
                    yPos = p.y;
                }
                const size_t n = FattureScelte().size();
                if (n == 0)
                    break;
                const std::wstring quante = n == 1 ? L"fattura" : std::to_wstring(n) + L" fatture";

                HMENU hMenu = CreatePopupMenu();
                AppendMenuW(hMenu, MF_STRING, IDM_APPLY_MINISTERO, L"Visualizza con foglio Ministero");
                AppendMenuW(hMenu, MF_STRING, IDM_APPLY_ASSOSOFTWARE, L"Visualizza con foglio Assosoftware");
                AppendMenuW(hMenu, MF_STRING, IDM_SETTINGS_SELECT_STYLESHEET, L"Cambia foglio di stile...");
                AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);
                AppendMenuW(hMenu, MF_STRING, IDM_PRINT_SELECTED, (L"Stampa " + quante + L"...").c_str());
                AppendMenuW(hMenu, MF_STRING, IDM_PDF_UNICO, (L"Salva " + quante + L" in PDF...").c_str());
                if (n > 1) AppendMenuW(hMenu, MF_STRING, IDM_PDF_SEPARATI, L"Salva un PDF per ogni fattura...");
                AppendMenuW(hMenu, MF_STRING, IDM_SALVA_ALLEGATI, L"Salva allegati...");
                AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);
                AppendMenuW(hMenu, MF_STRING, IDM_SPUNTA_TUTTE, L"Spunta tutte");
                AppendMenuW(hMenu, MF_STRING, IDM_SPUNTA_NESSUNA, L"Togli tutte le spunte");

                // Mostra il menu e ottieni la selezione
                int cmd = TrackPopupMenu(hMenu, TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RETURNCMD, 
                                        xPos, yPos, 0, hWnd, NULL);

                // Gestisci la selezione
                if (cmd != 0)
                {
                    SendMessage(hWnd, WM_COMMAND, MAKEWPARAM(cmd, 0), 0);
                }

                DestroyMenu(hMenu);
            }
        }
        break;
    case WM_SIZE:
        {
            // Ridimensiona i controlli quando la finestra viene ridimensionata
            RECT rcClient;
            GetClientRect(hWnd, &rcClient);

            int leftPanelWidth = 550;
            int margin = 20;  // Margine uniforme allineato
            int topOffset = TOOLBAR_HEIGHT + margin;

            // Ridimensiona la toolbar a tutta larghezza (stile web nav bar)
            if (g_hToolbar)
            {
                SetWindowPos(g_hToolbar, NULL, 0, 0, rcClient.right, TOOLBAR_HEIGHT,
                    SWP_NOZORDER | SWP_NOACTIVATE);
            }

            // Ridimensiona la status bar
            if (g_hStatusBar)
            {
                SendMessage(g_hStatusBar, WM_SIZE, 0, 0);
            }

            // Ottieni altezza status bar
            RECT rcStatus;
            int statusHeight = 0;
            if (g_hStatusBar)
            {
                GetWindowRect(g_hStatusBar, &rcStatus);
                statusHeight = rcStatus.bottom - rcStatus.top;
            }

            if (g_hSearchEdit)
            {
                MoveWindow(g_hSearchEdit,
                    margin + 1, topOffset + 1,
                    leftPanelWidth - LARGHEZZA_ORDINA - 10, SEARCH_BAR_HEIGHT - 2,
                    TRUE);
            }
            if (g_hOrdina)
                MoveWindow(g_hOrdina, margin + leftPanelWidth - LARGHEZZA_ORDINA, topOffset + 4, LARGHEZZA_ORDINA, 240, TRUE);
            if (g_hRiepilogo)
                MoveWindow(g_hRiepilogo, margin, rcClient.bottom - statusHeight - margin - ALTEZZA_RIEPILOGO + 6,
                    leftPanelWidth, ALTEZZA_RIEPILOGO, TRUE);

            int listTopOffset = topOffset + SEARCH_BAR_HEIGHT + 4;

            if (g_hListBox)
            {
                MoveWindow(g_hListBox,
                    margin + 1, listTopOffset + 1,
                    leftPanelWidth - 2,
                    rcClient.bottom - listTopOffset - margin - statusHeight - ALTEZZA_RIEPILOGO - 2,
                    TRUE);
            }

            // Forza ridisegno dei bordi personalizzati
            InvalidateRect(hWnd, NULL, TRUE);

            int browserWidth = rcClient.right - leftPanelWidth - 3 * margin;
            int browserHeight = rcClient.bottom - topOffset - margin - statusHeight - NAV_BAR_HEIGHT;

            if (g_hBrowserWnd)
            {
                MoveWindow(g_hBrowserWnd,
                    leftPanelWidth + 2 * margin, topOffset,
                    browserWidth, browserHeight,
                    TRUE);
            }

            // Riposiziona i pulsanti di navigazione e zoom sotto il browser
            int navY = topOffset + browserHeight + (NAV_BAR_HEIGHT - 30) / 2;
            int navBaseX = leftPanelWidth + 2 * margin + (browserWidth - 396) / 2;
            if (g_hBtnPrev)
                MoveWindow(g_hBtnPrev, navBaseX, navY, 125, 30, TRUE);
            if (g_hBtnNext)
                MoveWindow(g_hBtnNext, navBaseX + 135, navY, 125, 30, TRUE);
            if (g_hBtnZoomOut)
                MoveWindow(g_hBtnZoomOut, navBaseX + 275, navY, 28, 30, TRUE);
            if (g_hLabelZoom)
                MoveWindow(g_hLabelZoom, navBaseX + 308, navY, 55, 30, TRUE);
            if (g_hBtnZoomIn)
                MoveWindow(g_hBtnZoomIn, navBaseX + 368, navY, 28, 30, TRUE);
        }
        break;
    case WM_CTLCOLOREDIT:
        {
            // Personalizza colore del filtro di ricerca
            HDC hdcEdit = (HDC)wParam;
            HWND hCtl = (HWND)lParam;
            if (hCtl == g_hSearchEdit)
            {
                SetTextColor(hdcEdit, Tema::C(RGB(30, 41, 59)));      // Slate 800
                SetBkColor(hdcEdit, Tema::C(RGB(255, 255, 255)));
                return (LRESULT)Tema::Campo();
            }
        }
        break;
    case WM_CTLCOLORSTATIC:
        {
            // Personalizza label e zoom con sfondo della finestra
            HDC hdcStatic = (HDC)wParam;
            SetTextColor(hdcStatic, Tema::C(RGB(30, 41, 59)));
            SetBkColor(hdcStatic, Tema::C(RGB(248, 250, 252)));
            return (LRESULT)Tema::Sfondo();
        }
        break;
    case WM_PAINT:
        {
            PAINTSTRUCT ps;
            HDC hdc = BeginPaint(hWnd, &ps);

            // Disegna bordi piatti arrotondati attorno ai controlli (stile web)
            HPEN hBorderPen = CreatePen(PS_SOLID, 1, Tema::C(RGB(191, 219, 254)));  // Blue 200
            HPEN hOldPen = (HPEN)SelectObject(hdc, hBorderPen);
            HBRUSH hOldBrush = (HBRUSH)SelectObject(hdc, GetStockObject(NULL_BRUSH));

            // Bordo attorno alla casella di ricerca
            if (g_hSearchEdit)
            {
                RECT rcEdit;
                GetWindowRect(g_hSearchEdit, &rcEdit);
                MapWindowPoints(HWND_DESKTOP, hWnd, (LPPOINT)&rcEdit, 2);
                InflateRect(&rcEdit, 1, 1);
                RoundRect(hdc, rcEdit.left, rcEdit.top, rcEdit.right, rcEdit.bottom, 8, 8);
            }

            // Bordo attorno alla ListBox
            if (g_hListBox)
            {
                RECT rcList;
                GetWindowRect(g_hListBox, &rcList);
                MapWindowPoints(HWND_DESKTOP, hWnd, (LPPOINT)&rcList, 2);
                InflateRect(&rcList, 1, 1);
                RoundRect(hdc, rcList.left, rcList.top, rcList.right, rcList.bottom, 8, 8);
            }

            SelectObject(hdc, hOldBrush);
            SelectObject(hdc, hOldPen);
            DeleteObject(hBorderPen);

            EndPaint(hWnd, &ps);
        }
        break;
    case WM_DESTROY:
        // Elimina i font creati
        if (g_hFontNormal)
            DeleteObject(g_hFontNormal);
        if (g_hFontBold)
            DeleteObject(g_hFontBold);
        if (g_hFontSearch)
            DeleteObject(g_hFontSearch);
        if (g_hFontEmoji)
            DeleteObject(g_hFontEmoji);
        PostQuitMessage(0);
        break;
    default:
        // Gestisci notifica aggiornamento disponibile dal thread di background
        if (message == AutoUpdater::WM_APP_UPDATE_AVAILABLE)
        {
            UpdateInfo* pInfo = (UpdateInfo*)lParam;
            if (pInfo && pInfo->updateAvailable)
            {
                AutoUpdater::ShowUpdateDialog(hWnd, *pInfo, APP_VERSION);
            }
            return 0;
        }
        return DefWindowProc(hWnd, message, wParam, lParam);
    }
    return 0;
}

// Gestore di messaggi per la finestra Informazioni su.
INT_PTR CALLBACK About(HWND hDlg, UINT message, WPARAM wParam, LPARAM lParam)
{
    UNREFERENCED_PARAMETER(lParam);
    if (const INT_PTR t = Tema::Dialogo(hDlg, message, wParam, lParam)) return t;
    switch (message)
    {
    case WM_INITDIALOG:
        {
            std::wstring ver = std::wstring(L"Versione ") + APP_VERSION;
            SetDlgItemTextW(hDlg, IDC_ABOUT_VERSION, ver.c_str());
        }
        return (INT_PTR)TRUE;

    case WM_NOTIFY:
    {
        NMHDR* pHdr = reinterpret_cast<NMHDR*>(lParam);
        if (pHdr->idFrom == IDC_ABOUT_SYSLINK &&
            (pHdr->code == NM_CLICK || pHdr->code == NM_RETURN))
        {
            ShellExecuteW(nullptr, L"open", L"https://www.fatturaview.it",
                          nullptr, nullptr, SW_SHOWNORMAL);
            return (INT_PTR)TRUE;
        }
        break;
    }

    case WM_COMMAND:
        if (LOWORD(wParam) == IDOK || LOWORD(wParam) == IDCANCEL)
        {
            EndDialog(hDlg, LOWORD(wParam));
            return (INT_PTR)TRUE;
        }
        break;
    }
    return (INT_PTR)FALSE;
}

// Gestore di messaggi per la finestra di selezione foglio di stile
INT_PTR CALLBACK StylesheetSelector(HWND hDlg, UINT message, WPARAM wParam, LPARAM lParam)
{
    UNREFERENCED_PARAMETER(lParam);
    static std::vector<std::wstring> stylesheets;
    static std::wstring resourcesPath;

    if (const INT_PTR t = Tema::Dialogo(hDlg, message, wParam, lParam)) return t;
    switch (message)
    {
    case WM_INITDIALOG:
        {
            // Trova il percorso corretto della cartella Resources
            resourcesPath = GetResourcesPath();

            // Carica i fogli di stile dalla cartella Resources
            stylesheets = GetStylesheetsFromResources();

            HWND hList = GetDlgItem(hDlg, IDC_STYLESHEET_LIST);

            if (stylesheets.empty())
            {
                MessageBoxW(hDlg, 
                    L"Nessun foglio di stile trovato nella cartella Resources!\n\nAssicurati che i file .xsl siano nella cartella Resources\\",
                    L"Attenzione", MB_OK | MB_ICONWARNING);
                EndDialog(hDlg, IDCANCEL);
                return (INT_PTR)TRUE;
            }

            // Popola la listbox con i nomi dei file
            int selectedIndex = -1;
            for (size_t i = 0; i < stylesheets.size(); i++)
            {
                SendMessageW(hList, LB_ADDSTRING, 0, (LPARAM)stylesheets[i].c_str());

                // Se questo è il foglio corrente, selezionalo
                std::wstring currentName = g_lastXsltPath;
                size_t pos = currentName.find_last_of(L"\\/");
                if (pos != std::wstring::npos)
                    currentName = currentName.substr(pos + 1);

                if (stylesheets[i] == currentName)
                    selectedIndex = (int)i;
            }

            // Seleziona il foglio corrente o il primo
            if (selectedIndex >= 0)
                SendMessageW(hList, LB_SETCURSEL, selectedIndex, 0);
            else if (!stylesheets.empty())
                SendMessageW(hList, LB_SETCURSEL, 0, 0);

            // Mostra info sul foglio selezionato
            if (!stylesheets.empty())
            {
                int idx = (selectedIndex >= 0) ? selectedIndex : 0;
                std::wstring info = L"File: " + resourcesPath + stylesheets[idx];
                SetDlgItemTextW(hDlg, IDC_STYLESHEET_PREVIEW, info.c_str());
            }

            return (INT_PTR)TRUE;
        }

    case WM_COMMAND:
        if (LOWORD(wParam) == IDC_STYLESHEET_LIST && HIWORD(wParam) == LBN_SELCHANGE)
        {
            // Aggiorna l'anteprima quando cambia la selezione
            HWND hList = GetDlgItem(hDlg, IDC_STYLESHEET_LIST);
            int sel = (int)SendMessageW(hList, LB_GETCURSEL, 0, 0);
            if (sel >= 0 && sel < (int)stylesheets.size())
            {
                std::wstring info = L"File: " + resourcesPath + stylesheets[sel];
                SetDlgItemTextW(hDlg, IDC_STYLESHEET_PREVIEW, info.c_str());
            }
            return (INT_PTR)TRUE;
        }
        else if (LOWORD(wParam) == IDOK)
        {
            // Salva la selezione
            HWND hList = GetDlgItem(hDlg, IDC_STYLESHEET_LIST);
            int sel = (int)SendMessageW(hList, LB_GETCURSEL, 0, 0);

            if (sel >= 0 && sel < (int)stylesheets.size())
            {
                std::wstring fullPath = resourcesPath + stylesheets[sel];
                g_lastXsltPath = fullPath;
                SaveStylesheetPreference(fullPath);

                // Aggiorna la status bar nella finestra principale
                if (g_hStatusBar)
                {
                    std::wstring statusMsg = L"Foglio di stile: " + stylesheets[sel];
                    SendMessage(g_hStatusBar, SB_SETTEXT, 0, (LPARAM)statusMsg.c_str());
                }
            }

            EndDialog(hDlg, IDOK);
            return (INT_PTR)TRUE;
        }
        else if (LOWORD(wParam) == IDCANCEL)
        {
            EndDialog(hDlg, IDCANCEL);
            return (INT_PTR)TRUE;
        }
        break;
    }
    return (INT_PTR)FALSE;
}

// Dialog procedure per la configurazione della firma PDF
INT_PTR CALLBACK PdfSignConfigDialog(HWND hDlg, UINT message, WPARAM wParam, LPARAM lParam)
{
    static PdfSignConfig config;

    if (const INT_PTR t = Tema::Dialogo(hDlg, message, wParam, lParam)) return t;
    switch (message)
    {
    case WM_INITDIALOG:
        {
            // Carica la configurazione salvata
            PdfSigner::LoadConfig(config);

            // Imposta i valori nei controlli
            CheckDlgButton(hDlg, IDC_ENABLE_SIGNING, config.enabled ? BST_CHECKED : BST_UNCHECKED);
            SetDlgItemTextW(hDlg, IDC_CERT_PATH, config.certPath.c_str());
            SetDlgItemTextW(hDlg, IDC_CERT_PASSWORD, config.certPassword.c_str());
            SetDlgItemTextW(hDlg, IDC_SIGN_REASON, config.signReason.c_str());
            SetDlgItemTextW(hDlg, IDC_SIGN_LOCATION, config.signLocation.c_str());
            SetDlgItemTextW(hDlg, IDC_SIGN_CONTACT, config.signContact.c_str());

            return (INT_PTR)TRUE;
        }

    case WM_COMMAND:
        if (LOWORD(wParam) == IDC_CERT_BROWSE)
        {
            // Apri dialog per selezionare il certificato
            std::wstring certPath = OpenFileDialog(hDlg, 
                L"Certificati Digitali (*.pfx;*.p12)\0*.pfx;*.p12\0Tutti i file (*.*)\0*.*\0",
                L"Seleziona Certificato Digitale");

            if (!certPath.empty())
            {
                SetDlgItemTextW(hDlg, IDC_CERT_PATH, certPath.c_str());
            }
            return (INT_PTR)TRUE;
        }
        else if (LOWORD(wParam) == IDOK)
        {
            // Salva la configurazione
            config.enabled = (IsDlgButtonChecked(hDlg, IDC_ENABLE_SIGNING) == BST_CHECKED);

            WCHAR buffer[MAX_PATH];
            GetDlgItemTextW(hDlg, IDC_CERT_PATH, buffer, MAX_PATH);
            config.certPath = buffer;

            GetDlgItemTextW(hDlg, IDC_CERT_PASSWORD, buffer, MAX_PATH);
            config.certPassword = buffer;

            GetDlgItemTextW(hDlg, IDC_SIGN_REASON, buffer, MAX_PATH);
            config.signReason = buffer;

            GetDlgItemTextW(hDlg, IDC_SIGN_LOCATION, buffer, MAX_PATH);
            config.signLocation = buffer;

            GetDlgItemTextW(hDlg, IDC_SIGN_CONTACT, buffer, MAX_PATH);
            config.signContact = buffer;

            // Verifica che se abilitato, il certificato sia specificato
            if (config.enabled && config.certPath.empty())
            {
                MessageBoxW(hDlg, L"Specificare il percorso del certificato digitale!", L"Attenzione", MB_OK | MB_ICONWARNING);
                return (INT_PTR)TRUE;
            }

            // Verifica che il certificato esista
            if (config.enabled && GetFileAttributesW(config.certPath.c_str()) == INVALID_FILE_ATTRIBUTES)
            {
                MessageBoxW(hDlg, L"Il certificato specificato non esiste!", L"Errore", MB_OK | MB_ICONERROR);
                return (INT_PTR)TRUE;
            }

            // Salva la configurazione
            if (!PdfSigner::SaveConfig(config))
            {
                MessageBoxW(hDlg, L"Impossibile salvare la configurazione!", L"Errore", MB_OK | MB_ICONERROR);
                return (INT_PTR)TRUE;
            }

            MessageBoxW(hDlg, L"Configurazione salvata con successo!", L"Successo", MB_OK | MB_ICONINFORMATION);
            EndDialog(hDlg, IDOK);
            return (INT_PTR)TRUE;
        }
        else if (LOWORD(wParam) == IDCANCEL)
        {
            EndDialog(hDlg, IDCANCEL);
            return (INT_PTR)TRUE;
        }
        break;
    }
    return (INT_PTR)FALSE;
}

// ===========================================================================
//  Finestre di dialogo per file e cartelle
// ===========================================================================

std::wstring OpenFileDialog(HWND hWnd, const WCHAR* filter, const WCHAR* title)
{
    WCHAR szFile[MAX_PATH] = { 0 };
    OPENFILENAMEW ofn = { 0 };

    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hWnd;
    ofn.lpstrFile = szFile;
    ofn.nMaxFile = MAX_PATH;
    ofn.lpstrFilter = filter;
    ofn.lpstrTitle = title;
    ofn.Flags = OFN_PATHMUSTEXIST | OFN_FILEMUSTEXIST;

    if (GetOpenFileNameW(&ofn))
    {
        return std::wstring(szFile);
    }

    return L"";
}

// Ogni uso ha un proprio GUID: Windows ricorda per ciascuno l'ultima cartella
static const GUID GUID_APRI     = { 0x5a1f0b61, 0x3c1e, 0x4b8e, { 0x9d, 0x11, 0x20, 0x6c, 0x4f, 0x1a, 0x77, 0x01 } };
static const GUID GUID_PDF      = { 0x5a1f0b61, 0x3c1e, 0x4b8e, { 0x9d, 0x11, 0x20, 0x6c, 0x4f, 0x1a, 0x77, 0x02 } };
static const GUID GUID_ALLEGATI = { 0x5a1f0b61, 0x3c1e, 0x4b8e, { 0x9d, 0x11, 0x20, 0x6c, 0x4f, 0x1a, 0x77, 0x03 } };
static const GUID GUID_FOGLIO   = { 0x5a1f0b61, 0x3c1e, 0x4b8e, { 0x9d, 0x11, 0x20, 0x6c, 0x4f, 0x1a, 0x77, 0x04 } };

static std::wstring PercorsoDi(IShellItem* item)
{
    std::wstring r;
    PWSTR p = nullptr;
    if (item && SUCCEEDED(item->GetDisplayName(SIGDN_FILESYSPATH, &p)) && p) r = p;
    CoTaskMemFree(p);
    return r;
}

static std::vector<std::wstring> DialogoApri(HWND hWnd, const wchar_t* titolo, bool cartella, const GUID& memoria)
{
    std::vector<std::wstring> out;
    Com<IFileOpenDialog> d;
    if (FAILED(CoCreateInstance(CLSID_FileOpenDialog, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(d.Out())))) return out;
    d->SetClientGuid(memoria);
    d->SetTitle(titolo);
    DWORD opt = 0;
    d->GetOptions(&opt);
    opt |= FOS_FORCEFILESYSTEM;
    if (cartella) opt |= FOS_PICKFOLDERS;
    else
    {
        opt |= FOS_ALLOWMULTISELECT | FOS_FILEMUSTEXIST;
        const COMDLG_FILTERSPEC filtri[] = {
            { L"Fatture elettroniche (XML, P7M, ZIP)", L"*.xml;*.p7m;*.zip" }, { L"Tutti i file", L"*.*" } };
        d->SetFileTypes(2, filtri);
    }
    d->SetOptions(opt);
    if (FAILED(d->Show(hWnd))) return out;
    Com<IShellItemArray> scelti;
    DWORD n = 0;
    if (FAILED(d->GetResults(scelti.Out())) || FAILED(scelti->GetCount(&n))) return out;
    for (DWORD i = 0; i < n; ++i)
    {
        Com<IShellItem> it;
        if (SUCCEEDED(scelti->GetItemAt(i, it.Out())))
            if (std::wstring p = PercorsoDi(it.Get()); !p.empty()) out.push_back(p);
    }
    return out;
}

// Foglio di stile scelto dall'utente, a partire da quelli forniti con il programma
static std::wstring DialogoFoglio(HWND hWnd)
{
    Com<IFileOpenDialog> d;
    if (FAILED(CoCreateInstance(CLSID_FileOpenDialog, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(d.Out())))) return L"";
    d->SetClientGuid(GUID_FOGLIO);
    d->SetTitle(L"Seleziona foglio di stile");
    const COMDLG_FILTERSPEC filtri[] = { { L"Fogli di stile (XSL, XSLT)", L"*.xsl;*.xslt" }, { L"Tutti i file", L"*.*" } };
    d->SetFileTypes(2, filtri);
    DWORD opt = 0;
    d->GetOptions(&opt);
    d->SetOptions(opt | FOS_FORCEFILESYSTEM | FOS_FILEMUSTEXIST);
    wchar_t dir[MAX_PATH];
    Com<IShellItem> cartella, it;
    if (GetFullPathNameW(GetResourcesPath().c_str(), MAX_PATH, dir, NULL) &&
        SUCCEEDED(SHCreateItemFromParsingName(dir, NULL, IID_PPV_ARGS(cartella.Out()))))
        d->SetDefaultFolder(cartella.Get());
    if (FAILED(d->Show(hWnd)) || FAILED(d->GetResult(it.Out()))) return L"";
    return PercorsoDi(it.Get());
}

static std::wstring DialogoSalva(HWND hWnd, const wchar_t* titolo, const std::wstring& nome, const GUID& memoria)
{
    Com<IFileSaveDialog> d;
    if (FAILED(CoCreateInstance(CLSID_FileSaveDialog, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(d.Out())))) return L"";
    d->SetClientGuid(memoria);
    d->SetTitle(titolo);
    DWORD opt = 0;
    d->GetOptions(&opt);
    d->SetOptions(opt | FOS_FORCEFILESYSTEM | FOS_OVERWRITEPROMPT);
    const size_t punto = nome.find_last_of(L'.');
    const std::wstring est = punto == std::wstring::npos ? L"" : nome.substr(punto + 1);
    const std::wstring schema = L"*." + est;
    const COMDLG_FILTERSPEC filtri[] = { { L"File", schema.c_str() } };
    if (!est.empty()) { d->SetFileTypes(1, filtri); d->SetDefaultExtension(est.c_str()); }
    d->SetFileName(nome.c_str());
    if (FAILED(d->Show(hWnd))) return L"";
    Com<IShellItem> it;
    return SUCCEEDED(d->GetResult(it.Out())) ? PercorsoDi(it.Get()) : L"";
}

// ===========================================================================
//  Cartella temporanea: una per ogni avvio, eliminata alla chiusura
// ===========================================================================

// Elimina ricorsivamente tutti i file e le sottocartelle dentro folderPath
void ClearFolderContents(const std::wstring& folderPath)
{
    std::wstring base = folderPath;
    if (!base.empty() && base.back() != L'\\')
        base += L'\\';

    WIN32_FIND_DATAW fd;
    HANDLE hFind = FindFirstFileW((base + L"*").c_str(), &fd);
    if (hFind == INVALID_HANDLE_VALUE)
        return;
    do
    {
        if (wcscmp(fd.cFileName, L".") == 0 || wcscmp(fd.cFileName, L"..") == 0)
            continue;
        const std::wstring fullPath = base + fd.cFileName;
        if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)
        {
            if (!(fd.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT)) ClearFolderContents(fullPath);
            RemoveDirectoryW(fullPath.c_str());
        }
        else DeleteFileW(fullPath.c_str());
    } while (FindNextFileW(hFind, &fd));
    FindClose(hFind);
}

static void EliminaCartella(const std::wstring& p)
{
    if (p.empty()) return;
    ClearFolderContents(p);
    RemoveDirectoryW(p.c_str());
}

std::wstring GetTempExtractionPath()
{
    WCHAR t[MAX_PATH];
    GetTempPathW(MAX_PATH, t);
    const std::wstring temp = t;

    // Le versioni fino alla 1.3.6 lasciavano qui le ultime fatture aperte
    EliminaCartella(temp + L"FattureElettroniche");

    // Resti di sessioni terminate in modo anomalo
    WIN32_FIND_DATAW fd;
    HANDLE h = FindFirstFileW((temp + L"FatturaView-*").c_str(), &fd);
    if (h != INVALID_HANDLE_VALUE)
    {
        do
        {
            const DWORD pid = wcstoul(fd.cFileName + 12, nullptr, 10);
            if (!(fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) || !pid || pid == GetCurrentProcessId()) continue;
            HANDLE p = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, pid);
            DWORD codice = 0;
            const bool attivo = p && GetExitCodeProcess(p, &codice) && codice == STILL_ACTIVE;
            if (p) CloseHandle(p);
            if (!attivo) EliminaCartella(temp + fd.cFileName);
        } while (FindNextFileW(h, &fd));
        FindClose(h);
    }

    const std::wstring mia = temp + L"FatturaView-" + std::to_wstring(GetCurrentProcessId()) + L"\\";
    ClearFolderContents(mia);
    CreateDirectoryW(mia.c_str(), NULL);
    return mia;
}

// ===========================================================================
//  Finestra di avanzamento con pulsante Annulla
// ===========================================================================
class Avanzamento
{
public:
    Avanzamento(HWND padre, const wchar_t* titolo) : m_padre(padre)
    {
        static bool registrata = false;
        if (!registrata)
        {
            WNDCLASSEXW wc = { sizeof(wc) };
            wc.lpfnWndProc = Proc;
            wc.hInstance = hInst;
            wc.hCursor = LoadCursor(NULL, IDC_ARROW);
            wc.hbrBackground = NULL; // lo disegna WM_ERASEBKGND secondo il tema
            wc.lpszClassName = L"FatturaViewAvanzamento";
            registrata = RegisterClassExW(&wc) != 0;
        }
        const int l = 420, a = 170;
        RECT r = { 0, 0, GetSystemMetrics(SM_CXSCREEN), GetSystemMetrics(SM_CYSCREEN) };
        if (padre) GetWindowRect(padre, &r);
        m_hwnd = CreateWindowExW(WS_EX_DLGMODALFRAME, L"FatturaViewAvanzamento", titolo, WS_POPUP | WS_CAPTION,
                                 (r.left + r.right - l) / 2, (r.top + r.bottom - a) / 2, l, a, padre, NULL, hInst, this);
        m_testo = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_VISIBLE | SS_LEFT | SS_ENDELLIPSIS, 20, 16, 370, 22, m_hwnd, NULL, hInst, NULL);
        m_barra = CreateWindowExW(0, PROGRESS_CLASSW, L"", WS_CHILD | WS_VISIBLE, 20, 44, 370, 18, m_hwnd, NULL, hInst, NULL);
        HWND b = CreateWindowExW(0, L"BUTTON", L"Annulla", WS_CHILD | WS_VISIBLE | WS_TABSTOP, 290, 80, 100, 30, m_hwnd, (HMENU)IDCANCEL, hInst, NULL);
        for (HWND h : { m_testo, b }) SendMessage(h, WM_SETFONT, (WPARAM)g_hFontNormal, TRUE);
        Tema::ApplicaA(m_hwnd);
        if (padre) EnableWindow(padre, FALSE);
        m_inizio = GetTickCount64();
    }
    ~Avanzamento()
    {
        if (m_padre) { EnableWindow(m_padre, TRUE); SetForegroundWindow(m_padre); }
        DestroyWindow(m_hwnd);
    }
    void Passo(size_t fatti, size_t totale, const std::wstring& testo)
    {
        SendMessage(m_barra, PBM_SETRANGE32, 0, (LPARAM)totale);
        SendMessage(m_barra, PBM_SETPOS, (WPARAM)fatti, 0);
        SetWindowTextW(m_testo, testo.c_str());
    }
    // Mantiene viva l'interfaccia; restituisce false se l'utente ha annullato
    bool Continua()
    {
        // Compare solo se l'operazione dura: niente lampeggi con pochi file
        if (!IsWindowVisible(m_hwnd) && GetTickCount64() - m_inizio > 400) ShowWindow(m_hwnd, SW_SHOWNA);
        MSG msg;
        while (PeekMessageW(&msg, NULL, 0, 0, PM_REMOVE))
        {
            if (msg.message == WM_QUIT) { PostQuitMessage((int)msg.wParam); m_annullato = true; break; }
            if (IsDialogMessageW(m_hwnd, &msg)) continue;
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
        return !m_annullato;
    }
    bool Annullato() const { return m_annullato; }

private:
    static LRESULT CALLBACK Proc(HWND h, UINT m, WPARAM w, LPARAM l)
    {
        if (m == WM_NCCREATE) SetWindowLongPtrW(h, GWLP_USERDATA, (LONG_PTR)((CREATESTRUCTW*)l)->lpCreateParams);
        Avanzamento* a = (Avanzamento*)GetWindowLongPtrW(h, GWLP_USERDATA);
        if (m == WM_ERASEBKGND)
        {
            RECT r;
            GetClientRect(h, &r);
            FillRect((HDC)w, &r, Tema::Sfondo());
            return 1;
        }
        if (const INT_PTR t = Tema::Dialogo(h, m, w, l)) return t;
        if (a && ((m == WM_COMMAND && LOWORD(w) == IDCANCEL) || m == WM_CLOSE)) { a->m_annullato = true; return 0; }
        return DefWindowProcW(h, m, w, l);
    }
    HWND m_padre, m_hwnd = NULL, m_testo = NULL, m_barra = NULL;
    ULONGLONG m_inizio = 0;
    bool m_annullato = false;
};

static void Stato(const std::wstring& testo)
{
    if (g_hStatusBar) SendMessageW(g_hStatusBar, SB_SETTEXTW, 0, (LPARAM)testo.c_str());
}

static void Notifica(const std::wstring& testo, const wchar_t* tipo)
{
    Stato(testo);
    if (g_hBrowserWnd) FatturaViewer::ShowNotification(g_hBrowserWnd, testo, tipo);
}

// ===========================================================================
//  Apertura
// ===========================================================================
static std::wstring ElencoNomi(const std::vector<std::wstring>& nomi)
{
    std::wstring s;
    for (size_t i = 0; i < nomi.size() && i < 15; ++i) s += L"\u2022 " + nomi[i] + L"\n";
    if (nomi.size() > 15) s += L"\u2026 e altri " + std::to_wstring(nomi.size() - 15);
    return s;
}

void OnOpenPaths(HWND hWnd, const std::vector<std::wstring>& paths)
{
    if (paths.empty() || !g_pParser || g_occupato)
        return;
    g_occupato = true;
    EsitoCaricamento e;
    {
        Avanzamento av(hWnd, L"Lettura delle fatture");
        e = g_pParser->Carica(paths, [&](size_t i, size_t n) {
            av.Passo(i, n, L"File " + std::to_wstring(i + 1) + L" di " + std::to_wstring(n));
            return av.Continua();
        });
    }
    g_occupato = false;

    if (e.fatture.empty())
    {
        std::wstring msg = L"Nei file scelti non c'è nessuna fattura elettronica leggibile.";
        if (!e.errori.empty()) msg += L"\n\nFile non leggibili:\n" + ElencoNomi(e.errori);
        MessageBoxW(hWnd, msg.c_str(), L"Nessuna fattura trovata", MB_OK | MB_ICONWARNING);
        return;
    }

    g_fattureInfo.swap(e.fatture);
    g_corrente = -1;
    g_searchFilter.clear();
    if (g_hSearchEdit) SetWindowTextW(g_hSearchEdit, L"");
    RiempiElenco();

    std::wstring msg = std::to_wstring(g_fattureInfo.size()) +
        (g_fattureInfo.size() == 1 ? L" fattura caricata" : L" fatture caricate");
    if (e.ignorati) msg += L", " + std::to_wstring(e.ignorati) + L" file XML ignorati perché non sono fatture";
    Stato(msg);
    if (!e.errori.empty())
        MessageBoxW(hWnd, (msg + L".\n\nNon è stato possibile leggere:\n" + ElencoNomi(e.errori)).c_str(),
                    L"Alcuni file non sono leggibili", MB_OK | MB_ICONWARNING);
}

void OnOpenFile(HWND hWnd)
{
    OnOpenPaths(hWnd, DialogoApri(hWnd, L"Apri fatture", false, GUID_APRI));
}

void OnOpenFolder(HWND hWnd)
{
    OnOpenPaths(hWnd, DialogoApri(hWnd, L"Apri una cartella di fatture", true, GUID_APRI));
}

static void OnDropFiles(HWND hWnd, HDROP drop)
{
    std::vector<std::wstring> p;
    const UINT n = DragQueryFileW(drop, 0xFFFFFFFF, NULL, 0);
    for (UINT i = 0; i < n; ++i)
    {
        std::wstring s(DragQueryFileW(drop, i, NULL, 0) + 1, L'\0');
        s.resize(DragQueryFileW(drop, i, &s[0], (UINT)s.size()));
        p.push_back(s);
    }
    DragFinish(drop);
    OnOpenPaths(hWnd, p);
}

// ===========================================================================
//  Elenco
// ===========================================================================
enum Ordinamento { PER_FORNITORE, PER_DATA, PER_NUMERO, PER_IMPORTO, PER_CLIENTE };

static std::wstring Minuscolo(std::wstring s)
{
    if (!s.empty()) CharLowerBuffW(&s[0], (DWORD)s.size());
    return s;
}

static bool CorrispondeAllaRicerca(const FatturaInfo& f)
{
    if (g_searchFilter.empty()) return true;
    wchar_t grezzo[64] = L"";
    swprintf_s(grezzo, 64, L"%.2f", f.importo);
    const std::wstring tutto = Minuscolo(f.cedenteDenominazione + L" " + f.cessionarioDenominazione + L" " + f.numero + L" " +
        f.data + L" " + f.DataItaliana() + L" " + f.ImportoItaliano() + L" " + grezzo + L" " + f.tipoDocumento + L" " + f.nomeOriginale);
    std::wistringstream parole(Minuscolo(g_searchFilter));
    for (std::wstring p; parole >> p;)
        if (tutto.find(p) == std::wstring::npos) return false;
    return true;
}

// Riga dell'elenco -> indice in g_fattureInfo, -1 per le intestazioni
static int FatturaDellaRiga(int riga)
{
    return riga >= 0 && riga < (int)g_listBoxToFatturaIndex.size() ? g_listBoxToFatturaIndex[riga] : -1;
}

// Riempie l'elenco secondo ordinamento e ricerca correnti
void RiempiElenco()
{
    if (!g_hListBox) return;
    const int modo = g_hOrdina ? (int)SendMessage(g_hOrdina, CB_GETCURSEL, 0, 0) : PER_FORNITORE;

    std::vector<int> ordine;
    for (int i = 0; i < (int)g_fattureInfo.size(); ++i)
        if (CorrispondeAllaRicerca(g_fattureInfo[i])) ordine.push_back(i);
    std::stable_sort(ordine.begin(), ordine.end(), [&](int a, int b) {
        const FatturaInfo& x = g_fattureInfo[a];
        const FatturaInfo& y = g_fattureInfo[b];
        int c = 0;
        if (modo == PER_FORNITORE) c = StrCmpLogicalW(x.cedenteDenominazione.c_str(), y.cedenteDenominazione.c_str());
        else if (modo == PER_CLIENTE) c = StrCmpLogicalW(x.cessionarioDenominazione.c_str(), y.cessionarioDenominazione.c_str());
        else if (modo == PER_NUMERO) c = StrCmpLogicalW(x.numero.c_str(), y.numero.c_str());
        else if (modo == PER_IMPORTO) c = x.importo < y.importo ? -1 : x.importo > y.importo ? 1 : 0;
        if (c == 0) c = x.data.compare(y.data);
        if (c == 0) c = StrCmpLogicalW(x.numero.c_str(), y.numero.c_str());
        return c < 0;
    });

    SendMessage(g_hListBox, WM_SETREDRAW, FALSE, 0);
    SendMessage(g_hListBox, LB_RESETCONTENT, 0, 0);
    g_listBoxToFatturaIndex.clear();
    std::wstring gruppo;
    int prima = -1, rigaCorrente = -1;
    auto aggiungi = [&](const std::wstring& testo, int indice) {
        // L'indice va registrato prima: l'altezza della riga viene chiesta durante l'inserimento
        g_listBoxToFatturaIndex.push_back(indice);
        return (int)SendMessageW(g_hListBox, LB_ADDSTRING, 0, (LPARAM)testo.c_str());
    };
    for (int i : ordine)
    {
        const FatturaInfo& f = g_fattureInfo[i];
        const bool raggruppa = modo == PER_FORNITORE || modo == PER_CLIENTE;
        const std::wstring& g = modo == PER_CLIENTE ? f.cessionarioDenominazione : f.cedenteDenominazione;
        if (raggruppa && (prima < 0 || g != gruppo))
        {
            aggiungi(g.empty() ? L"(senza nome)" : g, -1);
            gruppo = g;
        }
        // Il testo serve ai lettori di schermo; la riga viene disegnata in DisegnaRigaFattura
        const int r = aggiungi(L"N. " + f.numero + L" del " + f.DataItaliana() + L", " + f.cedenteDenominazione + L", " +
                               f.cessionarioDenominazione + L", " + f.ImportoItaliano(), i);
        if (prima < 0) prima = r;
        if (i == g_corrente) rigaCorrente = r;
    }
    SendMessage(g_hListBox, WM_SETREDRAW, TRUE, 0);
    InvalidateRect(g_hListBox, NULL, TRUE);

    const bool cambiata = rigaCorrente < 0;
    if (cambiata) rigaCorrente = prima;
    if (rigaCorrente >= 0)
    {
        SendMessage(g_hListBox, LB_SETSEL, TRUE, rigaCorrente);
        SendMessage(g_hListBox, LB_SETCARETINDEX, rigaCorrente, FALSE);
        if (cambiata) MostraRiga(rigaCorrente);
    }
    AggiornaRiepilogo();
}

// Fatture su cui agiscono stampa, PDF e allegati: le spuntate, altrimenti le selezionate.
// Quelle nascoste dalla ricerca restano sempre escluse.
std::vector<int> FattureScelte()
{
    std::vector<int> spuntate, selezionate;
    for (int r = 0; r < (int)g_listBoxToFatturaIndex.size(); ++r)
    {
        const int i = g_listBoxToFatturaIndex[r];
        if (i < 0) continue;
        if (g_fattureInfo[i].spuntata) spuntate.push_back(i);
        if (SendMessage(g_hListBox, LB_GETSEL, r, 0) > 0) selezionate.push_back(i);
    }
    return spuntate.empty() ? selezionate : spuntate;
}

void AggiornaRiepilogo()
{
    int visibili = 0, spuntate = 0;
    for (int i : g_listBoxToFatturaIndex)
        if (i >= 0) { ++visibili; if (g_fattureInfo[i].spuntata) ++spuntate; }

    const std::vector<int> scelte = FattureScelte();
    double totale = 0;
    bool euro = true;
    for (int i : scelte)
    {
        totale += g_fattureInfo[i].importo;
        euro = euro && (g_fattureInfo[i].divisa.empty() || g_fattureInfo[i].divisa == L"EUR");
    }
    std::wstring t = L"Nessuna fattura aperta";
    if (!g_fattureInfo.empty())
    {
        t = std::to_wstring(visibili) + L" di " + std::to_wstring(g_fattureInfo.size()) + L" fatture";
        if (spuntate) t += L"  \u00B7  " + std::to_wstring(spuntate) + L" spuntate";
        if (scelte.size() > 1 && euro) t += L"  \u00B7  \x20AC " + NumeroItaliano(totale);
    }
    if (g_hRiepilogo) SetWindowTextW(g_hRiepilogo, t.c_str());

    const LPARAM attivo = MAKELONG(g_fattureInfo.empty() ? FALSE : TRUE, 0);
    for (int id : { IDM_APPLY_MINISTERO, IDM_APPLY_ASSOSOFTWARE, IDM_PRINT_SELECTED, IDM_PDF_UNICO, IDM_SALVA_ALLEGATI })
        if (g_hToolbar) SendMessage(g_hToolbar, TB_ENABLEBUTTON, id, attivo);
    UpdateNavButtons();
}

static void CambiaSpunta(int riga)
{
    const int i = FatturaDellaRiga(riga);
    if (i < 0) return;
    g_fattureInfo[i].spuntata = !g_fattureInfo[i].spuntata;
    RECT r;
    if (SendMessage(g_hListBox, LB_GETITEMRECT, riga, (LPARAM)&r) != LB_ERR) InvalidateRect(g_hListBox, &r, FALSE);
    AggiornaRiepilogo();
}

static void SpuntaTutte(bool si)
{
    if (si) { for (int i : g_listBoxToFatturaIndex) if (i >= 0) g_fattureInfo[i].spuntata = true; }
    else for (FatturaInfo& f : g_fattureInfo) f.spuntata = false;
    InvalidateRect(g_hListBox, NULL, FALSE);
    AggiornaRiepilogo();
}

static int RigaVicina(int passo)
{
    const int n = (int)g_listBoxToFatturaIndex.size();
    int r = -1;
    for (int k = 0; k < n; ++k) if (g_listBoxToFatturaIndex[k] >= 0 && g_listBoxToFatturaIndex[k] == g_corrente) r = k;
    if (r < 0) return -1;
    for (r += passo; r >= 0 && r < n; r += passo) if (g_listBoxToFatturaIndex[r] >= 0) return r;
    return -1;
}

void UpdateNavButtons()
{
    if (g_hBtnPrev) EnableWindow(g_hBtnPrev, RigaVicina(-1) >= 0);
    if (g_hBtnNext) EnableWindow(g_hBtnNext, RigaVicina(1) >= 0);
}

static void Sposta(int passo)
{
    const int r = RigaVicina(passo);
    if (r < 0) return;
    SendMessage(g_hListBox, LB_SETSEL, FALSE, -1);
    SendMessage(g_hListBox, LB_SETSEL, TRUE, r);
    SendMessage(g_hListBox, LB_SETCARETINDEX, r, FALSE);
    MostraRiga(r);
}

// Clic sulla casella e barra spaziatrice cambiano la spunta; il resto è il comportamento normale
static LRESULT CALLBACK ElencoProc(HWND h, UINT m, WPARAM w, LPARAM l, UINT_PTR, DWORD_PTR)
{
    if (m == WM_LBUTTONDOWN || m == WM_LBUTTONDBLCLK)
    {
        const DWORD r = (DWORD)SendMessage(h, LB_ITEMFROMPOINT, 0, l);
        RECT rc;
        if (!HIWORD(r) && SendMessage(h, LB_GETITEMRECT, LOWORD(r), (LPARAM)&rc) != LB_ERR &&
            GET_Y_LPARAM(l) < rc.bottom && GET_X_LPARAM(l) < LARGHEZZA_SPUNTA && FatturaDellaRiga(LOWORD(r)) >= 0)
        {
            SetFocus(h);
            CambiaSpunta(LOWORD(r));
            return 0;
        }
    }
    else if (m == WM_KEYDOWN && w == VK_SPACE)
    {
        CambiaSpunta((int)SendMessage(h, LB_GETCARETINDEX, 0, 0));
        return 0;
    }
    else if (m == WM_CHAR && w == L' ') return 0;
    return DefSubclassProc(h, m, w, l);
}

static void DisegnaRigaFattura(const DRAWITEMSTRUCT* d, const FatturaInfo& f)
{
    const bool sel = (d->itemState & ODS_SELECTED) != 0;
    const RECT& rc = d->rcItem;
    HDC dc = d->hDC;
    HBRUSH sfondo = CreateSolidBrush(sel ? Tema::C(RGB(219, 234, 254)) : Tema::C(RGB(255, 255, 255)));
    FillRect(dc, &rc, sfondo);
    DeleteObject(sfondo);

    HPEN linea = CreatePen(PS_SOLID, 1, Tema::C(RGB(226, 232, 240)));
    HPEN pOld = (HPEN)SelectObject(dc, linea);
    MoveToEx(dc, rc.left + 8, rc.bottom - 1, NULL);
    LineTo(dc, rc.right - 8, rc.bottom - 1);
    SelectObject(dc, pOld);
    DeleteObject(linea);

    // Casella di spunta
    const int lato = 18, cx = rc.left + 11, cy = (rc.top + rc.bottom - lato) / 2;
    HPEN bordo = CreatePen(PS_SOLID, 1, f.spuntata ? RGB(37, 99, 235) : Tema::C(RGB(148, 163, 184)));
    HBRUSH pieno = CreateSolidBrush(f.spuntata ? RGB(59, 130, 246) : Tema::C(RGB(255, 255, 255)));
    pOld = (HPEN)SelectObject(dc, bordo);
    HBRUSH bOld = (HBRUSH)SelectObject(dc, pieno);
    RoundRect(dc, cx, cy, cx + lato, cy + lato, 5, 5);
    if (f.spuntata)
    {
        HPEN segno = CreatePen(PS_SOLID, 2, RGB(255, 255, 255));
        SelectObject(dc, segno);
        const POINT v[3] = { { cx + 4, cy + 9 }, { cx + 8, cy + 13 }, { cx + 14, cy + 5 } };
        Polyline(dc, v, 3);
        SelectObject(dc, bordo);
        DeleteObject(segno);
    }
    SelectObject(dc, bOld);
    SelectObject(dc, pOld);
    DeleteObject(bordo);
    DeleteObject(pieno);

    // Prima riga: numero, data, importo. Seconda riga: nomi e graffetta degli allegati
    const int modo = g_hOrdina ? (int)SendMessage(g_hOrdina, CB_GETCURSEL, 0, 0) : PER_FORNITORE;
    std::wstring titolo = L"N. " + (f.numero.empty() ? std::wstring(L"\u2014") : f.numero) + L" del " + f.DataItaliana();
    if (f.documenti > 1) titolo += L" (lotto di " + std::to_wstring(f.documenti) + L")";
    const std::wstring nomi = modo == PER_FORNITORE ? f.cessionarioDenominazione
        : modo == PER_CLIENTE ? f.cedenteDenominazione
        : f.cedenteDenominazione + L" \u2192 " + f.cessionarioDenominazione;
    const std::wstring importo = f.ImportoItaliano();

    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, Tema::C(RGB(30, 41, 59)));
    const int meta = (rc.top + rc.bottom) / 2;
    const UINT stile = DT_SINGLELINE | DT_NOPREFIX;
    HFONT fOld = (HFONT)SelectObject(dc, g_hFontBold);
    RECT mis = { 0, 0, 0, 0 };
    DrawTextW(dc, importo.c_str(), -1, &mis, stile | DT_CALCRECT);
    RECT r1 = { rc.left + LARGHEZZA_SPUNTA, rc.top + 4, rc.right - 12, meta };
    DrawTextW(dc, importo.c_str(), -1, &r1, stile | DT_RIGHT | DT_VCENTER);
    r1.right -= mis.right + 12;
    DrawTextW(dc, titolo.c_str(), -1, &r1, stile | DT_VCENTER | DT_END_ELLIPSIS);

    RECT r2 = { rc.left + LARGHEZZA_SPUNTA, meta, rc.right - 12, rc.bottom - 4 };
    if (f.allegati)
    {
        SelectObject(dc, g_hFontEmoji);
        DrawTextW(dc, L"\U0001F4CE", -1, &r2, stile | DT_RIGHT | DT_VCENTER);
        r2.right -= 28;
    }
    SelectObject(dc, g_hFontNormal);
    SetTextColor(dc, Tema::C(RGB(71, 85, 105)));
    DrawTextW(dc, nomi.c_str(), -1, &r2, stile | DT_VCENTER | DT_END_ELLIPSIS);
    SelectObject(dc, fOld);

    if (d->itemState & ODS_FOCUS)
    {
        RECT fuoco = rc;
        InflateRect(&fuoco, -2, -2);
        DrawFocusRect(dc, &fuoco);
    }
}

// ===========================================================================
//  Visualizzazione
// ===========================================================================
static std::wstring EscapeHtml(const std::wstring& s)
{
    std::wstring o;
    for (wchar_t c : s)
    {
        if (c == L'&') o += L"&amp;";
        else if (c == L'<') o += L"&lt;";
        else if (c == L'>') o += L"&gt;";
        else if (c == L'"') o += L"&quot;";
        else if (c == L'\'') o += L"&#39;";
        else o += c;
    }
    return o;
}

// Foglio di stile da usare: le semplificate hanno un tracciato diverso e un foglio dedicato
static std::wstring FoglioPer(const FatturaInfo& f)
{
    const std::wstring res = GetResourcesPath();
    std::wstring x = g_lastXsltPath;
    if (x.empty() || GetFileAttributesW(x.c_str()) == INVALID_FILE_ATTRIBUTES) x = res + L"FoglioStileAssoSoftware.xsl";
    const std::wstring nome = Minuscolo(x.substr(x.find_last_of(L"\\/") + 1));
    const bool perSemplificate = nome.find(L"vfsm10") != std::wstring::npos;
    const bool perOrdinarie = nome.find(L"ministero") != std::wstring::npos || nome.find(L"asso") != std::wstring::npos ||
                              nome.find(L"fatturapa") != std::wstring::npos;
    if (f.semplificata && perOrdinarie) return res + L"Foglio_di_stile_VFSM10_v1.0.2.xsl";
    if (!f.semplificata && perSemplificate) return res + L"FoglioStileAssoSoftware.xsl";
    return x;
}

static bool HtmlFattura(int i, std::wstring& html)
{
    return i >= 0 && i < (int)g_fattureInfo.size() &&
           g_pParser->Trasforma(g_fattureInfo[i].filePath, FoglioPer(g_fattureInfo[i]), html);
}

// I collegamenti contengono solo la posizione dell'allegato, mai percorsi o nomi presi dalla fattura
static std::wstring BuildAttachmentsHtml()
{
    if (g_allegati.empty()) return L"";
    std::wstring h = L"<div style=\"margin:20px 0;max-width:800px;padding:14px 16px;border:2px solid #3b82f6;border-radius:10px;"
                     L"font-family:'Segoe UI',Arial,sans-serif;background:#eff6ff;\">"
                     L"<p style=\"margin:0 0 10px 0;font-weight:bold;color:#2563eb;font-size:1em;\">&#128206; Allegati (" +
                     std::to_wstring(g_allegati.size()) + L")</p><ul style=\"list-style:none;padding:0;margin:0;\">";
    for (size_t i = 0; i < g_allegati.size(); ++i)
    {
        const AllegatoInfo& a = g_allegati[i];
        const std::wstring n = std::to_wstring(i);
        h += L"<li style=\"padding:7px 0;border-bottom:1px solid #bfdbfe;\"><a href=\"app://allegato-apri-" + n +
             L"\" style=\"color:#2563eb;font-weight:600;text-decoration:none;\">&#128206; " + EscapeHtml(a.nome) + L"</a>";
        if (!a.descrizione.empty())
            h += L" <span style=\"color:#6b7280;font-size:0.9em;\"> - " + EscapeHtml(a.descrizione) + L"</span>";
        h += L" &nbsp;<a href=\"app://allegato-salva-" + n + L"\" style=\"background:#dbeafe;color:#2563eb;padding:2px 8px;"
             L"border-radius:10px;font-size:0.78em;font-weight:600;text-decoration:none;\">Salva con nome</a></li>";
    }
    return h + L"</ul></div>";
}

void MostraFattura(int i)
{
    if (i < 0 || i >= (int)g_fattureInfo.size()) return;
    g_corrente = i;
    HCURSOR vecchio = SetCursor(LoadCursor(NULL, IDC_WAIT));
    g_allegati = g_fattureInfo[i].allegati ? g_pParser->EstraiAllegati(g_fattureInfo[i].filePath) : std::vector<AllegatoInfo>();

    std::wstring html;
    const bool ok = HtmlFattura(i, html);
    if (!ok)
        html = L"<html><head></head><body style=\"font-family:'Segoe UI',sans-serif;padding:3em\"><h2>Impossibile visualizzare la fattura</h2>"
               L"<p>Il file non è più leggibile oppure il foglio di stile non è adatto.</p></body></html>";
    size_t fine = html.rfind(L"</body>");
    if (fine == std::wstring::npos) fine = html.rfind(L"</BODY>");
    html.insert(fine == std::wstring::npos ? html.size() : fine, BuildAttachmentsHtml());

    const std::wstring p = g_extractPath + L"vista.html";
    FatturaViewer::SaveHTMLToFile(html, p);
    if (g_hBrowserWnd) FatturaViewer::NavigateToHTML(g_hBrowserWnd, p);
    SetCursor(vecchio);

    std::wstring s = ok ? L"Fattura visualizzata" : L"Fattura non visualizzabile";
    if (!g_allegati.empty()) s += L" | " + std::to_wstring(g_allegati.size()) + (g_allegati.size() == 1 ? L" allegato" : L" allegati");
    Stato(s);
    UpdateNavButtons();
}

void MostraRiga(int riga)
{
    const int i = FatturaDellaRiga(riga);
    if (i >= 0) MostraFattura(i);
}

static void ImpostaZoom(int livello)
{
    g_zoomLevel = max(50, min(200, livello));
    if (g_hBrowserWnd) FatturaViewer::SetZoom(g_hBrowserWnd, g_zoomLevel);
    if (g_hLabelZoom) SetWindowTextW(g_hLabelZoom, (std::to_wstring(g_zoomLevel) + L"%").c_str());
    if (g_hBtnZoomIn)  EnableWindow(g_hBtnZoomIn, g_zoomLevel < 200);
    if (g_hBtnZoomOut) EnableWindow(g_hBtnZoomOut, g_zoomLevel > 50);
}

void OnApplySpecificStylesheet(HWND hWnd, const std::wstring& nomeFile)
{
    const std::wstring p = GetResourcesPath() + nomeFile;
    if (GetFileAttributesW(p.c_str()) == INVALID_FILE_ATTRIBUTES)
    {
        MessageBoxW(hWnd, (L"Foglio di stile non trovato:\n" + p).c_str(), L"Errore", MB_OK | MB_ICONERROR);
        return;
    }
    g_lastXsltPath = p;
    SaveStylesheetPreference(p);
    Stato(L"Foglio di stile: " + nomeFile);
    MostraFattura(g_corrente);
}

// ===========================================================================
//  Stampa e PDF
// ===========================================================================
static std::wstring NomePdf(const FatturaInfo& f)
{
    return NomeFileSicuro(f.cedenteDenominazione + L" - Fattura " + f.numero + L" del " + f.data) + L".pdf";
}

static bool ScegliFatture(HWND hWnd, std::vector<int>& scelte)
{
    if (g_occupato) return false;
    scelte = FattureScelte();
    if (scelte.empty())
        MessageBoxW(hWnd, L"Seleziona o spunta almeno una fattura nell'elenco.", L"Nessuna fattura scelta", MB_OK | MB_ICONINFORMATION);
    return !scelte.empty();
}

// Stampa di Windows, per i PC senza un browser adatto. Usa un visualizzatore a parte, fuori dalla vista.
static void StampaConWindows(HWND hWnd, const std::wstring& htmlPath)
{
    static HWND vista = NULL;
    if (!vista) vista = FatturaViewer::CreateBrowserControl(hWnd, hInst, -2000, 0, 900, 1200);
    if (!vista) return;
    FatturaViewer::NavigateToHTML(vista, htmlPath);
    bool pronta = false;
    {
        Avanzamento av(hWnd, L"Preparazione della stampa");
        av.Passo(1, 1, L"Impaginazione...");
        for (int i = 0; i < 1200 && av.Continua(); ++i)
        {
            Sleep(50);
            // I primi istanti lo stato è ancora quello della pagina precedente
            if (i > 6 && FatturaViewer::Pronto(vista)) { pronta = true; break; }
        }
    }
    if (pronta) FatturaViewer::PrintDocument(vista);
}

static bool PossoCrearePdf(HWND hWnd)
{
    if (!Esportazione::TrovaBrowser().empty()) return true;
    if (MessageBoxW(hWnd, L"Per salvare direttamente in PDF serve un browser come Edge, Chrome, Brave o Vivaldi, e su questo PC non ne risulta nessuno.\n\n"
                          L"Puoi ottenere lo stesso un PDF dalla stampa di Windows, scegliendo la stampante \"Microsoft Print to PDF\".\n\n"
                          L"Vuoi aprirla adesso?", L"Salva in PDF", MB_YESNO | MB_ICONINFORMATION) == IDYES)
        OnStampa(hWnd);
    return false;
}

static void FirmaSeAttiva(HWND hWnd, const std::wstring& pdf, const PdfSignConfig& cfg, bool& avvisato)
{
    if (!cfg.enabled) return;
    std::wstring err;
    if (!PdfSigner::SignPdf(pdf, cfg, err) && !avvisato)
    {
        avvisato = true;
        MessageBoxW(hWnd, (L"Errore durante la firma del PDF:\n" + err + L"\n\nIl PDF è stato salvato senza firma.").c_str(), L"Avviso", MB_OK | MB_ICONWARNING);
    }
}

// Prepara l'HTML di tutte le fatture indicate. Le fatture non trasformabili finiscono in "falliti".
static std::vector<std::wstring> PreparaHtml(const std::vector<int>& scelte, std::vector<std::wstring>& falliti, Avanzamento* av)
{
    std::vector<std::wstring> html;
    for (size_t k = 0; k < scelte.size(); ++k)
    {
        if (av)
        {
            av->Passo(k, scelte.size(), L"Preparazione " + std::to_wstring(k + 1) + L" di " + std::to_wstring(scelte.size()));
            if (!av->Continua()) return {};
        }
        std::wstring h;
        if (HtmlFattura(scelte[k], h)) html.push_back(std::move(h));
        else falliti.push_back(g_fattureInfo[scelte[k]].nomeOriginale);
    }
    return html;
}

static void AvvisaFalliti(HWND hWnd, const std::vector<std::wstring>& falliti)
{
    if (!falliti.empty())
        MessageBoxW(hWnd, (L"Non è stato possibile preparare:\n" + ElencoNomi(falliti)).c_str(), L"Attenzione", MB_OK | MB_ICONWARNING);
}

void OnSalvaPdfUnico(HWND hWnd)
{
    std::vector<int> scelte;
    if (!ScegliFatture(hWnd, scelte) || !PossoCrearePdf(hWnd)) return;
    const std::wstring dest = DialogoSalva(hWnd, L"Salva in PDF",
        scelte.size() == 1 ? NomePdf(g_fattureInfo[scelte[0]]) : std::wstring(L"Fatture.pdf"), GUID_PDF);
    if (dest.empty()) return;

    g_occupato = true;
    std::vector<std::wstring> falliti;
    bool ok = false, annullato = false;
    {
        Avanzamento av(hWnd, L"Creazione del PDF");
        const std::vector<std::wstring> html = PreparaHtml(scelte, falliti, &av);
        if (!html.empty())
        {
            const std::wstring p = g_extractPath + L"stampa.html";
            FatturaViewer::SaveHTMLToFile(Esportazione::UnisciHtml(html), p);
            av.Passo(scelte.size(), scelte.size(), L"Scrittura del PDF...");
            ok = Esportazione::CreaPdf(p, dest, g_extractPath, [&] { return av.Continua(); });
        }
        annullato = av.Annullato();
    }
    g_occupato = false;
    AvvisaFalliti(hWnd, falliti);
    if (ok)
    {
        PdfSignConfig cfg;
        bool avvisato = false;
        if (PdfSigner::LoadConfig(cfg)) FirmaSeAttiva(hWnd, dest, cfg, avvisato);
        Notifica(L"PDF salvato", L"success");
        ShellExecuteW(hWnd, L"open", dest.c_str(), NULL, NULL, SW_SHOWNORMAL);
    }
    else if (annullato) Stato(L"Creazione del PDF annullata");
    else MessageBoxW(hWnd, (L"Impossibile creare il PDF:\n" + dest + L"\n\nControlla che il file non sia aperto in un altro programma.").c_str(),
                     L"PDF non creato", MB_OK | MB_ICONERROR);
}

void OnSalvaPdfSeparati(HWND hWnd)
{
    std::vector<int> scelte;
    if (!ScegliFatture(hWnd, scelte) || !PossoCrearePdf(hWnd)) return;
    const std::vector<std::wstring> c = DialogoApri(hWnd, L"Cartella in cui salvare i PDF", true, GUID_PDF);
    if (c.empty()) return;

    g_occupato = true;
    std::vector<std::wstring> falliti;
    size_t creati = 0;
    {
        Avanzamento av(hWnd, L"Creazione dei PDF");
        PdfSignConfig cfg;
        bool avvisato = false;
        const bool firma = PdfSigner::LoadConfig(cfg) && cfg.enabled;
        for (size_t k = 0; k < scelte.size() && av.Continua(); ++k)
        {
            const FatturaInfo& f = g_fattureInfo[scelte[k]];
            av.Passo(k, scelte.size(), L"PDF " + std::to_wstring(k + 1) + L" di " + std::to_wstring(scelte.size()));
            std::wstring h;
            const std::wstring p = g_extractPath + L"stampa.html";
            const std::wstring dest = Esportazione::PercorsoLibero(c[0], NomePdf(f));
            bool ok = HtmlFattura(scelte[k], h);
            if (ok)
            {
                FatturaViewer::SaveHTMLToFile(Esportazione::UnisciHtml({ h }), p);
                ok = Esportazione::CreaPdf(p, dest, g_extractPath, [&] { return av.Continua(); });
            }
            if (av.Annullato()) break;
            if (!ok) { falliti.push_back(f.nomeOriginale); continue; }
            ++creati;
            if (firma) FirmaSeAttiva(hWnd, dest, cfg, avvisato);
        }
    }
    g_occupato = false;
    AvvisaFalliti(hWnd, falliti);
    Notifica(std::to_wstring(creati) + L" PDF salvati", creati ? L"success" : L"warning");
    if (creati) ShellExecuteW(hWnd, L"open", c[0].c_str(), NULL, NULL, SW_SHOWNORMAL);
}

void OnStampa(HWND hWnd)
{
    std::vector<int> scelte;
    if (!ScegliFatture(hWnd, scelte)) return;
    g_occupato = true;
    std::vector<std::wstring> falliti, html;
    {
        Avanzamento av(hWnd, L"Preparazione della stampa");
        html = PreparaHtml(scelte, falliti, &av);
    }
    g_occupato = false;
    AvvisaFalliti(hWnd, falliti);
    if (html.empty()) return;
    std::wstring h = Esportazione::UnisciHtml(html);
    static int n = 0;
    const std::wstring p = g_extractPath + L"stampante" + std::to_wstring(++n) + L".html";
    if (Esportazione::TrovaBrowser().empty())
    {
        FatturaViewer::SaveHTMLToFile(h, p);
        StampaConWindows(hWnd, p);
        return;
    }
    // La finestra del browser propone subito la stampa e si chiude quando è finita
    h.insert(h.rfind(L"</body>"), L"<script>addEventListener('afterprint',function(){close()});"
                                  L"addEventListener('load',function(){setTimeout(function(){print()},300)});</script>");
    FatturaViewer::SaveHTMLToFile(h, p);
    if (Esportazione::ApriStampa(p)) Stato(L"Scegli la stampante nella finestra che si è aperta");
    else StampaConWindows(hWnd, p);
}

// ===========================================================================
//  Allegati
// ===========================================================================
static bool Eseguibile(const std::wstring& nome)
{
    // Solo i tipi noti come innocui si aprono con un clic
    static const std::set<std::wstring> sicuri = { L"pdf", L"png", L"jpg", L"jpeg", L"gif", L"bmp", L"tif", L"tiff", L"webp",
        L"txt", L"csv", L"xml", L"log", L"rtf", L"doc", L"docx", L"xls", L"xlsx", L"ods", L"odt", L"ppt", L"pptx",
        L"zip", L"7z", L"rar", L"p7m", L"eml", L"msg" };
    const size_t punto = nome.find_last_of(L'.');
    return punto == std::wstring::npos || !sicuri.count(Minuscolo(nome.substr(punto + 1)));
}

static void OnSalvaAllegato(HWND hWnd, size_t i)
{
    if (i >= g_allegati.size()) return;
    const AllegatoInfo a = g_allegati[i];
    const std::wstring p = DialogoSalva(hWnd, L"Salva allegato", a.nome, GUID_ALLEGATI);
    if (p.empty()) return;
    if (ScriviFile(p, a.dati.data(), a.dati.size())) Notifica(L"Allegato salvato", L"success");
    else MessageBoxW(hWnd, (L"Impossibile scrivere il file:\n" + p).c_str(), L"Allegato", MB_OK | MB_ICONERROR);
}

static void OnApriAllegato(HWND hWnd, size_t i)
{
    if (i >= g_allegati.size()) return;
    const AllegatoInfo& a = g_allegati[i];
    if (Eseguibile(a.nome))
    {
        if (MessageBoxW(hWnd, (L"\"" + a.nome + L"\" è di un tipo che può contenere un programma, quindi non viene aperto direttamente.\n\n"
                               L"Vuoi salvarlo?").c_str(), L"Allegato", MB_YESNO | MB_ICONWARNING) == IDYES)
            OnSalvaAllegato(hWnd, i);
        return;
    }
    static int n = 0;
    const std::wstring dir = g_extractPath + L"allegato" + std::to_wstring(++n) + L"\\";
    CreateDirectoryW(dir.c_str(), NULL);
    const std::wstring p = dir + a.nome;
    if (!ScriviFile(p, a.dati.data(), a.dati.size()) || (INT_PTR)ShellExecuteW(hWnd, L"open", p.c_str(), NULL, NULL, SW_SHOWNORMAL) <= 32)
        MessageBoxW(hWnd, L"Nessun programma disponibile per aprire questo file.\nPuoi salvarlo con \"Salva con nome\".", L"Allegato", MB_OK | MB_ICONWARNING);
}

void OnSalvaAllegati(HWND hWnd)
{
    std::vector<int> scelte;
    if (!ScegliFatture(hWnd, scelte)) return;
    scelte.erase(std::remove_if(scelte.begin(), scelte.end(), [](int i) { return g_fattureInfo[i].allegati == 0; }), scelte.end());
    if (scelte.empty())
    {
        MessageBoxW(hWnd, L"Le fatture scelte non contengono allegati.", L"Allegati", MB_OK | MB_ICONINFORMATION);
        return;
    }
    const std::vector<std::wstring> c = DialogoApri(hWnd, L"Cartella in cui salvare gli allegati", true, GUID_ALLEGATI);
    if (c.empty()) return;
    size_t salvati = 0, errori = 0;
    g_occupato = true;
    {
        Avanzamento av(hWnd, L"Salvataggio degli allegati");
        for (size_t k = 0; k < scelte.size() && av.Continua(); ++k)
        {
            av.Passo(k, scelte.size(), L"Fattura " + std::to_wstring(k + 1) + L" di " + std::to_wstring(scelte.size()));
            for (const AllegatoInfo& a : g_pParser->EstraiAllegati(g_fattureInfo[scelte[k]].filePath))
                ScriviFile(Esportazione::PercorsoLibero(c[0], a.nome), a.dati.data(), a.dati.size()) ? ++salvati : ++errori;
        }
    }
    g_occupato = false;
    Notifica(std::to_wstring(salvati) + L" allegati salvati", errori ? L"warning" : L"success");
    if (errori) MessageBoxW(hWnd, (std::to_wstring(errori) + L" allegati non sono stati salvati.").c_str(), L"Allegati", MB_OK | MB_ICONWARNING);
}

// ===========================================================================
//  Uso da riga di comando, senza finestre
//    FatturaView.exe --pdf uscita.pdf file_o_cartelle...
//    FatturaView.exe --elenco uscita.txt file_o_cartelle...   (testo separato da tabulazioni)
// ===========================================================================
static std::wstring PercorsoCompleto(const std::wstring& p)
{
    wchar_t b[32768];
    const DWORD n = GetFullPathNameW(p.c_str(), 32768, b, NULL);
    return n && n < 32768 ? std::wstring(b, n) : p;
}

static int EseguiDaRigaDiComando(const std::vector<std::wstring>& arg)
{
    if (arg.size() < 3) return 1;
    const std::wstring uscita = PercorsoCompleto(arg[1]);
    std::vector<std::wstring> percorsi;
    for (size_t i = 2; i < arg.size(); ++i) percorsi.push_back(PercorsoCompleto(arg[i]));
    EsitoCaricamento e = g_pParser->Carica(percorsi);
    g_fattureInfo = e.fatture;

    if (arg[0] == L"--elenco")
    {
        std::wstring t;
        for (const FatturaInfo& f : e.fatture)
        {
            t += L"FATTURA\t" + f.nomeOriginale + L"\t" + f.numero + L"\t" + f.DataItaliana() + L"\t" + f.cedenteDenominazione + L"\t" +
                 f.cessionarioDenominazione + L"\t" + f.ImportoItaliano() + L"\t" + (f.semplificata ? L"semplificata" : L"ordinaria") + L"\r\n";
            for (const AllegatoInfo& a : g_pParser->EstraiAllegati(f.filePath))
                t += L"ALLEGATO\t" + a.nome + L"\t" + std::to_wstring(a.dati.size()) + L"\r\n";
        }
        for (const std::wstring& n : e.errori) t += L"ILLEGGIBILE\t" + n + L"\r\n";
        t += L"IGNORATI\t" + std::to_wstring(e.ignorati) + L"\r\n";
        FatturaViewer::SaveHTMLToFile(t, uscita);
        return e.fatture.empty() ? 1 : 0;
    }

    std::vector<int> tutte(e.fatture.size());
    std::iota(tutte.begin(), tutte.end(), 0);
    std::vector<std::wstring> falliti;
    const std::vector<std::wstring> html = PreparaHtml(tutte, falliti, nullptr);
    if (html.empty()) return 1;
    const std::wstring p = g_extractPath + L"stampa.html";
    FatturaViewer::SaveHTMLToFile(Esportazione::UnisciHtml(html), p);
    return Esportazione::CreaPdf(p, uscita, g_extractPath) && falliti.empty() ? 0 : 1;
}

static HICON CreateBadgeIcon(int size, COLORREF bgColor, const wchar_t* text)
{
    HDC hScreenDC = GetDC(NULL);

    BITMAPINFO bmi = {};
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = size;
    bmi.bmiHeader.biHeight = size; // bottom-up per CreateIconIndirect
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;

    DWORD* pBits = NULL;
    HBITMAP hColor = CreateDIBSection(hScreenDC, &bmi, DIB_RGB_COLORS, (void**)&pBits, NULL, 0);
    if (!hColor) { ReleaseDC(NULL, hScreenDC); return NULL; }

    HDC hMemDC = CreateCompatibleDC(hScreenDC);
    HBITMAP hOldBmp = (HBITMAP)SelectObject(hMemDC, hColor);
    memset(pBits, 0, size * size * 4);

    int rBase = GetRValue(bgColor);
    int gBase = GetGValue(bgColor);
    int bBase = GetBValue(bgColor);

    // Forma: rettangolo arrotondato stile squircle moderno
    int margin = 2;
    int cornerRadius = size / 5;

    // Gradiente verticale clippato alla forma arrotondata (chiaro in alto, scuro in basso)
    HRGN hRgn = CreateRoundRectRgn(margin, margin, size - margin + 1, size - margin + 1,
                                     cornerRadius * 2, cornerRadius * 2);
    SelectClipRgn(hMemDC, hRgn);

    TRIVERTEX vert[2] = {};
    vert[0].x = 0;
    vert[0].y = 0;
    vert[0].Red   = (USHORT)(min(255, rBase + 40) << 8);
    vert[0].Green = (USHORT)(min(255, gBase + 40) << 8);
    vert[0].Blue  = (USHORT)(min(255, bBase + 40) << 8);
    vert[1].x = size;
    vert[1].y = size;
    vert[1].Red   = (USHORT)(max(0, rBase - 25) << 8);
    vert[1].Green = (USHORT)(max(0, gBase - 25) << 8);
    vert[1].Blue  = (USHORT)(max(0, bBase - 25) << 8);
    GRADIENT_RECT gRect = { 0, 1 };
    GradientFill(hMemDC, vert, 2, &gRect, 1, GRADIENT_FILL_RECT_V);

    SelectClipRgn(hMemDC, NULL);
    DeleteObject(hRgn);

    // Bordo sottile più scuro per definizione
    HBRUSH hOldBr = (HBRUSH)SelectObject(hMemDC, GetStockObject(NULL_BRUSH));
    HPEN hBorderPen = CreatePen(PS_SOLID, 1,
        RGB(max(0, rBase - 50), max(0, gBase - 50), max(0, bBase - 50)));
    HPEN hOldPn = (HPEN)SelectObject(hMemDC, hBorderPen);
    RoundRect(hMemDC, margin, margin, size - margin, size - margin,
              cornerRadius * 2, cornerRadius * 2);
    SelectObject(hMemDC, hOldPn);
    SelectObject(hMemDC, hOldBr);
    DeleteObject(hBorderPen);

    // Lettera con ombra sottile per profondità
    SetBkMode(hMemDC, TRANSPARENT);
    int textLen = lstrlenW(text);
    int fontSize = (textLen > 1) ? -(size * 3 / 8) : -(size * 5 / 8);
    HFONT hFont = CreateFontW(fontSize, 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
        CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");
    HFONT hOldFont = (HFONT)SelectObject(hMemDC, hFont);

    // Ombra della lettera (1px offset in basso a destra)
    SetTextColor(hMemDC, RGB(max(0, rBase - 70), max(0, gBase - 70), max(0, bBase - 70)));
    RECT rcShadow = { 1, 1, size + 1, size + 1 };
    DrawTextW(hMemDC, text, -1, &rcShadow, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    // Lettera bianca
    SetTextColor(hMemDC, RGB(255, 255, 255));
    RECT rc = { 0, 0, size, size };
    DrawTextW(hMemDC, text, -1, &rc, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    SelectObject(hMemDC, hOldFont);
    DeleteObject(hFont);

    SelectObject(hMemDC, hOldBmp);
    DeleteDC(hMemDC);

    // Imposta alpha a 255 per i pixel disegnati (pre-multiplied alpha)
    for (int i = 0; i < size * size; i++)
    {
        if (pBits[i] & 0x00FFFFFF)
            pBits[i] |= 0xFF000000;
    }

    // Maschera monocromatica (tutto nero = completamente opaco)
    HBITMAP hMask = CreateBitmap(size, size, 1, 1, NULL);
    HDC hMaskDC = CreateCompatibleDC(hScreenDC);
    HBITMAP hOldMask = (HBITMAP)SelectObject(hMaskDC, hMask);
    RECT rcMask = { 0, 0, size, size };
    FillRect(hMaskDC, &rcMask, (HBRUSH)GetStockObject(BLACK_BRUSH));
    SelectObject(hMaskDC, hOldMask);
    DeleteDC(hMaskDC);
    ReleaseDC(NULL, hScreenDC);

    ICONINFO ii = {};
    ii.fIcon = TRUE;
    ii.hbmColor = hColor;
    ii.hbmMask = hMask;
    HICON hIcon = CreateIconIndirect(&ii);

    DeleteObject(hColor);
    DeleteObject(hMask);
    return hIcon;
}

// Crea un'icona stile documento Office: pagina bianca con fascia colorata a sinistra e lettera
static HICON CreateDocumentBadgeIcon(int size, COLORREF accentColor, const wchar_t* letter)
{
    HDC hScreenDC = GetDC(NULL);

    BITMAPINFO bmi = {};
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = size;
    bmi.bmiHeader.biHeight = size;
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;

    DWORD* pBits = NULL;
    HBITMAP hColor = CreateDIBSection(hScreenDC, &bmi, DIB_RGB_COLORS, (void**)&pBits, NULL, 0);
    if (!hColor) { ReleaseDC(NULL, hScreenDC); return NULL; }

    HDC hMemDC = CreateCompatibleDC(hScreenDC);
    HBITMAP hOldBmp = (HBITMAP)SelectObject(hMemDC, hColor);
    memset(pBits, 0, size * size * 4);

    int rBase = GetRValue(accentColor);
    int gBase = GetGValue(accentColor);
    int bBase = GetBValue(accentColor);

    int margin = 1;
    int stripeW = size * 2 / 5;
    int foldSize = size / 7;

    // 1. Corpo documento (sfondo bianco/grigio chiaro con bordo sottile)
    HBRUSH hDocBr = CreateSolidBrush(RGB(250, 250, 254));
    HPEN hDocPen = CreatePen(PS_SOLID, 1, RGB(195, 200, 212));
    HBRUSH hOldBr = (HBRUSH)SelectObject(hMemDC, hDocBr);
    HPEN hOldPn = (HPEN)SelectObject(hMemDC, hDocPen);
    RoundRect(hMemDC, stripeW - 2, margin, size - margin, size - margin, 2, 2);
    SelectObject(hMemDC, hOldPn);
    SelectObject(hMemDC, hOldBr);
    DeleteObject(hDocPen);
    DeleteObject(hDocBr);

    // 2. Righe di testo simulate (linee grigie orizzontali)
    HPEN hLinePen = CreatePen(PS_SOLID, 1, RGB(215, 218, 228));
    HPEN hOldLinePen = (HPEN)SelectObject(hMemDC, hLinePen);
    int lineX0 = stripeW + 3;
    int lineX1 = size - margin - 4;
    int lineY = margin + foldSize + 4;
    for (int i = 0; i < 4 && lineY < size - margin - 5; i++)
    {
        MoveToEx(hMemDC, lineX0, lineY, NULL);
        LineTo(hMemDC, lineX1 - (i == 2 ? 5 : 0), lineY);
        lineY += 5;
    }
    SelectObject(hMemDC, hOldLinePen);
    DeleteObject(hLinePen);

    // 3. Angolo piegato (dog-ear) in alto a destra
    POINT foldPts[3] = {
        { size - margin - foldSize, margin },
        { size - margin,            margin + foldSize },
        { size - margin - foldSize, margin + foldSize }
    };
    HBRUSH hFoldBr = CreateSolidBrush(RGB(230, 232, 242));
    HPEN hFoldPen = CreatePen(PS_SOLID, 1, RGB(195, 200, 212));
    SelectObject(hMemDC, hFoldBr);
    SelectObject(hMemDC, hFoldPen);
    Polygon(hMemDC, foldPts, 3);
    DeleteObject(hFoldBr);
    DeleteObject(hFoldPen);

    // 4. Fascia colorata a sinistra con gradiente
    HRGN hStripeRgn = CreateRoundRectRgn(margin, margin + 2, stripeW + 1, size - margin - 1, 5, 5);
    SelectClipRgn(hMemDC, hStripeRgn);

    TRIVERTEX vert[2] = {};
    vert[0].x = margin;
    vert[0].y = margin;
    vert[0].Red   = (USHORT)(min(255, rBase + 35) << 8);
    vert[0].Green = (USHORT)(min(255, gBase + 35) << 8);
    vert[0].Blue  = (USHORT)(min(255, bBase + 35) << 8);
    vert[1].x = stripeW + 1;
    vert[1].y = size - margin;
    vert[1].Red   = (USHORT)(max(0, rBase - 20) << 8);
    vert[1].Green = (USHORT)(max(0, gBase - 20) << 8);
    vert[1].Blue  = (USHORT)(max(0, bBase - 20) << 8);
    GRADIENT_RECT gRect = { 0, 1 };
    GradientFill(hMemDC, vert, 2, &gRect, 1, GRADIENT_FILL_RECT_V);

    SelectClipRgn(hMemDC, NULL);
    DeleteObject(hStripeRgn);

    // 5. Lettera bianca sulla fascia colorata
    SetBkMode(hMemDC, TRANSPARENT);
    SetTextColor(hMemDC, RGB(255, 255, 255));
    HFONT hFont = CreateFontW(-(stripeW * 3 / 4), 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
        CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");
    HFONT hOldFont = (HFONT)SelectObject(hMemDC, hFont);
    RECT rcLetter = { margin, margin, stripeW + 1, size - margin };
    DrawTextW(hMemDC, letter, -1, &rcLetter, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
    SelectObject(hMemDC, hOldFont);
    DeleteObject(hFont);

    SelectObject(hMemDC, hOldBmp);
    DeleteDC(hMemDC);

    for (int i = 0; i < size * size; i++)
    {
        if (pBits[i] & 0x00FFFFFF)
            pBits[i] |= 0xFF000000;
    }

    HBITMAP hMask = CreateBitmap(size, size, 1, 1, NULL);
    HDC hMaskDC = CreateCompatibleDC(hScreenDC);
    HBITMAP hOldMask = (HBITMAP)SelectObject(hMaskDC, hMask);
    RECT rcMask = { 0, 0, size, size };
    FillRect(hMaskDC, &rcMask, (HBRUSH)GetStockObject(BLACK_BRUSH));
    SelectObject(hMaskDC, hOldMask);
    DeleteDC(hMaskDC);
    ReleaseDC(NULL, hScreenDC);

    ICONINFO ii = {};
    ii.fIcon = TRUE;
    ii.hbmColor = hColor;
    ii.hbmMask = hMask;
    HICON hIcon = CreateIconIndirect(&ii);

    DeleteObject(hColor);
    DeleteObject(hMask);
    return hIcon;
}

HWND CreateToolbar(HWND hParent, HINSTANCE hInst)
{
    // Crea la toolbar con stile moderno
    HWND hToolbar = CreateWindowEx(0, TOOLBARCLASSNAME, NULL,
        WS_CHILD | WS_VISIBLE | TBSTYLE_FLAT | TBSTYLE_TOOLTIPS | TBSTYLE_LIST,
        0, 0, 0, 0,
        hParent, (HMENU)IDC_TOOLBAR, hInst, NULL);

    if (!hToolbar)
        return NULL;

    SendMessage(hToolbar, TB_BUTTONSTRUCTSIZE, (WPARAM)sizeof(TBBUTTON), 0);

    // Crea image list 32x32 con supporto alpha per icone moderne
    const int iconSize = 32;
    HIMAGELIST hImageList = ImageList_Create(iconSize, iconSize, ILC_COLOR32 | ILC_MASK, 4, 0);

    // Indice 0: Apri - icona cartella aperta dal sistema (Windows 10/11 nativa)
    SHSTOCKICONINFO sii = {};
    sii.cbSize = sizeof(sii);
    if (SUCCEEDED(SHGetStockIconInfo(SIID_FOLDEROPEN, SHGSI_ICON | SHGSI_LARGEICON, &sii)))
    {
        ImageList_AddIcon(hImageList, sii.hIcon);
        DestroyIcon(sii.hIcon);
    }
    else
    {
        HICON hFallback = (HICON)LoadImage(NULL, IDI_APPLICATION, IMAGE_ICON, iconSize, iconSize, LR_SHARED);
        ImageList_AddIcon(hImageList, hFallback);
    }

    // Indice 1: Ministero - icona stile documento con fascia blue e "M"
    HICON hIconM = CreateDocumentBadgeIcon(iconSize, RGB(37, 99, 235), L"M");
    if (hIconM) { ImageList_AddIcon(hImageList, hIconM); DestroyIcon(hIconM); }

    // Indice 2: Assosoftware - icona stile documento con fascia emerald e "A"
    HICON hIconA = CreateDocumentBadgeIcon(iconSize, RGB(16, 185, 129), L"A");
    if (hIconA) { ImageList_AddIcon(hImageList, hIconA); DestroyIcon(hIconA); }

    // Indice 3: Stampa PDF - badge amber/arancio con "PDF"
    HICON hIconPdf = CreateBadgeIcon(iconSize, RGB(245, 158, 11), L"PDF");
    if (hIconPdf) { ImageList_AddIcon(hImageList, hIconPdf); DestroyIcon(hIconPdf); }

    // Indici 4-6: cartella, stampante (icone di sistema), allegati
    for (SHSTOCKICONID id : { SIID_FOLDER, SIID_PRINTER })
    {
        SHSTOCKICONINFO si = {};
        si.cbSize = sizeof(si);
        if (SUCCEEDED(SHGetStockIconInfo(id, SHGSI_ICON | SHGSI_LARGEICON, &si)))
        {
            ImageList_AddIcon(hImageList, si.hIcon);
            DestroyIcon(si.hIcon);
        }
        else ImageList_AddIcon(hImageList, LoadIcon(NULL, IDI_APPLICATION));
    }
    HICON hIconAll = CreateDocumentBadgeIcon(iconSize, RGB(100, 116, 139), L"+");
    if (hIconAll) { ImageList_AddIcon(hImageList, hIconAll); DestroyIcon(hIconAll); }

    // Indice 7: foglio di stile personalizzato
    HICON hIconX = CreateDocumentBadgeIcon(iconSize, RGB(139, 92, 246), L"X");
    if (hIconX) { ImageList_AddIcon(hImageList, hIconX); DestroyIcon(hIconX); }

    SendMessage(hToolbar, TB_SETIMAGELIST, 0, (LPARAM)hImageList);
    SendMessage(hToolbar, TB_SETBUTTONSIZE, 0, MAKELONG(48, 48));

    // Pulsanti con indici image list (0=Apri, 1=Ministero, 2=Assosoftware, 3=Stampa)
    TBBUTTON tbb[] = {
        {0, IDM_OPEN_ZIP, TBSTATE_ENABLED, BTNS_AUTOSIZE | BTNS_SHOWTEXT, {0}, 0, (INT_PTR)L"Apri"},
        {4, IDM_APRI_CARTELLA, TBSTATE_ENABLED, BTNS_AUTOSIZE | BTNS_SHOWTEXT, {0}, 0, (INT_PTR)L"Cartella"},
        {0, 0, TBSTATE_ENABLED, BTNS_SEP, {0}, 0, 0},
        {1, IDM_APPLY_MINISTERO, 0, BTNS_AUTOSIZE | BTNS_SHOWTEXT, {0}, 0, (INT_PTR)L"Ministero"},
        {2, IDM_APPLY_ASSOSOFTWARE, 0, BTNS_AUTOSIZE | BTNS_SHOWTEXT, {0}, 0, (INT_PTR)L"Assosoftware"},
        {7, IDM_SETTINGS_SELECT_STYLESHEET, TBSTATE_ENABLED, BTNS_AUTOSIZE | BTNS_SHOWTEXT, {0}, 0, (INT_PTR)L"Foglio..."},
        {0, 0, TBSTATE_ENABLED, BTNS_SEP, {0}, 0, 0},
        {5, IDM_PRINT_SELECTED, 0, BTNS_AUTOSIZE | BTNS_SHOWTEXT, {0}, 0, (INT_PTR)L"Stampa"},
        {3, IDM_PDF_UNICO, 0, BTNS_AUTOSIZE | BTNS_SHOWTEXT, {0}, 0, (INT_PTR)L"Salva PDF"},
        {6, IDM_SALVA_ALLEGATI, 0, BTNS_AUTOSIZE | BTNS_SHOWTEXT, {0}, 0, (INT_PTR)L"Allegati"},
    };

    SendMessage(hToolbar, TB_ADDBUTTONS, sizeof(tbb) / sizeof(TBBUTTON), (LPARAM)&tbb);
    SendMessage(hToolbar, TB_AUTOSIZE, 0, 0);

    // Imposta la toolbar a tutta larghezza come una web nav bar
    RECT rcParent;
    GetClientRect(hParent, &rcParent);
    SetWindowPos(hToolbar, NULL, 0, 0, rcParent.right, TOOLBAR_HEIGHT,
        SWP_NOZORDER | SWP_NOACTIVATE);

    return hToolbar;
}

// Ottiene il percorso della cartella dell'applicazione
std::wstring GetApplicationPath()
{
    WCHAR exePath[MAX_PATH];
    GetModuleFileNameW(NULL, exePath, MAX_PATH);

    std::wstring path(exePath);
    size_t lastSlash = path.find_last_of(L"\\/");
    if (lastSlash != std::wstring::npos)
    {
        return path.substr(0, lastSlash + 1);
    }
    return L"";
}

// Carica la preferenza del foglio di stile dal Registry
void LoadStylesheetPreference()
{
    HKEY hKey;
    LONG result = RegOpenKeyExW(HKEY_CURRENT_USER, L"Software\\FatturaElettronicaViewer", 0, KEY_READ, &hKey);

    if (result == ERROR_SUCCESS)
    {
        WCHAR savedPath[MAX_PATH] = { 0 };
        DWORD dataSize = sizeof(savedPath);
        result = RegQueryValueExW(hKey, L"StylesheetPath", NULL, NULL, (LPBYTE)savedPath, &dataSize);

        if (result == ERROR_SUCCESS)
        {
            g_lastXsltPath = savedPath;
        }
        else
        {
            // Default: Assosoftware
            std::wstring resourcesPath = GetResourcesPath();
            g_lastXsltPath = resourcesPath + L"FoglioStileAssoSoftware.xsl";
        }

        RegCloseKey(hKey);
    }
    else
    {
        // Prima esecuzione: usa Assosoftware come predefinito
        std::wstring resourcesPath = GetResourcesPath();
        g_lastXsltPath = resourcesPath + L"FoglioStileAssoSoftware.xsl";
        SaveStylesheetPreference(g_lastXsltPath);
    }
}

// Salva la preferenza del foglio di stile nel Registry
void SaveStylesheetPreference(const std::wstring& path)
{
    HKEY hKey;
    LONG result = RegCreateKeyExW(HKEY_CURRENT_USER, L"Software\\FatturaElettronicaViewer", 0, NULL, 
        REG_OPTION_NON_VOLATILE, KEY_WRITE, NULL, &hKey, NULL);

    if (result == ERROR_SUCCESS)
    {
        RegSetValueExW(hKey, L"StylesheetPath", 0, REG_SZ, 
            (LPBYTE)path.c_str(), 
            (DWORD)((path.length() + 1) * sizeof(wchar_t)));

        RegCloseKey(hKey);
    }
}

// Ottiene la lista dei fogli di stile dalla cartella Resources
std::vector<std::wstring> GetStylesheetsFromResources()
{
    std::vector<std::wstring> stylesheets;

    // Lista di percorsi da cercare (utile per debug e release)
    std::vector<std::wstring> searchPaths = {
        g_appPath + L"Resources\\*.xsl",           // Release: accanto all'exe
        g_appPath + L"..\\..\\Resources\\*.xsl",   // Debug: due livelli sopra (da x64\Debug)
        g_appPath + L"..\\Resources\\*.xsl"        // Debug alternativo: un livello sopra
    };

    for (const auto& searchPath : searchPaths)
    {
        WIN32_FIND_DATAW findData;
        HANDLE hFind = FindFirstFileW(searchPath.c_str(), &findData);

        if (hFind != INVALID_HANDLE_VALUE)
        {
            do
            {
                if (!(findData.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY))
                {
                    // Verifica che non sia un duplicato
                    std::wstring fileName = findData.cFileName;
                    if (std::find(stylesheets.begin(), stylesheets.end(), fileName) == stylesheets.end())
                    {
                        stylesheets.push_back(fileName);
                    }
                }
            } while (FindNextFileW(hFind, &findData));

            FindClose(hFind);

            // Se abbiamo trovato file, non cercare oltre
            if (!stylesheets.empty())
                break;
        }
    }

    return stylesheets;
}

// Trova il percorso reale della cartella Resources (anche durante il debug)
std::wstring GetResourcesPath()
{
    std::vector<std::wstring> possiblePaths = {
        g_appPath + L"Resources\\",           // Release: accanto all'exe
        g_appPath + L"..\\..\\Resources\\",   // Debug: due livelli sopra (da x64\Debug)
        g_appPath + L"..\\Resources\\"        // Debug alternativo: un livello sopra
    };

    for (const auto& path : possiblePaths)
    {
        DWORD attribs = GetFileAttributesW(path.c_str());
        if (attribs != INVALID_FILE_ATTRIBUTES && (attribs & FILE_ATTRIBUTE_DIRECTORY))
        {
            return path;
        }
    }

    // Default: assume sia accanto all'exe
    return g_appPath + L"Resources\\";
}

// Applica tema moderno con palette Blue brand alla finestra
// Porta il tema in uso su finestra, controlli e pagina iniziale
void ApplicaTema(HWND hWnd)
{
    SetClassLongPtrW(hWnd, GCLP_HBRBACKGROUND, (LONG_PTR)Tema::Sfondo());
    Tema::ApplicaA(hWnd);
    ApplyModernWindowTheme(hWnd);
    DrawMenuBar(hWnd);
    if (g_corrente < 0 && g_hBrowserWnd)
        FatturaViewer::ShowWelcomePage(g_hBrowserWnd);
}

void ApplyModernWindowTheme(HWND hWnd)
{
    // 1. BORDI ARROTONDATI (Windows 11)
    DWM_WINDOW_CORNER_PREFERENCE cornerPref = DWMWCP_ROUND;
    DwmSetWindowAttribute(hWnd, DWMWA_WINDOW_CORNER_PREFERENCE, &cornerPref, sizeof(cornerPref));

    // 2. TITLE BAR - Blue brand
    COLORREF captionColor = Tema::Scuro() ? RGB(30, 41, 59) : RGB(59, 130, 246);
    DwmSetWindowAttribute(hWnd, DWMWA_CAPTION_COLOR, &captionColor, sizeof(captionColor));

    // 3. TESTO TITLE BAR BIANCO
    COLORREF textColor = RGB(255, 255, 255);
    DwmSetWindowAttribute(hWnd, DWMWA_TEXT_COLOR, &textColor, sizeof(textColor));

    // 4. BORDO - Blue scuro
    COLORREF borderColor = Tema::Scuro() ? RGB(51, 65, 85) : RGB(37, 99, 235);
    DwmSetWindowAttribute(hWnd, DWMWA_BORDER_COLOR, &borderColor, sizeof(borderColor));

    // 5. Bordi arrotondati moderni
    MARGINS margins = { 0, 0, 0, 0 };
    DwmExtendFrameIntoClientArea(hWnd, &margins);
}

// Create an icon from resources replacing a solid background color with transparency
HICON CreateIconWithTransparentBackground(HINSTANCE hInst, int resId, COLORREF bgColor)
{
    HICON hIcon = (HICON)LoadImageW(hInst, MAKEINTRESOURCEW(resId), IMAGE_ICON, 0, 0, LR_DEFAULTCOLOR);
    if (!hIcon)
        return NULL;

    ICONINFO ii;
    if (!GetIconInfo(hIcon, &ii))
        return hIcon;

    BITMAP bmpColor = {0};
    if (ii.hbmColor)
        GetObject(ii.hbmColor, sizeof(bmpColor), &bmpColor);

    HDC hdc = GetDC(NULL);

    if (ii.hbmColor)
    {
        int w = bmpColor.bmWidth;
        int h = bmpColor.bmHeight;
        BITMAPINFO bi = {0};
        bi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
        bi.bmiHeader.biWidth = w;
        bi.bmiHeader.biHeight = -h; // top-down
        bi.bmiHeader.biPlanes = 1;
        bi.bmiHeader.biBitCount = 32;
        bi.bmiHeader.biCompression = BI_RGB;

        void* pvBits = NULL;
        HBITMAP hbm32 = CreateDIBSection(hdc, &bi, DIB_RGB_COLORS, &pvBits, NULL, 0);
        if (hbm32 && pvBits)
        {
            HDC hMem = CreateCompatibleDC(hdc);
            HBITMAP hOld = (HBITMAP)SelectObject(hMem, hbm32);
            HDC hIconDC = CreateCompatibleDC(hdc);
            HBITMAP hOld2 = (HBITMAP)SelectObject(hIconDC, ii.hbmColor);

            BitBlt(hMem, 0, 0, w, h, hIconDC, 0, 0, SRCCOPY);

            DWORD* pixels = (DWORD*)pvBits;
            COLORREF target = bgColor & 0x00FFFFFF;
            for (int y = 0; y < h; ++y)
            {
                for (int x = 0; x < w; ++x)
                {
                    DWORD px = pixels[y * w + x];
                    COLORREF col = RGB(GetRValue(px), GetGValue(px), GetBValue(px));
                    if ((col & 0x00FFFFFF) == target)
                        pixels[y * w + x] = 0x00000000; // fully transparent
                    else
                        pixels[y * w + x] = 0xFF000000 | (px & 0x00FFFFFF);
                }
            }

            ICONINFO newii = {0};
            newii.fIcon = ii.fIcon;
            newii.xHotspot = ii.xHotspot;
            newii.yHotspot = ii.yHotspot;
            newii.hbmMask = ii.hbmMask;
            newii.hbmColor = hbm32;

            HICON hNewIcon = CreateIconIndirect(&newii);

            SelectObject(hIconDC, hOld2);
            DeleteDC(hIconDC);
            SelectObject(hMem, hOld);
            DeleteDC(hMem);
            DeleteObject(hbm32);

            ReleaseDC(NULL, hdc);
            if (ii.hbmColor) DeleteObject(ii.hbmColor);
            if (ii.hbmMask) DeleteObject(ii.hbmMask);
            DestroyIcon(hIcon);

            return hNewIcon;
        }
    }

    if (ii.hbmColor) DeleteObject(ii.hbmColor);
    if (ii.hbmMask) DeleteObject(ii.hbmMask);
    ReleaseDC(NULL, hdc);
    return hIcon;
}

INT_PTR CALLBACK LicenseDialogProc(HWND hDlg, UINT message, WPARAM wParam, LPARAM lParam)
{
    static HFONT hLicenseFont = NULL;
    if (const INT_PTR t = Tema::Dialogo(hDlg, message, wParam, lParam)) return t;
    switch (message)
    {
    case WM_INITDIALOG:
    {
        // Cerca LICENSE prima in g_appPath, poi in working dir
        std::wstring text;
        std::wstring licensePath = g_appPath + L"LICENSE";
        FILE* f = nullptr;
        _wfopen_s(&f, licensePath.c_str(), L"rt, ccs=UTF-8");
        if (!f) {
            // Prova anche working directory
            _wfopen_s(&f, L"LICENSE", L"rt, ccs=UTF-8");
        }
        if (f) {
            wchar_t buf[1024];
            while (fgetws(buf, 1024, f))
                text += buf;
            fclose(f);
        } else {
            // Versione inglese hardcoded
            text =
                L"MIT License\r\n\r\n"
                L"Copyright (c) 2026 Roberto Ferri\r\n\r\n"
                L"Permission is hereby granted, free of charge, to any person obtaining a copy\r\n"
                L"of this software and associated documentation files (the \"Software\"), to deal\r\n"
                L"in the Software without restriction, including without limitation the rights\r\n"
                L"to use, copy, modify, merge, publish, distribute, sublicense, and/or sell\r\n"
                L"copies of the Software, and to permit persons to whom the Software is\r\n"
                L"furnished to do so, subject to the following conditions:\r\n\r\n"
                L"The above copyright notice and this permission notice shall be included in all\r\n"
                L"copies or substantial portions of the Software.\r\n\r\n"
                L"THE SOFTWARE IS PROVIDED \"AS IS\", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR\r\n"
                L"IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,\r\n"
                L"FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE\r\n"
                L"AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER\r\n"
                L"LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,\r\n"
                L"OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE\r\n"
                L"SOFTWARE.\r\n";
        }
        // Aggiungi versione italiana (solo ASCII)
        text += L"\r\n\r\n--- Versione italiana non ufficiale ---\r\n";
        text += L"Licenza MIT\r\n\r\n";
        text += L"Copyright (c) 2026 Roberto Ferri\r\n\r\n";
        text += L"Con la presente si concede gratuitamente a chiunque ottenga una copia di questo software e dei relativi file di documentazione (il 'Software'), il permesso di trattare il Software senza restrizioni, inclusi senza limitazione i diritti di usare, copiare, modificare, unire, pubblicare, distribuire, concedere in sublicenza e/o vendere copie del Software, e di permettere alle persone a cui il Software e' fornito di farlo, alle seguenti condizioni:\r\n\r\n";
        text += L"L'avviso di copyright di cui sopra e questo avviso di autorizzazione devono essere inclusi in tutte le copie o parti sostanziali del Software.\r\n\r\n";
        text += L"IL SOFTWARE VIENE FORNITO 'COSI' COM'E'', SENZA GARANZIE DI ALCUN TIPO, ESPLICITE O IMPLICITE, INCLUSE MA NON LIMITATE ALLE GARANZIE DI COMMERCIABILITA', IDONEITA' PER UNO SCOPO PARTICOLARE E NON VIOLAZIONE. IN NESSUN CASO GLI AUTORI O I DETENTORI DEL COPYRIGHT SARANNO RESPONSABILI PER QUALSIASI RECLAMO, DANNO O ALTRA RESPONSABILITA', SIA IN UN'AZIONE DI CONTRATTO, ILLECITO O ALTRO, DERIVANTE DA, O IN CONNESSIONE CON IL SOFTWARE O L'USO O ALTRI RAPPORTI NEL SOFTWARE.\r\n";
        // Format nicer: add clear title, separators and paragraph spacing
        std::wstring formatted;
        formatted += L"MIT License\r\n";
        formatted += L"\r\n";
        formatted += L"Copyright (c) 2026 Roberto Ferri\r\n";
        // Use plain ASCII separator to avoid rendering issues with some fonts
        formatted += L"------------------------------------------------------------\r\n\r\n";

        // Ensure paragraphs are separated by an empty line for readability
        auto appendWithParagraphs = [&formatted](const std::wstring& src)
        {
            // split on \r\n and rejoin ensuring single blank line between paragraphs
            size_t pos = 0;
            size_t len = src.length();
            std::wstring paragraph;
            for (size_t i = 0; i < len; ++i)
            {
                paragraph += src[i];
                if (i + 1 < len && src[i] == L'\r' && src[i+1] == L'\n')
                {
                    // consume the \n as well
                    ++i;
                    // trim trailing spaces
                    while (!paragraph.empty() && (paragraph.back() == L'\r' || paragraph.back() == L'\n'))
                        paragraph.pop_back();
                    // add paragraph and a blank line
                    formatted += paragraph;
                    formatted += L"\r\n\r\n";
                    paragraph.clear();
                }
            }
            if (!paragraph.empty())
            {
                formatted += paragraph;
                formatted += L"\r\n\r\n";
            }
        };

        appendWithParagraphs(text);

        // Italian section header
        formatted += L"--- Versione italiana (non ufficiale) ---\r\n\r\n";
        // Build italian text from existing appended portion (we appended italian already in 'text')
        // To avoid duplication if italian already included, append nothing extra here.

        SetDlgItemTextW(hDlg, IDC_LICENSE_TEXT, formatted.c_str());
        // Migliora la formattazione della casella di testo: usa un font leggibile e rendi read-only
        if (!hLicenseFont)
        {
            HDC hdc = GetDC(hDlg);
            int logPixY = GetDeviceCaps(hdc, LOGPIXELSY);
            ReleaseDC(hDlg, hdc);

            // 10pt Segoe UI
            hLicenseFont = CreateFontW(-MulDiv(10, logPixY, 72), 0, 0, 0, FW_NORMAL,
                FALSE, FALSE, FALSE, DEFAULT_CHARSET, OUT_DEFAULT_PRECIS,
                CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                L"Segoe UI");
        }

        HWND hText = GetDlgItem(hDlg, IDC_LICENSE_TEXT);
        if (hText)
        {
            SendMessageW(hText, WM_SETFONT, (WPARAM)hLicenseFont, TRUE);
            // Make sure the control is read-only (if it's an edit control)
            SendMessageW(hText, EM_SETREADONLY, TRUE, 0);
            // Move caret to start and scroll to top
            SendMessageW(hText, EM_SETSEL, 0, 0);
            SendMessageW(hText, EM_SCROLLCARET, 0, 0);
        }

        return (INT_PTR)TRUE;
    }
    case WM_COMMAND:
        if (LOWORD(wParam) == IDOK || LOWORD(wParam) == IDCANCEL)
        {
            if (hLicenseFont)
            {
                DeleteObject(hLicenseFont);
                hLicenseFont = NULL;
            }
            EndDialog(hDlg, LOWORD(wParam));
            return (INT_PTR)TRUE;
        }
        break;
    }
    return (INT_PTR)FALSE;
}
