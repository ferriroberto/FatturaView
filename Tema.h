#pragma once
#include <windows.h>

// Tema chiaro e scuro. "Sistema" segue l'impostazione di Windows e cambia insieme a essa.
// Riguarda solo l'interfaccia: la fattura resta su foglio bianco, come in stampa.
namespace Tema
{
    enum Scelta { SISTEMA = 0, CHIARO = 1, SCURO = 2 };

    void   Inizializza();                 // Da chiamare prima di creare finestre
    Scelta Scelto();
    void   Imposta(Scelta s);             // Salva la preferenza
    bool   Aggiorna();                    // Ricalcola; true se il tema in uso è cambiato
    bool   Scuro();

    // Colore dell'interfaccia: riceve quello del tema chiaro e, se serve, lo traduce per lo scuro
    COLORREF C(COLORREF chiaro);
    HBRUSH   Sfondo();                    // Sfondo delle finestre
    HBRUSH   Campo();                     // Sfondo di caselle ed elenchi

    // Barra del titolo e controlli di una finestra e di tutte le sue figlie
    void ApplicaA(HWND finestra);
    void ApplicaBarraDiStato(HWND barra);
    void ApplicaSuggerimento(HWND casella);   // Testo grigio della casella di ricerca, leggibile sullo scuro

    // Messaggi dei dialoghi: se restituisce un valore diverso da 0 il messaggio è già gestito
    INT_PTR Dialogo(HWND h, UINT m, WPARAM w, LPARAM l);
    // Barra dei menu, che Windows non sa disegnare scura
    bool BarraMenu(HWND h, UINT m, WPARAM w, LPARAM l, LRESULT& esito);
}
