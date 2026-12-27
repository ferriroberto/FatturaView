#pragma once
#include <QMainWindow>
#include <QTemporaryDir>
#include <memory>

#include "FatturaParser.h"

class Aggiornamenti;
class QAction;
class QComboBox;
class QHBoxLayout;
class QLabel;
class QLineEdit;
class QListWidget;
class QListWidgetItem;
class QPrinter;
class QPushButton;
class QScrollArea;
class QSplitter;
class QWebEngineView;

class MainWindow : public QMainWindow
{
    Q_OBJECT
public:
    explicit MainWindow(QWidget* parent = nullptr);
    ~MainWindow() override;

    // "automatico": all'avvio, avvisa solo se c'è una versione nuova
    void controllaAggiornamenti(bool automatico);
    void apriPercorsi(const QStringList& percorsi);
    // Esporta tutte le fatture caricate in un PDF e poi chiama "fine" (uso da riga di comando)
    void esportaTutto(const QString& pdf, const std::function<void(bool)>& fine);

protected:
    void closeEvent(QCloseEvent* e) override;
    void dragEnterEvent(QDragEnterEvent* e) override;
    void dropEvent(QDropEvent* e) override;

private:
public:
    static void impostaColori();     // da chiamare anche prima di creare la finestra

private Q_SLOTS:
    void applicaTema();              // anche quando cambia il tema del sistema

private:
    void mostraBenvenuto();
    void creaAzioni();
    void creaCentro();
    void creaBarraStato();

    void apriFile();
    void apriCartella();
    void riempiElenco(bool nuove);
    void filtraElenco();
    void mostraCorrente();
    void aggiornaAllegati();
    void aggiornaStato();
    void sposta(int passo);
    void impostaZoom(int percento);
    void impostaFoglio(const QString& chiave);
    void scegliFoglio();
    void spuntaTutte(bool si);
    void menuElenco(const QPoint& pos);

    void stampa();
    void salvaPdfUnico();
    void salvaPdfSeparati();
    void creaPdf(const QString& html, const QString& file, std::function<void(bool)> fine);
    void pdfSuccessivo(const QList<int>& indici, int pos, const QString& cartella);

    void anteprimaAllegato(const Allegato& a);
    void salvaAllegato(const Allegato& a);
    void salvaAllegati();
    void apriAllegato(const Allegato& a);

    void informazioni();
    void licenza();

    int        indiceCorrente() const;
    QList<int> indiciScelti() const;      // spuntate, altrimenti selezionate
    QString    htmlFattura(int indice, QString* errore = nullptr);
    QString    htmlScelte(const QList<int>& indici);
    QString    percorsoFoglio(const QString& chiave) const;
    QString    cartellaRisorse() const;
    QString    scriviTemp(const QString& nome, const QByteArray& dati);
    QString    scriviAllegato(const Allegato& a);
    QString    cartellaRicordata(const QString& chiave) const;
    void       ricordaCartella(const QString& chiave, const QString& percorso);

    QTemporaryDir                  m_temp;
    std::unique_ptr<FatturaParser> m_parser;
    QList<FatturaInfo>             m_fatture;
    QList<Allegato>                m_allegati;
    QString                        m_foglio;      // "asso", "ministero" o percorso di un XSL
    int                            m_zoom = 100;
    int                            m_contaAllegati = 0;
    bool                           m_occupato = false;

    Aggiornamenti*  m_aggiornamenti = nullptr;
    QSplitter*      m_splitter = nullptr;
    QLineEdit*      m_cerca = nullptr;
    QComboBox*      m_ordina = nullptr;
    QListWidget*    m_elenco = nullptr;
    QLabel*         m_riepilogo = nullptr;
    QWebEngineView* m_vista = nullptr;
    QWebEngineView* m_vistaStampa = nullptr;  // fuori schermo, per PDF e stampante
    QScrollArea*    m_barraAllegati = nullptr;
    QHBoxLayout*    m_bottoniAllegati = nullptr;
    QPushButton*    m_prec = nullptr;
    QPushButton*    m_succ = nullptr;
    QPushButton*    m_btnZoom = nullptr;
    QAction*        m_azMinistero = nullptr;
    QAction*        m_azAsso = nullptr;
    QList<QAction*> m_azFatture;   // attive solo con fatture caricate
};
