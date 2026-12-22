#pragma once
#include <QByteArray>
#include <QHash>
#include <QList>
#include <QString>
#include <functional>

// Dati riassuntivi di una fattura, mostrati nell'elenco
struct FatturaInfo
{
    QString xmlPath;        // XML leggibile (per i .p7m è la copia decodificata)
    QString originalName;   // nome del file di partenza
    QString cedente;
    QString cessionario;
    QString numero;
    QString data;           // ISO aaaa-mm-gg
    QString tipoDocumento;
    QString divisa;
    double  importo = 0;
    bool    haImporto = false;
    bool    semplificata = false;
    int     documenti = 1;  // numero di FatturaElettronicaBody (lotti)
    int     allegati = 0;
};

struct Allegato
{
    QString    nome;
    QString    descrizione;
    QByteArray dati;
};

struct EsitoCaricamento
{
    QList<FatturaInfo> fatture;
    QStringList        errori;     // file che dovevano essere fatture ma non si leggono
    int                ignorati = 0; // XML validi ma non fatture (metadati, notifiche SdI)
};

// Lettura di FatturaPA: ZIP (libzip), P7M (OpenSSL), XML (libxml2), XSLT (libxslt)
class FatturaParser
{
public:
    explicit FatturaParser(const QString& tempDir);
    ~FatturaParser();
    FatturaParser(const FatturaParser&) = delete;
    FatturaParser& operator=(const FatturaParser&) = delete;

    // Carica file e cartelle. "avanzamento" restituisce false per interrompere.
    EsitoCaricamento carica(const QStringList& percorsi,
                            const std::function<bool(int, int)>& avanzamento = {});

    QString         trasforma(const QString& xmlPath, const QString& xsltPath, QString* errore = nullptr);
    QList<Allegato> allegati(const QString& xmlPath) const;

    static QByteArray decodificaP7m(const QByteArray& dati);
    // HTML unico, una fattura per pagina, da più HTML prodotti da trasforma()
    static QString    unisciHtml(const QStringList& html);
    static bool       supportato(const QString& nome);

private:
    void    caricaFile(const QString& path, const QString& nome, EsitoCaricamento& esito, int livello);
    void    caricaZip(const QString& path, const QString& nome, EsitoCaricamento& esito, int livello);
    QString nuovoFile(const QByteArray& dati, const QString& estensione);

    QString                m_temp;
    int                    m_contatore = 0;
    QHash<QString, void*>  m_fogli;     // fogli di stile già compilati
};
