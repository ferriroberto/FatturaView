#pragma once
#include <QObject>
#include <QString>
#include <functional>

class QNetworkAccessManager;
class QWidget;

// Controllo e installazione degli aggiornamenti pubblicati su GitHub.
// Il controllo invia solo una richiesta alla pagina delle release: nessun dato delle fatture.
class Aggiornamenti : public QObject
{
    Q_OBJECT
public:
    explicit Aggiornamenti(QWidget* finestra);

    // "automatico": all'avvio si parla solo se c'è una versione nuova
    void controlla(bool automatico);

private:
    enum class Tipo { Sconosciuto, AppImage, Deb, Rpm };
    struct Pacchetto { QString nome, url, sha256; };

    static Tipo tipoInstallazione();
    void proponi(const QString& versione, const QString& note, const Pacchetto& p, Tipo tipo);
    void scarica(const QString& versione, const Pacchetto& p, Tipo tipo);
    void installa(const QString& versione, const QString& file, Tipo tipo);
    void installatoAMano(const QString& file);
    void riavvia(const QString& versione);

    QWidget*               m_finestra;
    QNetworkAccessManager* m_rete;
    bool                   m_inCorso = false;
};
