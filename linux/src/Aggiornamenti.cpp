#include "Aggiornamenti.h"

#include <QApplication>
#include <QCryptographicHash>
#include <QDesktopServices>
#include <QDir>
#include <QFile>
#include <QFileInfo>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QMessageBox>
#include <QNetworkAccessManager>
#include <QNetworkReply>
#include <QProcess>
#include <QProgressDialog>
#include <QPushButton>
#include <QStandardPaths>
#include <QTemporaryDir>
#include <QTimer>
#include <QVersionNumber>

#include <cstdio>
#include <memory>

namespace {

const QString PAGINA = "https://github.com/ferriroberto/FatturaView/releases/latest";
const QString API    = "https://api.github.com/repos/ferriroberto/FatturaView/releases/latest";
const QString ORIGINE_PACCHETTI = "https://github.com/ferriroberto/FatturaView/releases/download/";

// Indirizzo alternativo, usato dalle prove
QString indirizzoDiProva() { return qEnvironmentVariable("FATTURAVIEW_AGGIORNAMENTI"); }

QNetworkRequest richiesta(const QUrl& url)
{
    QNetworkRequest r(url);
    r.setHeader(QNetworkRequest::UserAgentHeader, "FatturaView-Linux/" + QApplication::applicationVersion());
    r.setTransferTimeout(20000);
    return r;
}

bool riesce(const QString& programma, const QStringList& argomenti)
{
    const QString p = QStandardPaths::findExecutable(programma);
    if (p.isEmpty()) return false;
    QProcess q;
    q.setStandardOutputFile(QProcess::nullDevice());
    q.setStandardErrorFile(QProcess::nullDevice());
    q.start(p, argomenti);
    return q.waitForFinished(5000) && q.exitStatus() == QProcess::NormalExit && q.exitCode() == 0;
}

} // namespace

Aggiornamenti::Aggiornamenti(QWidget* finestra)
    : QObject(finestra), m_finestra(finestra), m_rete(new QNetworkAccessManager(this)) {}

Aggiornamenti::Tipo Aggiornamenti::tipoInstallazione()
{
    if (!qEnvironmentVariable("APPIMAGE").isEmpty()) return Tipo::AppImage;
    if (!QCoreApplication::applicationDirPath().startsWith("/opt/fatturaview/")) return Tipo::Sconosciuto;
    if (riesce("dpkg-query", {"-W", "fatturaview"})) return Tipo::Deb;
    if (riesce("rpm", {"-q", "fatturaview"})) return Tipo::Rpm;
    return Tipo::Sconosciuto;
}

void Aggiornamenti::controlla(bool automatico)
{
    if (m_inCorso) return;
    m_inCorso = true;
    const QString prova = indirizzoDiProva();
    QNetworkReply* rep = m_rete->get(richiesta(QUrl(prova.isEmpty() ? API : prova)));
    connect(rep, &QNetworkReply::finished, this, [this, rep, automatico, prova] {
        rep->deleteLater();
        m_inCorso = false;
        const QJsonObject o = QJsonDocument::fromJson(rep->readAll()).object();
        QString versione = o["tag_name"].toString();
        if (versione.startsWith('v')) versione.remove(0, 1);
        const auto nuova = QVersionNumber::fromString(versione);
        if (rep->error() != QNetworkReply::NoError || nuova.isNull())
        {
            if (!automatico)
                QMessageBox::warning(m_finestra, "Aggiornamenti",
                    QString("Controllo non riuscito. Puoi verificare a mano su<br><a href=\"%1\">%1</a>").arg(PAGINA));
            return;
        }
        if (nuova <= QVersionNumber::fromString(QApplication::applicationVersion()))
        {
            if (!automatico) QMessageBox::information(m_finestra, "Aggiornamenti", "Hai già la versione più recente.");
            return;
        }

        const Tipo tipo = tipoInstallazione();
        const QString fine = tipo == Tipo::AppImage ? ".AppImage" : tipo == Tipo::Deb ? ".deb" : tipo == Tipo::Rpm ? ".rpm" : "";
        Pacchetto p;
        for (const auto& v : o["assets"].toArray())
        {
            const QJsonObject a = v.toObject();
            const QString nome = QFileInfo(a["name"].toString()).fileName(), url = a["browser_download_url"].toString();
            const QString impronta = a["digest"].toString();
            // Si installa solo ciò che viene dal repository ufficiale e di cui si conosce l'impronta
            if (fine.isEmpty() || !nome.endsWith(fine) || !impronta.startsWith("sha256:")) continue;
            if (prova.isEmpty() && !url.startsWith(ORIGINE_PACCHETTI)) continue;
            p = {nome, url, impronta.mid(7).toLower()};
        }
        // All'avvio può essere aperto l'avviso sui file non leggibili: si aspetta che venga chiuso
        auto mostra = std::make_shared<std::function<void()>>();
        *mostra = [this, versione, note = o["body"].toString(), p, tipo, mostra] {
            if (QApplication::activeModalWidget()) { QTimer::singleShot(2000, this, *mostra); return; }
            const auto tieni = mostra;
            proponi(versione, note, p, tipo);
            QTimer::singleShot(0, this, [tieni] { *tieni = nullptr; });
        };
        (*mostra)();
    });
}

void Aggiornamenti::proponi(const QString& versione, const QString& note, const Pacchetto& p, Tipo tipo)
{
    QMessageBox b(QMessageBox::Information, "Aggiornamento disponibile",
                  QString("È disponibile FatturaView %1.\nStai usando la versione %2.").arg(versione, QApplication::applicationVersion()),
                  QMessageBox::NoButton, m_finestra);
    const bool diretto = !p.url.isEmpty();
    b.setInformativeText(diretto ? "Vuoi scaricarla e installarla adesso?" : "Vuoi aprire la pagina di download?");
    if (!note.isEmpty()) b.setDetailedText(note.section("### Download", 0, 0).trimmed());
    auto* si = b.addButton(diretto ? "Aggiorna adesso" : "Apri la pagina", QMessageBox::AcceptRole);
    auto* no = b.addButton("Più tardi", QMessageBox::RejectRole);
    b.setDefaultButton(si);
    b.setEscapeButton(no);
    b.exec();
    if (b.clickedButton() != si) return;
    if (diretto) scarica(versione, p, tipo);
    else QDesktopServices::openUrl(QUrl(PAGINA));
}

void Aggiornamenti::scarica(const QString& versione, const Pacchetto& p, Tipo tipo)
{
    // L'AppImage si scarica accanto a quella in uso, così la sostituzione finale è istantanea
    QString dest;
    if (tipo == Tipo::AppImage)
    {
        const QFileInfo attuale(QFileInfo(qEnvironmentVariable("APPIMAGE")).canonicalFilePath());
        if (attuale.exists() && QFileInfo(attuale.absolutePath()).isWritable()) dest = attuale.absoluteFilePath() + ".nuova";
    }
    if (dest.isEmpty())
    {
        QTemporaryDir d(QDir::tempPath() + "/fatturaview-aggiornamento-XXXXXX"); // leggibile solo dall'utente
        d.setAutoRemove(false);
        dest = d.filePath(p.nome);
    }
    auto file = std::make_shared<QFile>(dest);
    if (!file->open(QIODevice::WriteOnly | QIODevice::Truncate))
    {
        QMessageBox::warning(m_finestra, "Aggiornamento", "Impossibile scrivere il file:\n" + dest);
        return;
    }
    auto impronta = std::make_shared<QCryptographicHash>(QCryptographicHash::Sha256);
    auto* prog = new QProgressDialog("Scaricamento di FatturaView " + versione + "…", "Annulla", 0, 100, m_finestra);
    prog->setWindowTitle("Aggiornamento");
    prog->setWindowModality(Qt::WindowModal);
    prog->setMinimumDuration(0);
    prog->setAutoClose(false);
    prog->setAutoReset(false);
    prog->setValue(0);

    m_inCorso = true;
    QNetworkReply* rep = m_rete->get(richiesta(QUrl(p.url)));
    connect(prog, &QProgressDialog::canceled, rep, &QNetworkReply::abort);
    connect(rep, &QNetworkReply::downloadProgress, prog, [prog](qint64 fatti, qint64 totale) {
        if (totale > 0) prog->setValue(int(fatti * 100 / totale));
    });
    auto scrivi = [rep, file, impronta] {
        const QByteArray d = rep->readAll();
        impronta->addData(d);
        if (file->write(d) != d.size()) rep->abort();
    };
    connect(rep, &QNetworkReply::readyRead, this, scrivi);
    connect(rep, &QNetworkReply::finished, this, [=, this] {
        if (rep->error() == QNetworkReply::NoError) scrivi();
        const bool annullato = prog->wasCanceled();
        const bool scaricato = rep->error() == QNetworkReply::NoError && file->flush() && file->error() == QFile::NoError;
        file->close();
        rep->deleteLater();
        prog->disconnect();
        prog->hide();
        prog->deleteLater();
        m_inCorso = false;
        if (scaricato && impronta->result().toHex() == p.sha256.toLatin1()) { installa(versione, file->fileName(), tipo); return; }
        file->remove();
        if (tipo != Tipo::AppImage) QDir().rmdir(QFileInfo(*file).absolutePath());
        if (!annullato)
            QMessageBox::warning(m_finestra, "Aggiornamento", scaricato
                ? "Il file scaricato non corrisponde a quello pubblicato, quindi non è stato installato. Riprova più tardi."
                : "Scaricamento non riuscito. Controlla la connessione e riprova.");
    });
}

void Aggiornamenti::installa(const QString& versione, const QString& file, Tipo tipo)
{
    if (tipo == Tipo::AppImage)
    {
        QFile::setPermissions(file, QFile::permissions(file) | QFileDevice::ExeOwner | QFileDevice::ExeUser |
                                        QFileDevice::ExeGroup | QFileDevice::ExeOther);
        // Stesso nome della precedente, così collegamenti e menu continuano a funzionare
        const QString attuale = QFileInfo(qEnvironmentVariable("APPIMAGE")).canonicalFilePath();
        if (file == attuale + ".nuova" &&
            std::rename(QFile::encodeName(file).constData(), QFile::encodeName(attuale).constData()) == 0)
            riavvia(versione);
        else installatoAMano(file);
        return;
    }

    const QString pkexec = QStandardPaths::findExecutable("pkexec");
    QStringList cmd;
    if (tipo == Tipo::Deb) cmd = {QStandardPaths::findExecutable("apt-get"), "install", "-y", file};
    else if (const QString dnf = QStandardPaths::findExecutable("dnf"); !dnf.isEmpty()) cmd = {dnf, "install", "-y", file};
    else cmd = {QStandardPaths::findExecutable("zypper"), "--non-interactive", "install", "--allow-unsigned-rpm", file};
    if (pkexec.isEmpty() || cmd.first().isEmpty()) { installatoAMano(file); return; }

    // La password di amministratore la chiede il sistema, non FatturaView
    auto* attesa = new QProgressDialog("Installazione in corso…\nIl sistema può chiedere la password di amministratore.",
                                       QString(), 0, 0, m_finestra);
    attesa->setWindowTitle("Aggiornamento");
    attesa->setWindowModality(Qt::WindowModal);
    attesa->setWindowFlag(Qt::WindowCloseButtonHint, false);
    attesa->setMinimumDuration(0);
    attesa->show();
    auto* q = new QProcess(this);
    q->setStandardOutputFile(QProcess::nullDevice());
    q->setStandardErrorFile(QProcess::nullDevice());
    m_inCorso = true;
    auto fine = [=, this](bool ok) {
        m_inCorso = false;
        attesa->hide();
        attesa->deleteLater();
        q->deleteLater();
        if (!ok) { installatoAMano(file); return; }
        QFile::remove(file);
        QDir().rmdir(QFileInfo(file).absolutePath());
        riavvia(versione);
    };
    connect(q, &QProcess::finished, this, [fine](int codice, QProcess::ExitStatus s) { fine(s == QProcess::NormalExit && codice == 0); });
    connect(q, &QProcess::errorOccurred, this, [fine](QProcess::ProcessError e) { if (e == QProcess::FailedToStart) fine(false); });
    q->start(pkexec, cmd);
}

void Aggiornamenti::installatoAMano(const QString& file)
{
    // Il pacchetto è già verificato: lo si lascia in Scaricati
    QString nome = QFileInfo(file).fileName();
    if (nome.endsWith(".nuova")) nome.chop(6);
    QString dest = QStandardPaths::writableLocation(QStandardPaths::DownloadLocation) + "/" + nome;
    QDir().mkpath(QFileInfo(dest).absolutePath());
    if (file != dest) { QFile::remove(dest); if (!QFile::rename(file, dest)) dest = file; }
    QMessageBox::information(m_finestra, "Aggiornamento",
        "L'installazione automatica non è stata completata. La nuova versione è pronta qui:\n\n" + dest +
        "\n\nChiudi FatturaView e aprila dal gestore dei file per installarla.");
    QDesktopServices::openUrl(QUrl::fromLocalFile(QFileInfo(dest).absolutePath()));
}

void Aggiornamenti::riavvia(const QString& versione)
{
    QMessageBox b(QMessageBox::Information, "Aggiornamento completato",
                  "FatturaView " + versione + " è installato.\nRiavvia il programma per usarlo.", QMessageBox::NoButton, m_finestra);
    auto* si = b.addButton("Riavvia adesso", QMessageBox::AcceptRole);
    b.setEscapeButton(b.addButton("Più tardi", QMessageBox::RejectRole));
    b.setDefaultButton(si);
    b.exec();
    if (b.clickedButton() != si) return;
    const QString appimage = qEnvironmentVariable("APPIMAGE");
    m_finestra->close();
    QProcess::startDetached(appimage.isEmpty() ? QCoreApplication::applicationFilePath() : appimage, {});
}
