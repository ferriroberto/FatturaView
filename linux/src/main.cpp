#include "MainWindow.h"

#include <QApplication>
#include <QCommandLineParser>
#include <QFileInfo>
#include <QIcon>
#include <QLibraryInfo>
#include <QNetworkProxyFactory>
#include <QTimer>
#include <QTranslator>
#include <QUrl>

#include <csignal>
#include <sched.h>
#include <sys/wait.h>
#include <unistd.h>

// La sandbox di Chromium richiede gli "user namespace". Diverse distribuzioni (Ubuntu dalla 23.10,
// alcune configurazioni Debian/RHEL) li vietano alle applicazioni e QtWebEngine terminerebbe
// all'avvio: in quel caso la si disattiva. Le pagine sono locali, senza rete e senza JavaScript.
static bool sandboxDisponibile()
{
    if (geteuid() == 0) return false;
    const pid_t pid = fork();
    if (pid < 0) return false;
    if (pid == 0)
        _exit(unshare(CLONE_NEWUSER) == 0 && unshare(CLONE_NEWPID | CLONE_NEWNET) == 0 ? 0 : 1);
    int st = 1;
    waitpid(pid, &st, 0);
    return WIFEXITED(st) && WEXITSTATUS(st) == 0;
}

int main(int argc, char* argv[])
{
    if (!qEnvironmentVariableIsSet("QTWEBENGINE_DISABLE_SANDBOX") && !sandboxDisponibile())
        qputenv("QTWEBENGINE_DISABLE_SANDBOX", "1");

    QApplication app(argc, argv);
    app.setStyle("Fusion"); // l'unico stile sempre presente e che rispetta del tutto i colori del tema
    app.setApplicationName("FatturaView");
    app.setApplicationVersion(FATTURAVIEW_VERSION);
    app.setOrganizationName("FatturaView");
    app.setDesktopFileName("fatturaview");
    app.setWindowIcon(QIcon(":/icona.png"));

    QNetworkProxyFactory::setUseSystemConfiguration(true);
    QLocale::setDefault(QLocale(QLocale::Italian, QLocale::Italy));
    QTranslator tr;
    if (tr.load("qtbase_it", QLibraryInfo::path(QLibraryInfo::TranslationsPath)))
        app.installTranslator(&tr);

    QCommandLineParser p;
    p.setApplicationDescription("Visualizzatore di fatture elettroniche (FatturaPA)");
    p.addHelpOption();
    p.addVersionOption();
    QCommandLineOption pdf("pdf", "Converte le fatture indicate in un unico PDF ed esce.", "file.pdf");
    p.addOption(pdf);
    p.addPositionalArgument("file", "File .xml, .p7m, .zip o cartelle da aprire.", "[file...]");
    p.process(app);

    QStringList percorsi;
    for (const QString& a : p.positionalArguments())
        percorsi << (a.startsWith("file://") ? QUrl(a).toLocalFile() : QFileInfo(a).absoluteFilePath());

    MainWindow::impostaColori();
    MainWindow w;
    if (p.isSet(pdf))
    {
        const QString dest = QFileInfo(p.value(pdf)).absoluteFilePath();
        QTimer::singleShot(0, &w, [&] {
            w.apriPercorsi(percorsi);
            w.esportaTutto(dest, [](bool ok) { QCoreApplication::exit(ok ? 0 : 1); });
        });
        return app.exec();
    }
    w.show();
    QTimer::singleShot(2500, &w, [&] { w.controllaAggiornamenti(true); });
    if (!percorsi.isEmpty())
        QTimer::singleShot(0, &w, [&] { w.apriPercorsi(percorsi); });
    return app.exec();
}
