#pragma once
#include <QCoreApplication>
#include <QDesktopServices>
#include <QWebEnginePage>
#include <QWebEngineProfile>
#include <QWebEngineSettings>
#include <QWebEngineUrlRequestInterceptor>
#include <functional>

// Le pagine mostrate sono solo locali: ogni richiesta di rete viene bloccata.
class BloccaRete : public QWebEngineUrlRequestInterceptor
{
public:
    using QWebEngineUrlRequestInterceptor::QWebEngineUrlRequestInterceptor;
    void interceptRequest(QWebEngineUrlRequestInfo& i) override
    {
        static const QStringList rete{"http", "https", "ws", "wss", "ftp"};
        if (rete.contains(i.requestUrl().scheme())) i.block(true);
    }
};

class PaginaLocale : public QWebEnginePage
{
public:
    PaginaLocale(QObject* parent, bool javascript)
        : QWebEnginePage(profilo(), parent)
    {
        settings()->setAttribute(QWebEngineSettings::JavascriptEnabled, javascript);
        settings()->setAttribute(QWebEngineSettings::PluginsEnabled, true);
        settings()->setAttribute(QWebEngineSettings::PdfViewerEnabled, true);
        settings()->setAttribute(QWebEngineSettings::LocalContentCanAccessRemoteUrls, false);
        setBackgroundColor(Qt::white);
    }
    std::function<void(const QString&)> comando;

protected:
    bool acceptNavigationRequest(const QUrl& url, NavigationType tipo, bool) override
    {
        if (url.scheme() == "fatturaview")
        {
            if (comando) comando(url.path());
            return false;
        }
        if (tipo == NavigationTypeLinkClicked)
        {
            if (url.scheme().startsWith("http") || url.scheme() == "mailto") QDesktopServices::openUrl(url);
            return false;
        }
        return true;
    }

private:
    static QWebEngineProfile* profilo()
    {
        static QWebEngineProfile* p = [] {
            auto* q = new QWebEngineProfile(qApp); // in memoria: nessuna traccia su disco
            q->setUrlRequestInterceptor(new BloccaRete(q));
            return q;
        }();
        return p;
    }
};
