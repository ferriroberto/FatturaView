#include "MainWindow.h"
#include "WebSicuro.h"

#include <QtWidgets>
#include <QJsonDocument>
#include <QJsonObject>
#include <QNetworkAccessManager>
#include <QNetworkReply>
#include <QPageLayout>
#include <QPrintDialog>
#include <QPrinter>
#include <QWebEngineView>
#include <QVersionNumber>

#include <algorithm>

namespace {

const char* URL_SITO     = "https://www.fatturaview.it";
const char* URL_RELEASE  = "https://github.com/ferriroberto/FatturaView/releases/latest";
const char* URL_API      = "https://api.github.com/repos/ferriroberto/FatturaView/releases/latest";
constexpr int RUOLO_INDICE = Qt::UserRole;      // indice in m_fatture, -1 = intestazione
constexpr int RUOLO_CERCA  = Qt::UserRole + 1;

QString dataIt(const QString& iso)
{
    const QDate d = QDate::fromString(iso, Qt::ISODate);
    return d.isValid() ? d.toString("dd/MM/yyyy") : iso;
}

// QLocale segue il CLDR, che in italiano omette il punto sotto i 10.000: nelle fatture serve sempre
QString numeroIt(double v)
{
    QString n = QString::number(v, 'f', 2).replace('.', ',');
    for (int i = int(n.size()) - 6; i > (v < 0 ? 1 : 0); i -= 3) n.insert(i, '.');
    return n;
}

QString importoIt(const FatturaInfo& f)
{
    if (!f.haImporto) return {};
    const QString n = numeroIt(f.importo);
    return (f.divisa.isEmpty() || f.divisa == "EUR") ? "€ " + n : f.divisa + " " + n;
}

QString nomeFile(QString s)
{
    static const QRegularExpression vietati("[^\\w\\-. ]", QRegularExpression::UseUnicodePropertiesOption);
    return s.replace(vietati, "-").simplified().left(120);
}

QString senzaSovrascrivere(const QString& cartella, const QString& nome)
{
    const QFileInfo fi(nome);
    QString p = cartella + "/" + nome;
    for (int i = 2; QFile::exists(p); ++i)
        p = QString("%1/%2 (%3)%4").arg(cartella, fi.completeBaseName()).arg(i)
                .arg(fi.suffix().isEmpty() ? "" : "." + fi.suffix());
    return p;
}

} // namespace

// ---------------------------------------------------------------------------
MainWindow::MainWindow(QWidget* parent)
    : QMainWindow(parent)
    , m_temp(QDir::tempPath() + "/fatturaview-XXXXXX") // 0700, eliminata alla chiusura
    , m_parser(std::make_unique<FatturaParser>(m_temp.path()))
{
    setWindowTitle("FatturaView - Visualizzatore Fatture Elettroniche");
    setAcceptDrops(true);
    setMinimumSize(800, 500);

    QSettings s;
    m_foglio = s.value("foglio", "asso").toString();
    m_zoom   = s.value("zoom", 100).toInt();

    creaAzioni();
    creaCentro();
    creaBarraStato();

    if (!restoreGeometry(s.value("geometria").toByteArray())) { resize(1280, 780); setWindowState(Qt::WindowMaximized); }
    m_splitter->restoreState(s.value("divisore").toByteArray());

    QFile f(":/resources/welcome.html");
    if (f.open(QIODevice::ReadOnly)) m_vista->setHtml(QString::fromUtf8(f.readAll()));
    impostaZoom(m_zoom);
    aggiornaStato();
}

MainWindow::~MainWindow()
{
    // Le pagine web devono sparire prima del loro profilo
    delete m_vista;
    delete m_vistaStampa;
}

void MainWindow::closeEvent(QCloseEvent* e)
{
    QSettings s;
    s.setValue("geometria", saveGeometry());
    s.setValue("divisore", m_splitter->saveState());
    s.setValue("zoom", m_zoom);
    QMainWindow::closeEvent(e);
}

void MainWindow::dragEnterEvent(QDragEnterEvent* e)
{
    if (e->mimeData()->hasUrls()) e->acceptProposedAction();
}

void MainWindow::dropEvent(QDropEvent* e)
{
    QStringList p;
    for (const QUrl& u : e->mimeData()->urls())
        if (u.isLocalFile()) p << u.toLocalFile();
    e->acceptProposedAction();
    if (!p.isEmpty()) QTimer::singleShot(0, this, [this, p] { apriPercorsi(p); });
}

// ---------------------------------------------------------------------------
// Menu, barra degli strumenti, scorciatoie
// ---------------------------------------------------------------------------
void MainWindow::creaAzioni()
{
    auto az = [this](const QString& icona, const QString& testo, auto metodo, QKeySequence tasti = {}) {
        auto* a = new QAction(icona.isEmpty() ? QIcon() : QIcon(":/" + icona + ".svg"), testo, this);
        a->setShortcut(tasti);
        connect(a, &QAction::triggered, this, metodo);
        return a;
    };

    auto* aApri     = az("apri", "&Apri fatture...", [this] { apriFile(); }, QKeySequence::Open);
    auto* aCartella = az("cartella", "Apri &cartella intera...", [this] { apriCartella(); }, QKeySequence("Ctrl+Shift+O"));
    auto* aStampa   = az("stampa", "&Stampa selezionate...", [this] { stampa(); }, QKeySequence::Print);
    auto* aPdf      = az("pdf", "Salva selezionate in un &PDF...", [this] { salvaPdfUnico(); }, QKeySequence("Ctrl+S"));
    auto* aPdfSep   = az("pdf", "Salva un PDF per &ogni fattura...", [this] { salvaPdfSeparati(); }, QKeySequence("Ctrl+Shift+S"));
    auto* aAllegati = az("allegato", "Salva tutti gli a&llegati...", [this] { salvaAllegati(); });
    auto* aEsci     = az("", "&Esci", [this] { close(); }, QKeySequence("Ctrl+Q"));
    m_azMinistero   = az("ministero", "Foglio di stile &Ministero", [this] { impostaFoglio("ministero"); }, QKeySequence("Ctrl+1"));
    m_azAsso        = az("asso", "Foglio di stile &Assosoftware", [this] { impostaFoglio("asso"); }, QKeySequence("Ctrl+2"));
    m_azMinistero->setCheckable(true);
    m_azAsso->setCheckable(true);
    m_azFatture = {aStampa, aPdf, aPdfSep, aAllegati};

    QMenu* m = menuBar()->addMenu("&File");
    m->addActions({aApri, aCartella});
    m->addSeparator();
    m->addActions({aStampa, aPdf, aPdfSep});
    m->addSeparator();
    m->addAction(aAllegati);
    m->addSeparator();
    m->addAction(aEsci);

    m = menuBar()->addMenu("&Modifica");
    auto* aTutte   = az("", "&Spunta tutte", [this] { spuntaTutte(true); }, QKeySequence("Ctrl+Shift+A"));
    auto* aNessuna = az("", "&Togli tutte le spunte", [this] { spuntaTutte(false); }, QKeySequence("Ctrl+Shift+N"));
    m->addActions({aTutte, aNessuna});
    m->addSeparator();
    m->addAction(az("", "&Cerca nell'elenco", [this] { m_cerca->setFocus(); m_cerca->selectAll(); }, QKeySequence::Find));
    m_azFatture << aTutte << aNessuna;

    m = menuBar()->addMenu("&Visualizza");
    m->addActions({m_azMinistero, m_azAsso});
    m->addAction(az("", "&Seleziona foglio di stile...", [this] { scegliFoglio(); }));
    m->addSeparator();
    auto* aPrec = az("", "Fattura &precedente", [this] { sposta(-1); }, QKeySequence("Alt+Left"));
    auto* aSucc = az("", "Fattura s&uccessiva", [this] { sposta(1); }, QKeySequence("Alt+Right"));
    m->addActions({aPrec, aSucc});
    m_azFatture << aPrec << aSucc;
    m->addSeparator();
    auto* aPiu = az("", "&Ingrandisci", [this] { impostaZoom(m_zoom + 10); });
    aPiu->setShortcuts({QKeySequence("Ctrl++"), QKeySequence("Ctrl+=")});
    m->addActions({aPiu, az("", "&Rimpicciolisci", [this] { impostaZoom(m_zoom - 10); }, QKeySequence("Ctrl+-")),
                   az("", "Dimensione &normale", [this] { impostaZoom(100); }, QKeySequence("Ctrl+0"))});

    m = menuBar()->addMenu("&?");
    m->addAction(az("", "&Controlla aggiornamenti...", [this] { controllaAggiornamenti(); }));
    m->addSeparator();
    m->addAction(az("", "&Informazioni su FatturaView", [this] { informazioni(); }));
    m->addAction(az("", "&Licenza", [this] { licenza(); }));

    QToolBar* tb = addToolBar("Strumenti");
    tb->setMovable(false);
    tb->setIconSize(QSize(26, 26));
    tb->setToolButtonStyle(Qt::ToolButtonTextBesideIcon);
    aApri->setIconText("Apri");
    aCartella->setIconText("Cartella intera");
    m_azMinistero->setIconText("Ministero");
    m_azAsso->setIconText("Assosoftware");
    aStampa->setIconText("Stampa selezionate");
    aPdf->setIconText("PDF");
    aAllegati->setIconText("Salva allegati");
    tb->addActions({aApri, aCartella});
    tb->addSeparator();
    tb->addActions({m_azMinistero, m_azAsso});
    tb->addSeparator();
    tb->addActions({aStampa, aPdf, aAllegati});
}

// ---------------------------------------------------------------------------
void MainWindow::creaCentro()
{
    m_splitter = new QSplitter(Qt::Horizontal, this);
    m_splitter->setChildrenCollapsible(false);

    // Sinistra: ricerca, ordinamento, elenco
    auto* sx = new QWidget;
    auto* vs = new QVBoxLayout(sx);
    vs->setContentsMargins(8, 8, 4, 4);
    m_cerca = new QLineEdit;
    m_cerca->setPlaceholderText("Cerca per nome, numero, data, importo…");
    m_cerca->setClearButtonEnabled(true);
    m_ordina = new QComboBox;
    m_ordina->addItems({"Per fornitore", "Per data", "Per numero", "Per importo", "Per cliente"});
    m_ordina->setToolTip("Ordinamento dell'elenco");
    auto* riga = new QHBoxLayout;
    riga->addWidget(m_cerca, 1);
    riga->addWidget(m_ordina);
    m_elenco = new QListWidget;
    m_elenco->setSelectionMode(QAbstractItemView::ExtendedSelection);
    m_elenco->setContextMenuPolicy(Qt::CustomContextMenu);
    m_elenco->setHorizontalScrollBarPolicy(Qt::ScrollBarAlwaysOff);
    m_elenco->setTextElideMode(Qt::ElideRight);
    m_elenco->setIconSize(QSize(18, 18));
    m_riepilogo = new QLabel;
    m_riepilogo->setContentsMargins(4, 2, 4, 2);
    vs->addLayout(riga);
    vs->addWidget(m_elenco, 1);
    vs->addWidget(m_riepilogo);
    sx->setMinimumWidth(300);

    // Destra: allegati, fattura, navigazione
    auto* dx = new QWidget;
    auto* vd = new QVBoxLayout(dx);
    vd->setContentsMargins(4, 8, 8, 4);
    m_barraAllegati = new QScrollArea;
    m_barraAllegati->setWidgetResizable(true);
    m_barraAllegati->setFrameShape(QFrame::NoFrame);
    m_barraAllegati->setVerticalScrollBarPolicy(Qt::ScrollBarAlwaysOff);
    auto* contenitore = new QWidget;
    m_bottoniAllegati = new QHBoxLayout(contenitore);
    m_bottoniAllegati->setContentsMargins(0, 0, 0, 0);
    m_barraAllegati->setWidget(contenitore);
    m_barraAllegati->hide();

    m_vista = new QWebEngineView;
    auto* pagina = new PaginaLocale(m_vista, false);
    pagina->comando = [this](const QString& c) {
        QTimer::singleShot(0, this, [this, c] { c == "cartella" ? apriCartella() : apriFile(); });
    };
    m_vista->setPage(pagina);
    m_vista->setContextMenuPolicy(Qt::NoContextMenu);
    m_vista->setAcceptDrops(false); // il trascinamento lo gestisce la finestra
    connect(pagina, &QWebEnginePage::loadFinished, this, [this] { m_vista->setZoomFactor(m_zoom / 100.0); });

    m_vistaStampa = new QWebEngineView(this);
    m_vistaStampa->setPage(new PaginaLocale(m_vistaStampa, false));
    m_vistaStampa->hide();

    auto* nav = new QHBoxLayout;
    m_prec = new QPushButton("◀ Precedente");
    m_succ = new QPushButton("Successiva ▶");
    auto* meno = new QPushButton("−");
    auto* piu  = new QPushButton("+");
    m_btnZoom  = new QPushButton;
    m_btnZoom->setToolTip("Torna al 100%");
    for (auto* b : {meno, piu}) b->setFixedWidth(34);
    m_btnZoom->setFixedWidth(64);
    nav->addStretch();
    nav->addWidget(m_prec);
    nav->addWidget(m_succ);
    nav->addSpacing(20);
    nav->addWidget(meno);
    nav->addWidget(m_btnZoom);
    nav->addWidget(piu);
    nav->addStretch();

    vd->addWidget(m_barraAllegati);
    vd->addWidget(m_vista, 1);
    vd->addLayout(nav);

    m_splitter->addWidget(sx);
    m_splitter->addWidget(dx);
    m_splitter->setStretchFactor(1, 1);
    m_splitter->setSizes({430, 850});
    setCentralWidget(m_splitter);

    connect(m_prec, &QPushButton::clicked, this, [this] { sposta(-1); });
    connect(m_succ, &QPushButton::clicked, this, [this] { sposta(1); });
    connect(meno, &QPushButton::clicked, this, [this] { impostaZoom(m_zoom - 10); });
    connect(piu, &QPushButton::clicked, this, [this] { impostaZoom(m_zoom + 10); });
    connect(m_btnZoom, &QPushButton::clicked, this, [this] { impostaZoom(100); });
    connect(m_cerca, &QLineEdit::textChanged, this, [this] { filtraElenco(); });
    connect(m_ordina, &QComboBox::currentIndexChanged, this, [this] { riempiElenco(false); });
    connect(m_elenco, &QListWidget::currentItemChanged, this, [this] { mostraCorrente(); });
    connect(m_elenco, &QListWidget::itemSelectionChanged, this, [this] { aggiornaStato(); });
    connect(m_elenco, &QListWidget::itemChanged, this, [this] { aggiornaStato(); });
    connect(m_elenco, &QListWidget::customContextMenuRequested, this, [this](const QPoint& p) { menuElenco(p); });
}

void MainWindow::creaBarraStato()
{
    auto* l = new QLabel(QString("Autore: Roberto Ferri  ·  Versione %1  ·  <a href=\"%2\">www.fatturaview.it</a>")
                             .arg(QApplication::applicationVersion(), URL_SITO));
    l->setOpenExternalLinks(true);
    statusBar()->addPermanentWidget(l);
    statusBar()->showMessage("Pronto");
}

// ---------------------------------------------------------------------------
// Apertura
// ---------------------------------------------------------------------------
QString MainWindow::cartellaRicordata(const QString& chiave) const
{
    const QString p = QSettings().value("cartelle/" + chiave).toString();
    return QDir(p).exists() && !p.isEmpty() ? p : QStandardPaths::writableLocation(QStandardPaths::DocumentsLocation);
}

void MainWindow::ricordaCartella(const QString& chiave, const QString& p)
{
    QSettings().setValue("cartelle/" + chiave, QFileInfo(p).isDir() ? p : QFileInfo(p).absolutePath());
}

void MainWindow::apriFile()
{
    const QStringList f = QFileDialog::getOpenFileNames(this, "Apri fatture", cartellaRicordata("apri"),
        "Fatture elettroniche (*.xml *.XML *.p7m *.P7M *.zip *.ZIP);;Tutti i file (*)");
    if (f.isEmpty()) return;
    ricordaCartella("apri", f.first());
    apriPercorsi(f);
}

void MainWindow::apriCartella()
{
    const QString d = QFileDialog::getExistingDirectory(this, "Apri una cartella di fatture", cartellaRicordata("apri"));
    if (d.isEmpty()) return;
    ricordaCartella("apri", d);
    apriPercorsi({d});
}

void MainWindow::apriPercorsi(const QStringList& percorsi)
{
    if (m_occupato) return;
    m_occupato = true;
    QProgressDialog prog("Lettura delle fatture…", "Interrompi", 0, 0, this);
    prog.setWindowModality(Qt::WindowModal);
    prog.setMinimumDuration(600);
    const EsitoCaricamento e = m_parser->carica(percorsi, [&](int i, int n) {
        prog.setMaximum(n);
        prog.setValue(i);
        return !prog.wasCanceled();
    });
    prog.reset();
    m_occupato = false;

    if (e.fatture.isEmpty())
    {
        QString msg = "Nei file scelti non c'è nessuna fattura elettronica leggibile.";
        if (!e.errori.isEmpty()) msg += "\n\nFile non leggibili:\n" + e.errori.mid(0, 10).join('\n');
        if (isVisible()) QMessageBox::warning(this, "Nessuna fattura trovata", msg);
        else qWarning().noquote() << msg;
        return;
    }

    m_fatture = e.fatture;
    { const QSignalBlocker b(m_cerca); m_cerca->clear(); }
    riempiElenco(true);

    QString msg = m_fatture.size() == 1 ? "1 fattura caricata" : QString("%1 fatture caricate").arg(m_fatture.size());
    if (e.ignorati) msg += QString(" · %1 file XML ignorati perché non sono fatture").arg(e.ignorati);
    statusBar()->showMessage(msg);
    if (!e.errori.isEmpty())
    {
        const QString elenco = e.errori.mid(0, 15).join('\n') + (e.errori.size() > 15 ? "\n…" : "");
        if (isVisible())
            QMessageBox::warning(this, "Alcuni file non sono leggibili",
                                 QString("%1.\n\nNon è stato possibile leggere:\n%2").arg(msg, elenco));
        else qWarning().noquote() << "File non leggibili:" << elenco;
    }
}

// ---------------------------------------------------------------------------
// Elenco
// ---------------------------------------------------------------------------
void MainWindow::riempiElenco(bool nuove)
{
    const int corrente = indiceCorrente();
    QSet<int> spuntate;
    for (int r = 0; r < m_elenco->count(); ++r)
        if (m_elenco->item(r)->checkState() == Qt::Checked) spuntate << m_elenco->item(r)->data(RUOLO_INDICE).toInt();
    if (nuove) spuntate.clear(); // dopo una nuova apertura gli indici non valgono più

    QList<int> ordine(m_fatture.size());
    std::iota(ordine.begin(), ordine.end(), 0);
    QCollator coll(QLocale(QLocale::Italian));
    coll.setNumericMode(true);
    coll.setCaseSensitivity(Qt::CaseInsensitive);
    const int modo = m_ordina->currentIndex();
    std::stable_sort(ordine.begin(), ordine.end(), [&](int a, int b) {
        const auto &x = m_fatture[a], &y = m_fatture[b];
        int c = 0;
        if (modo == 0) c = coll.compare(x.cedente, y.cedente);
        else if (modo == 2) c = coll.compare(x.numero, y.numero);
        else if (modo == 3) c = x.importo < y.importo ? -1 : x.importo > y.importo;
        else if (modo == 4) c = coll.compare(x.cessionario, y.cessionario);
        if (c == 0) c = x.data.compare(y.data);
        if (c == 0) c = coll.compare(x.numero, y.numero);
        return c < 0;
    });

    {
        const QSignalBlocker blocca(m_elenco);
        m_elenco->clear();
        QString gruppo;
        QListWidgetItem* daMostrare = nullptr;
        for (int i : ordine)
        {
            const FatturaInfo& f = m_fatture[i];
            const QString g = modo == 0 ? f.cedente : modo == 4 ? f.cessionario : QString();
            if (!g.isEmpty() && g != gruppo)
            {
                auto* h = new QListWidgetItem(g, m_elenco);
                h->setFlags(Qt::ItemIsEnabled);
                h->setData(RUOLO_INDICE, -1);
                h->setBackground(QColor("#6366f1"));
                h->setForeground(Qt::white);
                QFont fn = h->font();
                fn.setBold(true);
                h->setFont(fn);
                h->setSizeHint(QSize(0, 28));
                gruppo = g;
            }
            QString t = QString("N. %1 del %2").arg(f.numero.isEmpty() ? "—" : f.numero, dataIt(f.data));
            if (f.documenti > 1) t += QString(" (lotto di %1)").arg(f.documenti);
            if (const QString imp = importoIt(f); !imp.isEmpty()) t += "   " + imp;
            t += "\n" + (modo == 0 ? f.cessionario : modo == 4 ? f.cedente : f.cedente + " → " + f.cessionario);
            auto* it = new QListWidgetItem(t, m_elenco);
            it->setFlags(Qt::ItemIsEnabled | Qt::ItemIsSelectable | Qt::ItemIsUserCheckable);
            it->setCheckState(spuntate.contains(i) ? Qt::Checked : Qt::Unchecked);
            it->setData(RUOLO_INDICE, i);
            it->setData(RUOLO_CERCA, (t + " " + f.cedente + " " + f.originalName + " " + f.tipoDocumento + " "
                                      + QString::number(f.importo, 'f', 2)).toLower());
            if (f.allegati) it->setIcon(QIcon(":/allegato.svg"));
            it->setSizeHint(QSize(0, QFontMetrics(m_elenco->font()).height() * 2 + 14));
            it->setToolTip(f.originalName + (f.allegati ? QString("\nAllegati: %1").arg(f.allegati) : QString()));
            if (!daMostrare || (!nuove && i == corrente)) daMostrare = it;
        }
        if (daMostrare) { m_elenco->setCurrentItem(daMostrare); m_elenco->scrollToItem(daMostrare); }
    }
    filtraElenco();
    mostraCorrente();
}

void MainWindow::filtraElenco()
{
    const QStringList parole = m_cerca->text().toLower().split(' ', Qt::SkipEmptyParts);
    QListWidgetItem *intest = nullptr, *primo = nullptr;
    for (int r = 0; r < m_elenco->count(); ++r)
    {
        auto* it = m_elenco->item(r);
        if (it->data(RUOLO_INDICE).toInt() < 0) { intest = it; it->setHidden(true); continue; }
        const QString t = it->data(RUOLO_CERCA).toString();
        const bool ok = std::all_of(parole.begin(), parole.end(), [&](const QString& p) { return t.contains(p); });
        it->setHidden(!ok);
        if (ok && intest) intest->setHidden(false);
        if (ok && !primo) primo = it;
    }
    // La fattura mostrata è sempre una di quelle in elenco
    if (primo && m_elenco->currentItem() && m_elenco->currentItem()->isHidden()) m_elenco->setCurrentItem(primo);
    aggiornaStato();
}

int MainWindow::indiceCorrente() const
{
    auto* it = m_elenco->currentItem();
    const int i = it ? it->data(RUOLO_INDICE).toInt() : -1;
    return i < m_fatture.size() ? i : -1;
}

// Le fatture nascoste dal filtro non vengono mai stampate o esportate
QList<int> MainWindow::indiciScelti() const
{
    QList<int> spunte, selez;
    for (int r = 0; r < m_elenco->count(); ++r)
    {
        auto* it = m_elenco->item(r);
        const int i = it->data(RUOLO_INDICE).toInt();
        if (i < 0 || it->isHidden()) continue;
        if (it->checkState() == Qt::Checked) spunte << i;
        if (it->isSelected()) selez << i;
    }
    return spunte.isEmpty() ? selez : spunte;
}

void MainWindow::spuntaTutte(bool si)
{
    {
        const QSignalBlocker b(m_elenco);
        for (int r = 0; r < m_elenco->count(); ++r)
        {
            auto* it = m_elenco->item(r);
            if (it->data(RUOLO_INDICE).toInt() >= 0 && (!si || !it->isHidden()))
                it->setCheckState(si ? Qt::Checked : Qt::Unchecked);
        }
    }
    m_elenco->viewport()->update();
    aggiornaStato();
}

void MainWindow::sposta(int passo)
{
    for (int r = m_elenco->currentRow() + passo; r >= 0 && r < m_elenco->count(); r += passo)
        if (auto* it = m_elenco->item(r); !it->isHidden() && it->data(RUOLO_INDICE).toInt() >= 0)
        {
            m_elenco->setCurrentItem(it);
            return;
        }
}

void MainWindow::aggiornaStato()
{
    int visibili = 0, spuntate = 0, prima = -1, ultima = -1;
    double totale = 0;
    bool soloEuro = true;
    const auto scelti = indiciScelti();
    for (int r = 0; r < m_elenco->count(); ++r)
    {
        auto* it = m_elenco->item(r);
        if (it->isHidden() || it->data(RUOLO_INDICE).toInt() < 0) continue;
        ++visibili;
        if (prima < 0) prima = r;
        ultima = r;
        if (it->checkState() == Qt::Checked) ++spuntate;
    }
    for (int i : scelti)
    {
        totale += m_fatture[i].importo;
        soloEuro &= m_fatture[i].divisa.isEmpty() || m_fatture[i].divisa == "EUR";
    }
    QString t = m_fatture.isEmpty() ? QString("Nessuna fattura aperta")
              : QString("%1 di %2 fatture").arg(visibili).arg(m_fatture.size());
    if (spuntate) t += QString(" · %1 spuntate").arg(spuntate);
    if (scelti.size() > 1 && soloEuro) t += " · € " + numeroIt(totale);
    m_riepilogo->setText(t);

    for (QAction* a : m_azFatture) a->setEnabled(!m_fatture.isEmpty());
    const int r = m_elenco->currentRow();
    m_prec->setEnabled(prima >= 0 && r > prima);
    m_succ->setEnabled(ultima >= 0 && r < ultima);
    m_azMinistero->setChecked(m_foglio == "ministero");
    m_azAsso->setChecked(m_foglio == "asso");
}

void MainWindow::menuElenco(const QPoint& pos)
{
    auto* it = m_elenco->itemAt(pos);
    if (!it || it->data(RUOLO_INDICE).toInt() < 0) return;
    const auto scelti = indiciScelti();
    const int n = int(scelti.size());
    QMenu m(this);
    m.addAction("Visualizza con foglio Ministero", this, [this] { impostaFoglio("ministero"); });
    m.addAction("Visualizza con foglio Assosoftware", this, [this] { impostaFoglio("asso"); });
    m.addSeparator();
    m.addAction(n > 1 ? QString("Stampa %1 fatture…").arg(n) : "Stampa fattura…", this, [this] { stampa(); });
    m.addAction(n > 1 ? QString("Salva %1 fatture in un PDF…").arg(n) : "Salva in PDF…", this, [this] { salvaPdfUnico(); });
    if (n > 1) m.addAction("Salva un PDF per ogni fattura…", this, [this] { salvaPdfSeparati(); });
    m.addSeparator();
    m.addAction("Spunta tutte", this, [this] { spuntaTutte(true); });
    m.addAction("Togli tutte le spunte", this, [this] { spuntaTutte(false); });
    m.exec(m_elenco->viewport()->mapToGlobal(pos));
}

// ---------------------------------------------------------------------------
// Fogli di stile e visualizzazione
// ---------------------------------------------------------------------------
QString MainWindow::cartellaRisorse() const
{
    const QString exe = QCoreApplication::applicationDirPath();
    for (const char* rel : {"/../share/fatturaview/Resources", "/Resources", "/../Resources", "/../../Resources"})
        if (QFile::exists(exe + rel + "/FoglioStileAssoSoftware.xsl")) return QDir::cleanPath(exe + rel);
    return {};
}

QString MainWindow::percorsoFoglio(const QString& chiave) const
{
    if (chiave == "ministero") return cartellaRisorse() + "/FoglioStileMinistero.xsl";
    if (chiave == "asso" || !QFile::exists(chiave)) return cartellaRisorse() + "/FoglioStileAssoSoftware.xsl";
    return chiave;
}

void MainWindow::impostaFoglio(const QString& chiave)
{
    m_foglio = chiave;
    QSettings().setValue("foglio", chiave);
    aggiornaStato();
    if (indiceCorrente() >= 0) mostraCorrente();
}

void MainWindow::scegliFoglio()
{
    const QString f = QFileDialog::getOpenFileName(this, "Seleziona foglio di stile", cartellaRicordata("foglio"),
                                                   "Fogli di stile (*.xsl *.xslt);;Tutti i file (*)");
    if (f.isEmpty()) return;
    ricordaCartella("foglio", f);
    impostaFoglio(f);
}

QString MainWindow::htmlFattura(int i, QString* errore)
{
    // Le fatture semplificate hanno un tracciato diverso e un foglio ministeriale dedicato
    const QString xsl = m_fatture[i].semplificata && (m_foglio == "asso" || m_foglio == "ministero")
        ? cartellaRisorse() + "/Foglio_di_stile_VFSM10_v1.0.2.xsl" : percorsoFoglio(m_foglio);
    return m_parser->trasforma(m_fatture[i].xmlPath, xsl, errore);
}

QString MainWindow::scriviTemp(const QString& nome, const QByteArray& dati)
{
    const QString p = m_temp.filePath(nome);
    QFile f(p);
    return f.open(QIODevice::WriteOnly) && f.write(dati) == dati.size() ? p : QString();
}

// Ogni allegato va in una sottocartella propria: conserva il nome senza sovrascrivere altri file
QString MainWindow::scriviAllegato(const Allegato& a)
{
    const QString d = QString("allegato%1").arg(++m_contaAllegati);
    return QDir(m_temp.path()).mkdir(d) ? scriviTemp(d + "/" + a.nome, a.dati) : QString();
}

void MainWindow::mostraCorrente()
{
    const int i = indiceCorrente();
    aggiornaAllegati();
    aggiornaStato();
    if (i < 0) return;
    QString err;
    QString html = htmlFattura(i, &err);
    if (html.isEmpty())
        html = "<html><head><meta charset=\"utf-8\"></head><body style=\"font-family:sans-serif;padding:3em\"><h2>"
               "Impossibile visualizzare la fattura</h2><p>" + err.toHtmlEscaped() + "</p></body></html>";
    m_vista->load(QUrl::fromLocalFile(scriviTemp("vista.html", html.toUtf8())));
}

void MainWindow::impostaZoom(int p)
{
    m_zoom = std::clamp(p, 30, 300);
    m_vista->setZoomFactor(m_zoom / 100.0);
    m_btnZoom->setText(QString::number(m_zoom) + "%");
}

// ---------------------------------------------------------------------------
// Stampa e PDF
// ---------------------------------------------------------------------------
QString MainWindow::htmlScelte(const QList<int>& indici)
{
    QStringList html, falliti;
    QProgressDialog prog("Preparazione delle fatture…", "Annulla", 0, int(indici.size()), this);
    prog.setWindowModality(Qt::WindowModal);
    prog.setMinimumDuration(600);
    for (int k = 0; k < indici.size(); ++k)
    {
        prog.setValue(k);
        if (prog.wasCanceled()) return {};
        const QString h = htmlFattura(indici[k]);
        h.isEmpty() ? falliti << m_fatture[indici[k]].originalName : html << h;
    }
    prog.reset();
    if (!falliti.isEmpty())
    {
        const QString msg = "Non è stato possibile preparare:\n" + falliti.join('\n');
        if (isVisible()) QMessageBox::warning(this, "Attenzione", msg);
        else qWarning().noquote() << msg;
    }
    return html.isEmpty() ? QString() : FatturaParser::unisciHtml(html);
}

void MainWindow::creaPdf(const QString& html, const QString& file, std::function<void(bool)> fine)
{
    auto* pag = m_vistaStampa->page();
    connect(pag, &QWebEnginePage::loadFinished, this, [this, pag, file, fine](bool ok) {
        if (!ok) { fine(false); return; }
        connect(pag, &QWebEnginePage::pdfPrintingFinished, this,
                [fine](const QString&, bool riuscito) { fine(riuscito); }, Qt::SingleShotConnection);
        pag->printToPdf(file, QPageLayout(QPageSize(QPageSize::A4), QPageLayout::Portrait,
                                          QMarginsF(10, 10, 10, 10), QPageLayout::Millimeter));
    }, Qt::SingleShotConnection);
    pag->load(QUrl::fromLocalFile(scriviTemp("stampa.html", html.toUtf8())));
}

void MainWindow::stampa()
{
    const auto scelti = indiciScelti();
    if (scelti.isEmpty() || m_occupato) { statusBar()->showMessage("Seleziona o spunta almeno una fattura"); return; }

    auto stampante = std::make_shared<QPrinter>(QPrinter::HighResolution);
    stampante->setResolution(300); // WebEngine stampa per immagini: a 1200 dpi è lentissima
    stampante->setPageSize(QPageSize(QPageSize::A4));
    stampante->setPageMargins(QMarginsF(10, 10, 10, 10), QPageLayout::Millimeter);
    stampante->setDocName(scelti.size() == 1 ? "Fattura " + m_fatture[scelti.first()].numero : "Fatture elettroniche");
    QPrintDialog dlg(stampante.get(), this);
    dlg.setWindowTitle(scelti.size() == 1 ? "Stampa fattura" : QString("Stampa %1 fatture").arg(scelti.size()));
    if (dlg.exec() != QDialog::Accepted) return;

    const QString html = htmlScelte(scelti);
    if (html.isEmpty()) return;
    m_occupato = true;
    statusBar()->showMessage("Stampa in corso…");
    connect(m_vistaStampa->page(), &QWebEnginePage::loadFinished, this, [this, stampante](bool ok) {
        auto fine = [this, stampante](bool riuscita) {
            m_occupato = false;
            statusBar()->showMessage(riuscita ? "Fatture inviate alla stampante" : "Stampa non riuscita");
            if (!riuscita) QMessageBox::warning(this, "Stampa", "La stampa non è riuscita. Controlla la stampante e riprova.");
        };
        if (!ok) { fine(false); return; }
        connect(m_vistaStampa, &QWebEngineView::printFinished, this, fine, Qt::SingleShotConnection);
        m_vistaStampa->print(stampante.get());
    }, Qt::SingleShotConnection);
    m_vistaStampa->page()->load(QUrl::fromLocalFile(scriviTemp("stampa.html", html.toUtf8())));
}

void MainWindow::salvaPdfUnico()
{
    const auto scelti = indiciScelti();
    if (scelti.isEmpty() || m_occupato) { statusBar()->showMessage("Seleziona o spunta almeno una fattura"); return; }
    const auto& f = m_fatture[scelti.first()];
    const QString proposto = scelti.size() == 1
        ? nomeFile(QString("%1 - Fattura %2 del %3").arg(f.cedente, f.numero, f.data)) : QString("Fatture");
    QString dest = QFileDialog::getSaveFileName(this, "Salva in PDF",
        cartellaRicordata("pdf") + "/" + proposto + ".pdf", "File PDF (*.pdf)");
    if (dest.isEmpty()) return;
    if (!dest.endsWith(".pdf", Qt::CaseInsensitive)) dest += ".pdf";
    ricordaCartella("pdf", dest);
    const QString html = htmlScelte(scelti);
    if (html.isEmpty()) return;
    m_occupato = true;
    statusBar()->showMessage("Creazione del PDF…");
    creaPdf(html, dest, [this, dest](bool ok) {
        m_occupato = false;
        statusBar()->showMessage(ok ? "PDF salvato: " + dest : "PDF non creato");
        if (ok) QDesktopServices::openUrl(QUrl::fromLocalFile(dest));
        else QMessageBox::warning(this, "PDF", "Impossibile scrivere il file:\n" + dest);
    });
}

void MainWindow::salvaPdfSeparati()
{
    const auto scelti = indiciScelti();
    if (scelti.isEmpty() || m_occupato) { statusBar()->showMessage("Seleziona o spunta almeno una fattura"); return; }
    const QString d = QFileDialog::getExistingDirectory(this, "Cartella in cui salvare i PDF", cartellaRicordata("pdf"));
    if (d.isEmpty()) return;
    ricordaCartella("pdf", d);
    m_occupato = true;
    pdfSuccessivo(scelti, 0, d);
}

void MainWindow::pdfSuccessivo(const QList<int>& indici, int pos, const QString& cartella)
{
    if (pos >= indici.size())
    {
        m_occupato = false;
        statusBar()->showMessage(QString("%1 PDF salvati in %2").arg(pos).arg(cartella));
        QDesktopServices::openUrl(QUrl::fromLocalFile(cartella));
        return;
    }
    statusBar()->showMessage(QString("PDF %1 di %2…").arg(pos + 1).arg(indici.size()));
    const auto& f = m_fatture[indici[pos]];
    const QString dest = senzaSovrascrivere(cartella,
        nomeFile(QString("%1 - Fattura %2 del %3").arg(f.cedente, f.numero, f.data)) + ".pdf");
    const QString html = htmlFattura(indici[pos]);
    auto errore = [this, dest] {
        m_occupato = false;
        QMessageBox::warning(this, "PDF", "Operazione interrotta: impossibile creare\n" + dest);
    };
    if (html.isEmpty()) { errore(); return; }
    creaPdf(html, dest, [=, this](bool ok) {
        // Il passo successivo parte dopo il ritorno al ciclo eventi, a segnali scollegati
        if (ok) QTimer::singleShot(0, this, [=, this] { pdfSuccessivo(indici, pos + 1, cartella); });
        else errore();
    });
}

void MainWindow::esportaTutto(const QString& pdf, const std::function<void(bool)>& fine)
{
    QList<int> tutte;
    for (int r = 0; r < m_elenco->count(); ++r)
        if (const int i = m_elenco->item(r)->data(RUOLO_INDICE).toInt(); i >= 0) tutte << i;
    const QString html = tutte.isEmpty() ? QString() : htmlScelte(tutte);
    html.isEmpty() ? fine(false) : creaPdf(html, pdf, fine);
}

// ---------------------------------------------------------------------------
// Allegati
// ---------------------------------------------------------------------------
void MainWindow::aggiornaAllegati()
{
    while (QLayoutItem* v = m_bottoniAllegati->takeAt(0)) { if (v->widget()) v->widget()->deleteLater(); delete v; }
    const int i = indiceCorrente();
    m_allegati = i >= 0 && m_fatture[i].allegati ? m_parser->allegati(m_fatture[i].xmlPath) : QList<Allegato>();
    m_barraAllegati->setVisible(!m_allegati.isEmpty());
    if (m_allegati.isEmpty()) return;

    m_bottoniAllegati->addWidget(new QLabel(QString("Allegati (%1):").arg(m_allegati.size())));
    for (const Allegato& a : std::as_const(m_allegati))
    {
        auto* b = new QToolButton;
        b->setIcon(QIcon(":/allegato.svg"));
        b->setText(fontMetrics().elidedText(a.nome, Qt::ElideMiddle, 260));
        b->setToolTip(QString("%1\n%2").arg(a.nome, QLocale().formattedDataSize(a.dati.size()))
                      + (a.descrizione.isEmpty() ? "" : "\n" + a.descrizione));
        b->setToolButtonStyle(Qt::ToolButtonTextBesideIcon);
        b->setPopupMode(QToolButton::MenuButtonPopup);
        auto* m = new QMenu(b);
        m->addAction("Anteprima", this, [this, a] { anteprimaAllegato(a); });
        m->addAction("Salva con nome…", this, [this, a] { salvaAllegato(a); });
        m->addAction("Apri con il programma predefinito", this, [this, a] { apriAllegato(a); });
        b->setMenu(m);
        connect(b, &QToolButton::clicked, this, [this, a] { anteprimaAllegato(a); });
        m_bottoniAllegati->addWidget(b);
    }
    m_bottoniAllegati->addStretch();
    m_barraAllegati->setFixedHeight(fontMetrics().height() + 28); // lascia posto alla barra di scorrimento
}

void MainWindow::anteprimaAllegato(const Allegato& a)
{
    const QString est = QFileInfo(a.nome).suffix().toLower();
    const bool pdf = est == "pdf";
    static const QStringList immagini{"png", "jpg", "jpeg", "gif", "bmp", "webp"};
    static const QStringList testo{"txt", "csv", "xml", "log"};
    if (!pdf && !immagini.contains(est) && !testo.contains(est))
    {
        QMessageBox box(QMessageBox::Question, a.nome,
            "L'anteprima è disponibile per PDF, immagini e file di testo.\nCosa vuoi fare con questo allegato?",
            QMessageBox::Cancel, this);
        auto* bs = box.addButton("Salva…", QMessageBox::AcceptRole);
        auto* ba = box.addButton("Apri con il programma predefinito", QMessageBox::ActionRole);
        box.exec();
        if (box.clickedButton() == bs) salvaAllegato(a);
        else if (box.clickedButton() == ba) apriAllegato(a);
        return;
    }

    auto* dlg = new QDialog(this);
    dlg->setAttribute(Qt::WA_DeleteOnClose);
    dlg->setWindowTitle(a.nome);
    dlg->setWindowFlag(Qt::WindowMaximizeButtonHint);
    dlg->resize(900, 760);
    auto* v = new QVBoxLayout(dlg);
    if (testo.contains(est))
    {
        auto* t = new QPlainTextEdit(QString::fromUtf8(a.dati));
        t->setReadOnly(true);
        t->setFont(QFontDatabase::systemFont(QFontDatabase::FixedFont));
        v->addWidget(t, 1);
    }
    else
    {
        // Solo il visore PDF integrato ha bisogno di JavaScript
        auto* w = new QWebEngineView(dlg);
        w->setPage(new PaginaLocale(w, pdf));
        w->setContextMenuPolicy(Qt::NoContextMenu);
        w->load(QUrl::fromLocalFile(scriviAllegato(a)));
        v->addWidget(w, 1);
    }
    auto* bb = new QDialogButtonBox;
    connect(bb->addButton("Salva con nome…", QDialogButtonBox::ActionRole), &QPushButton::clicked, dlg, [this, a] { salvaAllegato(a); });
    connect(bb->addButton("Apri con il programma predefinito", QDialogButtonBox::ActionRole), &QPushButton::clicked, dlg, [this, a] { apriAllegato(a); });
    connect(bb->addButton("Chiudi", QDialogButtonBox::RejectRole), &QPushButton::clicked, dlg, &QDialog::close);
    v->addWidget(bb);
    dlg->show();
}

void MainWindow::salvaAllegato(const Allegato& a)
{
    const QString d = QFileDialog::getSaveFileName(this, "Salva allegato", cartellaRicordata("allegati") + "/" + a.nome);
    if (d.isEmpty()) return;
    ricordaCartella("allegati", d);
    QSaveFile f(d);
    const bool ok = f.open(QIODevice::WriteOnly) && f.write(a.dati) == a.dati.size() && f.commit();
    ok ? statusBar()->showMessage("Allegato salvato: " + d)
       : (void)QMessageBox::warning(this, "Allegato", "Impossibile scrivere il file:\n" + d);
}

void MainWindow::salvaAllegati()
{
    QList<int> con;
    for (int i : indiciScelti()) if (m_fatture[i].allegati) con << i;
    if (con.isEmpty()) { QMessageBox::information(this, "Allegati", "Le fatture scelte non contengono allegati."); return; }
    const QString d = QFileDialog::getExistingDirectory(this, "Cartella in cui salvare gli allegati", cartellaRicordata("allegati"));
    if (d.isEmpty()) return;
    ricordaCartella("allegati", d);
    int n = 0, errori = 0;
    for (int i : con)
        for (const Allegato& a : m_parser->allegati(m_fatture[i].xmlPath))
        {
            QFile f(senzaSovrascrivere(d, a.nome));
            f.open(QIODevice::WriteOnly) && f.write(a.dati) == a.dati.size() ? ++n : ++errori;
        }
    statusBar()->showMessage(QString("%1 allegati salvati in %2").arg(n).arg(d));
    if (errori) QMessageBox::warning(this, "Allegati", QString("%1 allegati non sono stati salvati.").arg(errori));
}

void MainWindow::apriAllegato(const Allegato& a)
{
    // I programmi eseguibili si possono solo salvare
    static const QStringList vietati{"exe", "bat", "cmd", "com", "scr", "js", "vbs", "jar", "sh", "run", "desktop", "msi", "appimage", "py"};
    if (vietati.contains(QFileInfo(a.nome).suffix().toLower()))
    {
        QMessageBox::warning(this, "Allegato", "Per sicurezza i file eseguibili non vengono aperti: puoi solo salvarli.");
        return;
    }
    const QString p = scriviAllegato(a);
    if (p.isEmpty() || !QDesktopServices::openUrl(QUrl::fromLocalFile(p)))
        QMessageBox::warning(this, "Allegato", "Nessun programma disponibile per aprire questo file.");
}

// ---------------------------------------------------------------------------
// Aiuto
// ---------------------------------------------------------------------------
void MainWindow::controllaAggiornamenti()
{
    auto* nam = new QNetworkAccessManager(this);
    QNetworkRequest r{QUrl(URL_API)};
    r.setHeader(QNetworkRequest::UserAgentHeader, "FatturaView-Linux");
    r.setTransferTimeout(10000);
    QNetworkReply* rep = nam->get(r);
    statusBar()->showMessage("Controllo aggiornamenti…");
    connect(rep, &QNetworkReply::finished, this, [this, rep, nam] {
        nam->deleteLater();
        statusBar()->clearMessage();
        QString tag = QJsonDocument::fromJson(rep->readAll()).object()["tag_name"].toString();
        if (tag.startsWith('v')) tag.remove(0, 1);
        const auto nuova = QVersionNumber::fromString(tag);
        if (nuova.isNull())
        {
            QMessageBox::warning(this, "Aggiornamenti", QString("Controllo non riuscito. Puoi verificare a mano su<br>"
                                 "<a href=\"%1\">%1</a>").arg(URL_RELEASE));
            return;
        }
        if (nuova <= QVersionNumber::fromString(QApplication::applicationVersion()))
            QMessageBox::information(this, "Aggiornamenti", "Hai già la versione più recente.");
        else if (QMessageBox::question(this, "Aggiornamenti",
                     QString("È disponibile la versione %1. Vuoi aprire la pagina di download?").arg(tag)) == QMessageBox::Yes)
            QDesktopServices::openUrl(QUrl(URL_RELEASE));
    });
}

void MainWindow::informazioni()
{
    QMessageBox b(this);
    b.setWindowTitle("Informazioni su FatturaView");
    b.setIconPixmap(QIcon(":/icona.png").pixmap(72, 72));
    b.setText(QString("<h3>FatturaView %1 per Linux</h3>Visualizzatore di fatture elettroniche (FatturaPA)<br><br>"
                      "Autore: Roberto Ferri<br>Copyright © 2026 Roberto Ferri<br><a href=\"%2\">www.fatturaview.it</a><br><br>"
                      "<small>Funziona senza inviare dati in rete. La firma digitale dei file P7M non viene verificata.<br>"
                      "Usa Qt %3 (LGPL v3), libxml2, libxslt, libzip e OpenSSL.</small>")
                  .arg(QApplication::applicationVersion(), URL_SITO, qVersion()));
    b.exec();
}

void MainWindow::licenza()
{
    QFile f(cartellaRisorse() + "/../LICENSE");
    QMessageBox::information(this, "Licenza MIT", f.open(QIODevice::ReadOnly) ? QString::fromUtf8(f.readAll())
                             : QString("FatturaView è distribuito con licenza MIT.\nCopyright (c) 2026 Roberto Ferri"));
}
