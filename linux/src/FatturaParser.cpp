#include "FatturaParser.h"

#include <QDir>
#include <QDirIterator>
#include <QFile>
#include <QFileInfo>
#include <QRegularExpression>
#include <QSet>

#include <libxml/parser.h>
#include <libxml/tree.h>
#include <libxml/xpath.h>
#include <libxslt/transform.h>
#include <libxslt/xsltInternals.h>
#include <libxslt/xsltutils.h>
#include <openssl/bio.h>
#include <openssl/cms.h>
#include <openssl/err.h>
#include <zip.h>

#include <memory>

namespace {

constexpr zip_uint64_t MAX_VOCE_ZIP = 300ull * 1024 * 1024;
constexpr int          MAX_ANNIDAMENTO = 4;

struct DocDel { void operator()(xmlDocPtr d) const { xmlFreeDoc(d); } };
using Doc = std::unique_ptr<xmlDoc, DocDel>;

const xmlChar* X(const char* s) { return reinterpret_cast<const xmlChar*>(s); }
QString Q(const xmlChar* s) { return QString::fromUtf8(reinterpret_cast<const char*>(s)); }

QByteArray leggi(const QString& path)
{
    QFile f(path);
    return f.open(QIODevice::ReadOnly) ? f.readAll() : QByteArray();
}

// Toglie i namespace dagli elementi interni: lo schema li vuole senza, ma alcuni
// gestionali li dichiarano come predefiniti e i fogli di stile non trovano più i dati.
void togliNamespace(xmlNodePtr n)
{
    for (; n; n = n->next)
        if (n->type == XML_ELEMENT_NODE) { n->ns = nullptr; togliNamespace(n->children); }
}

Doc apri(const QByteArray& dati)
{
    // Niente rete e niente espansione di entità esterne; HUGE serve per allegati oltre 10 MB
    const int opt = XML_PARSE_NONET | XML_PARSE_HUGE | XML_PARSE_NOERROR | XML_PARSE_NOWARNING;
    Doc doc(xmlReadMemory(dati.constData(), int(dati.size()), nullptr, nullptr, opt));
    // Codifica dichiarata sbagliata: secondo tentativo. Mai XML_PARSE_RECOVER, che mostrerebbe
    // come intera una fattura troncata.
    if (!doc)
        doc.reset(xmlReadMemory(dati.constData(), int(dati.size()), nullptr, "windows-1252", opt));
    return doc;
}

bool eFattura(const Doc& doc)
{
    xmlNodePtr r = doc ? xmlDocGetRootElement(doc.get()) : nullptr;
    return r && Q(r->name).startsWith("FatturaElettronica");
}

bool eSemplificata(const Doc& doc)
{
    xmlNodePtr r = xmlDocGetRootElement(doc.get());
    if (Q(r->name).contains("Semplificata")) return true;
    xmlChar* v = xmlGetProp(r, X("versione"));
    const bool s = v && Q(v).startsWith("FSM");
    xmlFree(v);
    return s;
}

void normalizza(const Doc& doc)
{
    xmlNodePtr r = xmlDocGetRootElement(doc.get());
    togliNamespace(r->children);
    const char* uri = eSemplificata(doc)
        ? "http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.0"
        : "http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.2";
    if (!r->ns || Q(r->ns->href) != uri)
    {
        xmlNsPtr ns = xmlNewNs(r, X(uri), X("fview"));
        if (ns) xmlSetNs(r, ns);
    }
}

class XPath
{
public:
    explicit XPath(const Doc& d) : m_ctx(xmlXPathNewContext(d.get())) {}
    ~XPath() { xmlXPathFreeContext(m_ctx); }
    QString testo(const char* expr, xmlNodePtr base = nullptr) const
    {
        const auto n = nodi(expr, base);
        if (n.isEmpty()) return {};
        xmlChar* c = xmlNodeGetContent(n.first());
        const QString s = Q(c).simplified();
        xmlFree(c);
        return s;
    }
    QByteArray grezzo(const char* expr, xmlNodePtr base) const
    {
        const auto n = nodi(expr, base);
        if (n.isEmpty()) return {};
        xmlChar* c = xmlNodeGetContent(n.first());
        const QByteArray b(reinterpret_cast<const char*>(c));
        xmlFree(c);
        return b;
    }
    QList<xmlNodePtr> nodi(const char* expr, xmlNodePtr base = nullptr) const
    {
        QList<xmlNodePtr> out;
        m_ctx->node = base ? base : xmlDocGetRootElement(m_ctx->doc);
        xmlXPathObjectPtr o = xmlXPathEvalExpression(X(expr), m_ctx);
        if (o && o->nodesetval)
            for (int i = 0; i < o->nodesetval->nodeNr; ++i) out << o->nodesetval->nodeTab[i];
        xmlXPathFreeObject(o);
        return out;
    }
private:
    xmlXPathContextPtr m_ctx;
};

QString denominazione(const XPath& x, const char* chi)
{
    const QByteArray b = QByteArray("//FatturaElettronicaHeader/") + chi;
    QString s = x.testo((b + "//Denominazione").constData());
    if (s.isEmpty())
        s = (x.testo((b + "//Cognome").constData()) + " " + x.testo((b + "//Nome").constData())).trimmed();
    return s;
}

QByteArray decomprimi(const QByteArray& dati)
{
    zip_error_t e;
    zip_error_init(&e);
    zip_source_t* s = zip_source_buffer_create(dati.constData(), dati.size(), 0, &e);
    zip_t* z = s ? zip_open_from_source(s, ZIP_RDONLY, &e) : nullptr;
    QByteArray out;
    if (!z) { if (s) zip_source_free(s); }
    else
    {
        zip_stat_t st;
        if (zip_get_num_entries(z, 0) == 1 && zip_stat_index(z, 0, 0, &st) == 0 && st.size < MAX_VOCE_ZIP)
            if (zip_file_t* f = zip_fopen_index(z, 0, 0))
            {
                out.resize(qsizetype(st.size));
                if (zip_fread(f, out.data(), st.size) != zip_int64_t(st.size)) out.clear();
                zip_fclose(f);
            }
        zip_close(z);
    }
    zip_error_fini(&e);
    return out;
}

} // namespace

// ---------------------------------------------------------------------------
FatturaParser::FatturaParser(const QString& tempDir) : m_temp(tempDir) { xmlInitParser(); }

FatturaParser::~FatturaParser()
{
    for (void* f : std::as_const(m_fogli)) xsltFreeStylesheet(static_cast<xsltStylesheetPtr>(f));
    xsltCleanupGlobals();
}

bool FatturaParser::supportato(const QString& nome)
{
    const QString n = nome.toLower();
    return n.endsWith(".xml") || n.endsWith(".p7m") || n.endsWith(".zip");
}

QString FatturaParser::nuovoFile(const QByteArray& dati, const QString& est)
{
    const QString p = QString("%1/f%2.%3").arg(m_temp).arg(++m_contatore).arg(est);
    QFile f(p);
    return f.open(QIODevice::WriteOnly) && f.write(dati) == dati.size() ? p : QString();
}

// ---------------------------------------------------------------------------
// P7M: DER, PEM o Base64; il contenuto può essere a sua volta Base64 o firmato di nuovo.
// La firma non viene verificata: serve solo a leggere la fattura.
// ---------------------------------------------------------------------------
QByteArray FatturaParser::decodificaP7m(const QByteArray& origine)
{
    QByteArray dati = origine;
    for (int giro = 0; giro < 6 && !dati.isEmpty(); ++giro)
    {
        const QByteArray inizio = dati.left(200).trimmed();
        if (inizio.startsWith("<") || inizio.startsWith("\xEF\xBB\xBF<") ||
            inizio.startsWith("\xFF\xFE") || inizio.startsWith("\xFE\xFF"))
            return dati;

        if (dati[0] != 0x30) // non è DER: deve essere Base64, con o senza intestazioni PEM
        {
            QByteArray b64;
            for (const QByteArray& riga : dati.split('\n'))
                if (!riga.startsWith("-----")) b64 += riga.trimmed();
            const auto r = QByteArray::fromBase64Encoding(b64, QByteArray::AbortOnBase64DecodingErrors);
            if (!r) return {};
            dati = *r;
            continue;
        }

        BIO* in = BIO_new_mem_buf(dati.constData(), int(dati.size()));
        CMS_ContentInfo* cms = d2i_CMS_bio(in, nullptr);
        BIO_free(in);
        QByteArray contenuto;
        if (cms)
        {
            ASN1_OCTET_STRING** os = CMS_get0_content(cms);
            if (os && *os)
                contenuto = QByteArray(reinterpret_cast<const char*>(ASN1_STRING_get0_data(*os)),
                                       ASN1_STRING_length(*os));
            CMS_ContentInfo_free(cms);
        }
        ERR_clear_error();
        // "30..." può anche essere testo Base64 che comincia per '0': in tal caso cms è nullo
        if (contenuto.isEmpty())
        {
            const auto r = QByteArray::fromBase64Encoding(dati.simplified().replace(' ', ""),
                                                          QByteArray::AbortOnBase64DecodingErrors);
            if (!r) return {};
            contenuto = *r;
        }
        dati = contenuto;
    }
    return {};
}

// ---------------------------------------------------------------------------
// Caricamento
// ---------------------------------------------------------------------------
EsitoCaricamento FatturaParser::carica(const QStringList& percorsi,
                                       const std::function<bool(int, int)>& avanzamento)
{
    QStringList file;
    for (const QString& p : percorsi)
    {
        if (!QFileInfo(p).isDir()) { file << p; continue; }
        QStringList trovati;
        QDirIterator it(p, QDir::Files, QDirIterator::Subdirectories);
        while (it.hasNext())
            if (const QString f = it.next(); supportato(f)) trovati << f;
        trovati.sort();
        file += trovati;
    }
    file.removeDuplicates();

    EsitoCaricamento esito;
    for (int i = 0; i < file.size(); ++i)
    {
        if (avanzamento && !avanzamento(i, int(file.size()))) break;
        caricaFile(file[i], QFileInfo(file[i]).fileName(), esito, 0);
    }
    return esito;
}

void FatturaParser::caricaFile(const QString& path, const QString& nome, EsitoCaricamento& esito, int livello)
{
    const QString n = nome.toLower();
    if (n.endsWith(".zip")) { caricaZip(path, nome, esito, livello); return; }

    QByteArray dati = leggi(path);
    QString xmlPath = path;
    if (n.endsWith(".p7m"))
    {
        dati = decodificaP7m(dati);
        xmlPath = dati.isEmpty() ? QString() : nuovoFile(dati, "xml");
    }
    Doc doc = dati.isEmpty() ? Doc() : apri(dati);
    if (!doc || xmlPath.isEmpty()) { esito.errori << nome; return; }
    if (!eFattura(doc)) { ++esito.ignorati; return; }

    normalizza(doc);
    const XPath x(doc);
    FatturaInfo f;
    f.xmlPath       = xmlPath;
    f.originalName  = nome;
    f.semplificata  = eSemplificata(doc);
    f.cedente       = denominazione(x, "CedentePrestatore");
    f.cessionario   = denominazione(x, "CessionarioCommittente");
    f.numero        = x.testo("//DatiGeneraliDocumento/Numero");
    f.data          = x.testo("//DatiGeneraliDocumento/Data").left(10);
    f.tipoDocumento = x.testo("//DatiGeneraliDocumento/TipoDocumento");
    f.divisa        = x.testo("//DatiGeneraliDocumento/Divisa");
    f.documenti     = int(x.nodi("//FatturaElettronicaBody").size());
    f.allegati      = int(x.nodi("//Allegati").size());
    if (f.cedente.isEmpty()) f.cedente = nome;

    // Totale del file: per i lotti è la somma dei documenti
    for (xmlNodePtr body : x.nodi("//FatturaElettronicaBody"))
    {
        const QString tot = x.testo("DatiGenerali/DatiGeneraliDocumento/ImportoTotaleDocumento", body);
        if (!tot.isEmpty()) { f.importo += tot.toDouble(); f.haImporto = true; continue; }
        for (xmlNodePtr v : x.nodi("DatiBeniServizi/DatiRiepilogo/ImponibileImporto | DatiBeniServizi/DatiRiepilogo/Imposta"
                                   " | DatiBeniServizi/Importo", body))
        {
            xmlChar* c = xmlNodeGetContent(v);
            f.importo += Q(c).trimmed().toDouble();
            xmlFree(c);
            f.haImporto = true;
        }
    }
    esito.fatture << f;
}

void FatturaParser::caricaZip(const QString& path, const QString& archivio, EsitoCaricamento& esito, int livello)
{
    int err = 0;
    zip_t* z = livello < MAX_ANNIDAMENTO ? zip_open(QFile::encodeName(path).constData(), ZIP_RDONLY, &err) : nullptr;
    if (!z) { esito.errori << archivio; return; }

    const zip_int64_t n = zip_get_num_entries(z, 0);
    for (zip_int64_t i = 0; i < n; ++i)
    {
        zip_stat_t st;
        if (zip_stat_index(z, i, 0, &st) != 0) continue;
        const QString voce = QString::fromUtf8(st.name);
        if (!supportato(voce) || voce.startsWith("__MACOSX/")) continue;
        // Il percorso interno all'archivio non viene mai usato per scrivere su disco
        const QString nome = voce.section('/', -1).section('\\', -1);

        QByteArray dati;
        zip_file_t* zf = st.size <= MAX_VOCE_ZIP ? zip_fopen_index(z, i, 0) : nullptr;
        if (zf)
        {
            dati.resize(qsizetype(st.size));
            if (zip_fread(zf, dati.data(), st.size) != zip_int64_t(st.size)) dati.clear();
            zip_fclose(zf);
        }
        const QString tmp = dati.isEmpty() ? QString() : nuovoFile(dati, "dat");
        if (tmp.isEmpty()) { esito.errori << nome; continue; }
        caricaFile(tmp, nome, esito, livello + 1);
    }
    zip_close(z);
}

// ---------------------------------------------------------------------------
// Fogli di stile
// ---------------------------------------------------------------------------
QString FatturaParser::trasforma(const QString& xmlPath, const QString& xsltPath, QString* errore)
{
    auto fallisce = [&](const QString& m) { if (errore) *errore = m; return QString(); };

    auto* foglio = static_cast<xsltStylesheetPtr>(m_fogli.value(xsltPath));
    if (!foglio)
    {
        xmlDocPtr d = xmlReadFile(QFile::encodeName(xsltPath).constData(), nullptr, XML_PARSE_NONET);
        foglio = d ? xsltParseStylesheetDoc(d) : nullptr;
        if (!foglio) { if (d) xmlFreeDoc(d); return fallisce("Il foglio di stile non è valido."); }
        m_fogli.insert(xsltPath, foglio);
    }

    Doc doc = apri(leggi(xmlPath));
    if (!eFattura(doc)) return fallisce("Il file della fattura non è più leggibile.");
    normalizza(doc);

    Doc res(xsltApplyStylesheet(foglio, doc.get(), nullptr));
    if (!res) return fallisce("Il foglio di stile non è applicabile a questa fattura.");

    xmlChar* out = nullptr;
    int len = 0;
    xsltSaveResultToString(&out, &len, res.get(), foglio);
    const QString html = QString::fromUtf8(reinterpret_cast<char*>(out), len);
    xmlFree(out);
    return html.trimmed().isEmpty() ? fallisce("Il foglio di stile non ha prodotto alcun contenuto.") : html;
}

QString FatturaParser::unisciHtml(const QStringList& html)
{
    static const QRegularExpression reStile("<style[^>]*>.*?</style>",
        QRegularExpression::DotMatchesEverythingOption | QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression reBody("<body[^>]*>(.*)</body>",
        QRegularExpression::DotMatchesEverythingOption | QRegularExpression::CaseInsensitiveOption);
    QStringList stili;
    QString corpo;
    for (const QString& h : html)
    {
        for (auto it = reStile.globalMatch(h); it.hasNext();)
            if (const QString s = it.next().captured(); !stili.contains(s)) stili << s;
        const auto b = reBody.match(h);
        QString interno = b.hasMatch() ? b.captured(1) : h;
        interno.remove(reStile);
        corpo += QString("<div%1>%2</div>")
                     .arg(corpo.isEmpty() ? "" : " style=\"break-before:page\"", interno);
    }
    return "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><title>Fatture</title>" + stili.join('\n') +
           // I fogli ministeriali hanno larghezze fisse e ombre che uscirebbero dal foglio A4
           "<style>@media print{body{margin:0}#fattura-elettronica{width:auto!important;max-width:100%!important}"
           ".page{width:auto!important;max-width:none!important;margin:0 0 5mm!important;box-shadow:none!important;"
           "-webkit-box-shadow:none!important;box-sizing:border-box}table{max-width:100%}}</style>"
           "</head><body>" + corpo + "</body></html>";
}

// ---------------------------------------------------------------------------
// Allegati
// ---------------------------------------------------------------------------
QList<Allegato> FatturaParser::allegati(const QString& xmlPath) const
{
    QList<Allegato> out;
    Doc doc = apri(leggi(xmlPath));
    if (!eFattura(doc)) return out;
    normalizza(doc);
    const XPath x(doc);
    QSet<QString> usati;
    for (xmlNodePtr n : x.nodi("//Allegati"))
    {
        Allegato a;
        a.descrizione = x.testo("DescrizioneAttachment", n);
        a.dati = QByteArray::fromBase64(x.grezzo("Attachment", n));

        QString nome = x.testo("NomeAttachment", n).section('/', -1).section('\\', -1);
        static const QRegularExpression vietati("[\\x00-\\x1f:*?\"<>|]");
        nome.replace(vietati, "_");
        while (nome.startsWith('.')) nome.remove(0, 1);
        if (nome.isEmpty()) nome = "allegato";

        if (x.testo("AlgoritmoCompressione", n).toUpper() == "ZIP" && !nome.endsWith(".zip", Qt::CaseInsensitive))
            if (const QByteArray d = decomprimi(a.dati); !d.isEmpty()) a.dati = d;

        // Spesso il nome è senza estensione: la si ricava dal formato o dal contenuto
        QString est = x.testo("FormatoAttachment", n).toLower().remove('.');
        if (a.dati.startsWith("%PDF")) est = "pdf";
        else if (a.dati.startsWith("\x89PNG")) est = "png";
        else if (a.dati.startsWith("\xFF\xD8\xFF")) est = "jpg";
        static const QRegularExpression estOk("^[a-z0-9]{1,5}$");
        if (QFileInfo(nome).suffix().isEmpty() ||
            (est == "pdf" && !nome.endsWith(".pdf", Qt::CaseInsensitive)))
            if (estOk.match(est).hasMatch()) nome += "." + est;

        const QString base = nome;
        for (int i = 2; usati.contains(nome.toLower()); ++i)
        {
            const QFileInfo fi(base);
            nome = QString("%1 (%2)%3").arg(fi.completeBaseName()).arg(i)
                       .arg(fi.suffix().isEmpty() ? "" : "." + fi.suffix());
        }
        usati << nome.toLower();
        a.nome = nome;
        out << a;
    }
    return out;
}
