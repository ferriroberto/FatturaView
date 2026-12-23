#include "ArchivioZip.h"
#include <array>

namespace
{
    uint16_t Le16(const uint8_t* p) { return (uint16_t)(p[0] | (p[1] << 8)); }
    uint32_t Le32(const uint8_t* p) { return p[0] | (p[1] << 8) | (p[2] << 16) | ((uint32_t)p[3] << 24); }

    uint32_t Crc32(const std::vector<uint8_t>& d)
    {
        static const std::array<uint32_t, 256> tabella = [] {
            std::array<uint32_t, 256> t{};
            for (uint32_t i = 0; i < 256; ++i)
            {
                uint32_t c = i;
                for (int k = 0; k < 8; ++k) c = (c & 1) ? 0xEDB88320u ^ (c >> 1) : c >> 1;
                t[i] = c;
            }
            return t;
        }();
        uint32_t c = 0xFFFFFFFFu;
        for (uint8_t b : d) c = tabella[(c ^ b) & 0xFF] ^ (c >> 8);
        return c ^ 0xFFFFFFFFu;
    }

    // Decompressione "deflate" (RFC 1951)
    class Inflate
    {
    public:
        Inflate(const uint8_t* in, size_t n, std::vector<uint8_t>& out, size_t max)
            : m_in(in), m_n(n), m_out(out), m_max(max) {}

        bool Esegui()
        {
            for (;;)
            {
                const int ultimo = Bit(1);
                const int tipo = Bit(2);
                if (m_errore) return false;
                bool ok = false;
                if (tipo == 0) ok = Memorizzato();
                else if (tipo == 1) ok = Fisso();
                else if (tipo == 2) ok = Dinamico();
                if (!ok || m_errore) return false;
                if (ultimo) return true;
            }
        }

    private:
        struct Huffman
        {
            std::array<uint16_t, 16>  conta{};
            std::array<uint16_t, 288> simboli{};
        };

        int Bit(int quanti)
        {
            while (m_nbit < quanti)
            {
                if (m_pos >= m_n) { m_errore = true; return 0; }
                m_buf |= (uint32_t)m_in[m_pos++] << m_nbit;
                m_nbit += 8;
            }
            const int v = (int)(m_buf & ((1u << quanti) - 1));
            m_buf >>= quanti;
            m_nbit -= quanti;
            return v;
        }

        static bool Costruisci(Huffman& h, const uint8_t* lung, int n)
        {
            h.conta.fill(0);
            for (int i = 0; i < n; ++i) h.conta[lung[i]]++;
            int resto = 1;
            for (int l = 1; l < 16; ++l)
            {
                resto = (resto << 1) - h.conta[l];
                if (resto < 0) return false;
            }
            std::array<uint16_t, 16> off{};
            for (int l = 1; l < 15; ++l) off[l + 1] = (uint16_t)(off[l] + h.conta[l]);
            for (int i = 0; i < n; ++i)
                if (lung[i]) h.simboli[off[lung[i]]++] = (uint16_t)i;
            return true;
        }

        int Decodifica(const Huffman& h)
        {
            int codice = 0, primo = 0, indice = 0;
            for (int l = 1; l < 16; ++l)
            {
                codice |= Bit(1);
                if (m_errore) return -1;
                const int c = h.conta[l];
                if (codice - c < primo) return h.simboli[(size_t)indice + (codice - primo)];
                indice += c;
                primo = (primo + c) << 1;
                codice <<= 1;
            }
            return -1;
        }

        bool Memorizzato()
        {
            m_buf = 0;
            m_nbit = 0;
            if (m_pos + 4 > m_n) return false;
            const uint16_t len = Le16(m_in + m_pos), neg = Le16(m_in + m_pos + 2);
            m_pos += 4;
            if ((uint16_t)~neg != len || m_pos + len > m_n || m_out.size() + len > m_max) return false;
            m_out.insert(m_out.end(), m_in + m_pos, m_in + m_pos + len);
            m_pos += len;
            return true;
        }

        bool Codici(const Huffman& lungh, const Huffman& dist)
        {
            static const uint16_t baseL[29] = { 3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258 };
            static const uint8_t  extraL[29] = { 0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0 };
            static const uint16_t baseD[30] = { 1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577 };
            static const uint8_t  extraD[30] = { 0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13 };
            for (;;)
            {
                int s = Decodifica(lungh);
                if (s < 0) return false;
                if (s < 256)
                {
                    if (m_out.size() >= m_max) return false;
                    m_out.push_back((uint8_t)s);
                    continue;
                }
                if (s == 256) return true;
                s -= 257;
                if (s >= 29) return false;
                const int len = baseL[s] + Bit(extraL[s]);
                const int d = Decodifica(dist);
                if (d < 0 || d >= 30) return false;
                const size_t indietro = (size_t)baseD[d] + Bit(extraD[d]);
                if (m_errore || indietro > m_out.size() || m_out.size() + len > m_max) return false;
                for (int i = 0; i < len; ++i) m_out.push_back(m_out[m_out.size() - indietro]);
            }
        }

        bool Fisso()
        {
            uint8_t l[288];
            for (int i = 0; i < 288; ++i) l[i] = (uint8_t)(i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8);
            Huffman hl, hd;
            Costruisci(hl, l, 288);
            for (int i = 0; i < 30; ++i) l[i] = 5;
            Costruisci(hd, l, 30);
            return Codici(hl, hd);
        }

        bool Dinamico()
        {
            static const uint8_t ordine[19] = { 16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15 };
            const int nl = Bit(5) + 257, nd = Bit(5) + 1, nc = Bit(4) + 4;
            if (m_errore || nl > 286 || nd > 30) return false;
            uint8_t l[320] = {};
            for (int i = 0; i < nc; ++i) l[ordine[i]] = (uint8_t)Bit(3);
            Huffman hc;
            if (!Costruisci(hc, l, 19)) return false;
            uint8_t lung[320] = {};
            for (int i = 0; i < nl + nd;)
            {
                const int s = Decodifica(hc);
                if (s < 0) return false;
                if (s < 16) { lung[i++] = (uint8_t)s; continue; }
                uint8_t valore = 0;
                int volte;
                if (s == 16)
                {
                    if (i == 0) return false;
                    valore = lung[i - 1];
                    volte = 3 + Bit(2);
                }
                else volte = s == 17 ? 3 + Bit(3) : 11 + Bit(7);
                if (m_errore || i + volte > nl + nd) return false;
                while (volte--) lung[i++] = valore;
            }
            Huffman hl, hd;
            return Costruisci(hl, lung, nl) && Costruisci(hd, lung + nl, nd) && Codici(hl, hd);
        }

        const uint8_t*        m_in;
        size_t                m_n;
        std::vector<uint8_t>& m_out;
        size_t                m_max;
        size_t                m_pos = 0;
        uint32_t              m_buf = 0;
        int                   m_nbit = 0;
        bool                  m_errore = false;
    };
}

bool ArchivioZip::Apri(const uint8_t* dati, size_t n)
{
    m_dati = dati;
    m_lunghezza = n;
    m_voci.clear();
    if (n < 22) return false;

    // L'indice si trova partendo dal fondo, dove può esserci un commento
    size_t fine = n - 22;
    const size_t limite = n > 22 + 65535 ? n - 22 - 65535 : 0;
    while (Le32(dati + fine) != 0x06054b50)
    {
        if (fine == limite) return false;
        --fine;
    }
    const uint16_t voci = Le16(dati + fine + 10);
    const uint32_t dim = Le32(dati + fine + 12), inizio = Le32(dati + fine + 16);
    if (voci == 0xFFFF || inizio == 0xFFFFFFFF) return false; // ZIP64: oltre 4 GB, non previsto
    if (dim > fine || inizio > fine - dim) return false;
    m_spostamento = fine - dim - inizio;

    size_t p = fine - dim;
    for (uint16_t i = 0; i < voci; ++i)
    {
        if (p + 46 > fine || Le32(dati + p) != 0x02014b50) return false;
        VoceZip v;
        v.flag = Le16(dati + p + 8);
        v.metodo = Le16(dati + p + 10);
        v.crc = Le32(dati + p + 16);
        v.compressi = Le32(dati + p + 20);
        v.originali = Le32(dati + p + 24);
        v.offset = Le32(dati + p + 42);
        const size_t ln = Le16(dati + p + 28), le = Le16(dati + p + 30), lc = Le16(dati + p + 32);
        if (p + 46 + ln + le + lc > fine) return false;
        v.nome.assign((const char*)dati + p + 46, ln);
        v.utf8 = (v.flag & 0x800) != 0;
        m_voci.push_back(std::move(v));
        p += 46 + ln + le + lc;
    }
    return true;
}

bool ArchivioZip::Estrai(const VoceZip& v, std::vector<uint8_t>& out) const
{
    out.clear();
    if ((v.flag & 1) || v.originali > MAX_VOCE) return false;
    const size_t p = m_spostamento + v.offset;
    if (p > m_lunghezza || m_lunghezza - p < 30 || Le32(m_dati + p) != 0x04034b50) return false;
    const size_t d = p + 30 + Le16(m_dati + p + 26) + Le16(m_dati + p + 28);
    if (d > m_lunghezza || m_lunghezza - d < v.compressi) return false;

    if (v.metodo == 0)
        out.assign(m_dati + d, m_dati + d + v.compressi);
    else if (v.metodo == 8)
    {
        if (!Inflate(m_dati + d, v.compressi, out, v.originali).Esegui()) return false;
    }
    else return false;
    return out.size() == v.originali && Crc32(out) == v.crc;
}
