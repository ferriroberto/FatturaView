#pragma once
#include <cstdint>
#include <string>
#include <vector>

// Lettura di archivi ZIP in memoria, senza passare dalla shell di Windows.
// I percorsi interni non vengono mai usati per scrivere su disco: decide chi chiama.
struct VoceZip
{
    std::string nome;              // nome interno, così come registrato
    bool        utf8 = false;      // true se il nome è dichiarato UTF-8, altrimenti è in codepage OEM
    uint16_t    metodo = 0;
    uint16_t    flag = 0;
    uint32_t    crc = 0;
    uint32_t    compressi = 0;
    uint32_t    originali = 0;
    uint32_t    offset = 0;
};

class ArchivioZip
{
public:
    // Limite per singola voce, contro gli archivi costruiti per esaurire la memoria
    static constexpr uint32_t MAX_VOCE = 300u * 1024 * 1024;

    // I dati devono restare validi finché si usa l'archivio
    bool Apri(const uint8_t* dati, size_t lunghezza);
    const std::vector<VoceZip>& Voci() const { return m_voci; }
    // false se la voce è cifrata, danneggiata, troppo grande o usa un metodo non supportato
    bool Estrai(const VoceZip& voce, std::vector<uint8_t>& uscita) const;

private:
    const uint8_t*       m_dati = nullptr;
    size_t               m_lunghezza = 0;
    size_t               m_spostamento = 0;   // byte estranei prima dell'archivio
    std::vector<VoceZip> m_voci;
};
