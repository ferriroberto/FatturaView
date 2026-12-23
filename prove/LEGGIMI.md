# Prove automatiche

`fatture/` contiene fatture inventate, una per ogni formato da saper leggere: XML normali e con namespace anomali,
P7M a blocchi, in Base64 e con doppia firma, ZIP annidati e con nomi uguali, fattura semplificata, file rotti.

`Prova-Windows.ps1` le apre con l'eseguibile compilato, controlla elenco, allegati e PDF e fotografa la finestra.
Lo esegue il workflow GitHub a ogni modifica; in locale: `.\prove\Prova-Windows.ps1 -Exe x64\Release\FatturaView.exe`.
