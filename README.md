# Maadluskalendri planeerimise abiprogramm
Valisime projekti teemaks uue aasta Eesti maadluskalendri koostamise, sest varasemate aastate võistluste ning
rahvusvaheliste võistluste ja turniiride kuupäevade võrdlemine on tülikas ja ajakulukas töö. Loodud programmiga
loodame tööd vähendada ning aega säästa. Programmi eesmärgiks on lihtsustada järgmiste aastate kalendri koostamist.
## Autorid
Liina Press, Age Sild, Kristjan Okas

## Programmi töö selgitus
Mida programm teeb?</br>

Milliseid vahendeid vajab?</br>
* Konkreetse aasta rahvusvaheliste võistluste .json fail uww.org lehelt.
* Eelmise aasta sündmuste .xslx fail, mis annab Eesti ürituste sisendi uueks aastaks.
* import json
* from datetime import datetime
* from openpyxl import load_workbook</br>

Kuidas käivitada ja kasutada?</br>