# Maadluskalendri planeerimise abiprogramm
Valisime projekti teemaks uue aasta Eesti maadluskalendri koostamise, sest varasemate aastate võistluste ning
rahvusvaheliste võistluste ja turniiride kuupäevade võrdlemine on tülikas ja ajakulukas töö. Loodud programmiga
loodame tööd vähendada ning aega säästa. Programmi eesmärgiks on lihtsustada järgmiste aastate kalendri koostamist.
## Autorid
Liina Press, Age Sild, Kristjan Okas

## Programmi töö selgitus
Mida programm teeb?</br>
* Programm loeb kahest erinevast failist (.json ja .xslx) maadluskalendri sündmused ja kirjutab sündmused uude exceli faili uueks kalendriks.</br>

Milliseid vahendeid vajab?</br>
* Konkreetse aasta rahvusvaheliste võistluste .json fail uww.org lehelt.
* Eelmise aasta sündmuste .xslx fail, mis annab Eesti ürituste sisendi uueks aastaks.
* Pythoni faili käivitamise tarkvara
* Pythonis imporditakse:</br>

    * import json
    * import math
    * from copy import copy
    * from datetime import datetime

    * from openpyxl import load_workbook
    * from openpyxl.styles import Alignment

    * import os
    * import tkinter as tk
    * from tkinter import filedialog, messagebox

Kuidas käivitada ja kasutada?</br>
    * Programm avab käivitamisel dialoogiakna, kus küsib kasutajalt aastaaarvu, sisendfaili ja väljundfaili nime</br>