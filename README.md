# Maadluskalendri planeerimise abiprogramm
Valisime projekti teemaks uue aasta Eesti maadluskalendri koostamise, sest varasemate aastate võistluste ning
rahvusvaheliste võistluste ja turniiride kuupäevade võrdlemine on tülikas ja ajakulukas töö. Loodud programmiga
loodame tööd vähendada ning aega säästa. Programmi eesmärgiks on lihtsustada järgmiste aastate kalendri koostamist.

## Autorid
Liina Press, Age Sild, Kristjan Okas

## Programmi töö selgitus
**Mida programm teeb?**
Programm tõmbab UWW (United World Wrestling) API-st automaatselt valitud aasta rahvusvaheliste võistluste andmed, ühendab need eelmise aasta Eesti kalendri Excelist saadud kohalike sündmustega ning genereerib uue, ühendatud ja vormindatud Exceli kalendrifaili.

**Milliseid vahendeid vajab?**
* Eelmise aasta sündmuste .xlsx fail, mis annab Eesti ürituste sisendi (ja kujundusmallid) uueks aastaks.
* Pythoni faili käivitamise tarkvara (nt Thonny).
* Pythonisse peavad olema paigaldatud `requests` ja `openpyxl` teegid.

**Kasutatavad Pythoni moodulid:**
* `json`, `math`, `os`, `re`, `sys`
* `copy` (copy)
* `datetime` (datetime, timedelta)
* `requests`
* `openpyxl` (load_workbook, styles.Alignment)
* `tkinter` (tk, filedialog, messagebox)

**Kuidas käivitada ja kasutada?**
Programm avab käivitamisel graafilise dialoogiakna, kus küsib kasutajalt:
1. Soovitud aastat (selle aasta andmed loetakse UWW lehelt).
2. Arhiivifaili (.xlsx), milleks on reeglina eelmise aasta kalender (kohustuslik).
3. Uue loodava kalendrifaili nime (tühjaks jätmisel genereeritakse failinimi automaatselt kujul `EML-kalender-<aasta>.xlsx`).
