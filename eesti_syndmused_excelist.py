from openpyxl import load_workbook

FAILINIMI = "EML-kalender-2027.xlsx"

KUUDE_PAISED = ["JAANUAR", "VEEBRUAR", "MÄRTS", "APRILL", "MAI", "JUUNI",
                "JUULI", "AUGUST", "SEPTEMBER", "OKTOOBER", "NOVEMBER", "DETSEMBER"]
ROHELINE = "FF92D050"   # Eesti meistrivõistluste värv mallis


def loe_eesti_sundmused(fail=FAILINIMI):
    ws = load_workbook(fail).active
    sundmused = []
    kuu = None

    for rida in ws.iter_rows(min_row=1):
        a, b, c, d, e = (x.value for x in rida[:5])

        # Kuu päis (nt "JAANUAR") määrab kuu järgnevatele ridadele
        if isinstance(a, str) and a.strip().upper() in KUUDE_PAISED:
            kuu = KUUDE_PAISED.index(a.strip().upper()) + 1
            continue

        # Vahele jäävad päisealad, tühjad read ja read ilma nimeta/asukohata
        if kuu is None or not c or not d:
            continue

        asukoht = str(d).strip()
        if "," in asukoht:          # koma asukohas = välismaa
            continue

        roheline = rida[0].fill.fill_type == "solid" and rida[0].fill.fgColor.rgb == ROHELINE

        sundmused.append({
            str(c).strip(): {
                "paevad": str(a).strip() if a else "",   # nädalapäevad jäävad alles
                "aeg": "käsitsi",                               # kuupäev jäetakse tühjaks
                "asukoht": asukoht,
                "liik": str(e).strip() if e else "",
                "kuu": kuu,
                "tuup": "EMV" if roheline else "",
            }
        })
    return sundmused


eesti_sundmused = loe_eesti_sundmused()
# -- see osa on ainult kontrollimiseks välja prinditud, hiljem võib eemaldada
for yksus in eesti_sundmused:
    for nimi, info in yksus.items():
        print(f"{info['paevad']} | {info['aeg']} | {nimi} | {info['asukoht']} | {info['liik']} | {info['kuu']} | {info['tuup']}")
# -- kontrolli osa lõpp
