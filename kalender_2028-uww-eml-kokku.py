import json
import math # ümardamine, et arvutada mitu rida on vaja pikale nimedele/asukohale
from copy import copy # stiilide kopeerimiseks
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Alignment

JSON_FAIL = "calender-2028.json" # saadud UWW kalendrist (https://uww.org/event-calendar)
MALL = "EML-kalender-2027.xlsx"      # eelmise aasta Eesti maadluse kalender
VALJUND = "EML-kalender-2028.xlsx"  # loodav uue aasta kalender
AASTA = 2028 # aasta, mis kuvatakse Exceli päises

with open(JSON_FAIL, "r", encoding="utf-8") as fail:
    # json sisu salvestatakse siia
    andmed = json.load(fail)     
# kuude numbrid sõnadeks
KUUD = ["jaan", "veebr", "märts", "apr", "mai", "juuni",  
        "juuli", "aug", "sept", "okt", "nov", "dets"]
# kuude päised mallis
KUUDE_PAISED = ["JAANUAR", "VEEBRUAR", "MÄRTS", "APRILL", "MAI", "JUUNI",  
                "JUULI", "AUGUST", "SEPTEMBER", "OKTOOBER", "NOVEMBER", "DETSEMBER"]
PAEVAD = ["E", "T", "K", "N", "R", "L", "P"]

# Sõnaraamatud eestikeelsete nimedega (RIIGID ja LINNAD sisend on 2028 ingliskeelne json)
RIIGID = {
    "Albania": "Albaania", "Algeria": "Alžeeria", "American Samoa": "Ameerika Samoa", "Armenia": "Armeenia",
    "Austria": "Austria", "Azerbaijan": "Aserbaidžaan", "Belarus": "Valgevene", "Belgium": "Belgia",
    "Bosnia and Herzegovina": "Bosnia ja Hertsegoviina", "Brazil": "Brasiilia", "Bulgaria": "Bulgaaria",
    "Canada": "Kanada", "China": "Hiina", "Croatia": "Horvaatia", "Cyprus": "Küpros", "Czech Republic": "Tšehhi",
    "Czechia": "Tšehhi", "Denmark": "Taani", "Egypt": "Egiptus", "Estonia": "Eesti", "Finland": "Soome",
    "France": "Prantsusmaa", "Georgia": "Gruusia", "Germany": "Saksamaa", "Greece": "Kreeka", "Hungary": "Ungari",
    "Iceland": "Island", "India": "India", "Iran": "Iraan", "Ireland": "Iirimaa", "Israel": "Iisrael",
    "Italy": "Itaalia", "Japan": "Jaapan", "Jordan": "Jordaania", "Kazakhstan": "Kasahstan",
    "Kosovo": "Kosovo", "Kyrgyzstan": "Kirgiisia", "Latvia": "Läti", "Lithuania": "Leedu",
    "Luxembourg": "Luksemburg", "Mexico": "Mehhiko", "Moldova": "Moldova", "Mongolia": "Mongoolia",
    "Montenegro": "Montenegro", "Morocco": "Maroko", "Netherlands": "Holland",
    "North Macedonia": "Põhja-Makedoonia", "Norway": "Norra", "Peru": "Peruu", "Poland": "Poola",
    "Portugal": "Portugal", "Romania": "Rumeenia", "Serbia": "Serbia", "Slovakia": "Slovakkia",
    "Slovenia": "Sloveenia", "South Korea": "Lõuna-Korea", "Spain": "Hispaania", "Sweden": "Rootsi",
    "Switzerland": "Šveits", "Tunisia": "Tuneesia", "Turkey": "Türgi", "Türkiye": "Türgi",
    "Ukraine": "Ukraina", "United Kingdom": "Ühendkuningriik", "United States": "Ameerika Ühendriigid",
    "Uzbekistan": "Usbekistan",
}
LINNAD = {
    "Alexandria": "Aleksandria", "Athens": "Ateena", "Belgrade": "Belgrad", "Bucharest": "Bukarest",
    "Copenhagen": "Kopenhaagen", "Kyiv": "Kiiev", "Prague": "Praha", "Rome": "Rooma", "Vienna": "Viin",
    "Warsaw": "Varssavi", "Budapest": "Budapest", "Sofia": "Sofia", "Tallinn": "Tallinn",
    "Tbilisi": "Tbilisi", "Zagreb": "Zagreb",
}
LIIGI_JARJEKORD = ["GR", "FS", "WW", "BW"]   # maadlusliikide koodid; nagu mallis: GR/FS/WW
TIITLIVOISTLUSED = ("continental-championships", "world-championships", "olympic-games") # need on tiitlivõistlused, mis on mallis eraldi stiiliga


def parsi(tekst):
    """Tagasta kuupäev datetime objektina"""
    return datetime.fromisoformat(tekst[:10])

def toimumisaeg(algus_tekst, lopp_tekst): 
    """Tagasta kuupäev(ad) inimloetava tekstina"""
    algus, lopp = parsi(algus_tekst), parsi(lopp_tekst)
    a_kuu = KUUD[algus.month - 1] # -1 sest kuud on 1-12, aga listi indeksid 0-11
    l_kuu = KUUD[lopp.month - 1]
    if algus == lopp:               
        return f"{algus.day}. {a_kuu}" 
    if algus.month == lopp.month:   
        return f"{algus.day}. - {lopp.day}. {l_kuu}"
    return f"{algus.day}. {a_kuu} - {lopp.day}. {l_kuu}"

def paevad(algus_tekst, lopp_tekst):
    """Tagasta nädalapäev(ad)"""
    algus, lopp = parsi(algus_tekst), parsi(lopp_tekst)
    if algus == lopp:
        return PAEVAD[algus.weekday()]
    return f"{PAEVAD[algus.weekday()]}-{PAEVAD[lopp.weekday()]}"

# UWW sündmuste valimine:
def on_euroopas(sundmus):
    """Tagasta sündmus, mis on Euroopas"""
    return any(
        l["country"]["continent"]["name"] == "Europe"
        for l in sundmus["location"]["city"]
    )

def sobiv_nimi(sundmus):
    """Tagasta sündmus, mille nimes on World või European"""
    nimi = sundmus["title"].lower()
    return "world" in nimi or "european" in nimi

def sobiv_tyyp(sundmus):
    """Tagasta sündmus, mille tüüp on olympic-games või world-championships"""
    tyyp = sundmus["event_type"].lower()
    return "olympic-games" in tyyp or "world-championships" in tyyp

def liik_malli_jargi(sport):
    """Tagasta liigi koodid kaldkriipsude vahel õiges järjekorras"""
    koodid = {s.upper() for s in sport}
    return "/".join(k for k in LIIGI_JARJEKORD if k in koodid)

def koosta(sundmus):
    """Tagasta sõnastik, mille võtmed on sündmuse nimed ja väärtused on sõnastikud päevade, aja, asukoha ja liigi kohta"""
    linnad = sundmus["location"]["city"]
    if linnad:
        # kui mitu kandidaatlinna: igaüks eraldi reale
        asukoht = "\n".join(
            f"{LINNAD.get(l['name'], l['name'])}, "
            f"{RIIGID.get(l['country']['name'], l['country']['name'])}" 
            for l in linnad
        )
    else:
        asukoht = "Asukoht määramata"
    return {
        sundmus["title"]: {
            "paevad": paevad(sundmus["date"]["start"], sundmus["date"]["end"]),
            "aeg": toimumisaeg(sundmus["date"]["start"], sundmus["date"]["end"]),
            "asukoht": asukoht,
            "liik": liik_malli_jargi(sundmus["sport"]),
            # lisaväljad Exceli jaoks, et valida õige värv ja kuu:
            "kuu": parsi(sundmus["date"]["start"]).month,
            "tuup": "tiitel" if sundmus["event_type"] in TIITLIVOISTLUSED else "uww",
        }
    }
# valitud - käib kõik JSON-i üritused läbi ja jätab alles need, mille puhul vähemalt üks kolmest tingimusest on tõene
# ISO-kuupäevad (2028-01-17...) sorteeruvad tähestikuliselt õigesti
# sundmused - paneb ürituste sõnastikud kokku järjendisse
valitud = [s for s in andmed["json"] if on_euroopas(s) or sobiv_nimi(s) or sobiv_tyyp(s)] 
valitud.sort(key=lambda s: s["date"]["start"]) 
sundmused = [koosta(s) for s in valitud]

# Eesti meistrivõistluste värv mallis
ROHELINE = "FF92D050"   

# ---------- Eesti sündmused
def loe_eesti_sundmused(fail=MALL):
    """Eesti üritused mallist: välismaa (koma veerus D) jäetakse välja, kuupäev jääb tühjaks."""
    ws_mall = load_workbook(fail).active
    tulemus = []
    kuu = None
    # võtab iga rea esimesed 5 veergu (A-E) ja salvestab muutujatesse a-e
    for rida in ws_mall.iter_rows(min_row=1):
        a, b, c, d, e = (x.value for x in rida[:5]) 
        
        # Kuu päis (nt "JAANUAR") määrab kuu järgnevatele ridadele
        if isinstance(a, str) and a.strip().upper() in KUUDE_PAISED: 
            kuu = KUUDE_PAISED.index(a.strip().upper()) + 1
            continue
        # Vahele jäävad päisealad, tühjad read ja read ilma nimeta/asukohata
        if kuu is None or not c or not d:
            continue 
        # asukoht veerust D, eemaldab tühikud algusest ja lõpust    
        asukoht = str(d).strip() 
        # koma asukohas = välismaa
        if "," in asukoht:       
            continue
        # kontrollib, kas A veeru täitevärv on roheline (Eesti MV)    
        roheline = (rida[0].fill.fill_type == "solid" 
                    and rida[0].fill.fgColor.rgb == ROHELINE)
        # lisab sündmuse sõnastikku, kus võtmed on sündmuse nimed ja väärtused on sõnastikud päevade, aja, asukoha ja liigi kohta            
        tulemus.append({
            str(c).strip(): {
                "paevad": str(a).strip() if a else "",
                "aeg": "",
                "asukoht": asukoht,
                "liik": str(e).strip() if e else "",
                "kuu": kuu,
                "tuup": "emv" if roheline else "eesti",
            }
        })
    return tulemus

# loeb Eesti üritused mallist ja salvestab järjendisse eesti_sundmused
eesti_sundmused = loe_eesti_sundmused() 

# Ühendamine: rahvusvahelised (kronoloogiliselt) ja Eesti (kuupäevata) kuu kaupa
koik_sundmused = sundmused + eesti_sundmused
koik_sundmused.sort(key=lambda y: next(iter(y.values()))["kuu"])

# laeb mallina Exceli faili ja võtab aktiivse töölehe (esimene leht)
wb = load_workbook(MALL) 
ws = wb.active

# Stiilid võetakse malli enda ridadest
S_KUU = [ws.cell(7, c) for c in (1, 2)]                         # kuu päis (JAANUAR)
S_KUU = [copy(c._style) for c in S_KUU]
S_TIITEL = [copy(ws.cell(21, c)._style) for c in range(1, 6)]  # tiitlivõistlus (U23 EM)
S_UWW = [copy(ws.cell(8, c)._style) for c in range(1, 6)]      # UWW turniir (kollane)
S_EESTI = [copy(ws.cell(9, c)._style) for c in range(1, 6)]    # tavaline Eesti üritus (täita pole)
S_EMV = [copy(ws.cell(13, c)._style) for c in range(1, 6)]     # Eesti MV (roheline)
STIILID = {"tiitel": S_TIITEL, "uww": S_UWW, "eesti": S_EESTI, "emv": S_EMV} # sõnastik stiilide jaoks, et hiljem valida stiil vastavalt sündmuse tüübile

# Vana sisu (alates 7. reast) kustutatakse(esmalt tühistatakse lahtrite ühendused, siis kustutatakse read)
for vahemik in list(ws.merged_cells.ranges):
    if vahemik.min_row >= 7:
        ws.unmerge_cells(str(vahemik))
ws.delete_rows(7, ws.max_row)
for r in list(ws.row_dimensions):
    if r >= 7:
        del ws.row_dimensions[r]

ws.title = str(AASTA)
ws.column_dimensions["B"].width = 20   # pikad kuupäevad ("28. veebr - 5. märts")
ws["A2"] = f"MAADLUSKALENDER  {AASTA}" # pealkiri, mis on mallist võetud, aga aasta number muudetud

rida = 7
# Iga kuu jaoks kirjutatakse päiserida (ühendatud A:B) ja siis kõik selle kuu üritused.
for kuu_nr in range(1, 13):
    # kuu päis, ühendatud A:B nagu mallis
    ws.cell(rida, 1, KUUDE_PAISED[kuu_nr - 1])
    ws.cell(rida, 1)._style = copy(S_KUU[0])
    ws.cell(rida, 2)._style = copy(S_KUU[1])
    ws.merge_cells(start_row=rida, start_column=1, end_row=rida, end_column=2)
    rida += 1

    # Sündmuste lisamine: käib läbi kõik sündmused ja lisab need, mis kuuluvad käesolevasse kuusse
    for yksus in koik_sundmused:
        for nimi, info in yksus.items(): 
            if info["kuu"] != kuu_nr: # kui sündmuse kuu ei ühti käesoleva kuuga, siis jätab vahele
                continue
            # väärtused, mis pannakse Exceli lahtritesse A-E
            vaartused = [info["paevad"], info["aeg"], nimi, info["asukoht"], info["liik"]]

            # stiilid, mis pannakse Exceli lahtritesse A-E vastavalt sündmuse tüübile (tiitel/uww/eesti/emv)
            stiilid = STIILID[info["tuup"]] 

            # käib läbi veerud 1-5 (A-E) ja väärtused ning stiilid
            for veerg, (v, st) in enumerate(zip(vaartused, stiilid), start=1): 
                c = ws.cell(rida, veerg, v)
                c._style = copy(st)
                c.number_format = "General"   # aeg on tekst, mitte kuupäev
            ws.cell(rida, 2).alignment = Alignment(horizontal="right") # B veerg (kuupäevad) on paremale joondatud

            # kui liik on pikk (nt "GR/FS/WW/BW"), siis vähendatakse kirja suurust veerus E
            if len(info["liik"]) > 11: 
                f = copy(ws.cell(rida, 5).font)
                f.sz = 7.5 
                ws.cell(rida, 5).font = f 

            # Pikad nimed/asukohad: vajadusel väiksem kiri ja murtud read
            read_d = info["asukoht"].split("\n") # jagab asukoha mitmerealiseks, kui on mitu linna
            pikk_c = len(nimi) > 26
            pikk_d = len(read_d) > 1 or max(len(x) for x in read_d) > 18 
            for veerg, pikk in ((3, pikk_c), (4, pikk_d)):
                c = ws.cell(rida, veerg)
                if pikk:
                    f = copy(c.font)
                    f.sz = 9
                    c.font = f
                c.alignment = Alignment(wrap_text=True, vertical="center")
            ridu = max(math.ceil(len(nimi) / 31) if pikk_c else 1,
                       sum(math.ceil(len(x) / 22) for x in read_d) if pikk_d else 1)
            # kui mitu rida on vaja, siis suurendatakse rea kõrgust ja joondatakse veerud A, B ja E keskele
            if ridu > 1:
                for veerg in (1, 2, 5): 
                    c = ws.cell(rida, veerg)
                    c.alignment = Alignment(horizontal=c.alignment.horizontal,
                                            vertical="center")
                ws.row_dimensions[rida].height = 12.5 * ridu
            rida += 1
# salvestab Exceli faili uue nimega
wb.save(VALJUND) 
 # prindib konsooli teate salvestamise kohta 
print(f"Salvestatud: {VALJUND} ({len(sundmused)} rahvusvahelist + {len(eesti_sundmused)} Eesti = {len(koik_sundmused)} sündmust)")