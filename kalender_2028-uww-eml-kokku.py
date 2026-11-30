import json # json faili lugemiseks
import math # ümardamine, et arvutada mitu rida on vaja pikale nimedele/asukohale
from copy import copy # stiilide kopeerimiseks
from datetime import datetime # kuupäevade töötlemiseks

from openpyxl import load_workbook # Exceli lugemiseks ja kirjutamiseks
from openpyxl.styles import Alignment

JSON_FAIL = "calender-2028.json" # JSON_FAIL on 2028. aasta rahvusvaheliste võistluste json-fail, mis on saadud UWW kalendrist (https://uww.org/event-calendar) ja salvestatud kohalikku faili. 
MALL = "EML-kalender-2027.xlsx"      # MALL on eelmise aasta Eesti maadluse kalender, millelt võetakse stiilid ja kuupäevad.
VALJUND = "EML-kalender-2028.xlsx"  # VALJUND on uue aasta kalender, kuhu kirjutatakse nii rahvusvahelised kui ka Eesti võistlused.
AASTA = 2028 # Aasta number, mis kuvatakse Exceli päises

with open(JSON_FAIL, "r", encoding="utf-8") as fail:
    andmed = json.load(fail)     # json sisu salvestatakse siia

KUUD = ["jaan", "veebr", "märts", "apr", "mai", "juuni",  # kuude numbrid sõnadeks
        "juuli", "aug", "sept", "okt", "nov", "dets"]
KUUDE_PAISED = ["JAANUAR", "VEEBRUAR", "MÄRTS", "APRILL", "MAI", "JUUNI",  # kuude päised mallis
                "JUULI", "AUGUST", "SEPTEMBER", "OKTOOBER", "NOVEMBER", "DETSEMBER"]
PAEVAD = ["E", "T", "K", "N", "R", "L", "P"]   # nädalapäevad

# Sõnaraamatud eestikeelsete nimedega (RIIGID ja LINNAD sisend on 2028 ingliskeelne json, NB! järgmine aasta võib muutuda)
RIIGID = {
    "Croatia": "Horvaatia", "Egypt": "Egiptus", "Georgia": "Gruusia",
    "Greece": "Kreeka", "Romania": "Rumeenia", "Jordan": "Jordaania",
    "Mongolia": "Mongoolia", "Algeria": "Alžeeria", "Kazakhstan": "Kasahstan",
    "Kyrgyzstan": "Kõrgõzstan", "Uzbekistan": "Usbekistan",
    "United States": "USA", "Peru": "Peruu", "American Samoa": "Ameerika Samoa",
}
LINNAD = {"Athens": "Ateena", "Alexandria": "Aleksandria"}
LIIGI_JARJEKORD = ["GR", "FS", "WW", "BW"]   # maadlusliikide koodid; nagu mallis: GR/FS/WW
TIITLIVOISTLUSED = ("continental-championships", "world-championships", "olympic-games") # need on tiitlivõistlused, mis on mallis eraldi stiiliga


def parsi(tekst):
    return datetime.fromisoformat(tekst[:10]) # võtab aja tekstist 10 esimest märki (kellaaeg jääb välja) ja teeb datetime objektiks


def toimumisaeg(algus_tekst, lopp_tekst): # muudab kuupävad nö inimloetavaks tekstiks
    algus, lopp = parsi(algus_tekst), parsi(lopp_tekst)
    a_kuu = KUUD[algus.month - 1] # -1 sest kuud on 1-12, aga listi indeksid 0-11
    l_kuu = KUUD[lopp.month - 1]
    if algus == lopp:               
        return f"{algus.day}. {a_kuu}"  # kui algus ja lõpp on samal päeval, tagastatakse ainult üks kuupäev
    if algus.month == lopp.month:   
        return f"{algus.day}. - {lopp.day}. {l_kuu}"  # kui algus ja lõpp on samas kuus, näidatakse ainult kuu nime lõpus
    return f"{algus.day}. {a_kuu} - {lopp.day}. {l_kuu}" # kuuvahetuse korral näidatakse mõlemat kuud (nt "28. veebr - 5. märts")


def paevad(algus_tekst, lopp_tekst): # annab nädalapäevad
    algus, lopp = parsi(algus_tekst), parsi(lopp_tekst)
    if algus == lopp:                       # tagastab ühe nädalapäeva, kui algus ja lõpp on samal päeval
        return PAEVAD[algus.weekday()] 
    return f"{PAEVAD[algus.weekday()]}-{PAEVAD[lopp.weekday()]}" # tagastab päevade vahemiku

### Sündmuste valimine:
def on_euroopas(sundmus):
    # 1. tingimus: sündmus toimub Euroopas
    return any(
        l["country"]["continent"]["name"] == "Europe"
        for l in sundmus["location"]["city"]
    )

def sobiv_nimi(sundmus):
    # 2. tingimus: sündmusenimes on World või European
    nimi = sundmus["title"].lower()
    return "world" in nimi or "european" in nimi

def sobiv_tyyp(sundmus):
    # 3. tingimus: võistluste tüüp on olympic-games või world-championships
    tyyp = sundmus["event_type"].lower()
    return "olympic-games" in tyyp or "world-championships" in tyyp


def liik_malli_jargi(sport):
    koodid = {s.upper() for s in sport} #muudab koodid suurtähtedeks
    return "/".join(k for k in LIIGI_JARJEKORD if k in koodid) # kaldkriips vahele, et oleks nagu mallis (GR/FS/WW/BW) ja järjekord on LIIGI_JARJEKORD järgi


def koosta(sundmus):
    # funktsioon, mis paneb ürituse kokku sõnastikuks; võti on ürit. nimi, väärtused päevad, aeg, asukoht ja liik
    linnad = sundmus["location"]["city"]
    if linnad:
        # kui mitu kandidaatlinna: igaüks eraldi reale
        asukoht = "\n".join(
            f"{LINNAD.get(l['name'], l['name'])}, " # kui linn või riik on sõnastikus, siis eestikeelne nimi, muidu ingliskeelne
            f"{RIIGID.get(l['country']['name'], l['country']['name'])}" 
            for l in linnad
        )
    else:
        asukoht = "Asukoht määramata" # kui linn puudub, siis asukoht on määramata

    # Sündmuse sõnastik, mille võtmed on: päevad, aeg, asukoht, liik ja lisaväljad kuu ja tuup (tiitel/uww/eesti/emv)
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

valitud = [s for s in andmed["json"] if on_euroopas(s) or sobiv_nimi(s) or sobiv_tyyp(s)] # käib kõik JSON-i üritused läbi ja jätab alles need, mille puhul vähemalt üks kolmest tingimusest on tõene
valitud.sort(key=lambda s: s["date"]["start"]) # ISO-kuupäevad (2028-01-17...) sorteeruvad tähestikuliselt õigesti
sundmused = [koosta(s) for s in valitud] # paneb ürituste sõnastikud kokku järjendisse

ROHELINE = "FF92D050"   # Eesti meistrivõistluste värv mallis

# -------------- Eesti sündmused
def loe_eesti_sundmused(fail=MALL):
    """Eesti üritused mallist: välismaa (koma veerus D) jäetakse välja, kuupäev jääb tühjaks."""
    ws_mall = load_workbook(fail).active # laeb malli ja võtab aktiivse töölehe
    tulemus = []        # siia kogutakse Eesti üritused sõnastikuna
    kuu = None          # kuu number, mis määratakse kuu päise järgi
    for rida in ws_mall.iter_rows(min_row=1):
        a, b, c, d, e = (x.value for x in rida[:5]) # võtab iga rea esimesed 5 veergu (A-E) ja salvestab muutujatesse a-e
        
        # Kuu päis (nt "JAANUAR") määrab kuu järgnevatele ridadele
        if isinstance(a, str) and a.strip().upper() in KUUDE_PAISED: # kui A veerg on string ja see on kuupäise nimekirjas, siis määratakse kuu number
            kuu = KUUDE_PAISED.index(a.strip().upper()) + 1 # +1, sest listi indeksid on 0-11, aga kuud on 1-12
            continue  # jätkab järgmise rea töötlemisega, et kuu päis ei satuks sündmuste hulka

        # Vahele jäävad päisealad, tühjad read ja read ilma nimeta/asukohata
        if kuu is None or not c or not d: # jätab vahele tühjad read või read, kus pole sündmuse nime (C) või asukohta (D)
            continue 
            
        asukoht = str(d).strip() # asukoht veerust D, eemaldab tühikud algusest ja lõpust
        if "," in asukoht:       # koma asukohas = välismaa
            continue
            
        roheline = (rida[0].fill.fill_type == "solid" # kontrollib, kas A veeru täitevärv on roheline (Eesti MV)
                    and rida[0].fill.fgColor.rgb == ROHELINE)
                    
        tulemus.append({
            str(c).strip(): {
                "paevad": str(a).strip() if a else "", # nädalapäevad jäävad alles
                "aeg": "",                             # kuupäev jäetakse tühjaks
                "asukoht": asukoht,                   # asukoht veerust D, mis on juba kontrollitud, et see on Eesti linn
                "liik": str(e).strip() if e else "", # liik jääb tühjaks, kui veerg E on tühi
                "kuu": kuu,                          # kuu number, mis määrati kuu päise järgi
                "tuup": "emv" if roheline else "eesti",
            }
        })
    return tulemus


eesti_sundmused = loe_eesti_sundmused() # loeb Eesti üritused mallist ja salvestab järjendisse eesti_sundmused

# Ühendamine: rahvusvahelised (kronoloogiliselt) ja Eesti (kuupäevata) kuu kaupa.
# sort on stabiilne, seega jäävad rahvusvahelised kuu sees enne Eesti omi.
koik_sundmused = sundmused + eesti_sundmused # ühendab rahvusvahelised ja Eesti üritused ühte järjendisse
koik_sundmused.sort(key=lambda y: next(iter(y.values()))["kuu"]) # sorteerib kuu järgi, st rahvusvahelised jäävad kuu sees enne Eesti omi, sest sort on stabiilne


wb = load_workbook(MALL) # laeb malli Exceli faili
ws = wb.active  # võtab aktiivse töölehe (esimene leht)

# Stiilid võetakse malli enda ridadest
S_KUU = [ws.cell(7, c) for c in (1, 2)]                      # kuu päis (JAANUAR)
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
for kuu_nr in range(1, 13): # käib läbi kõik kuud 1-12
    # kuu päis, ühendatud A:B nagu mallis
    ws.cell(rida, 1, KUUDE_PAISED[kuu_nr - 1]) # kuupäis (nt "JAANUAR")
    ws.cell(rida, 1)._style = copy(S_KUU[0]) # stiil kuupäisele
    ws.cell(rida, 2)._style = copy(S_KUU[1]) # stiil kuupäisele
    ws.merge_cells(start_row=rida, start_column=1, end_row=rida, end_column=2) # ühendab A ja B veeru kuupäise jaoks
    rida += 1 # järgmisele reale, et hakata lisama sündmusi

    # Sündmuste lisamine: käib läbi kõik sündmused ja lisab need, mis kuuluvad käesolevasse kuusse
    for yksus in koik_sundmused: # iga sündmus on sõnastik, mille võtmed on sündmuse nimed ja väärtused on sõnastikud päevade, aja, asukoha ja liigi kohta
        for nimi, info in yksus.items(): 
            if info["kuu"] != kuu_nr: # kui sündmuse kuu ei ühti käesoleva kuuga, siis jätab vahele
                continue
            vaartused = [info["paevad"], info["aeg"], nimi, info["asukoht"], info["liik"]] # väärtused, mis pannakse Exceli lahtritesse A-E
            stiilid = STIILID[info["tuup"]] # stiilid, mis pannakse Exceli lahtritesse A-E vastavalt sündmuse tüübile (tiitel/uww/eesti/emv)
            for veerg, (v, st) in enumerate(zip(vaartused, stiilid), start=1): # käib läbi veerud 1-5 (A-E) ja väärtused ning stiilid
                c = ws.cell(rida, veerg, v) # paneb väärtuse lahtrisse
                c._style = copy(st) # paneb stiili lahtrisse
                c.number_format = "General"   # aeg on tekst, mitte kuupäev
            ws.cell(rida, 2).alignment = Alignment(horizontal="right") # B veerg (kuupäevad) on paremale joondatud

            if len(info["liik"]) > 11: # kui liik on pikk (nt "GR/FS/WW/BW"), siis vähendatakse kirja suurust veerus E
                f = copy(ws.cell(rida, 5).font) # kopeerib veeru E fondi
                f.sz = 7.5 # vähendab fondi suurust
                ws.cell(rida, 5).font = f # paneb uue fondi veergu E

            # Pikad nimed/asukohad: vajadusel väiksem kiri ja murtud read
            read_d = info["asukoht"].split("\n") # jagab asukoha mitmerealiseks, kui on mitu linna
            pikk_c = len(nimi) > 26 # kui sündmuse nimi on pikem kui 26 tähemärki, siis vähendatakse kirja suurust veerus C
            pikk_d = len(read_d) > 1 or max(len(x) for x in read_d) > 18 # kui asukoht on mitmerealine või pikem kui 18 tähemärki, siis vähendatakse kirja suurust veerus D
            for veerg, pikk in ((3, pikk_c), (4, pikk_d)): # veerud C ja D, kus võib olla pikk tekst
                c = ws.cell(rida, veerg)
                if pikk:
                    f = copy(c.font)
                    f.sz = 9
                    c.font = f
                c.alignment = Alignment(wrap_text=True, vertical="center")
            ridu = max(math.ceil(len(nimi) / 31) if pikk_c else 1,
                       sum(math.ceil(len(x) / 22) for x in read_d) if pikk_d else 1)
            if ridu > 1: # kui mitu rida on vaja, siis suurendatakse rea kõrgust ja joondatakse veerud A, B ja E keskele
                for veerg in (1, 2, 5): # veerud A, B ja E, mis on keskele joondatud
                    c = ws.cell(rida, veerg)
                    c.alignment = Alignment(horizontal=c.alignment.horizontal,
                                            vertical="center")
                ws.row_dimensions[rida].height = 12.5 * ridu
            rida += 1 # järgmisele reale, et hakata lisama järgmist sündmust

wb.save(VALJUND) # salvestab Exceli faili uue nimega
print(f"Salvestatud: {VALJUND} ({len(sundmused)} rahvusvahelist + {len(eesti_sundmused)} Eesti = {len(koik_sundmused)} sündmust)") # prindib konsooli teate salvestamise kohta 