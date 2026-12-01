import json
import math # ümardamine, et arvutada mitu rida on vaja pikale nimedele/asukohale
import os
import re
import sys
from copy import copy # stiilide kopeerimiseks
from datetime import datetime, timedelta

import requests
from openpyxl import load_workbook
from openpyxl.styles import Alignment

JSON_FAIL = "calender-2028.json" # saadud UWW kalendrist (https://uww.org/event-calendar)
MALL = "EML-kalender-2027.xlsx"      # eelmise aasta Eesti maadluse kalender
VALJUND = "EML-kalender-2028.xlsx"  # loodav uue aasta kalender
AASTA = 2028 # aasta, mis kuvatakse Exceli päises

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

# Eesti meistrivõistluste värv mallis
ROHELINE = "FF92D050"   
ASUKOHT_MAARAMATA = "Asukoht määramata"   # UWW sündmus ilma linnata (vt koosta)
STIILILEHT = "_stiilid"   # peidetud leht väljundis, kust järgmine aasta stiilid loeb

# ---------- UWW andmete laadimine (import.txt)
UWW_URL = "https://uwworg-api.uww.org/rpc/v1/event/calendar"
# Kui DevToolsis (Network -> "calendar" -> Payload) on näha täpne päring, pane see siia;
# {aasta} asendatakse aastaga. None = proovitakse allolevaid tõenäolisi variante.
UWW_PAYLOAD = None


def _paringu_variandid(aasta):
    """Päringuvariandid järjekorras. Vastus kujul {"json": [...]} viitab oRPC protokollile,
    mis ootab ka sisendit kujul {"json": {...}}."""
    if UWW_PAYLOAD is not None:
        sisu = json.loads(json.dumps(UWW_PAYLOAD).replace("{aasta}", str(aasta)))
        return [("POST", "DevTools payload", sisu)]
    return [
        ("POST", 'oRPC {"json": {"year": ...}}', {"json": {"year": aasta}}),
        ("POST", 'algne {"year": ...}', {"year": aasta}),
        ("GET",  'oRPC GET ?data=', {"json": {"year": aasta}}),
    ]


def _on_sundmuste_vastus(vastus):
    """Kas vastus on sama kujuga nagu salvestatud JSON-fail: {"json": [sündmus, ...]}"""
    return (isinstance(vastus, dict) and isinstance(vastus.get("json"), list)
            and all(isinstance(s, dict) and "title" in s for s in vastus["json"]))


def too_uww_api(aasta, jutukas=False):
    """Proovib UWW API päringuvariante. Tagastab (andmed, variandi nimi) või (None, vigade kirjeldus)."""
    headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
        "User-Agent": "Mozilla/5.0",
        "Origin": "https://uww.org",
        "Referer": "https://uww.org/event-calendar",
    }
    vead = []
    for meetod, nimi, payload in _paringu_variandid(aasta):
        try:
            if meetod == "POST":
                response = requests.post(UWW_URL, json=payload, headers=headers, timeout=30)
            else:
                response = requests.get(UWW_URL, params={"data": json.dumps(payload)},
                                        headers=headers, timeout=30)
            if jutukas:
                print(f"[{nimi}] HTTP {response.status_code}: {response.text[:400]}")
            vastus = response.json()
            if response.status_code == 200 and _on_sundmuste_vastus(vastus):
                return vastus, nimi
            # oRPC veateade (nt vale sisendi skeem) on kujul {"json": {"message": ...}}
            teade = vastus.get("json", {}).get("message") if isinstance(vastus, dict) and isinstance(vastus.get("json"), dict) else None
            vead.append(f"{nimi}: HTTP {response.status_code}" + (f" ({teade})" if teade else ""))
        except (requests.RequestException, ValueError) as viga:
            vead.append(f"{nimi}: {type(viga).__name__}")
    return None, "; ".join(vead)


def lae_uww_andmed(aasta, json_fail=JSON_FAIL, kaustad=()):
    """Proovib UWW API-t; kui see ei õnnestu, loeb kohaliku JSON-faili.
    JSON-faili otsitakse kaustadest järjekorras: antud kaustad (nt arhiivi kaust), skripti kaust, töökaust.
    Õnnestunud API vastus salvestatakse esimesse kausta varuks järgmiseks korraks.
    Tagastab (andmed, allikas)."""
    kaustad = [k for k in kaustad if k] + [os.path.dirname(os.path.abspath(__file__)), os.getcwd()]

    andmed, info = too_uww_api(aasta)
    if andmed is not None:
        try:   # varufail järgmiseks korraks
            with open(os.path.join(kaustad[0], json_fail), "w", encoding="utf-8") as fail:
                json.dump(andmed, fail, ensure_ascii=False)
        except OSError:
            pass
        return andmed, f"UWW API ({info})"
    print(f"UWW API ei andnud sündmusi ({info}), kasutan JSON-faili.")

    for kaust in kaustad:
        tee = os.path.join(kaust, json_fail)
        if os.path.exists(tee):
            with open(tee, "r", encoding="utf-8") as fail:
                # json sisu salvestatakse siia
                andmed = json.load(fail)
            return andmed, tee
    raise FileNotFoundError(
        f"UWW API ei vastanud ({info}) ja faili {json_fail} ei leitud kaustadest: " + ", ".join(kaustad))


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

def vota(d, *votmed):
    """Turvaline pesastatud lugemine: vota(s, "location", "city") -> None, kui mõni tase puudub."""
    for v in votmed:
        if not isinstance(d, dict):
            return None
        d = d.get(v)
    return d

def linnad_list(sundmus):
    """Sündmuse linnad järjendina (None või puuduv väli -> tühi järjend)"""
    linnad = vota(sundmus, "location", "city")
    return [l for l in linnad if isinstance(l, dict)] if isinstance(linnad, list) else []

def tyyp_norm(sundmus):
    """Sündmuse tüüp ühtsel kujul (väiketähed, tühikuteta) – kasutavad nii valik kui stiil"""
    return str(sundmus.get("event_type") or "").strip().lower()

# UWW sündmuste valimine:
def on_euroopas(sundmus):
    """Tagasta sündmus, mis on Euroopas"""
    return any(
        vota(l, "country", "continent", "name") == "Europe"
        for l in linnad_list(sundmus)
    )

def sobiv_nimi(sundmus):
    """Tagasta sündmus, mille nimes on World või European"""
    nimi = str(sundmus.get("title") or "").lower()
    return "world" in nimi or "european" in nimi

def sobiv_tyyp(sundmus):
    """Tagasta sündmus, mille tüüp on olympic-games või world-championships"""
    return tyyp_norm(sundmus) in ("olympic-games", "world-championships")

TUNDMATUD_LIIGID = set()   # kogutakse kokkuvõtte jaoks

def liik_malli_jargi(sport):
    """Tagasta liigi koodid kaldkriipsude vahel õiges järjekorras; tundmatud koodid lõppu"""
    koodid = {str(s).strip().upper() for s in (sport or []) if s is not None and str(s).strip()}
    tundmatud = sorted(koodid - set(LIIGI_JARJEKORD))
    TUNDMATUD_LIIGID.update(tundmatud)
    return "/".join([k for k in LIIGI_JARJEKORD if k in koodid] + tundmatud)

def koosta(sundmus):
    """Tagasta sõnastik, mille võtmed on sündmuse nimed ja väärtused on sõnastikud päevade, aja, asukoha ja liigi kohta"""
    linnad = linnad_list(sundmus)
    if linnad:
        # kui mitu kandidaatlinna: igaüks eraldi reale
        asukoht = "\n".join(
            f"{LINNAD.get(l.get('name'), l.get('name') or '?')}, "
            f"{RIIGID.get(vota(l, 'country', 'name'), vota(l, 'country', 'name') or '?')}" 
            for l in linnad
        )
    else:
        asukoht = ASUKOHT_MAARAMATA
    return {
        sundmus["title"]: {
            "paevad": paevad(sundmus["date"]["start"], sundmus["date"]["end"]),
            "aeg": toimumisaeg(sundmus["date"]["start"], sundmus["date"]["end"]),
            "asukoht": asukoht,
            "liik": liik_malli_jargi(sundmus["sport"]),
            # lisaväljad Exceli jaoks, et valida õige värv ja kuu:
            "kuu": parsi(sundmus["date"]["start"]).month,
            "tuup": "tiitel" if tyyp_norm(sundmus) in TIITLIVOISTLUSED else "uww",
            "algus": sundmus["date"]["start"][:10],   # kuu sees sorteerimiseks
        }
    }

# ---------- Eesti sündmuste kuupäevad
def arhiivi_aasta(ws, vaikimisi):
    """Arhiivi aasta lehe nimest (nt "2027") või pealkirjast A2 ("MAADLUSKALENDER  2027")"""
    for tekst in (ws.title, str(ws["A2"].value or "")):
        leitud = re.search(r"(19|20)\d{2}", tekst)
        if leitud:
            return int(leitud.group())
    return vaikimisi

def _kuu_nr(sona):
    """'veebr', 'veebruar', 'märts' ... -> kuu number või None"""
    sona = (sona or "").strip().lower().rstrip(".")
    for i, k in enumerate(KUUD):
        if sona.startswith(k) or (len(sona) >= 3 and k.startswith(sona)):
            return i + 1
    return None

def loe_kuupaev(b, aasta):
    """Veeru B kuupäev (nt "12. jaan", "12.-13. jaan", "28. veebr - 1. märts" või Exceli kuupäev)
    -> (algus, lopp) datetime'idena või None"""
    if isinstance(b, datetime):
        return b, b
    leitud = re.fullmatch(r"\s*(\d{1,2})\.\s*([^\d\s-]+)?\s*(?:-\s*(\d{1,2})\.\s*([^\d\s-]+))?\s*", str(b or ""))
    if not leitud:
        return None
    p1, k1, p2, k2 = leitud.groups()
    kuu1, kuu2 = _kuu_nr(k1 or k2), _kuu_nr(k2 or k1)
    if not kuu1 or not kuu2:
        return None
    try:
        algus = datetime(aasta, kuu1, int(p1))
        lopp = datetime(aasta, kuu2, int(p2 or p1))
    except ValueError:
        return None
    return (algus, lopp) if lopp >= algus else None

def paku_kuupaev(algus, lopp, aasta):
    """Sama nädalapäev samal nädalal uues aastas (nihe täisnädalates)"""
    try:
        sama_paev = algus.replace(year=aasta)
    except ValueError:            # 29. veebruar
        sama_paev = algus.replace(year=aasta, day=28)
    nihe = timedelta(weeks=round((sama_paev - algus).days / 7))
    uus = algus + nihe
    while uus.year < aasta:       # nt 1. jaan -> 31. dets eelmisel aastal: nädal edasi
        uus += timedelta(weeks=1)
    while uus.year > aasta:
        uus -= timedelta(weeks=1)
    return uus, uus + (lopp - algus)


# ---------- Eesti sündmused
def loe_eesti_sundmused(fail=MALL, aasta=None):
    """Eesti üritused mallist: välismaa (koma veerus D) ja asukohata UWW sündmused jäetakse välja.
    Kui veerus B on kuupäev, pakutakse uueks aastaks sama nädalapäev; muidu jäävad A ja B tühjaks."""
    ws_mall = load_workbook(fail).active
    vana_aasta = arhiivi_aasta(ws_mall, (aasta or AASTA) - 1)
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
        # koma asukohas = välismaa; "Asukoht määramata" = eelmise aasta UWW sündmus
        if "," in asukoht or asukoht == ASUKOHT_MAARAMATA:       
            continue
        # kontrollib, kas A veeru täitevärv on roheline (Eesti MV)    
        roheline = (rida[0].fill.fill_type == "solid" 
                    and rida[0].fill.fgColor.rgb == ROHELINE)

        # uus kuupäev ja nädalapäev, kui vana kuupäev on teada; muidu tühi (vana nädalapäev oleks vale)
        paevad_uus, aeg_uus, kuu_uus, pakutud, algus_iso = "", "", kuu, False, None
        vana = loe_kuupaev(b, vana_aasta)
        if vana and aasta:
            algus, lopp = paku_kuupaev(*vana, aasta)
            paevad_uus = paevad(algus.isoformat(), lopp.isoformat())
            aeg_uus = toimumisaeg(algus.isoformat(), lopp.isoformat())
            kuu_uus, pakutud, algus_iso = algus.month, True, algus.date().isoformat()

        # lisab sündmuse sõnastikku, kus võtmed on sündmuse nimed ja väärtused on sõnastikud päevade, aja, asukoha ja liigi kohta            
        tulemus.append({
            str(c).strip(): {
                "paevad": paevad_uus,
                "aeg": aeg_uus,
                "asukoht": asukoht,
                "liik": str(e).strip() if e else "",
                "kuu": kuu_uus,
                "tuup": "emv" if roheline else "eesti",
                "pakutud": pakutud,
                "algus": algus_iso,   # None = kuupäevata, läheb kuu lõppu
            }
        })
    return tulemus


# ---------- Kalendri koostamine (endine moodulitaseme kood, nüüd funktsioonis, et kasutajaliides saaks seda kutsuda)
def koosta_kalender(aasta=AASTA, arhiiv=MALL, valja=VALJUND):
    """Koostab kalendri ja salvestab selle Excelisse. Tagastab kokkuvõtte kasutajaliidese jaoks."""
    MALL = arhiiv      # kohalikud nimed, et allolev kood jääks samaks
    VALJUND = valja
    AASTA = aasta

    TUNDMATUD_LIIGID.clear()
    andmed, uww_allikas = lae_uww_andmed(AASTA, f"calender-{AASTA}.json",
                                         kaustad=[os.path.dirname(os.path.abspath(MALL))])

    # valitud - käib kõik JSON-i üritused läbi ja jätab alles need, mille puhul vähemalt üks kolmest tingimusest on tõene
    # ISO-kuupäevad (2028-01-17...) sorteeruvad tähestikuliselt õigesti
    # sundmused - paneb ürituste sõnastikud kokku järjendisse
    # Vigane sündmus (puuduv kuupäev vms) jäetakse vahele, ülejäänud töödeldakse edasi.
    valitud, vahele_jaetud = [], []
    for s in (andmed.get("json") or []):
        try:
            if on_euroopas(s) or sobiv_nimi(s) or sobiv_tyyp(s):
                parsi(s["date"]["start"]), parsi(s["date"]["end"])   # kontroll, et kuupäevad on loetavad
                valitud.append(s)
        except (KeyError, TypeError, ValueError, AttributeError) as viga:
            vahele_jaetud.append(f"{vota(s, 'title') or '?'} ({type(viga).__name__}: {viga})")
    valitud.sort(key=lambda s: s["date"]["start"]) 
    sundmused = []
    for s in valitud:
        try:
            sundmused.append(koosta(s))
        except (KeyError, TypeError, ValueError, AttributeError) as viga:
            vahele_jaetud.append(f"{vota(s, 'title') or '?'} ({type(viga).__name__}: {viga})")
    for v in vahele_jaetud:
        print("Vahele jäetud:", v)

    # loeb Eesti üritused mallist ja salvestab järjendisse eesti_sundmused
    eesti_sundmused = loe_eesti_sundmused(MALL, AASTA) 

    # Ühendamine: kuu kaupa, kuu sees kuupäeva järgi; kuupäevata Eesti üritused kuu lõppu (mallis olnud järjekorras)
    koik_sundmused = sundmused + eesti_sundmused
    def jarjestus(y):
        info = next(iter(y.values()))
        return (info["kuu"], info["algus"] is None, info["algus"] or "")
    koik_sundmused.sort(key=jarjestus)

    # laeb mallina Exceli faili ja võtab aktiivse töölehe (esimene leht)
    wb = load_workbook(MALL) 
    ws = wb.active

    # Stiilid: kui mall on selle skripti väljund, loetakse need peidetud lehelt (read seal on alati samad);
    # muidu, nagu enne, malli enda ridadest
    if STIILILEHT in wb.sheetnames:
        st_ws = wb[STIILILEHT]
        S_KUU = [copy(st_ws.cell(1, c)._style) for c in (1, 2)]
        S_TIITEL, S_UWW, S_EESTI, S_EMV = (
            [copy(st_ws.cell(r, c)._style) for c in range(1, 6)] for r in (2, 3, 4, 5))
    else:
        if any(str(ws.cell(r, 1).value or "").strip().upper() in KUUDE_PAISED for r in (8, 9, 13, 21)):
            print("HOIATUS: stiiliread (8, 9, 13, 21) sisaldavad kuu päist – mall ei ole 2027 kujul, värvid võivad olla valed.")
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

                # pakutud (kinnitamata) kuupäev: nädalapäev ja kuupäev kaldkirjas
                if info.get("pakutud"):
                    for veerg in (1, 2):
                        f = copy(ws.cell(rida, veerg).font)
                        f.i = True
                        ws.cell(rida, veerg).font = f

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
    # peidetud stiilileht: rida 1 kuu päis, 2 tiitel, 3 UWW, 4 Eesti, 5 Eesti MV – järgmine aasta loeb stiilid siit
    if STIILILEHT in wb.sheetnames:
        del wb[STIILILEHT]
    st_ws = wb.create_sheet(STIILILEHT)
    for c, st in enumerate(S_KUU, start=1):
        st_ws.cell(1, c)._style = copy(st)
    st_ws.cell(1, 1, "JAANUAR")
    for r, (nimi, rida_stiilid) in enumerate(
            (("tiitel", S_TIITEL), ("uww", S_UWW), ("eesti", S_EESTI), ("emv", S_EMV)), start=2):
        for c, st in enumerate(rida_stiilid, start=1):
            st_ws.cell(r, c)._style = copy(st)
        st_ws.cell(r, 3, nimi)
    st_ws.sheet_state = "hidden"
    wb.active = wb.index(ws)

    # salvestab Exceli faili uue nimega
    wb.save(VALJUND) 
    # prindib konsooli teate salvestamise kohta 
    print(f"Salvestatud: {VALJUND} ({len(sundmused)} rahvusvahelist + {len(eesti_sundmused)} Eesti = {len(koik_sundmused)} sündmust)")
    if TUNDMATUD_LIIGID:
        print("Tundmatud liigikoodid (lisatud lõppu):", ", ".join(sorted(TUNDMATUD_LIIGID)))

    pakutud = sum(1 for y in eesti_sundmused for i in y.values() if i["pakutud"])
    # kokkuvõte kasutajaliidese jaoks (võtmed, mida kasutajaliides ootab)
    return {
        "fail": VALJUND,
        "uww": len(sundmused),
        "uww_allikas": uww_allikas,
        "eesti": len(eesti_sundmused),
        "pakutud": pakutud,
        "kuupaevata": len(eesti_sundmused) - pakutud,
        "korduvad": [],                     # korduvate eemaldamist pole veel olemas
        "vahele_jaetud": vahele_jaetud,
        "tundmatud_liigid": sorted(TUNDMATUD_LIIGID),
    }


# ---------- Kasutajaliides (kasutajaliides.py)
def kaivita():
    import tkinter as tk   # imporditakse siin, et arvutusosa töötaks ka ilma tkinterita
    from tkinter import filedialog, messagebox

    def vali_fail():
        # faili valimise aken arhiivi Exceli jaoks
        tee = filedialog.askopenfilename(title="Vali arhiivi Exceli fail", filetypes=[("Excel", "*.xlsx")])
        if tee:
            faili_sisestus.delete(0, tk.END)
            faili_sisestus.insert(0, tee)

    def loe_sisend(vaja_arhiivi=True):
        # kontrollib sisestatud andmeid; tagastab (aasta, arhiivi fail, väljundfail) või None
        aasta = aasta_sisestus.get().strip()
        faili_nimi = faili_sisestus.get().strip()

        if not aasta.isdigit() or len(aasta) != 4:
            messagebox.showerror("Viga", "Sisesta aasta neljakohalise arvuna.")
            return None

        if vaja_arhiivi and not faili_nimi:
            messagebox.showerror("Viga", "Sisesta Exceli faili nimi.")
            return None

        valja = valja_sisestus.get().strip()
        if not valja:   # vaikimisi nimi: EML-kalender-<aasta>.xlsx arhiivifaili kausta
            valja = os.path.join(os.path.dirname(faili_nimi), f"EML-kalender-{aasta}.xlsx")
        return int(aasta), faili_nimi, valja

    def kinnita():
        # koostab kalendri ja salvestab selle Excelisse
        sisend = loe_sisend()
        if not sisend:
            return
        aasta, arhiiv, valja = sisend
        try:
            tulemus = koosta_kalender(aasta, arhiiv, valja)
        except Exception as viga:
            messagebox.showerror("Viga", str(viga))
            return

        lisatud = tulemus["uww"]                 # X: lisatud UWW kirjed
        kokku = tulemus["uww"] + tulemus["eesti"]  # X + Y: koos arhiivist tulnud Eesti sündmustega
        sonum = (f"Lisati {lisatud} {'kirje' if lisatud == 1 else 'kirjet'}, "
                 f"nüüd on kalendris {kokku} {'sündmus' if kokku == 1 else 'sündmust'}.")
        # hoiatused ainult siis, kui neid on
        if tulemus["korduvad"]:
            sonum += "\n\nEemaldatud korduvad sündmused: " + ", ".join(tulemus["korduvad"])
        if tulemus.get("vahele_jaetud"):
            sonum += "\n\nVigased UWW sündmused (vahele jäetud): " + "; ".join(tulemus["vahele_jaetud"])
        if tulemus.get("tundmatud_liigid"):
            sonum += "\n\nTundmatud liigikoodid: " + ", ".join(tulemus["tundmatud_liigid"])
        if kusi_valjumist(sonum):
            aken.destroy()   # lõpetab mainloop'i ja programmi

    def kusi_valjumist(sonum):
        # kokkuvõte + "Välju programmist?" nuppudega Välju / Ei; tagastab True, kui valiti Välju
        valik = {"valju": False}
        dlg = tk.Toplevel(aken)
        dlg.title("Valmis")
        dlg.resizable(False, False)
        dlg.transient(aken)
        tk.Label(dlg, text=sonum, justify="left", wraplength=400).pack(padx=20, pady=(20, 10))
        tk.Label(dlg, text="Välju programmist?").pack(padx=20, pady=(0, 10))
        nupud = tk.Frame(dlg)
        nupud.pack(pady=(0, 15))

        def vali(valju):
            valik["valju"] = valju
            dlg.destroy()

        tk.Button(nupud, text="Välju", width=10, command=lambda: vali(True)).pack(side="left", padx=5)
        tk.Button(nupud, text="Ei", width=10, command=lambda: vali(False)).pack(side="left", padx=5)
        dlg.protocol("WM_DELETE_WINDOW", lambda: vali(False))   # akna sulgemine = Ei
        dlg.grab_set()           # põhiaken on dialoogi ajal lukus
        aken.wait_window(dlg)
        return valik["valju"]

    aken = tk.Tk()
    aken.title("Maadluskalender")
    aken.geometry("460x330")
    aken.resizable(False, False)

    tk.Label(aken, text="Aasta:").pack(anchor="w", padx=20, pady=(20, 5))
    aasta_sisestus = tk.Entry(aken)
    aasta_sisestus.insert(0, str(datetime.now().year + 1))
    aasta_sisestus.pack(fill="x", padx=20)

    tk.Label(aken, text="Lae üles Eesti maadluskalender - kohustuslik").pack(anchor="w", padx=20, pady=(12, 5))
    rida = tk.Frame(aken)
    rida.pack(fill="x", padx=20)
    faili_sisestus = tk.Entry(rida)
    faili_sisestus.pack(side="left", fill="x", expand=True)
    tk.Button(rida, text="Vali...", command=vali_fail).pack(side="left", padx=(5, 0))

    tk.Label(aken, text="Uue kalendri faili nimi (tühjaks jätmisel EML-kalender-<aasta>.xlsx):").pack(
        anchor="w", padx=20, pady=(12, 5))
    valja_sisestus = tk.Entry(aken)
    valja_sisestus.pack(fill="x", padx=20)

    tk.Button(aken, text="Koosta kalender", command=kinnita).pack(pady=(18, 5))

    aken.mainloop()


if __name__ == "__main__":
    # python maadluskalender.py --testi-api 2028  -> näitab, mida UWW API iga päringuvariandi peale vastab
    if len(sys.argv) >= 2 and sys.argv[1] == "--testi-api":
        test_aasta = int(sys.argv[2]) if len(sys.argv) > 2 else AASTA
        andmed, info = too_uww_api(test_aasta, jutukas=True)
        print("\nTULEMUS:", f"OK – {len(andmed['json'])} sündmust ({info})" if andmed else f"ei õnnestunud – {info}")
    else:
        kaivita()
