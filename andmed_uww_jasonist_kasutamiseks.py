import json
from datetime import datetime

with open("calender-2028.json", "r", encoding="utf-8") as fail:
    andmed = json.load(fail)

KUUD = ["jaan", "veebr", "märts", "apr", "mai", "juuni",
        "juuli", "aug", "sept", "okt", "nov", "dets"]
PAEVAD = ["E", "T", "K", "N", "R", "L", "P"]                                            


def parsi(tekst):
    return datetime.fromisoformat(tekst[:10]) # võtab 10 esimest märki (kellaaeg jääb välja)


def toimumisaeg(algus_tekst, lopp_tekst): # muudab kuupävad tekstilisemaks
    algus, lopp = parsi(algus_tekst), parsi(lopp_tekst)
    a_kuu = KUUD[algus.month - 1]
    l_kuu = KUUD[lopp.month - 1]
    if algus == lopp:
        return f"{algus.day}. {a_kuu}"
    if algus.month == lopp.month:
        return f"{algus.day}. - {lopp.day}. {l_kuu}"
    return f"{algus.day}. {a_kuu} - {lopp.day}. {l_kuu}"


def paevad(algus_tekst, lopp_tekst): # annab nädalapäevad
    algus, lopp = parsi(algus_tekst), parsi(lopp_tekst)
    if algus == lopp:
        return PAEVAD[algus.weekday()]
    return f"{PAEVAD[algus.weekday()]}-{PAEVAD[lopp.weekday()]}"

                                   
def on_euroopas(sundmus):
    # 1. tingimus: vähemalt ühe sündmuse continent on Europe
    return any(
        l["country"]["continent"]["name"] == "Europe"
        for l in sundmus["location"]["city"]
    )


def sobiv_nimi(sundmus):
    # 2. tingimus: nimes on World või European
    nimi = sundmus["title"].lower()
    return "world" in nimi or "european" in nimi


def sobiv_tyyp(sundmus):
    # 3. tingimus: võistluste tüüp on olympic-games või world-championships
    tyyp = sundmus["event_type"].lower()
    return "olympic-games" in tyyp or "world-championships" in tyyp

def koosta(sundmus):
    # paneb ürituse kokku sõnastikuks; võti on ürit. nimi, väärtused päevad, aeg, asukoht ja liik
    linnad = sundmus["location"]["city"]
    if linnad:
        asukoht = "; ".join(f"{l['name']}, {l['country']['name']}" for l in linnad)
    else:
        asukoht = "Asukoht määramata"

    return {
        sundmus["title"]: {
            "paevad": paevad(sundmus["date"]["start"], sundmus["date"]["end"]),                                                                               
            "aeg": toimumisaeg(sundmus["date"]["start"], sundmus["date"]["end"]),
            "asukoht": asukoht,
            "liik": ", ".join(sundmus["sport"]),
        }
    }


valitud = [s for s in andmed["json"] if on_euroopas(s) or sobiv_nimi(s) or sobiv_tyyp(s)] # üritused käiakse läbi, alles jäävad need, mis on Euroopas või mille nimes on "world" või "european" või mille tüüp on sobiv.
valitud.sort(key=lambda s: s["date"]["start"])  # ISO-kuupäevad sorteeruvad tähestikuliselt õigesti

sundmused = [koosta(s) for s in valitud] # paneb ürituste sõnastikud kokku järjendisse

# -- see osa on ainult kontrollimiseks välja prinditud, hiljem võib eemaldada
for yksus in sundmused:
    for nimi, info in yksus.items():
        print(f"{info['paevad']} {info['aeg']} | {nimi} | {info['asukoht']} | {info['liik']}")
# -- kontrolli osa lõpp
