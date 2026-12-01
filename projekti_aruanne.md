# Projekti aruanne: Maadluskalendri planeerimise abiprogramm

## Üldandmed
**Projekti nimi:** Maadluskalendri planeerimise abiprogramm
**Autorid:** Liina Press, Age Sild, Kristjan Okas

**Lühikirjeldus: Mida programm teeb ja millist probleemi see lahendab?**
Valisime projekti teemaks Eesti maadluskalendri koostamise. Varasema aasta Eesti võistluste ja rahvusvaheliste võistluste kokku kogumine ja kuupäevade võrdlemine on maadluskalendri koostajale tülikas ning ajakulukas töö. Loodud programmiga loodame kalendri kokku panemise tööd lihtsustada ning pakkuda ajasäästu. 

Programm koostab Eesti Maadlusliidu (EML) uue aasta kalendri Exceli failina, läbides järgmised sammud:
1. Loeb UWW (rahvusvahelise maadlusliidu) uue aasta sündmused otse API kaudu (kui API ei vasta, kasutab varuvariandina JSON-faili);
2. Valib välja need sündmused, mis EML-i huvitavad (Euroopa võistlused, suurvõistlused);
3. Loeb EML-i eelmise aasta Exceli failist kohalikud sündmused;
4. Kasutab sama Exceli faili uue kalendri mallina ja säilitab stiilid;
5. Kirjutab rahvusvahelised ja Eesti sündmused (pakkudes välja nihutatud kuupäevad) kokku uude Exceli faili.

---

## Tööprotsess

Alguses tuletasime meelde tulemuse kriteeriumid. Rahvusvahelise organisatsiooni võistluskalendrist pakuvad EML-le huvi ainult need võistlused, mis toimuvad Euroopas või mis on seotud rahvusvaheliste suurvõistlustega. Teine kriteerium oli võtta Eesti võistlused varasemast EML-i `.xlsx` failist ja luua uus fail täpselt samasuguse põhimõtte ja kujunduse (stiilide) järgi.

EML-i kalendri laadisime alla veebilehelt [maadlusliit.ee/maadluskalender](https://maadlusliit.ee/maadluskalender/). Algselt tegime UWW andmete allalaadimise lokaalsesse `.json` faili manuaalselt, kuid projekti edenedes asendasime manuaalsed failide sissesöötmised veebist kontrollimisega (API integratsioon). 

Esimese sammuna otsustasime luua programmi tuuma, mis suudab kätte saada vajalikud andmed. Tuli tutvuda andmestruktuuriga ning aru saada, kuidas sealt vajalikku infot eraldada. Oli vaja luua funktsioonid, mis aitaksid korjata sisendist välja huvipakkuvad sündmused ning muudaksid ajaga seotud info oodatud väljundile vastavaks (toimumisajad, nädalapäevad).

Teise sammuna tegime programmi osa, mille eesmärk oli kätte saada andmed Exceli failist. Edasi tegelesime programmide kokku tõstmise ja uude faili kirjutamisega. Tulemuse ühelaadsuse tagamiseks tuli programmi väljundit kompileerimise järel muuta, et kuupäevad ja toimumisajad vastaksid korrektselt ISO standardile ja spetsiifilisele mallile.

Lõpuks programmeeriti kogu lahenduse ümber graafiline kasutajaliides (GUI), viidi osad tervikuks ning testiti töökindlust. Koodi ja funktsioonide täpsustamine käis iteratiivselt terve protsessi vältel. Kõik algselt kirjutatud lahendused lõplikku koodi ei jõudnud.

---

## Milliseid AI vahendeid (nimetage) ja kuidas kasutasite?
AI vahenditest kasutasime tasuta Claude (Sonnet 5.5), tasulist Claude (Sonnet) desktop-versiooni ja keeletoimetamiseks tasulist Google Gemini (Neon). AI-lt sai esmalt küsitud soovitusi, kuidas sellise ülesande lahendamisega alustada ja milliseid vahendeid kasutada (näiteks EML-i ebatraditsioonilise Exceli faili töötlemiseks soovitas AI `pandas`-e asemel pigem `openpyxl` teeki). 

Valitud ülesanne oli meie esmaste teadmiste taseme jaoks kohati üsna korralik väljakutse. Rasketes kohtades (eriti Exceli ridade/veergude ühendamiste ja stiilide kopeerimisega seotud koodi kirjutamisel) aitas AI olulisel määral kaasa. Claude abi sai kasutatud ka API päringute veatöötluse ehitamisel ja erinevate skriptide funktsioonide üheks terviklikuks programmiks integreerimisel.

---

## Millised raskused tekkisid ja kuidas need lahendasite?

1. **Ebatraditsiooniline andmestruktuur Excelis:** Olemasolev EML-i kalender Exceli failis ei ole tavapärane andmebaasitabel; andmed on seal visuaalselt hallatud (ühendatud lahtrid, värvikoodid Eesti MV tähistamiseks jne). Sellest failist sisu välja korjamine ning hiljem uuendatud sisu ja kopeeritud stiilidega tagasi lisamine oli korralik nikerdamine, mis nõudis spetsiifilist openpyxl lahendust.
2. **Standarditele vastavus:** Programmi väljundit tuli töö käigus korduvalt muuta, et kuupäevade ja toimumisaegade parse'imine vastaks rangelt standarditele, muidu polnud väljundi ühelaadsus (sorteerimine ja kuvamine) tagatud.
3. **Erijuhud (Edge cases):** Tuleb märkida, et praeguses revisjonis töötab programm usaldusväärselt standardjuhtumite korral. Väga spetsiifilised erisused (edge cases) andmete sisestuses (näiteks väga ebatüüpilised Exceli muudatused varasemas arhiivis) ei ole selles versioonis täielikult kaetud.
4. **Kasutajakogemus (UX):** User testing viidi läbi grupisiseselt. Sisetestimise tagasiside (Age Sild) osutas, et programmi töö on esmalt liiga "tehniline". Selle põhjal muutis Kristjan programmi käitumist kasutajale arusaadavamaks: vähendati tehnilist teksti kasutajaliideses (nt "Aasta - loeb UWWst"), lisati infokastid, mis annavad selget tagasisidet, mida programm tegi (mitu sündmust lisati), ja küsivad konkreetselt, mida edasi teha (Välju või Ei).

---

## Programmi osad

**Graafika või andmetöötlus: JAH**
Projekti käivitamisel avaneb `tkinter`iga loodud graafiline liides (GUI), mis küsib kasutajalt sisendit (aasta, arhiivifail) ja pakub nuppe andmete töötlemiseks.

**Töö failiga: JAH**
Programm teeb otsepäringuid UWW API-sse (võrguliiklus) või loeb/kirjutab kohalikku `.json` faili (fallback). Programm loeb andmeid ja visuaalseid stiile algsest `.xlsx` failist ning salvestab uue kalendri uude `.xlsx` faili.

**Andmestruktuurid (järjendid, ennikud, hulgad, sõnastikud): JAH**
* **Järjendid (list):** `KUUD`, `KUUDE_PAISED`, `PAEVAD`, `LIIGI_JARJEKORD`, `valitud`, `sündmused`, `eesti_sundmused`, `koik_sundmused`; Exceli stiilide kogumid (`S_KUU`, `S_TIITEL`, jne).
* **Ennikud (tuple):** `TIITLIVOISTLUSED`, päringuvariandid funktsioonis `_paringu_variandid`.
* **Hulgad (set):** `TUNDMATUD_LIIGID` (võimaldab unikaalseid tundmatuid koode kokku koguda).
* **Sõnastikud (dictionary):** `RIIGID`, `LINNAD`, `STIILID`, lisaks on kõik imporditavad sündmused hoitud hierarhiliste sõnastikena.

**Kahemõõtmeline andmestruktuur: JAH**
* `RIIGID` ja `LINNAD` on sõnastikud (string-võti viitab string-väärtusele).
* Iga sündmus failides ja listides on mitmetasandiline sõnastik (sündmuse nimi võtmeks, mille all on sõnastik toimumisaja, asukoha, tüübi ja kuupäevaga).
* Stiilisõnastik `STIILID` sisaldab pesastatud struktuuri, kus iga võtme väärtuseks on nimekiri (list) kopeeritud Exceli lahtristiilidest.

**Tsükkel: JAH**
Kasutatakse ohtralt `for`-tsükleid (Exceli ridade itereerimiseks, sündmuste filtreerimiseks ja loomiseks). Samuti on kasutusel `while`-tsükkel (funktsioonis `paku_kuupaev` nädalate nihutamiseks uude aastasse).

**Funktsioonid: JAH (üle 15 eraldiseisva funktsiooni)**
Nende hulgas: `too_uww_api`, `lae_uww_andmed`, `parsi`, `toimumisaeg`, `paevad`, `vota`, `linnad_list`, `sobiv_tyyp`, `koosta`, `loe_kuupaev`, `paku_kuupaev`, `loe_eesti_sundmused`, `koosta_kalender`, `kaivita` jt.

**Tingimuslause: JAH**
Kasutatakse laialdaselt `if/elif/else` lauseid andmete valideerimisel, erijuhtude kontrollil ja kasutajaliidese teavituste logimisel.

---

## Ajakulu ja tööjaotus (kokkuvõte)

Iga rühmaliikme ligikaudne ajakulu ja rollid:
* **Age Sild (9 tundi):** Põhiline esialgse koodi kirjutaja, andmetöötluse tuuma loomine ja andmestruktuuride haldus. Sisetestimise ja kasutajakogemuse tagasiside andmine.
* **Liina Press (9 tundi):** Infoallikate koondamine ja analüüs, GUI (graafilise kasutajaliidese) esialgse arhitektuuri kirjutamine.
* **Kristjan Okas (8 tundi):** "Product manager" roll. Asendas manuaalsed failide sissesöötmised veebipäringutega (UWW API integratsioon), integreeris meeskonnaliikmete erinevad osad töötavaks tervikuks, tegeles testimise ja veaparandusega, viis Age tagasiside põhjal sisse muudatused programmi UX-käitumisse (dialoogid, väljumisprotsess).

**Projekti lõplik ajakulu kokku: 26 töötundi.**