# Projekti aruanne: Maadluskalendri planeerimise abiprogramm

## Üldandmed
**Projekti nimi:** Maadluskalendri planeerimise abiprogramm
**Autorid:** Liina Press, Age Sild, Kristjan Okas
**Lõplik programmifail:** `maadluskalender_RC.py`

**Lühikirjeldus: Mida programm teeb ja millist probleemi see lahendab?**
Valisime projekti teemaks Eesti maadluskalendri koostamise. Varasema aasta Eesti võistluste ja rahvusvaheliste võistluste kokku kogumine ja kuupäevade võrdlemine on maadluskalendri koostajale tülikas ning ajakulukas töö. Loodud programmiga loodame kalendri kokku panemise tööd lihtsustada ning pakkuda ajasäästu.

Programm koostab Eesti Maadlusliidu (EML) uue aasta kalendri Exceli failina, läbides järgmised sammud:
1. Laeb UWW (rahvusvahelise maadlusliidu) valitud aasta sündmused otse API kaudu. Kui API ei vasta, kasutab varuvariandina JSON-faili; iga eduka API päringu järel salvestatakse värske JSON-fail arhiivi kausta järgmise korra varuks.
2. Valib välja need sündmused, mis EML-i huvitavad (täpsemalt jaotises „Kuidas sündmused valitakse“).
3. Loeb EML-i eelmise aasta Exceli failist Eesti sündmused.
4. Pakub Eesti sündmustele uue aasta kuupäeva (sama nädalapäev samal nädalal), kui eelmise aasta failis on kuupäev olemas. Pakutud kuupäevad on kaldkirjas, et neid oleks lihtne kinnitatud kuupäevadest eristada.
5. Kasutab sama Exceli faili uue kalendri mallina ja säilitab stiilid (värvid, fondid, ühendatud lahtrid). Stiilid salvestatakse ka uue faili peidetud lehele, et järgmisel aastal saaks uut kalendrit koostada juba programmi enda väljundist.
6. Kirjutab rahvusvahelised ja Eesti sündmused kuude kaupa ning kuu sees kuupäeva järgi uude Exceli faili.
7. Kuvab kokkuvõtte („Lisati X kirjet, nüüd on kalendris X+Y sündmust“) ja küsib, kas programmist väljuda.

---

## Tööprotsess

Alguses tuletasime meelde tulemuse kriteeriumid. Rahvusvahelise organisatsiooni võistluskalendrist pakuvad EML-le huvi ainult need võistlused, mis toimuvad Euroopas või mis on seotud rahvusvaheliste suurvõistlustega. Teine kriteerium oli võtta Eesti võistlused varasemast EML-i `.xlsx` failist ja luua uus fail täpselt samasuguse põhimõtte ja kujunduse (stiilide) järgi.

EML-i kalendri laadisime alla veebilehelt [maadlusliit.ee/maadluskalender](https://maadlusliit.ee/maadluskalender/). Algselt laadisime UWW andmed käsitsi kohalikku `.json` faili; projekti edenedes asendasime selle otsepäringuga UWW API-sse. JSON-fail jäi alles varuvariandiks.

Esimese sammuna otsustasime luua programmi tuuma, mis suudab kätte saada vajalikud andmed. Tuli tutvuda andmestruktuuriga ning aru saada, kuidas sealt vajalikku infot eraldada. Oli vaja luua funktsioonid, mis aitaksid korjata sisendist välja huvipakkuvad sündmused ning muudaksid ajaga seotud info oodatud väljundile vastavaks (toimumisajad, nädalapäevad).

Teise sammuna tegime programmi osa, mille eesmärk oli kätte saada andmed Exceli failist. Edasi ühendasime kolm eraldi skripti (API päring, kalendri koostamine ja kasutajaliides) üheks programmiks ning tegelesime uude faili kirjutamisega. Tulemuse ühelaadsuse tagamiseks tuli väljundit testimise järel korduvalt muuta: UWW andmetes ISO-vormingus (AAAA-KK-PP) kuupäevad teisendatakse malli eestikeelsesse kujusse (nt „12. - 13. veebr“) koos nädalapäevadega (nt „L-P“).

Lõpuks programmeeriti kogu lahenduse ümber graafiline kasutajaliides (GUI), viidi osad tervikuks ning testiti töökindlust. Koodi ja funktsioonide täpsustamine käis iteratiivselt terve protsessi vältel. Kõik algselt kirjutatud lahendused lõplikku koodi ei jõudnud.

---

## Milliseid AI vahendeid (nimetage) ja kuidas kasutasite?
AI vahenditest kasutasime tasuta Claude'i (Sonnet 5.5), tasulist Claude'i (Opus 5.5) ja keeletoimetamiseks tasulist Google Geminit (Neon). AI-lt sai esmalt küsitud soovitusi, kuidas sellise ülesande lahendamisega alustada ja milliseid vahendeid kasutada (näiteks EML-i ebatraditsioonilise Exceli faili töötlemiseks soovitas AI `pandas`-e asemel pigem `openpyxl` teeki).

Valitud ülesanne oli meie esmaste teadmiste taseme jaoks kohati üsna korralik väljakutse. Rasketes kohtades (eriti Exceli ridade/veergude ühendamiste ja stiilide kopeerimisega seotud koodi kirjutamisel) aitas AI olulisel määral kaasa.

Programmi viimases etapis oli Claude Opus 5.5 roll suur. Kristjan määras nõuded ja tegi otsused (mida parandada ja kuidas programm peab käituma); Claude Opus 5.5 kirjutas ja testis vastavad koodimuudatused ning Kristjan vaatas tulemused üle. Claude'i abil tehti:
* kolme eraldi skripti ühendamine üheks programmiks;
* UWW API päringu ümberehitus (päringuvariandid, veatöötlus, varufaili otsimine ja salvestamine) ning `--testi-api` testrežiim;
* koodi ülevaatus ja leitud vigade parandamine (vt jaotis „Erijuhud“);
* sündmuste sorteerimine kuupäeva järgi ja pakutud kuupäevade kaldkiri;
* kasutajaliidese muudatused (kokkuvõtte tekst, väljumise dialoog, kasutu nupu eemaldamine);
* selle aruande faktikontroll koodi vastu.

---

## Millised raskused tekkisid ja kuidas need lahendasite?

1. **Ebatraditsiooniline andmestruktuur Excelis:** Olemasolev EML-i kalender Exceli failis ei ole tavapärane andmebaasitabel; andmed on seal visuaalselt hallatud (ühendatud lahtrid, värvikoodid Eesti MV tähistamiseks jne). Sellest failist sisu välja korjamine ning hiljem uuendatud sisu ja kopeeritud stiilidega tagasi lisamine oli korralik nikerdamine, mis nõudis spetsiifilist `openpyxl` lahendust.
2. **Kuupäevade teisendamine:** UWW annab kuupäevad ISO-vormingus, kuid mall eeldab eestikeelset kuju ja nädalapäevi. Väljundit tuli korduvalt muuta, et kuupäevad oleksid ühelaadsed ja sündmused sorteeruksid õigesti.
3. **Dokumenteerimata API:** UWW API päringuvorming ei ole avalikult kirjeldatud. Salvestatud vastuse kuju (`{"json": [...]}`) järgi tuvastati, et tegu on oRPC protokolliga, mis ootab ka päringut kujul `{"json": {...}}`. Programm proovib mitut päringuvarianti ja kasutab esimest, mis annab sündmused.
4. **Programmi töö järgmisel aastal:** Esimene versioon töötas EML-i failiga, kuid mitte iseenda väljundiga järgmise aasta mallina (värvid kadusid, osa sündmusi kordus, nädalapäevad olid valed). Probleemid ja lahendused on kirjas jaotises „Erijuhud“.
5. **Kasutajakogemus (UX):** Kasutajatestimine viidi läbi grupisiseselt. Sisetestimise tagasiside (Age Sild) osutas, et programmi töö oli esialgu liiga „tehniline“. Selle põhjal muudeti programmi käitumist kasutajale arusaadavamaks:
   * arhiivifaili välja silt on nüüd „Lae üles Eesti maadluskalender - kohustuslik“;
   * eemaldati nupp „Salvesta muudatused arhiivi“, millel puudus funktsioon;
   * lõpuaken teatab lihtsas keeles, mida programm tegi („Lisati 13 kirjet, nüüd on kalendris 18 sündmust.“);
   * sama aken küsib „Välju programmist?“ nuppudega **Välju** ja **Ei**; „Ei“ jätab programmi avatuks uueks katseks.

   Väljundfaili välja silt („Uue kalendri faili nimi (tühjaks jätmisel EML-kalender-<aasta>.xlsx)“) on endiselt pigem tehniline.

---

## Erijuhud

Koodi ülevaatusel ja testimisel leiti järgmised erijuhud. Enamik neist on selles versioonis lahendatud.

### Lahendatud

| Erijuht | Mis juhtus enne | Lahendus |
|---|---|---|
| Stiilid teisel aastal | Stiilid loeti kindlatelt ridadelt (7, 8, 9, 13, 21). Programmi enda väljundis on neil ridadel kuude päised, mistõttu järgmisel aastal kaotasid tiitlivõistlused oranži ja Eesti MV rohelise värvi. | Stiilid salvestatakse uue faili peidetud lehele `_stiilid` ja loetakse järgmisel aastal sealt. EML-i enda failiga kasutatakse endiselt kindlaid ridu; kui need ei vasta oodatule, kuvatakse hoiatus. |
| Asukohata UWW sündmus | Ilma linnata UWW sündmus kirjutati kujul „Asukoht määramata“ (koma puudub). Järgmisel aastal loeti see Eesti sündmuseks ja see ilmus kalendrisse kaks korda. | „Asukoht määramata“ read jäetakse Eesti sündmuste lugemisel välja. |
| Vananenud nädalapäevad | Eesti sündmuse nädalapäev (veerg A) kopeeriti eelmisest aastast, kuigi kuupäev tühjendati, seega oli nädalapäev uuel aastal vale. | Kui veerus B on kuupäev, arvutatakse uus kuupäev ja nädalapäev; muidu jäetakse mõlemad tühjaks. |
| Puudulikud UWW andmed | Kui linnade loend oli `None` või riigil puudus kontinent, katkes kogu programmi töö (`TypeError`, `KeyError`). | Andmeid loetakse turvaliselt (funktsioonid `vota`, `linnad_list`). Sündmus, mida ei saa töödelda (nt kuupäev puudub), jäetakse eraldi vahele ja selle nimi kuvatakse kokkuvõttes; ülejäänud töö jätkub. |
| Sündmuse tüübi kontroll | Valik ja stiil kontrollisid tüüpi erinevalt (üks väiketähtedega alamstringina, teine täpse vastena). | Mõlemad kasutavad sama ühtlustatud kuju (funktsioon `tyyp_norm`: tühikud eemaldatud, väiketähed). |
| Tundmatud liigikoodid | Koodid väljaspool GR/FS/WW/BW (nt grappling „GRP“) kadusid liigi veerust märkamatult. | Tundmatud koodid lisatakse teadaolevate järele (nt „GR/FS/GRP“) ja kuvatakse hoiatusena. Tühjad väärtused jäetakse vahele. |
| Kuupäeva nihutamine üle aastavahetuse | Sama nädalapäeva hoidmiseks nihutatakse kuupäeva täisnädalates. Ilma lisakontrollita oleks näiteks 1. jaanuar 2027 liikunud 31. detsembrisse 2027. | Kui nihutatud kuupäev satub valele aastale, korrigeeritakse seda nädala võrra. Testitud: R 1. jaan 2027 → R 7. jaan 2028. |
| 29. veebruar | Liigaasta kuupäeva ei saa tavalisse aastasse otse üle viia. | Kasutatakse 28. veebruari ja nihutatakse edasi nädalates. |
| Sündmus liigub teise kuusse | Nihutatud kuupäev võib langeda eelmisse kuusse (nt 28. veebr – 1. märts 2027 → 27.–28. veebr 2028). | Sündmus paigutatakse uue kuupäeva kuu alla. |
| Mitu kandidaatlinna | UWW sündmusel võib olla mitu võimalikku toimumiskohta. | Iga linn kirjutatakse lahtris eraldi reale ja rea kõrgust suurendatakse. |
| Varu-JSON-i asukoht | JSON-faili otsiti ainult kaustast, kust programm käivitati. | Faili otsitakse arhiivifaili kaustast, programmi kaustast ja töökaustast. Kui seda ei leita, kuvatakse selge veateade koos otsitud kaustadega. |
| Puuduv funktsioon | Kasutajaliides kutsus funktsioone, mida üheski lähtefailis polnud. | `koosta_kalender` loodi olemasolevast koodist; funktsioonita nupp eemaldati. |

### Teadaolevad piirangud

* **Väljundfaili laiend:** kui kasutaja sisestab väljundfaili nime käsitsi ilma laiendita `.xlsx`, salvestab programm korrektse Exceli faili, kuid see ei avane topeltklõpsuga Excelis. Arhiivifail peab lõppema laiendiga `.xlsx` (nupp „Vali...“ tagab selle).
* **Pakutud kuupäevad:** Eesti sündmusele pakutakse kuupäeva ainult siis, kui eelmise aasta failis on veerus B kuupäev. Kaldkiri on ainult visuaalne märge: kinnitamisel tuleb see Excelis käsitsi eemaldada ning järgmisel aastal nihutatakse nii kinnitatud kui ka pakutud kuupäevi.
* **Esimene käivitus EML-i failiga:** stiilid loetakse kindlatelt ridadelt (7, 8, 9, 13, 21). Kui EML muudab oma faili ülesehitust, võivad värvid olla valed; programm kuvab sel juhul hoiatuse.
* **Peidetud leht `_stiilid`:** kui kasutaja selle kustutab, kasutab järgmine käivitus jälle kindlaid ridu, mis programmi väljundis ei sobi.
* **Eesti ja välismaa sündmuste eristamine:** välismaal toimuv sündmus tuvastatakse koma järgi asukohas („Riia, Läti“). Eesti sündmus, mille asukohas on koma, jääks välja.
* **Eesti meistrivõistlused** tuvastatakse ainult rohelise täitevärvi (`FF92D050`) järgi.
* **UWW API:** päringuvorming ei ole dokumenteeritud. Kui UWW seda muudab, kasutab programm varu-JSON-faili. Programm ei kontrolli, et API vastuses oleks ainult valitud aasta sündmused.
* **Arhiivifaili lehed:** töödeldakse ainult arhiivifaili aktiivset lehte.

### Edasised arendused (kliendi soovid, selles versioonis teostamata)
* Arhiivilehtede väljajätmine töötlemisest.
* Kaks eraldi ISO-vormingus (AAAA-KK-PP) kuupäevaveergu Exceli väljundis: `start_date` ja `end_date`.

---

## Kuidas sündmused valitakse

**UWW sündmused.** Sündmus võetakse kalendrisse, kui vähemalt üks järgmistest tingimustest on tõene:
1. vähemalt üks sündmuse (kandidaat)linnadest asub Euroopas (funktsioon `on_euroopas`);
2. sündmuse pealkirjas on sõna „world“ või „european“, suur- ja väiketähti eristamata (funktsioon `sobiv_nimi`);
3. sündmuse tüüp on `olympic-games` või `world-championships` (funktsioon `sobiv_tyyp`).

Tingimuste tõttu tulevad kalendrisse ka mõned väljaspool Euroopat toimuvad sündmused, mille pealkirjas on „world“ (nt World Cup ja World Beach Wrestling Series etapid). Teiste maailmajagude meistrivõistlused (nt Panameerika) jäävad välja. 2028. aasta UWW andmetest (28 sündmust) valiti 13.

UWW sündmuse kujundus valitakse tüübi järgi: kontinentaalsed meistrivõistlused, maailmameistrivõistlused ja olümpiamängud saavad tiitlivõistluse stiili, ülejäänud UWW turniiri stiili. Linnade ja riikide nimed tõlgitakse eesti keelde sõnaraamatute `LINNAD` ja `RIIGID` abil; puuduvad nimed jäävad ingliskeelseks. Maadlusliigid kirjutatakse järjekorras GR/FS/WW/BW, tundmatud koodid nende järele.

**Eesti sündmused.** Eelmise aasta Exceli failist loetakse read kuude päiste (JAANUAR, VEEBRUAR, …) alt. Vahele jäetakse read:
* millel puudub nimi (veerg C) või asukoht (veerg D);
* mille asukohas on koma (välismaal toimuv sündmus, mis tuleb uuesti UWW andmetest);
* mille asukoht on „Asukoht määramata“ (eelmise aasta asukohata UWW sündmus).

Rohelise täitevärviga read tähistavad Eesti meistrivõistlusi ja saavad ka uues kalendris rohelise stiili; ülejäänud saavad tavalise Eesti sündmuse stiili.

**Järjestus.** Sündmused rühmitatakse kuude kaupa ja kuu sees sorteeritakse alguskuupäeva järgi, nii et UWW ja Eesti sündmused on segamini. Kuupäevata Eesti sündmused lähevad kuu lõppu samas järjekorras, nagu need olid eelmise aasta failis. Kui kaks sündmust algavad samal päeval, tuleb UWW sündmus enne.

---

## Programmi osad

**Graafika või andmetöötlus: JAH**
Projekti käivitamisel avaneb `tkinter`-iga loodud graafiline kasutajaliides (GUI). See küsib aastat, eelmise aasta kalendrifaili (nupp „Vali...“) ja soovi korral uue faili nime ning koostab kalendri nupuga „Koosta kalender“. Lõpus kuvab see kokkuvõtte ja küsib, kas programmist väljuda.

**Töö failiga: JAH**
Programm teeb päringuid UWW API-sse ja salvestab vastuse kohalikku `.json` faili, mida kasutatakse varuvariandina, kui API ei vasta. Programm loeb andmeid ja visuaalseid stiile eelmise aasta `.xlsx` failist ning salvestab uue kalendri uude `.xlsx` faili.

**Andmestruktuurid (järjendid, ennikud, hulgad, sõnastikud): JAH**
* **Järjendid (list):** `KUUD`, `KUUDE_PAISED`, `PAEVAD`, `LIIGI_JARJEKORD`, `valitud`, `sundmused`, `eesti_sundmused`, `koik_sundmused`; Exceli stiilide kogumid (`S_KUU`, `S_TIITEL` jne).
* **Ennikud (tuple):** `TIITLIVOISTLUSED`; päringuvariandid funktsioonis `_paringu_variandid` (iga variant on ennik: meetod, nimi, päringu sisu); sorteerimisvõti funktsioonis `jarjestus`.
* **Hulgad (set):** `TUNDMATUD_LIIGID` (kogub unikaalsed tundmatud liigikoodid); `koodid` funktsioonis `liik_malli_jargi`.
* **Sõnastikud (dictionary):** `RIIGID`, `LINNAD`, `STIILID`, funktsiooni `koosta_kalender` tagastatav kokkuvõte; kõik sündmused on hoitud pesastatud sõnastikena.

**Kahemõõtmeline andmestruktuur: JAH**
* Iga sündmus on mitmetasandiline sõnastik (sündmuse nimi võtmeks, mille all on sõnastik toimumisaja, asukoha, liigi, kuu ja tüübiga); `koik_sundmused` on selliste sõnastike järjend.
* Stiilisõnastik `STIILID` on pesastatud struktuur, kus iga võtme väärtuseks on järjend kopeeritud Exceli lahtristiilidest.
* Exceli tööleht ise on kahemõõtmeline tabel, mida programm loeb ja kirjutab ridade ja veergude kaupa (`ws.cell(rida, veerg)`).

**Tsükkel: JAH**
Kasutatakse ohtralt `for`-tsükleid (Exceli ridade läbimiseks, sündmuste filtreerimiseks, API päringuvariantide proovimiseks ja failide kirjutamiseks). Samuti on kasutusel `while`-tsükkel (funktsioonis `paku_kuupaev` kuupäeva nihutamiseks õigesse aastasse).

**Funktsioonid: JAH (22 eraldiseisvat funktsiooni ja 6 sisemist funktsiooni)**
Nende hulgas: `too_uww_api`, `lae_uww_andmed`, `parsi`, `toimumisaeg`, `paevad`, `vota`, `linnad_list`, `tyyp_norm`, `on_euroopas`, `sobiv_nimi`, `sobiv_tyyp`, `liik_malli_jargi`, `koosta`, `loe_kuupaev`, `paku_kuupaev`, `loe_eesti_sundmused`, `koosta_kalender`, `kaivita`; kasutajaliidese sees näiteks `loe_sisend`, `kinnita` ja `kusi_valjumist`.

**Tingimuslause: JAH**
Kasutatakse laialdaselt `if`/`else` lauseid andmete valideerimisel, erijuhtude kontrollil ja kasutajaliidese teavitustes. Vigade käsitlemiseks kasutatakse `try`/`except` plokke (API päring, failide lugemine, vigaste sündmuste vahelejätmine, kasutajaliidese veateated).

---

## Käivitamine, sisendfailid ja testimine

### Nõuded
* Python 3.8 või uuem.
* Teegid `openpyxl` ja `requests`: `pip install openpyxl requests`.
* `tkinter` (Windowsi ja macOS-i python.org-i paigalduses kaasas; Linuxis eraldi pakett, nt `python3-tk`).

### Sisendfailid
1. **Eesti maadluskalender (kohustuslik):** EML-i eelmise aasta kalender `.xlsx` failina. Selle saab alla laadida EML-i veebilehelt [maadlusliit.ee/maadluskalender](https://maadlusliit.ee/maadluskalender/), kus on iga aasta jaoks eraldi fail (nt 2028. aasta kalendri jaoks „Maadluskalender 2027“). Faili nimi võib olla ükskõik milline, kuid laiend peab olema `.xlsx`.
2. **UWW andmed:** laaditakse automaatselt API kaudu. Varuks võib arhiivifaili kausta panna faili `calender-<aasta>.json` (UWW kalendri andmed, [uww.org/event-calendar](https://uww.org/event-calendar)); programm salvestab selle ise iga eduka API päringu järel.

### Kasutamine
1. Käivita programm: `python maadluskalender_RC.py`.
2. Sisesta aasta (vaikimisi järgmine aasta).
3. Vali nupuga „Vali...“ eelmise aasta EML-i kalender.
4. Soovi korral sisesta uue faili nimi; tühjaks jätmisel salvestatakse `EML-kalender-<aasta>.xlsx` arhiivifailiga samasse kausta.
5. Vajuta „Koosta kalender“, loe kokkuvõtet ja vali **Välju** (programm sulgub) või **Ei** (saab uuesti proovida).

API ühendust saab kontrollida ka ilma kasutajaliideseta: `python maadluskalender_RC.py --testi-api 2028`.

### Väljund
* Uus kalender `EML-kalender-<aasta>.xlsx`. Pakutud kuupäevad on kaldkirjas. Failis on peidetud leht `_stiilid`, mida ei tohi kustutada, sest järgmise aasta kalender loeb stiilid sealt.
* Varufail `calender-<aasta>.json` (pärast edukat API päringut).

### Testimine
Claude Opus 5.5 testis programmi järgmiselt:
* **Ühendamise õigsus:** ühendatud programmi ja algse kalendriskripti väljund samade sisenditega võrreldi lahter lahtri haaval (väärtused, täitevärvid, fondid, ühendatud lahtrid) – erinevusi ei olnud.
* **Päris UWW andmed:** 2028. aasta JSON-failiga (28 sündmust) valiti 13 rahvusvahelist sündmust; koos testmalli 5 Eesti sündmusega 18 sündmust.
* **Mitme aasta ahel:** kalender koostati 2027 → 2028 → 2029, kasutades iga kord eelmise aasta väljundit mallina. Kontrolliti, et stiilid ei muutuks, sündmused ei korduks ja nädalapäevad vastaksid päris kalendrile.
* **Vigased andmed:** puuduvad linnad, riigid, kontinendid ja kuupäevad ning tundmatud liigikoodid.
* **API loogika:** simuleeritud server, mis aktsepteerib ainult oRPC-kujulist päringut; olukord, kus kõik päringud ebaõnnestuvad; puuduv varufail.
* **Kasutajaliidese loogika:** sisendi kontroll (vale aasta, puuduv fail), kalendri koostamine ning nupud **Välju**, **Ei** ja akna sulgemine.

Claude'i testides kasutati EML-i faili struktuuri järgi tehtud testmalli, mitte päris EML-i faili, ning kasutajaliidest testiti simuleeritud `tkinter`-iga. Autorid kinnitasid oma arvutis, et UWW API päring töötab. [Täiendage: autorite testid päris EML-i faili ja kasutajaliidesega.]

---

## Ajakulu ja tööjaotus (kokkuvõte)

Iga rühmaliikme ligikaudne ajakulu ja rollid:
* **Age Sild (9 tundi):** Põhiline esialgse koodi kirjutaja, andmetöötluse tuuma loomine ja andmestruktuuride haldus. Sisetestimise ja kasutajakogemuse tagasiside andmine.
* **Liina Press (9 tundi):** Infoallikate koondamine ja analüüs, GUI (graafilise kasutajaliidese) esialgse arhitektuuri kirjutamine.
* **Kristjan Okas (8 tundi):** „Product manager“ roll. Juhtis käsitsi failide asendamist UWW API päringutega ja meeskonnaliikmete osade ühendamist töötavaks tervikuks, määras parandatavad vead ja Age tagasiside põhjal kasutajakogemuse muudatused (dialoogid, väljumine) ning testis tulemust. Koodimuudatused kirjutas ja testis tema juhiste järgi Claude Opus 5.5.

**Projekti lõplik ajakulu kokku: 26 töötundi.**
