# Funkcionalnosti po vlogah

Stanje: **v4.206** (2026-12-11)

## Vloge

Aplikacija pozna tri vloge uporabnikov. Vsaka višja vloga ima tudi vse funkcionalnosti nižjih.

| Vloga | Oznaka v sistemu | Kaj vidi |
|---|---|---|
| **Operater** | `operator` | Svoje naloge in nedodeljene naloge, samo svojo evidenco dela |
| **Vodja organizacije** | `supervisor` | Vse naloge, evidenco dela vseh operaterjev v svoji organizaciji |
| **Administrator** | `admin` | Vse — plus ustvarjanje in urejanje nalogov, strank in uporabnikov |

Poleg tega obstaja še **stranka brez računa**, ki prek povezave izpolni deklaracijo posevkov — tabelarični vnos (ena vrstica na GERK, stolpci kot v pravi predlogi "Tabela kulture"/LabResults, vrsta Polje ali Trajni nasad glede na izbiro admina ob ustvarjanju povezave), s pravim Excel-like "fill handle" (povleci vrednost dol čez več vrstic, da jo skopiraš vanje) in iskalnimi spustnimi seznami pri Kulturi/Sorti/Tipu gnojila (začneš tipkati, nabor se oža — Kultura in Tip gnojila iz admin seznamov v Izdelavi načrta, Sorta iz že vnesenih vrednosti) na računalniku; na telefonu se vsaka vrstica prikaže kot svoja kartica.

Samoregistracija ni mogoča — račune ustvari samo administrator (od v3.7).

---

## 1. Operater

**Prijava in aplikacija**
- Prijava z e-pošto in geslom, ponastavitev pozabljenega gesla po e-pošti
- Namestitev na telefon (PWA), prikaz verzije aplikacije
- Prikaz seznamov v obliki kartic ali kompaktno
- Pika ob imenu v glavi prikazuje stanje sledenja lokaciji (zelena = aktivno, rdeča = lokacija ni dosegljiva); aplikacija v ozadju vsakih 15 s zapiše lokacijo, dokler je odprta v ospredju

**Delovni nalogi**
- Vidi SAMO naloge, ki so eksplicitno dodeljeni njemu (polje "Izvajalec") — nedodeljenih nalogov ne vidi noben operater, admin jih mora najprej dodeliti (Matej, 2026-12-03: prej je vsak operater videl tudi vse nedodeljene naloge, da jih je lahko kdorkoli prevzel — to je bilo namerno odstranjeno)
- Iskanje po stranki (s predlogi; gumb ✕ v iskalnem polju ga takoj počisti) in filter po statusu (več statusov hkrati)
- Za vsak nalog: datum vnosa, stranka, število GERK-ov in segmentov (vsak v obliki »oddelanih/skupaj«, npr. »3/5« — GERK šteje za oddelanega, ko ima zabeležen Start IN Konec; segment šteje za oddelanega, ko je na takem GERK-u), skupni ha, status
- Majhna oznaka ob imenu stranke (🌾 polje / 🍇🍎 trajni nasad) — prevladujoč tip rabe tal stranke po ha, izračunan iz podatkov registra GERK-ov (SI RABA_ID / HR ARKOD); stranke brez znanega podatka o rabi nimajo oznake
- Pregledni zemljevid nalogov — oznake ob oddaljenem pogledu, oblike parcel ob približanju; ob prehodu miške prikaže stranko in GERK, klik na GERK/segment prikaže samo tisti nalog v seznamu za odpiranje; zapre se z gumbom ✕ v zgornjem desnem kotu zemljevida — če ima GERK uvoženo KML cono, se tudi tu prikaže samo ta (enako kot pri posameznem nalogu); oznake so barvno kodirane po statusu naloga (plan = sivo, v delu = oranžno, izvedeno = zeleno)
- Na mobilni napravi se podrobnosti naloga odprejo čez cel zaslon (gumb za nazaj v glavi), glava je strnjena v eno vrstico (št. naloga/stranka/izvaja/datum/status), datum je samo informativen (uredi se s svinčnikom), zemljevid je nižji, GERK-i pa se listajo en po en z gumboma gor/dol namesto drsenja. Čas na poti je nad zemljevidom, opomba takoj pod njim; uvoz KML con, ročno dodajanje GERK-a, izvoz vzorčenja in gumbi »Zaključi delo«/»Izbriši nalog« na telefonu niso prikazani (dostopni le na računalniku). Gumb »N segmentov« na telefonu preklopi cel prikaz GERK-a med podatki o delu in seznamom segmentov (namesto da se segmenti razširijo pod njimi)
- Razširitev zemljevida (gumb »⛶ Razširi« / »⤡ Pomanjšaj«) je na voljo tudi na telefonu, v spodnjem desnem kotu zemljevida — razširi ga navzdol čez preostanek zaslona namesto GERK-ov. Nerazširjen: kartica GERK-ov (z opombo) se sama prilagodi svoji dejanski vsebini namesto da se razteza na fiksno višino, zemljevid pa zraste in zapolni tako sproščen prostor
- Na zemljevidih (pregledni in pri posameznem nalogu) preklop za prikaz cest in imen krajev nad satelitskim posnetkom — privzeto izklopljen

**Podrobnosti naloga**
- Glava s stranko, datumom in statusom (samo za branje), kdo je delal na nalogu in skupni čas
- Izbira datuma (tudi za nazaj, za naknadni vnos)
- Za vsak GERK:
  - **Start** / **Konec** za beleženje časa
  - Svinčnik za popravek datuma, začetka ali konca
  - Ko kdorkoli vpiše čas, se GERK obarva zeleno in zaklene
  - Admin in vodja organizacije vidita, kdo drug je delal na tem GERK-u in kdaj (ime, datum, čas); navaden operater vidi samo, da je GERK že oddelan (brez imena/časa) — en nalog, razdeljen med dva operaterja, enemu ne sme razkriti dela drugega (tudi na ravni baze, ne le prikaza — RLS, 2026-12-02)
- Segmenti in vzorci GERK-a (št. vzorca, vzorčenje, globina, tip LAB analize) — samo za branje
- Pisanje opomb na segmente / vzorce — segment se označi rdeče, če opomba pravi "ne", "ne pobereš" ali "ne poberes", ali če je polje Vzorčenje nastavljeno na "ne pobereš" (tudi pika ob strnjenem seznamu "N segmentov", brez razširitve)
- **Čas na poti** — več vnosov, vsak z vrsto vozila (traktor ipd.), trajanjem in opombo; brisanje vnosov
- Traktor (predlogi iz lastne zgodovine) in opombe — vse se shrani samodejno
- Zemljevid parcel naloga, ki ga lahko razširiš, z imenom izbranega GERK-a — če ima GERK uvoženo KML cono, se prikaže samo ta (ne uradna ARKOD oblika poleg nje)
- Pri nalogih **Vzorčenje** (status Plan ali V delu): zajem GPS točk na terenu (**Zajemi točko**), seznam točk, prikaz na zemljevidu, brisanje

**Evidenca dela**
- Samo lastni vnosi, po mesecih
- Seštevki: število vnosov, ure dela, ure na poti, število GERK-ov, čas na poti po vrsti vozila
- Vnosi arhiviranih nalogov so skriti

---

## 2. Vodja organizacije

Vse, kar ima Operater, in dodatno:
- Vidi **vse** delovne naloge, ne le dodeljenih / nedodeljenih
- Vidi vpisane čase in čas na poti drugih operaterjev na kateremkoli nalogu
- V Evidenci dela vidi vnose vseh operaterjev **svoje organizacije**, z imenom pri vsakem vnosu
- Značka »Nadzornik« v glavi
- Ne more ustvarjati, urejati ali brisati ničesar razen lastnih vpisov

---

## 3. Administrator

Vse zgoraj, in dodatno:

**Stikalo Admin / Uporabnik** v glavi — skrije vse skrbniške gumbe (npr. za ogled, kaj vidi operater), ne spremeni pa prikazanih podatkov.

**Delovni nalogi**
- Ustvarjanje naloga (**+ Nov delovni nalog**): stranka, izvajalec, vrsta storitve, GERK-i s ha in lokacijo, segmenti, stroški, status, opombe
- Uvoz con iz KML (več datotek hkrati, prilagojeni / razdeljeni GERK-i, predlogi GERK-ov, opozorilo ob neujemanju številke GERK-a)
- Uvoz con neposredno iz OneSoil (en GERK naenkrat, brez ročnega izvoza/uvoza datoteke) — samo admin; poišče polje po kodi GERK-a (enak postopek kot sinhronizacija produktivnosti), poleg con uvozi tudi VRA produktivnost za novo-uvožene segmente
- Ko je na zemljevidu naloga GERK brez meje (nov GERK, ki ga dnevna osvežitev registra še ni ujela), se v ozadju samodejno poskusi takojšen prenos meje iz registra (samo SI, samo admin) — brez čakanja do naslednjega jutra
- Uvoz seznama GERK-ov z lepljenjem
- Sprememba statusa (Plan → V delu → Izvedeno → Izdan račun); status se samodejno usklajuje z dejanskim stanjem zajetega časa v obe smeri — Plan (brez zajetega časa), V delu (vsaj en GERK ima zajet začetek), Izvedeno (vsi GERK-i imajo zajet začetek in konec); če se pozneje zajet čas na GERK-u zbriše ali popravi, se status samodejno vrne nazaj. Ročna sprememba statusa je še vedno mogoča kadarkoli, a jo samodejna uskladitev lahko popravi, če ne ustreza dejanskemu stanju — razen pri "Izdan račun", ki ostane vedno samo ročen
- Ročno dodajanje GERK-a/-ov obstoječemu nalogu (ne le prek uvoza KML) — isto polje za lepljenje kot pri ustvarjanju naloga (seznam šifer, ali lab. lista GERK/Ha/FMS/Št. segmenta — zadnja takoj ustvari tudi segmente/vzorce s pravo št. segmenta). Deluje ne glede na status naloga; če je nalog že "Izvedeno", se ob dodanem še nedokončanem GERK-u status samodejno vrne na "V delu". Odstranjevanje GERK-a, odstranjevanje segmentacije con
- Sestavljen vnos GERK-a (npr. "688697+6492082+6492080"), kadar eno dejansko polje sestavlja več uradnih GERK-ov — zemljevid prikaže in izračuna vse združene meje kot en vnos
- Dodajanje stranke nalogu, ki je (izjemoma) nima — "+ Dodaj stranko" v glavi naloga; enako kot pri ustvarjanju naloga je mogoče tudi ustvariti povsem novo stranko na mestu ("+ Dodaj novo stranko")
- **Zamenjava stranke na nalogu, ki že ima eno** — gumb "⇄ Zamenjaj" ob imenu stranke v glavi naloga (enako iskanje kot pri dodajanju), s potrditvenim oknom pred izvedbo. GERK-i/segmenti/vzorci/opravljeno delo na nalogu ostanejo nespremenjeni, sprosti se samo povezava na polja (field_id) stare stranke. Ni na voljo, če nalog že ima zahtevan/izdan račun (da se izogne neskladju med računom in stranko)
- Sprememba izvajalca neposredno v glavi naloga (spustni seznam) — enaka dodelitev kot s kartice v Planiranju
- Izbira več GERK-ov znotraj enega naloga → **izvoz v Excel** (CSV, ena vrstica na segment: GERK, segment, ha — ha je površina posameznega segmenta, ne skupna površina GERK-a), **izvoz vzorčenja** (shapefile .shp/.shx/.dbf/.prj v .zip, ena vrstica na cono, v obliki za NextFarm/laboratorij — ha, št. segmenta, prostorski sistem UTM 33N, stolpci z laboratorijskimi vrednostmi prazni do prejema rezultatov; GERK-i brez uvožene cone namesto nje uporabijo uradno ARKOD mejo, če obstaja; SCHLAGNAME vsebuje samo golo št. gerka iz tega naloga, brez imena polja ali stranke) ali skupno brisanje
- Gumb **"Export v OneSoil"** (ob »Uvozi iz OneSoil«, nad seznamom GERK-ov) — izvozi meje vseh GERK-ov naloga naenkrat v KML (uradna meja GERK-a, ali uvožena cona če obstaja), za ročni uvoz in segmentacijo v OneSoil, preden se segmentacija uvozi nazaj prek »Uvoz con neposredno iz OneSoil«; ime vsake oznake v KML-ju je »GERK + naziv stranke«, ne le gola koda GERK-a
- Izbira več delovnih nalogov (potrditveni okvirčki v glavnem seznamu) → **izvoz v Excel** ali skupno brisanje. Izvoz je CSV (odpre se neposredno v Excelu), ena vrstica na segment GERK-a (ali na GERK, če ta nima segmentov), stolpci: Št. naloga, Datum, Status, Izvajalec, GERK, Ha, Ime gerka, Segment, Vzorčenje, Stranka — segmenti razvrščeni naraščajoče po številki, Ha je površina posameznega GERK-a (iz uvožene KML cone ali ročnega vnosa), ne vsota po segmentih
- Isti izbor delovnih nalogov → **izvoz predloge "Tabela kulture"** (.xlsx, ločeno od zgornjega CSV izvoza) — izbereš državo (Slovenija/Hrvaška) in tip kulture (Polje/Trajni nasad), nato se generira ena od 4 pravih predlog z izpolnjeno kodo GERK-a/ARKOD-a, površino in imenom polja (ostali stolpci ostanejo prazni za ročno dopolnitev), eno vrstico na GERK (ne podvojeno, če je GERK na več izbranih nalogih); ime datoteke: `tabela_kulture_<ime stranke>_<datum>` (`N_strank`, če je izbranih strank več)
- Dodajanje, urejanje in brisanje segmentov / vzorcev (št. vzorca, vzorčenje, globina — izbira **več globin hkrati**, če je isti segment vzorčen na dveh ali več globinah; vsak dodatni vzorec dobi pripono globine v št. vzorca, npr. »14700_30«; če se potreba po drugi globini odkrije naknadno, se obstoječi »bosi« vzorec na tem segmentu samodejno preimenuje z isto pripono, pod pogojem da ima že nastavljeno svojo globino) ter tip LAB analize (basic / micro elements)
- Urejanje vpisanih časov kateregakoli operaterja
- Arhiviranje in obnova nalogov, skupno arhiviranje več nalogov, pregled arhiva
- Vidi vso evidenco dela, brez omejitve na organizacijo

**Sledenje naročilom** — nov zavihek, viden samo v načinu Admin
- Sledenje, kateri vzorec (segment GERK-a) je pospravljen v katero fizično škatlo za pošiljanje v laboratorij
- Status naročila sledi celotnemu poteku: V delu → Izvedeno → Paket v pripravi → Poslani → Delno prejeta analiza → Analiza prejeta; privzeti filter ob odprtju zavihka: V delu + Izvedeno + Paket v pripravi + Delno prejeta analiza + Analiza prejeta (večstopenjski izbirnik, enak principu pri Delovnih nalogih) — »V delu« dodan, da je nalog viden tudi, če je treba delno zaračunati delo, ki še ni v celoti izvedeno. Dokler je datum pošiljanja še danes, se namesto "Poslani"/"Poslano" prikaže "Se pošlje danes" (velja za nalog, segment in pošiljko) — od jutri naprej spet "Poslani"/"Poslano", brez posega; filtriranje po statusu ni prizadeto
- Rdeča oznaka »⚠ Ni rezultata analize« pri vzorcih, ki se vzorčijo, a še nimajo rezultata in še niso poslani v laboratorij (pri že poslanih oznake ni); segment, označen »ne vzorčimo«, ne šteje proti statusu »Analiza prejeta«
- Škatla se zaključi in pošlje (vpraša za dejanski datum pošiljanja — lahko včeraj ali jutri, ne nujno danes); natisljiv seznam vsebine škatle (Nalog + Segment, v angleščini, ena škatla na svojem listu za tiskanje); DPD sledilna številka na vsaki škatli
- Nova škatla predlaga naslednje prosto ime »BoxN_ddmmyyyy« (številčenje se dnevno resetira) in ne dovoli imena, ki že obstaja; ob pošiljanju škatle se tako samodejno dodeljeno ime (če še sledi vzorcu »BoxN_ddmmyyyy«) prilagodi dejanskemu datumu pošiljanja namesto datuma ustvarjanja
- Seznam segmentov za pošiljanje zdaj po statusu (Paket v pripravi/Poslani/Delno ali v celoti prejeta analiza) prikazuje tudi segmente iz naročil, ki še niso v celoti zaključena (»V delu«) — en delno narejen nalog lahko že ima nekaj segmentov pripravljenih za pošiljanje, drugi pa še ne
- Segmenti: iskalnik v treh ločenih poljih (Segment/GERK/Stranka, da se številke ne prekrivajo); checkbox »Skrij že v pošiljki«; stolpec »Datum pošiljke« (kdaj je bila pošiljka dejansko poslana), filtriran z lastnim »od/do« datumskim filtrom; stolpec »Stanje vzorca« (Ni v pošiljki/V pošiljki/Poslano/Analiza prejeta — stanje TEGA segmenta), ločeno od stolpca »Status«, ki je agregiran status celotnega naloga (en segment z rezultatom lahko naloga premakne na »Delno prejeta analiza«, čeprav je drug segment istega naloga sam zase šele poslan); bulk dejanja (vzorčenje/pošiljka za več označenih segmentov) po izvedbi odznačijo izbor
- Pošiljke: checkboxi + »izberi vse«; ob izbiri dva izvoza — preprost CSV (Order/Segment, angleško) in »Eurofins izvoz« (pravi .xlsx po predlogi za laboratorij); ime datoteke obeh izvozov privzeto vsebuje datum pošiljke (sent_at), ne datuma izvoza — pri več izbranih pošiljkah se uporabi najnovejši od njihovih datumov
- Iskanje najde nalog tudi po GERK kodi, čeprav GERK ni prikazan kot svoj stolpec v tabeli
- Checkboxi + »izberi vse« v seznamu naročil; ob izbiri vrstica z dejanji za izbrana naročila (izvoz v Excel, natisni škatle)
- Gumb **»Pripravi račun«** (samo ikona, pod statusom naloga): pregled podatkov (stranka, davčna številka/Minimax ID, sklic, GERK-i, opravljeno delo) pred pošiljanjem zahteve v Minimax — zahteva se zapiše šele po potrditvi; na voljo tudi za naloge s statusom »V delu«, ne samo za »Izvedeno«/»Izdan Račun« (obstoječi delni način — po GERK-ih ali po odstotku — je bil namenjen prav temu, dokler ga je status skrival; Matej, 2026-12-01); stolpec **Status** (pripet na desni rob tabele) prikazuje dejansko stanje računa (Osnutek/Poslano/Plačano) neposredno iz zrcaljenih Minimax podatkov, ločeno od statusa naloga samega
- Izvoz v Excel: enak stolpčni format kot pri Delovnih nalogih (Št. naloga, Datum, Status, Izvajalec, GERK, Ha, Ime gerka, Segment, Vzorčenje, Stranka; segmenti razvrščeni naraščajoče), z dodanimi vsemi stolpci laboratorijskih rezultatov na koncu

**Planiranje** — zavihek trenutno skrit (2026-11-26, nadomeščen s Kartico kmeta v zavihkovni vrstici), koda ostaja nespremenjena za morebitno kasnejšo obnovitev
- Koledar za razporejanje odprtih delovnih nalogov: povleci nalog na dan koledarja (razporedi vse še nerazporejene GERK-e naenkrat)
- Kartice odprtih nalogov: številka pred imenom stranke (razvrščeno padajoče po njej), skupno število GERK-ov, segmentov in ha (enako kot na glavnem seznamu Delovni nalogi)
- Filter po izvajalcu (celoten seznam upravičenih izvajalcev, ne le tistih z odprtim nalogom)
- Dodelitev izvajalca neposredno s kartice; barvna oznaka izvajalca na koledarju (poleg zeleno/rumeno za dokončano/delno razporejeno), koledarski vnos prikaže izvajalca in številko/stranko naloga
- Gumb ✕ na koledarskem vnosu odstrani nalog s tega datuma (sprosti ga nazaj med kartice)
- Dvoklik (na kartico ali koledarski vnos) odpre isto pojavno okno kot na glavnem seznamu Delovni nalogi — brez posebnega ločenega okna; ob odprtju iz koledarja glavno datumsko polje v glavi prikaže in ureja planirani datum tega vnosa neposredno (brez omejitve na pretekle datume)

**Kartica kmeta** — nov zavihek, viden samo v načinu Admin. Admin orodje za upravljanje ene stranke (ne analitični dashboard — Matej, 2026-11-26: osredotoči se na urejanje, prisotnost podatkov in statuse)
- Seznam strank (iskanje po imenu, filter »Z delovnim nalogom« — privzeto vključen; število GERK-ov in skupna ha na stranko, prava izračunana ha za stranke z delovnim nalogom) → izbrana stranka: zgornja leva četrtina osnovni podatki + urejanje, zgornja desna zemljevid, spodaj gost Excel-podoben seznam GERK-ov
- Ob imenu stranke (zgornja leva četrtina) enaka oznaka 🌾/🍇🍎 kot na glavnem seznamu Delovni nalogi — prevladujoč tip rabe tal po ha
- **Urejanje osnovnih podatkov stranke**: gumb »✎ Uredi« odpre isti obrazec kot v »Seznam strank« (ista logika, brez podvajanja) — sprememba se takoj pozna tudi tukaj. Obrazec vključuje tudi **»Vrsta kmetije«** (Poljedelstvo / Živinoreja / Sadjarstvo in vinogradništvo / neznano) — podatek obstaja v bazi (enkratni uvoz iz Pipedrive), a je bil doslej izpolnjen samo pri manjšini strank; prikazan tudi v zgornji levi četrtini, če je nastavljen
- **Dodajanje nove stranke** (novo, 2026-11-26): gumb »+ Dodaj stranko« poleg naslova seznama odpre isti obrazec za novo stranko kot drugod v aplikaciji; nova stranka (brez polj/nalogov) se takoj odpre in izbere, tudi če filter »Z delovnim nalogom« ostane vključen
- **Dodajanje/urejanje/brisanje GERK-ov neposredno tukaj** (novo, 2026-11-26): gumb »+ Dodaj GERK« in ✎/🗑 na vsaki vrstici — GERK koda, ime in ha se vnesejo ročno (brez preverjanja proti uradnemu registru), brisanje je mehko (`deleted_at`, obnovljivo)
- Seznam GERK-ov je ena vrstica na GERK s stolpci: GERK, Ime, Ha, **Kultura** (zelena kljukica, če je stranka za to polje karkoli izpolnila na letošnji deklaraciji — tudi če sama kultura ni bila vpisana — poleg imena kulture ali »Izpolnjeno«; z miško nad vrednostjo se prikaže polna podrobnost: kultura naslednje leto, sorta, ozelenitev, slama, organsko gnojilo, regenerativne prakse), Meja (3-stanjska oznaka: **Cona vzorčenja** / **Samo uradna meja** / **Brez meje**, ista prioriteta kot SHP izvoz), **Lab. analiza** (datum zadnje, oznaka »zastarela« če starejša od 2 let), **Zadnji nalog** (status), **OneSoil** (preverjeno/ni/še ni — gumb »Preveri« je na zahtevo, nikoli samodejno)
- V zgornjem delu (ob osnovnih podatkih stranke): oznaka, ali je stranka za letošnje leto že oddala deklaracijo posevkov (zelena kljukica / sivo "še ni"), ter gumba **Ustvari povezavo**/**Kopiraj** za deklaracijo (izbira Polje/Trajni nasad, link je klikljiv) — brez skoka na Seznam strank
- Klik na vrstico ali na polje na zemljevidu ju poveže (zemljevid se približa nanj)
- Na računalniku zavihek zapolni cel zaslon (brez omejitve na 1100 px) in brez skrolanja strani — skrola se samo seznam GERK-ov, če je treba; na telefonu/tablici se stolpci razporedijo pod sabo, stran se skrola
- Spodaj, privzeto strnjeno: »Pretekle storitve in dokumenti« (pravi seznam delovnih nalogov in uvoženih Excel datotek laboratorija za to stranko)

**Gnojilni načrt** — nov zavihek, viden samo v načinu Admin
- **Analize tal**: laboratorijski rezultati tal, prikazani v smeri dela — nalog → stranka → GERK → vzorec (segment) → vrednosti analize (pH, P₂O₅, K₂O, humus, Mg, datum analize, izvorna datoteka) → **gnojilni načrt** (Osnutek/Potrjeno z datumom in gumbom **Odpri**, ali **+ Ustvari**, ki odpre čarovnika z že izbrano stranko in GERK-om). Privzeto so prikazani samo rezultati, povezani z vzorcem iz delovnega naloga; **Prikaz: Nepovezani** pokaže ostale (z lab. kodo, stanjem in gumbom Poveži). Iskanje (tudi po nalogu in imenu datoteke), razvrščanje s klikom na glavo stolpca (▲ naraščajoče / ▼ padajoče, prazne vrednosti vedno na koncu; privzeto po številki vzorca padajoče); vzorci brez laboratorijske kode so označeni "Brez lab. kode". Štirje ločeni večstopenjski (multiselect) filtri — **Status** (⚠ Manjka/⚙ Napovedan/Uvoženi rezultati analize/✓ Ročno), **Stranka**, **Delovni nalog**, **GERK** (zadnja trije se zgradijo iz dejanskih podatkov na seznamu) — vsak ima svoj gumb **Izberi vse** in svoje iskalno polje za hitrejše iskanje po lastnem seznamu možnosti, poljubna kombinacija izbir znotraj in med filtri; segment, označen »ne pobereš«, je prav tako viden na seznamu — Napovedni model zanj prav tako izračuna vrednost, zato se prikaže kot »⚙ Napovedan«, enako kot vsak drug napovedan segment (ne kot posebna kategorija); izbira (checkbox) enega ali več rezultatov pokaže plavajočo vrstico z dejanji — **Izvozi** rezultate v obliki laboratorijskega poročila (ista oblika kot Načrti → Lab results)
- **Uvoz Excel**: izbira več datotek ali cele mape (ali povleci in spusti) z izvozi laboratorija — obe obliki glave (MINTASZAM/MINTAAZONO in SamplePartnerCode/ClientSampleCode); predogled pred uvozom (povezani / nepovezani / več zadetkov, že obstoječi rezultati, neberljive vrednosti); že uvožena datoteka se samodejno preskoči. Filter imena datoteke (privzeto "proagrar <tekoče leto>") — pri izbiri cele mape se uvozijo samo datoteke, katerih ime vsebuje vse besede filtra. Ime datoteke se shrani kot vir vsakega rezultata, datum analize se prebere iz imena (npr. "Proagrar d.o.o._21.10.2026.xlsx"). Vrednosti "<25"/">60" se shranijo kot število, originalno besedilo laboratorija ostane zapisano
- Rezultat se samodejno poveže z vzorcem v delovnem nalogu, če se številka vzorca ujema z natanko enim vzorcem; sicer ročna povezava (gumb **Poveži**, izbira med vzorci s to številko)
- **Nastavitve** — privzete vrednosti za nove načrte, urejanje z gumbom **Uredi nastavitve**: osnovni parametri izračuna in privzeta gnojila, mineralna gnojila (ime, hranilo, vsebnost, EKO, aktivno; dodajanje), organska gnojila (dodajanje), apnenje po pH, faktorji karte, kulture z odvzemom P/K in privzetim pridelkom (iskanje, dodajanje, aktivna). Spremenjena polja so označena, števec sprememb; **Shrani spremembe …** najprej prikaže seznam vseh sprememb (staro → novo) in preveri vrednosti (npr. meje morajo naraščati, vsebnost je delež 0–1, imena in številke kultur se ne podvajajo) — zapiše se šele po **Potrdi in shrani**. Prekliči ali odhod z neshranjenimi spremembami vpraša za potrditev. Shranjeni načrti in odprti osnutki obdržijo svoje vrednosti; neaktivna gnojila/kulture se ne ponudijo v novih načrtih
- Klik na zavihek **Gnojilni načrt** vedno vrne na glavni zaslon (Analize tal); ob neshranjenih spremembah v čarovniku ali Nastavitvah najprej vpraša. Vrstni red podstrani: Analize tal, Napovedni model, Načrti, Nastavitve
- **Načrti**: seznam gnojilnih načrtov (en načrt = eno polje/GERK na določen datum) z iskanjem in filtrom statusa; odpiranje, kopiranje in brisanje načrta; izbira več načrtov omogoči izvoz v Excel — **Izvozi** (predloga Drinovec/Rola, dva lista) ali **Lab results** (oblika laboratorijskega poročila, en list — MINTASZAM/MINTAAZONO/pH (KCl)/KA/CaCO3/Humusz/NO2+NO3-N/P2O5/K2O/Mg/Na/Zn/Cu/Mn/Össz.só/SO4-S/Fe)
- **Nov načrt** — postopek po korakih: (1) stranka in eno ali več njenih polj (GERK iz delovnega naloga z vzorčenjem; gumb Izberi vse), datum načrta, prvo/naslednje leto; (2) segmenti z analizami in površino (vključi/izključi segment, popravi površino samo za ta načrt); (3) kultura (iskanje s tipkanjem — vsaka vpisana beseda se mora ujemati, šumniki niso pomembni; ↑/↓ in Enter za izbiro), pričakovan pridelek, slama DA/NE, in **organska gnojila — posebej za vsak izbrani GERK** (več vnosov na GERK, npr. gnoj + gnojevka; predizpolnjeno iz deklaracije tega GERK-a, če obstaja); (4) parametri izračuna; (5) rezultat po segmentih (kg/ha ter realno in mapa skupaj; opozorilo z imeni GERK-ov brez organskega gnojila, z gumbom nazaj na korak 3); (6) besedilo za poročilo — eno na GERK (samodejno iz organskih gnojil tega GERK-a) — in potrditev. Osnutek se shrani ob vsakem koraku
- **Več polj naenkrat** (skupinski načrt): vsa izbrana polja ene stranke uporabijo isto kulturo, pridelek in parametre; **organska gnojila se vnašajo posebej za vsak GERK** (gnojenje je dejstvo o polju, ne o kulturi) — na vsakem koraku je opozorilo s seznamom GERK-ov; opozorilo tudi, če deklaracije izbranih polj navajajo različne kulture. Vsako polje dobi svoj načrt (izračun po segmentih, rezultat z vmesno vsoto na polje in skupno vsoto), načrti so povezani v skupino: na seznamu oznaka "skupina N", odpre/kopira/potrdi se cela skupina; polje, odstranjeno iz izbire, se ob shranjevanju izbriše
- Vrednosti iz Nastavitev so v načrtu **privzete in jih je mogoče spremeniti samo za ta načrt** (ciljne vrednosti, meje, faktorji, odvzem kulture, vsebnost gnojil, tabela apnenja, faktorji karte, hranila organskih gnojil); spremenjene vrednosti so označene "spremenjeno" z gumbom za ponastavitev, uporabljene vrednosti se shranijo skupaj z načrtom — kasnejše spremembe Nastavitev ne spremenijo obstoječih načrtov
- Potrjen načrt je samo za ogled; za spremembe "Kopiraj kot nov osnutek"
- **Napovedni model**: izbira GERK-a prikaže 6 zemljevidov (VRA, P₂O₅, K₂O, KA, pH, humus, vsak s svojo lestvico/razponom spodaj) in tabelo matrike virov + tabelo 15 elementov po segmentih — laboratorijski segmenti poudarjeno, segmenti brez lastnega vzorca pa izračunano (ležeče) iz ostalih vzorčenih segmentov istega GERK-a, GERK-ov v bližini (do 3 km ali istega kmeta) in OneSoil produktivnosti — izračun je zdaj natančen port resnično preverjenega modela (vsa 15 elementov po pravi metodi glede na situacijo, ne le P2O5/K2O; realna teža skupne meje med segmenti). Klik na vrstico v matriki jo odpre za urejanje (% delež vsakega vira, samodejno preračunano na 100 %) z gumbom **Potrdi** (potrjena vrstica se zaklene, obarva zeleno); P2O5/K2O lahko vpišeš neposredno v tabeli in posebej potrdiš. **Izvoz CSV** in **Ponastavi GERK** (dvojni klik, briše vse uporabniške vnose tega GERK-a). Izgled sledi referenčnemu orodju (lastna pisava in barvna shema, ločeno od ostale aplikacije). Deli, ki (še) niso narejeni: viri iz drugih GERK-ov (samo znotraj istega GERK-a), urejanje uteži znotraj "združi" skupine, Shift+klik na zemljevidu (izvor se ureja prek tabele matrike)

**Seznam strank**
- Seznam strank z iskanjem in podrobnosti stranke
- Ustvarjanje povezave za deklaracijo (jezik samodejno, vrsta kulture Polje/Trajni nasad ročno), kopiranje, pošiljanje po e-pošti / ponovno pošiljanje, zgodovina povezav
- Pregled oddanih deklaracij posevkov po parcelah
- Arhiviranje stranke (arhivira tudi njene parcele in naloge) in obnova

**Izvajalci (uporabniki)**
- Dodajanje uporabnika in pošiljanje prijavnih podatkov po e-pošti
- Ponastavitev gesla, brisanje uporabnika
- Nastavitev vloge in organizacije (Vodja organizacije mora imeti organizacijo)
- Izbira, kdo je lahko izbran kot izvajalec naloga (kljukica)

**Poročila** — celozaslonski pogled (ne zavihek v vrstici zgoraj — odpre se prek +, gumb ← Nazaj se vrne na prejšnji zavihek)
- Prvo poročilo: za vsak delovni nalog — stranka, številka, status, izvajalec, ha (dodeljeni), **izvedeni ha** (samo GERK-i z zabeleženim začetnim IN končnim časom — pri nalogu "V delu" manj kot dodeljeni ha), zabeležen čas, čas med GERK-i (premori znotraj istega dne/izvajalca med zaključkom enega GERK-a in začetkom naslednjega), skupni čas (zabeležen + med GERK-i), število zajetih točk ter razmerje zajetih točk na uro in na izvedene ha, izvedeni ha/točko, čas/izvedeni ha, izvedeni ha/h (z in brez poti), prevoz traktor/avto (čas na poti po vrsti vozila), delež dela proti poti, celotni strošek naloga (če je vnesen). Vsa razmerja z ha računajo z izvedenimi ha, ne dodeljenimi
- **Vzorčeni ha** (nov stolpec ob izvedenih ha): izvedeni ha brez segmentov, označenih »ne pobereš« (v polju Vzorčenje ali kot opomba »ne« / »ne pobereš«); površina segmenta iz vzorca ali uvožene KML cone, ob prehodu miške je prikazano, koliko segmentov in ha je odštetih. Potrditveno polje **Brez »ne pobereš«** v vrstici filtrov preklopi, s katerimi ha se računajo razmerja (Točk/ha, Ha/točko, Čas/ha, Ha/h, Ha/h s potjo) in graf Ha — stolpec, ki je trenutno uporabljen, je označen; izbira se zapomni v brskalniku
- Filtri (vsi v eni vrstici): status (privzeto Izvedeno), izvajalec, spustni večizbirni seznam strank (z "Izberi vse"), obdobje vnosa (Od/Do) — poljubno kombinirani
- Prva vrstica tabele je vedno vsota (Skupaj, ali Izbrano, če je izbrana vsaj ena vrstica) — za zneske sešteva, za razmerja (Točk/h, Ha/h, Delo/pot ipd.) pa znova izračuna iz vsot namesto povprečenja posameznih vrstic
- Potrditveni okvirček na vsaki vrstici (+ izberi vse v glavi) — ko je izbrana vsaj ena vrstica, oznake nad tabelo namesto skupnih vsot prikažejo vsote samo za izbrano
- Stolpični grafikon nad tabelo: preklop Mesečno/Tedensko/Dnevno (privzeto tedensko) in preklop Čas/Ha (privzeto Čas) — Čas prikazan po barvah ločeno na zabeležen čas in čas med GERK-i, Ha kot lastna skala (izvedeni ha, ne dodeljeni) — sledi trenutno nastavljenim filtrom, in če je izbrana vsaj ena vrstica (potrditveni okvirček), prikaže samo izbrano, enako kot oznake nad tabelo

> Orodja za ustvarjanje in upravljanje (vključno s Seznamom strank, Izvajalci in Poročili) so dostopna samo prek plavajočega gumba **+**, ki je viden samo v načinu Admin.
