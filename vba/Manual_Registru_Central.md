---
title: "Manual de utilizare – Registru Central"
subtitle: "Versiunea programului: 3.56 · actualizat la 03.12.2026"
lang: ro-RO
---

Manualul descrie versiunea 3.56 a programului și se actualizează la fiecare versiune nouă.

**Cuprins**

1. Despre program și instalare (1.1 Prima instalare · 1.2 Instalarea unei versiuni noi · 1.3 Fișier pentru o asociație nouă)
2. Ecranul principal și reguli generale
3. Tab 1 – Asociație
4. Tab 2 – Structură
5. Tab 3 – Proprietari
6. Tab 4 – Contabilitate (6.1 Cum se leagă încasările și plățile · 6.2 Registrele contabile · 6.3 Situația soldurilor activ / pasiv · 6.4 Soldurile de deschidere · 6.5 Debitorii)
7. Tab 5 – Avizier (7.1 Facturi în curs de distribuire și Coloane listă · 7.2 Liste și documente · 7.3 Majorări de fonduri · 7.4 Citire index lunar · 7.5 Setări listă de plată · 7.5a Cheltuieli Garaj / Boxă · 7.6 Import citiri și valori · 7.7 Trimitere email)
8. Tab 8 – Importuri (proprietari, citiri, chitanțe, facturi furnizori, extras bancar)
9. Tab 6 – Personal și Tab 7 – Documente
10. Probleme frecvente și soluții
11. Istoricul versiunilor

# 1. Despre program și instalare

Registru Central ține evidența asociațiilor de proprietari: structura, proprietarii, facturile, lista de plată, încasările, registrele, personalul și documentele.

**Fișierele programului** (folderul `Desktop\REG CENTRAL V3`):

| Fișier | Rol |
| --- | --- |
| Registru_Central.xlam | Programul propriu-zis (codul și formularul). Nu se deschide direct. |
| Sablon_Asociatie.xlsm | Fișierul unei asociații. Toate datele asociației stau aici. |
| Manual_Registru_Central.docx | Acest manual, actualizat la fiecare versiune. |
| CITESTE-MA.txt | Lista modificărilor pe versiuni. |

**Pornire**

1. Deschide fișierul asociației (de exemplu Sablon_Asociatie.xlsm).
2. Dacă Excel cere, apasă Enable Content (activare macro-uri).
3. Formularul se deschide singur, pe tot ecranul. Dacă nu, apasă butonul albastru **DESCHIDE FORMULAR** din foaia START.
4. Verifică versiunea în colțul din dreapta jos, sub butonul **Închide** (acum: Versiunea 3.56).

**Închidere:** apasă **Închide** în formular. Programul salvează datele, închide fișierul asociației și Registrul central. Celelalte fișiere Excel deschise rămân deschise; Excel se închide doar dacă nu mai e deschis niciun alt fișier.

## 1.1 Prima instalare pe un calculator

1. Copiază folderul **REG CENTRAL V3** pe Desktop (calea trebuie să fie `C:\Users\<utilizator>\Desktop\REG CENTRAL V3`).
2. Clic dreapta pe fiecare fișier `.xlam` și `.xlsm` → **Properties** → bifează **Unblock** (dacă apare) → OK. Fișierele primite pe email sau descărcate sunt blocate de Windows.
3. În Excel: **File → Options → Trust Center → Trust Center Settings**:
    1. **Trusted Locations → Add new location** → alege folderul REG CENTRAL V3, bifează **Subfolders of this location are also trusted** → OK.
    2. **Macro Settings** → bifează **Trust access to the VBA project object model** (necesar doar pentru instalarea versiunilor noi).
4. Afișează tabul **Developer**: **File → Options → Customize Ribbon** → bifează **Developer** → OK.
5. Deschide **Sablon_Asociatie.xlsm**. Dacă programul cere locul fișierului Registru_Central.xlam, arată-i folderul REG CENTRAL V3. Calea se ține minte.
6. Verifică în dreapta jos versiunea afișată.

## 1.2 Instalarea unei versiuni noi

O versiune nouă vine ca fișiere `mod*.bas`, `frmProprietari_cod.txt` și `texte.txt`, puse în folderul REG CENTRAL V3. Programul face singur o copie de siguranță (`Registru_Central_backup_<data_ora>.xlam`).

1. Închide programul cu **Închide** și închide toate fișierele Excel.
2. Deschide Excel → **Blank workbook** (Book1).
3. **Developer → Visual Basic**. Jos, în fereastra **Immediate** (dacă lipsește: View → Immediate Window), scrie pe rând, cu Enter după fiecare rând:

```
Workbooks("Registru_Central.xlam").Close False
Workbooks.Open "C:\Users\<utilizator>\Desktop\REG CENTRAL V3\Registru_Central.xlam": Workbooks("Book1").VBProject.VBComponents.Import "C:\Users\<utilizator>\Desktop\REG CENTRAL V3\modInstalare.bas"
Application.Run "Book1!InstaleazaRefactorizarea"
```

4. În fereastra care se deschide alege folderul **REG CENTRAL V3** → OK. Așteaptă mesajul „Gata” (aproximativ 20 de secunde) → OK.
5. În Visual Basic, clic pe **VBAProject (Registru_Central.xlam)** → **Debug → Compile VBAProject**. Dacă nu apare nicio eroare, instalarea e corectă. La eroare, notează modulul și rândul arătat și trimite-le.
6. În Immediate scrie `Workbooks("Registru_Central.xlam").Save` → Enter.
7. Închide Excel fără să salvezi Book1, apoi deschide asociația. Versiunea din dreapta jos trebuie să fie cea nouă.

Instalarea se face o singură dată pe sesiune Excel: dacă trebuie repetată, închide întâi Excel complet.

## 1.3 Fișier pentru o asociație nouă

1. În Tab 1 apasă **Asociație nouă**. Programul face un fișier nou și gol (din Sablon_Asociatie.xlsm, fără datele altor asociații) și îl deschide.
2. Completează tabul 1 Asociație (capitolul 3) și apasă **Salvează**. Fișierul primește singur numele asociației (de exemplu `ASOCIATIA DE PROPRIETARI 7 AB.xlsm`).

# 2. Ecranul principal și reguli generale

Formularul are 7 taburi, parcurse în ordine la o asociație nouă: Asociație → Structură → Proprietari → Contabilitate → Avizier → Personal → Documente.

- **Asociația în lucru** (jos, în mijloc): numele și CUI-ul asociației cu care lucrezi, doar pentru informare. Toate taburile arată datele ei. Altă asociație se alege din tabul 1. Asociație.
- **Starea taburilor:** verde = completat, portocaliu = următorul pas, albastru închis = tabul deschis.
- **Taburile 2 și 3 ascunse:** după completare, Structura și Proprietarii se ascund. Ca să le vezi din nou, deschide Tab 1 și apasă **Modifică date**.
- **Subtaburile** fiecărui tab sunt butoanele de pe al doilea rând.

**Reguli valabile peste tot**

- **Sume:** virgula și punctul sunt același lucru. 12,5 = 12.5, în orice căsuță.
- **Datele** se scriu zz.ll.aaaa; se acceptă și zz/ll/aaaa, zz,ll,aaaa sau zz-ll-aaaa (de exemplu 27,11,2026). **Calendar:** dublu clic (sau tasta F4) pe orice căsuță de dată deschide un calendar; săgețile < > schimbă luna, clic pe zi scrie data, **Azi** pune data de azi, **Închide** îl ascunde. Ziua de azi apare îngroșată, data din căsuță este marcată cu galben.
- **Lunile** apar în litere: Decembrie 2026 (nu 12.2026). Se acceptă și scris „12.2026”.
- **Mesajele** programului apar cu verde (reușit) sau roșu (de corectat), sub butoanele fiecărei pagini.
- **Ferestrele de întrebare** (confirmări, alegerea fișierului) au butoanele în română: OK, Anulează, Da, Nu, Deschide. Excel își păstrează limba lui în meniurile proprii (de exemplu în previzualizarea pentru tipărire), iar Windows în bara de sus a ferestrei de alegere a fișierului.

# 3. Tab 1 – Asociație

Aici introduci datele de identificare ale asociației; după salvare, tabul devine verde.

1. Scrie codul unic de înregistrare (CUI, fără „RO”) și apasă **Completează datele după codul unic de înregistrare**. Programul verifică cifra de control și preia denumirea, adresa, localitatea, județul și starea asociației.
2. Completează telefonul, emailul și observațiile.
3. Apasă **Salvează**.

**Alte butoane:** **Asociație nouă** (fișier nou, gol, pentru altă asociație), **Modifică date** (reafișează taburile Structură și Proprietari pentru modificări; tot atunci apare și **Șterge**, care șterge asociația selectată în listă).

Lista **Asociațiile din acest fișier** arată numărul, denumirea, codul unic, localitatea și numărul de proprietăți.

# 4. Tab 2 – Structură

Structura definește blocurile, scările, proprietățile, conducerea și contoarele generale; din ea programul creează singur lista de plată.

**Subtab Blocuri și scări**

1. **Blocurile:** scrie numele blocului (sau mai multe, separate prin virgulă) și apasă **Adaugă bloc**.
2. **Scările și proprietățile:** alege blocul, scrie numărul de scări, primul apartament, numărul de apartamente, spații comerciale și garaje / boxe, apoi **Adaugă scara**.
3. **Conducerea asociației:** președinte, administrator, cenzor și membrii comitetului executiv (nume + funcție, **Adaugă membru**). Pe documente apar doar cei care semnează actul respectiv. Pe rapoarte și registre semnăturile președintelui, cenzorului și administratorului stau pe același rând, în trei coloane: funcția, numele și locul pentru semnătură.
4. Apasă **Salvează**.

**Subtab Contoare generale** – contoarele furnizorilor (RAJA, RADET etc.)

1. Alege **tipul contorului** (Apa rece, Apa calda, Caldura, Energie electrica, Gaz sau un tip nou).
2. Bifează ce deservește: **Toată asociația** sau anumite scări (Bloc / Scară), spații comune, garaje.
3. Scrie seria / denumirea, unitatea de măsură și **indexul inițial** (de la furnizor).
4. Apasă **Adaugă**. Pentru modificări: selectezi contorul din listă, **Actualizează** sau **Șterge**.

Indexul nou al contoarelor generale se scrie lunar în Avizier → Citire index lunar (capitolul 7).

# 5. Tab 3 – Proprietari

Tabul are patru subtaburi: Date proprietari, Preluare solduri, Apometre și Import date.

**Date proprietari**

- **Sumarul de sus** (trei rânduri, se actualizează după fiecare **Salvează**, **Șterge** sau import): numărul de proprietăți, suprafețele, cotele-părți și câte sunt necompletate; apometrele și verificările lor; tipurile de încălzire – câte proprietăți sunt **Branșat**, **Debranșat**, **Parțial debranșat**, **Centrală proprie** și **Contract furnizor**. Dacă există, apar și cele fără tip de încălzire (**Necompletat**; la repartizarea încălzirii sunt tratate ca branșate) și garajele / boxele (fără încălzire).
- Alegi proprietatea din listă și completezi: nume, prenume, CNP, contact, suprafață utilă, SET, număr de camere, număr de persoane, tip încălzire (Branșat, Debranșat, Parțial debranșat, Centrală proprie, Contract furnizor), apoi **Salvează**.
- Cota parte indiviză se calculează singură (suprafața apartamentului / suprafața totală).
- **Următorul necompletat** sare la prima proprietate căreia îi lipsesc date și spune ce lipsește: nume, prenume, suprafață, camere, persoane (la spații comerciale și garaje doar nume și suprafață).
- La spații comerciale suprafața utilă este obligatorie; la garaje / boxe se poate lăsa goală (atunci garajul nu primește nimic din cheltuielile pe cotă-parte, doar curentul garajului, dacă e setat).

**Garaje și boxe construite după înființare**

1. Alege din listă apartamentul proprietarului garajului (sau boxei).
2. Apasă **Adaugă garaj / boxă**: se pregătește un garaj nou în același bloc și aceeași scară, cu numărul următor liber (G1, G2…; se poate schimba), cu proprietarul apartamentului și legat direct de acel apartament.
3. Completează suprafața utilă, dacă o știi (nu este obligatorie), apoi **Salvează**.

**Transfer garaj / boxă, proprietar nou** (sub formular, vizibil doar când e ales un garaj): alegi apartamentul noului proprietar; după confirmare, garajul trece pe numele lui și pe rândul apartamentului lui din listă, iar vechiul proprietar rămâne în foaia ISTORIC_PROPRIETARI. Varianta **Proprietar din afara asociației (rând separat în listă)** deschide fereastra Schimbă proprietarul.

**Garajele în lista de plată.** Garajul legat de un apartament nu are rând propriu: tot ce i s-a împărțit din facturi (inclusiv fondurile lunare și curentul garajului) se adună în coloana **Cheltuieli garaj / boxe** de pe rândul apartamentului și intră în totalul lui. Chitanța, restanța și penalizările sunt ale apartamentului. Un garaj fără apartament (proprietar din afara blocului) rămâne pe rând separat, cu suma în aceeași coloană. La un garaj vechi fără legătură, programul îl leagă de apartamentul cu același CNP (sau același nume) la **Salvează**. Coloana se completează la următorul **Întocmește Lista de Plată**; o listă făcută înainte rămâne cum era. Dacă un garaj avea sold dinainte, soldul rămâne pe garaj, se încasează în Încasări pe garaj și apare ca atenționare sub listă.

Numărul de garaje / boxe al scării din Structură se actualizează singur. Suprafața lui intră în suprafața totală, deci cotele-părți ale tuturor proprietăților se recalculează. Un garaj greșit se șterge cu **Șterge**.

**Vânzarea unei proprietăți (schimbarea proprietarului)**

1. Alege proprietatea din listă (apartament, spațiu comercial sau garaj / boxă) și apasă **Schimbă proprietarul**.
2. Fereastra arată proprietarul actual și datoriile la data de azi. Datoriile, penalizările și fondurile rămân la proprietate și apar pe listele următoare, pe numele noului proprietar.
3. Scrie data schimbării, actul (de exemplu contractul de vânzare-cumpărare, număr și dată) și datele noului proprietar. Dacă noul proprietar are deja altă proprietate în asociație, îl alegi din listă și datele se completează singure. La apartament poți schimba și numărul de persoane.
4. Apasă **Salvează schimbarea**. Vechiul proprietar, data, actul și datoriile din acel moment rămân în foaia ISTORIC_PROPRIETARI.

La vânzarea unui garaj, garajul trece singur pe apartamentul noului proprietar (cel de la care i-ai preluat datele sau cel cu același CNP / nume); dacă noul proprietar nu are apartament în asociație, garajul primește rând separat. La vânzarea unui apartament, programul spune ce garaje sunt legate de el; dacă vechiul proprietar le păstrează, le muți cu **Transfer garaj / boxă, proprietar nou**.

Dacă se schimbă și suprafața sau alte date, le modifici după aceea în formular și apeși **Salvează**.

**Preluare solduri** – sumele de la preluarea asociației

1. Alege **Luna soldurilor** = luna ultimei liste făcute înainte de program. Programul face prima listă pentru luna următoare.
2. Selectează apartamentul în tabel și completează: datoria lunii curente, restanța, penalitățile, fond rulment achitat / restant, fond reparații achitat / restant.
3. Apasă **Salvează soldurile**. Soldurile se blochează după generarea primei luni.

**Apometre**

- Alegi apartamentul sau proprietarul direct din fereastră și adaugi apometrele: loc (baie, bucătărie), tip (apa rece / apa calda), serie, data verificării, index inițial.
- Tabelul arată, pentru luna aleasă în **Luna citirii**: index vechi, index nou și consum.
- Seria e importantă la importul citirilor: după ea programul găsește apometrul (capitolul 7.6).

**Import date** – preia proprietarii dintr-o listă de plată Excel

1. Alegi fișierul și foaia; programul potrivește coloanele (nume și prenume, suprafață, SET, camere, persoane, restanță, datorie lună curentă, fonduri).
2. Numele complet se împarte singur: primul cuvânt = Nume, restul = Prenume.
3. **Previzualizează**, apoi **Importă**.

# 6. Tab 4 – Contabilitate

Contabilitatea are șase subtaburi; facturile introduse aici alimentează lista de plată a lunii.

| Subtab | Ce faci acolo |
| --- | --- |
| Registru furnizor | Furnizorii asociației, cu categoria fiecăruia. Lista **Arată furnizorii din categoria** filtrează tabelul. Dedesubt: **Raport facturi și plăți** – bifezi furnizorii (sau **Toți** / **Niciunul**), alegi Toată perioada sau Interval de date și apeși butonul; fiecare furnizor are pagina lui (sold la începutul perioadei, facturi, plăți, sold după fiecare operațiune, total, sold de plată), tipărită pe orizontală (landscape), potrivită pe lățimea paginii. Același raport îl dau și butoanele Fișa furnizorului / Fișele tuturor furnizorilor de la plata facturilor. |
| Facturi / Bon fiscal | În stânga înregistrezi facturile: furnizor, CUI, număr, dată, scadență, sumă, **Din care penalități (lei)** (doar dacă factura conține și penalități; restul sumei e consumul), categorie cheltuială implicită (poate rămâne „fără categorie”; se alege apoi la repartizare), observații (**Adaugă factura**, **Actualizează**, **Șterge**, **Formular gol**). Dacă furnizorul nu este în Registru furnizor, programul te avertizează și, la confirmare, îl adaugă în registru (cu CUI-ul și categoria facturii). Luna cheltuielilor este luna din data facturii. Același număr și aceeași dată ca o factură deja înregistrată sunt permise: programul întreabă și, la confirmare, o adaugă ca factură separată (cea existentă rămâne neschimbată). Clic pe o factură din lista din dreapta o încarcă în formular. În dreapta: tabelul facturilor neachitate; bifezi facturile și apeși **Pune plata pe facturile selectate**, care deschide opțiunile plății (dată, sumă, sursă, tip și număr document, observații, **Selectează toate / Deselectează / Selectează scadențele**, **Înregistrează plata**, **Renunță**). Dedesubt, **Corectează plățile facturii** (inclusiv ștergerea unei plăți). Fișa furnizorului se tipărește din Registru furnizor. Modul de repartizare și „Se aplică la” se aleg în Avizier → Facturi în curs de distribuire. |
| Emite chitanțe / Încasări | Alegi apartamentul, data și modalitatea (Numerar sau unul din conturile bancare ale asociației), apoi **Încasează**. Suma acoperă întâi cea mai veche datorie; surplusul devine avans. La numerar, **Emite și tipărește** salvează chitanța și deschide previzualizarea (apeși Print acolo); **Emite fără tipărire** doar o salvează. **Tipărește chitanța** rămâne pentru retipărire, iar **Anulează chitanța** pentru anulare. Formatul se alege în Setări contabile → Format tipărire chitanțe / dispoziții; implicit este **3 exemplare pe A4 orizontal** (aceeași chitanță de trei ori, una lângă alta, cu linie punctată de tăiere și „Exemplarul 1/2/3”; cu acest format dispozițiile se tipăresc pe A4). Celelalte formate (A4, A5, imprimantă termică) rămân disponibile; prin bancă nu se emite chitanță, ci scrii **Document bancă** (extras sau ordin de plată), care apare în registre. |
| Dispoziții de plată / încasare | Plățile și încasările asociației, depunerea și ridicarea de numerar, transferul între conturi și recuperarea de la debitori; butonul **Debitori** pentru situația debitorilor și scoaterea din evidență (vezi 6.5). |
| Registre contabile | Toate registrele contabile, pentru vizualizare și tipărire (vezi 6.2), și situația soldurilor activ / pasiv (vezi 6.3). Se actualizează singure la deschiderea ecranului. |
| Setări contabile | Conturile bancare (IBAN), perioada de grație și penalitățile (implicit 0 zile, 0,02 % pe zi; scadența se setează în Avizier → Setări listă de plată). Banii din casă, sumele din conturi la început și bilanțul de deschidere s-au mutat în Registre contabile → Situația soldurilor activ / pasiv (vezi 6.3 și 6.4); butonul **Deschide situația soldurilor >>** duce acolo. La **6. Seria și numărul chitanțelor** stabilești seria (litere, cifre, cratimă), primul număr și dacă numerotarea reîncepe în fiecare an (bifat implicit), apoi **Salvează seria**; dedesubt apare următoarea chitanță. Numărul este cel mai mare număr folosit în aceeași serie și perioadă plus 1, dar nu mai mic decât primul număr (pentru un chitanțier nou). Cu reluare anuală numărul arată „SERIE nr/an”, fără reluare „SERIE nr”. |

## 6.1 Cum se leagă încasările și plățile

Fiecare mișcare de bani are o **sursă**: casa (numerar) sau un cont bancar anume. Conturile se introduc în Contabilitate → Setări contabile (conturi bancare); contul colector nu se folosește.

| Operație | Unde | Ce se completează automat |
| --- | --- | --- |
| Încasare de la proprietar | Emite chitanțe / Încasări | Chitanța (numerar) sau documentul băncii, registrul de casă sau al contului ales, fondurile apartamentului, registrul-jurnal |
| Plata facturilor | Facturi / Bon fiscal | Plata pe fiecare factură bifată (cea mai veche întâi), registrul casei sau al contului ales, fișa furnizorului |
| Plată / încasare fără factură | Dispoziții de plată / încasare | Dispoziția de plată sau de încasare, registrul casei sau al contului |
| Depunere / ridicare numerar | Dispoziții, tip „Depunere în bancă” / „Ridicare din bancă” | Ieșire din casă și intrare în cont (sau invers), pe contul ales |
| Transfer între conturi | Dispoziții, tip „Transfer între conturi” | Ieșire din contul sursă, intrare în contul destinație |
| Plată din fondul de rulment / reparații | Dispoziții, „Din fond” + **Apartamentele care plătesc...** | Partea fiecărui apartament, după cota parte, scade din fondul lui |
| Factură cu mod „din fond de rulment / reparații” | Facturi / Bon fiscal: bifezi factura, apoi **Apartamentele care plătesc din fond...** | Plata facturii, iar partea fiecărui apartament scade din fondul lui |
| Restituire avans proprietar | Dispoziții, tip „Restituire avans proprietar” | Suma propusă este avansul apartamentului; avansul scade, banii ies din casă sau din cont |
| Restituire de la furnizor | Dispoziții, tip „Restituire de la furnizor” | Alegi factura sau nota de credit cu bani de primit înapoi; banii intră în casă sau în cont, factura nu mai are sold |

**Verificări:** nicio plată nu poate depăși soldul casei sau al contului ales la data plății; nici fondul de rulment, de reparații sau de penalizări nu poate ajunge pe minus. Transferul cere un cont destinație diferit de cel sursă.

**Tipul documentului la plata facturilor:** pentru casă – chitanță furnizor, bon fiscal, dispoziție de plată, stat de salarii, proces verbal, notă contabilă; pentru bancă – ordin de plată, extras de cont, notă contabilă. Numărul documentului se scrie separat.

**Apartamentele care plătesc din fond:** butonul apare la o plată din fondul de rulment sau de reparații fără proprietar ales, și la Facturi / Bon fiscal când bifezi o factură cu mod „din fond”. Bifezi apartamentele (toate, pe bloc, pe scară sau unul câte unul) și vezi imediat suma fiecăruia. Dacă nu alegi nimic, plata se împarte la toate apartamentele, după cota parte (la fel și pentru plățile mai vechi din fond).

**Nota de credit (factura storno):** la Contabilitate > Facturi / Bon fiscal poți scrie o sumă cu minus; programul cere confirmare și o înregistrează ca notă de credit. Banii de primit înapoi se încasează din Dispoziții, tip „Restituire de la furnizor”.

**Categoria facturii contează:** după ea se face repartizarea și comparația la importul valorilor. Categorii folosite la citiri: Apa rece, Apa calda, Caldura, **Citire apometre / repartitoare** (nouă în 3.11, pentru factura serviciului de citire).

**Scadența și penalitățile.** Scadența unei liste de plată = data afișării listei (ziua în care s-a repartizat luna) + zilele până la scadență din Avizier → Setări listă de plată. Penalitățile pornesc după scadență și perioada de grație. Pentru lunile preluate la deschidere, scadența este 1 al lunii următoare + zilele până la scadență.

**Restanță** înseamnă datorie cu scadența depășită. Lista restanțierilor, notificările și emailul de notificare arată separat restanța, penalitățile și lista curentă încă în termen, plus totalul datorat. **Notificările de restanță** se numerotează continuu în cursul anului și nu se emit pentru un apartament fără restanțe.

## 6.1a Import chitanțe din Excel sau CSV

În **Emite chitanțe / Încasări**, butonul **Importă chitanțe din fișier (Excel / CSV)** deschide un ecran ca la importul de proprietari:

1. **Alege fișierul**; programul alege foaia și rândul cu titluri (le poți schimba și apăsa **Recitește**).
2. **Potrivirea coloanelor**: apartament, nume plătitor, bloc, scară, data, numărul chitanței sau documentul băncii, suma totală și, dacă există, sumele pe întreținere, fond de rulment, fond de reparații, penalizări, modalitatea și observațiile. Ce nu există în fișier rămâne „nu există în fișier”. Programul ține minte potrivirea pentru importul următor.
3. Pentru rândurile fără coloană alegi **data** și **modalitatea** pentru tot fișierul, iar blocul și scara dacă nu sunt coloane.
4. **Previzualizează** arată fiecare rând cu apartamentul găsit, numărul, sumele și starea („se importă” sau motivul pentru care nu se importă). Apartamentul se caută după număr (și în texte ca „[Scara 7B A] Ap. 13 …”), bloc, scară și numele proprietarului (fără prefixe ca „[Propr]”).
5. **Apartament negăsit sau greșit**: selectezi rândul în listă, alegi dedesubt apartamentul și apeși **Atribuie**; rândul trece la „se importă (apartament ales de tine)”. Cu „(nu se importă)” lași rândul deoparte. Alegerile rămân cât lucrezi cu același fișier și aceeași foaie, și la întoarcerea la potrivirea coloanelor.
6. **Importă acum** trece chitanțele în registre, în ordinea datei.

Reguli: numărul din fișier se păstrează (seria se ia din text, de exemplu „CH 123”); chitanțele fără număr primesc numărul următor din seria din Setări contabile. Prin bancă este obligatoriu documentul băncii. Dacă fișierul are doar suma totală, ea acoperă întâi cea mai veche lună de întreținere datorată, iar ce rămâne devine avans; fondurile și penalizările se iau doar din coloanele lor. Nu se importă: apartament negăsit, sume greșite, dată în viitor sau în perioada blocată, chitanță sau încasare care există deja, număr repetat în fișier. Chitanțele importate nu se tipăresc automat; le poți tipări din lista chitanțelor apartamentului.

## 6.2 Registrele contabile: vizualizare și tipărire

În Contabilitate → **Registre contabile** registrele se actualizează automat când deschizi ecranul. Apeși butonul registrului dorit și se deschide fereastra lui, în care alegi:

- **Perioada:** Toată perioada, O lună (din lista **Luna**) sau Interval de date (**De la** – **Până la**, zz.ll.aaaa; data se poate alege și din calendar, cu dublu clic sau F4);
- **Contul bancar:** doar la Registrul de plăți și încasări – bancă;
- **Apartament (opțional):** doar la registrele care se pot filtra pe apartament (jurnal, unic, fondul de rulment, de reparații, de penalizări, plăți și încasări casă / bancă). Scrii numele proprietarului sau numărul apartamentului în căsuța de căutare și alegi din listă; primul rând, **(toate apartamentele)**, înseamnă toată asociația. Registrul-inventar, registrul sumelor speciale și registrul de casă cuprind mereu toată asociația, așa că fereastra lor nu are apartament.

Apeși **Previzualizează registrul** (sau dublu clic pe apartament); **Renunță** închide fereastra fără registru. Fiecare buton întocmește registrul pe formularul cu codul lui și deschide previzualizarea, de unde îl tipărești. Registrul are sold la începutul perioadei, totalul perioadei, sold final și semnăturile (președinte, cenzor, administrator).

| Buton | Ce conține |
| --- | --- |
| Registrul-jurnal (cod 14-1-1/A) | Toate încasările și plățile, cu coloane separate pentru numerar și bancă; la final soldul casei și al băncii la începutul și la sfârșitul perioadei. |
| Registrul-inventar (cod 14-1-2) | Inventarierea la sfârșitul perioadei alese (cel mult data de azi), pentru toată asociația. |
| Registrul unic de venituri și cheltuieli | Încasările (venituri) și plățile (cheltuieli) asociației, din casă și din bancă, cu rezultatul perioadei. Depunerile, ridicările de numerar și transferurile între conturi nu apar. |
| Registrul fondului de rulment (cod 14-6-25/a) / de reparații (cod 14-6-25/b) | Soldul preluat din fișa apartamentelor, încasările din chitanțe, plățile și restituirile din fond. Pentru un apartament: doar încasările și restituirile lui. |
| Registrul sumelor speciale (cod 14-6-25/c) | Încasările de la terți și plățile din sumele speciale; este al întregii asociații. |
| Registrul fondului de penalizări (cod 14-6-25/d) | Penalitățile încasate și cheltuielile din fond. |
| Registrul de casă (cod 14-4-7A) | O pagină pentru fiecare zi cu operațiuni de casă, în două exemplare: exemplarul 1 rămâne la casier, exemplarul 2 se predă la contabilitate cu actele de casă. Fiecare pagină are reportul din ziua precedentă, operațiunile, totalul zilei și soldul final. |
| Registru de plăți și încasări – casă / bancă | Registrul casei sau al contului bancar ales în fereastra registrului. Cu un apartament ales, se listează doar operațiunile lui, fără sold. |
| Actualizează toate registrele | Refă foile de lucru ale registrelor (CASA_, BANCA_, FOND_…, SUME_SPECIALE_). Ele sunt ascunse în fișierul asociației; registrele de tipărit sunt foile TIPAR_…. |

Sub registre, grupul **Situații și rapoarte contabile** (nu depind de perioada și de apartamentul alese deasupra):

| Buton | Ce conține |
| --- | --- |
| Raport semestrial venituri / cheltuieli | Veniturile și cheltuielile asociației pe semestrul curent. |
| Buget anual și execuție | Bugetul anului curent (completezi coloana B) și execuția lui. |
| Excedent / deficit (art. 74) | Rezultatul anului curent: încasări minus cheltuieli. |
| Situația soldurilor activ / pasiv (cod 14-6-30/d) | Vezi 6.3. |
| Plaja chitanțelor folosite (pe serii) | Un rând pentru fiecare serie și perioadă de numerotare (de la o reluare a numerotării la următoarea): de la ce număr și până la ce număr, câte chitanțe s-au emis, câte sunt anulate, numerele lipsă (nefolosite în program), prima și ultima emitere și suma încasată. Chitanțele emise înainte de versiunea 3.26 apar în seria CH, numerotate pe an. |

**Tipărirea este alb-negru:** la orice previzualizare sau tipărire programul scoate culorile de fundal și face tot textul negru, ca să fie vizibil la o imprimantă alb-negru.

Foile tipărite se păstrează în fișierul asociației (TIPAR_JURNAL_…, TIPAR_UNIC_…, TIPAR_REG_CASA_… etc.). Registrul-jurnal și registrul-inventar se fac doar de aici (nu mai sunt și în Documente).

## 6.3 Situația soldurilor elementelor de activ și de pasiv (14-6-30/d)

Se face din Contabilitate → **Registre contabile**: apeși **Situația soldurilor activ / pasiv (cod 14-6-30/d)** și se deschide fereastra situației, pe tot ecranul:

- sus: **Ziua** (scrii data zz.ll.aaaa sau dublu clic pentru calendar; la o dată completă situația se recalculează singură), **Verifică**, **Validează și blochează**, **Tipărește**, **Alte solduri de deschidere** (doar la bilanțul de deschidere), **Opțiuni...** și **Închide**; în dreapta scrie ce arată fereastra (bilanț de deschidere sau situația la ziua aleasă);
- la mijloc: formularul 14-6-30/d, cu **Activul** în stânga (rândurile 1–7) și **Pasivul** în dreapta (rândurile 1–6), totalurile și corelația (total partea I = total partea a II-a, sau diferența în roșu);
- clic pe un rând sau pe **Detalii...** arată jos, în dreapta, de unde vine suma (fiecare apartament, factură, cont sau dispoziție);
- jos, în stânga: **casa și fiecare cont bancar**, cu soldul din registre și o căsuță; jos, în dreapta: mesajele și ultima situație validată.

Fereastra are **două moduri, după Ziua**:

- **Ziua = prima zi a lunii de început** (sau o dată mai veche): **bilanțul de deschidere** (vezi 6.4). În căsuțe scrii banii din casă și suma din fiecare cont la început și apeși **Salvează casa și conturile**. Cât timp deschiderea nu este validată, fereastra se deschide singură aici.
- **Orice altă zi** (nu în viitor): **situația la acea zi**. Casa și conturile vin din registre; în căsuța fiecărui cont scrii **soldul din extrasul de cont**, iar coloana **Diferența** arată „egal” sau diferența față de registru.

**Tipărește** face foaia ACTIVPASIV_<asociație> cu formularul oficial și, de la pagina a doua, detaliile fiecărui rând. Dacă o cheie de control nu se verifică, apare un mesaj pe ecran cu cheile care nu se verifică (de exemplu „Total activ nu este egal cu total pasiv: diferența -100.00 lei”). Apoi programul întreabă **Tipărești și detaliile?**: **Da** = formularul și detaliile, **Nu** = doar formularul, pe o pagină, **Anulează** = fără tipărire (foaia rămâne deschisă). Formularul se tipărește pe orizontală (landscape), încadrat pe o pagină; cheile de control nu se tipăresc. Toate soldurile se iau **la data situației**.

**Opțiuni...** (setate pe asociație, implicit ambele bifate, ca în formularul oficial):

- **Include datoriile proprietarilor la fonduri și penalizările de încasat** în rubricile 4 activ și 1–4 pasiv. Debifat, ele nu apar deloc (rubricile 1–4 pasiv se numesc „Sold fond...”, nu „Sold și datorii”).
- **Include facturile nerepartizate și neachitate deloc** în rubricile 6 activ și 5 pasiv.

Opțiunile nu schimbă echilibrul: aceeași sumă iese și din activ, și din pasiv.

| Rând | De unde ia suma |
| --- | --- |
| Activ 1. Sold în casă | Soldul final din registrul de casă la data situației |
| Activ 2. Sold conturi la bănci | Soldurile registrelor de bancă, fiecare cont |
| Activ 3. Neachitat din lista curentă | Ce datorează proprietarii din ultima listă de plată emisă până la data situației |
| Activ 4. Restanțe | Întreținerea din lunile mai vechi, fondurile neachitate și penalizările calculate la data situației |
| Activ 5. Debitori | Bani de primit înapoi de la furnizori, plăți fără factură, diferențe negative de rotunjire |
| Activ 6. Acte de plată nerepartizate | Facturile care nu au intrat încă într-o listă de plată |
| Activ 7. Acte de plată din fonduri | Facturile cu mod „din fond” încă neplătite; și penalitățile din facturi, dacă Penalizări furnizor are modul „Din fond de penalizări” |
| Pasiv 1–2. Fond de rulment / reparații | „Sold și datorii”: banii din fond plus ce datorează proprietarii la fond |
| Pasiv 3. Sume speciale | Încasat de la terți minus plătit |
| Pasiv 4. Alte fonduri | Fondul de penalizări (încasate și de încasat), alte fonduri preluate și, pe rând separat, diferența la preluarea soldurilor |
| Pasiv 5. Furnizori | Facturile neachitate la data situației |
| Pasiv 6. Creditori diverși | Avansurile proprietarilor, diferențele pozitive de rotunjire, încasări fără destinație |

**Cheile de control** (verificate la fiecare calcul; cele care nu se verifică apar jos, în fereastră): total activ = total pasiv; rândul 1 = registrul de casă; casa și conturile nu sunt negative; banii din fonduri nu sunt negativi; soldurile de deschidere sunt validate.

**Validarea:** butonul **Validează și blochează** ia soldurile din extrase din căsuțele conturilor și validează doar dacă toate cheile de control se verifică și extrasele sunt egale cu registrele (altfel spune ce lipsește sau ce diferă). Situația validată se păstrează în foaia SITUATII_SOLDURI; dacă alegi din nou aceeași zi, căsuțele arată extrasele salvate.

**Atenție:** după validare, chitanțele, dispozițiile, plățile, facturile și listele cu data până la data situației **nu mai pot fi adăugate, modificate, anulate sau șterse**. O greșeală descoperită ulterior se corectează cu o operație cu dată mai nouă. Situația lunii se face automat și la repartizarea lunii (la sfârșitul lunii).

## 6.4 Soldurile de deschidere (bilanțul de deschidere)

Se fac o singură dată, la preluarea asociației, înainte de generarea primei luni. La deschidere Activul trebuie să fie egal cu Pasivul; fiecare sumă se pune pe rândul ei, doar dacă are o cauză dovedită.

1. **Setări contabile → 1. Conturi bancare (IBAN):** adaugi fiecare cont.
2. **Registre contabile → Situația soldurilor activ / pasiv**, cu **Ziua** = prima zi a lunii de început (fereastra se deschide singură așa până la validare): în căsuțele de jos scrii **banii din casă** și **suma din fiecare cont**, apoi **Salvează casa și conturile**.
3. **Proprietari → Preluare solduri:** alegi **Luna soldurilor** și completezi pe fiecare apartament datoria lunii curente, restanța (datorie și penalități), fondurile de rulment și de reparații (achitat și restant) și alte fonduri achitate; **Salvează soldurile**.
4. **Facturile furnizorilor neachitate la preluare:** le introduci în Contabilitate → **Facturi / Bon fiscal**, cu luna cheltuielilor dinaintea lunii de început. Programul le adună singur la Pasiv – Furnizori; le plătești apoi normal, din casă sau din bancă. Nu intră în listele de plată noi (au fost acoperite din listele vechi).
5. **Alte solduri de deschidere** (butonul de sus din fereastra situației, la bilanțul de deschidere): se deschide o fereastră cu sumele la nivelul asociației:
   - **Sume speciale (Pasiv)** – banii din venituri din părți comune; intră ca sold la început în registrul sumelor speciale;
   - **Fond de penalizări (Pasiv)** – intră ca sold la început în registrul fondului de penalizări;
   - **Debitori (Activ)** – fiecare debitor separat: nume, sumă și de ce datorează (**Salvează**, **Șterge**);
   - **Diferența la preluare** – suma, sensul și procesul-verbal de predare-primire (număr și dată). **Pasiv – bani în plus** apare ca rând separat în fiecare situație a soldurilor; **Activ – bani lipsă** devine debitorul „Lipsa la preluare”, care se recuperează sau se scoate din evidență ca orice debitor (vezi 6.5).

   Apeși **Salvează**; **Închide** o ascunde, iar grila arată bilanțul recalculat.
6. **Verifică:** grila arată bilanțul pe rubricile formularului: Activ 1 casa, 2 băncile, 4 restanțele (cu luna curentă și fondurile restante), 5 debitorii (+ bani lipsă); Pasiv 1–2 fondurile (achitat + restant), 3 sume speciale, 4 alte fonduri și fondul de penalizări (+ bani în plus), 5 furnizorii. Corelația trebuie să se verifice (diferența 0,00); clic pe un rând arată sumele pe apartamente.
7. **Validează și blochează** (salvează întâi căsuțele de casă și conturi): după validare, soldurile de deschidere, sumele din fereastră și operațiile cu data dinaintea lunii de început nu se mai pot adăuga sau modifica. **Tipărește** face și foaia bilanțului de deschidere. Pentru situațiile următoare schimbi **Ziua**.

## 6.5 Debitorii: recuperare și scoatere din evidență

Debitorii stau la Activ, rândul 5 al situației soldurilor, cu ce mai au de dat: suma de la preluare minus ce s-a recuperat minus ce s-a scos din evidență.

**Recuperarea banilor** (debitorul plătește, tot sau o parte): în Contabilitate → **Dispoziții de plată / încasare** alegi tipul **Recuperare de la debitor**, apoi debitorul din listă. Programul completează numele și suma rămasă (o poți micșora; nu poate fi mai mare). Alegi numerar sau contul și apeși **Emite dispoziția**. Contabil: casa sau banca cresc, debitorii scad; nu este venit și nici datorie, deci nu apare la creditori diverși. Dispoziția anulată readuce suma la debitor.

**Scoaterea din evidență** (suma nu se mai poate recupera): doar pe baza unei hotărâri a adunării generale. În Dispoziții apeși **Debitori: situație și scoatere din evidență >>**. Fereastra arată fiecare debitor (preluat, recuperat, scos din evidență, de recuperat). Selectezi debitorul, scrii data, suma, hotărârea adunării generale (număr și dată) și fondul din care se acoperă (fond de rulment, fond de reparații, fond de penalizări sau sume speciale), apoi **Scoate din evidență** și confirmi. Debitorul scade, iar fondul ales scade cu aceeași sumă (apare și în registrul fondului). Suma nu poate depăși ce mai are de dat debitorul și nici soldul fondului. **Anulează scoaterea selectată** o întoarce, dacă perioada nu e blocată.

# 7. Tab 5 – Avizier

Avizierul produce lista de plată a lunii, din facturi, citiri și setări.

**Luna cheltuielilor se alege într-un singur loc: Facturi în curs de distribuire.** În Liste și documente lunare, Citire index lunar și Trimitere email luna apare doar ca informare (căsuța galbenă) și urmează luna aleasă acolo; pentru altă lună te întorci în Facturi în curs de distribuire.

## 7.1 Facturi în curs de distribuire

Facturile se înregistrează și se modifică în Contabilitate → Facturi / Bon fiscal; aici le repartizezi. Alegi luna și vezi două tabele:

- **Facturi de repartizat** (stânga): furnizor și număr, sumă, categorie, mod de repartizare. Aici sunt facturile fără categorie și cele fără mod de repartizare stabilit care nu sunt încă în lista de plată.
- **Facturi repartizate** (dreapta): furnizor și număr, sumă, mod de repartizare și **În listă**: „Da” dacă factura apare în lista de plată a lunii, „NU, refă lista” dacă trebuie apăsat din nou **Întocmește Lista de Plată**. Modul luat din categorie apare cu „(implicit)”. Sub tabele apare și o atenționare cu roșu.

**Repartizarea unei facturi:** alegi factura din unul dintre tabele, apoi **Categorie cheltuială** (obligatorie; furnizorul fără categorie implicită o primește pe aceasta), **Mod repartizare (factura)** și **Se aplică la** – toată asociația, un bloc, o scară sau **Apartamente alese** (le bifezi în lista care apare dedesubt) – și apeși **Repartizează**. Modul ales (sau, dacă lași „implicit”, modul categoriei) se scrie pe factură, iar factura trece în Facturi repartizate, cu „NU, refă lista” până la următoarea **Întocmește Lista de Plată**. Factura aplicată pe apartamente alese se împarte doar lor; în listă apare „doar …”. O factură pusă pe categoria **Garaj / Boxă** se împarte în mod egal la garajele / boxele din zona aleasă (de exemplu o reparație a garajelor; cu Apartamente alese poți alege doar unele garaje).

**Anulează repartizarea:** alegi factura în Facturi repartizate și apeși butonul; după confirmare, factura revine în Facturi de repartizat (categoria rămâne). Dacă era în listă, iese din ea la următoarea **Întocmește Lista de Plată**. Repartizarea se poate schimba sau anula cât timp lista lunii nu intră într-o situație a soldurilor validată.

**Întocmește Lista de Plată** (cu **Data afișării listei**, implicit azi) împarte pe apartamente doar facturile din **Facturi repartizate**. Facturile din Facturi de repartizat nu intră în listă: programul le arată și te întreabă dacă întocmești lista fără ele; la **Nu**, lista rămâne neatinsă. Categoriile cu valori importate (7.6) intră direct cu valorile din fișier.

**Mod repartizare** (buton): în dreapta, categoriile cu modul aplicat; alegi o categorie, modul ei pentru asociație și apeși **Setează modul categoriei** (sau **Revino la modul implicit**). **Categorie nouă (doar pentru această asociație)**: scrii denumirea, alegi modul și apeși **Adaugă categoria**. La categoria **Garaj / Boxă** lista modurilor este cea a garajelor: **Nu folosește curent** (implicit), **Contor separat**, **Sumă fixă**, **Procent din factură** – cum plătesc toate garajele curentul (vezi 7.5a).

**Încălzire (pe tip)** – când alegi acest mod pe o categorie (în Mod repartizare), în stânga apare explicația cu datele asociației: factura se împarte pe mp (SET; unde lipsește, suprafața utilă) după tipul de încălzire din fișa apartamentului. Debranșații și parțial debranșații primesc procentul „coloane” din factură, împărțit lor pe mp; debranșații plătesc doar procentul lor din această parte, parțial debranșații toată partea. Branșații plătesc restul facturii pe mp. Cei cu centrală proprie plătesc procentul stabilit din costul pe mp al branșaților. Cei cu contract direct la furnizor nu plătesc. Procentele se setează în Avizier → Setări listă de plată.

**Data afișării listei** apare în antetul listei; din ea curge scadența (data afișării + zilele până la scadență) și, după scadență, penalitățile. O listă emisă într-o perioadă cu situația soldurilor validată nu se mai reface.

**Categorii** noi: Indemnizații (președinte, cenzor, comitet); Cheltuieli asociație (consumabile, transport, comision bancă); Penalizări furnizor (implicit **Restanțieri (pondere restanță)**).

**Facturi de penalități de la furnizori:** înregistrezi factura cu categoria Penalizări furnizor. Modul **Restanțieri (pondere restanță)** o împarte doar apartamentelor cu restanță scadentă la sfârșitul lunii cheltuielilor, proporțional cu restanța fiecăruia (exemplu: restanțe 300 și 100 lei, penalitate 40 lei → 30 și 10 lei). Apartamentele fără restanță nu plătesc nimic. Dacă nu există restanțieri, programul avertizează la Întocmește Lista de Plată.

**Factură cu consum și penalități pe același document** (de exemplu RAJA): o înregistrezi o singură dată, cu suma totală, și scrii în **Din care penalități (lei)** partea de penalități. În Avizier → Facturi în curs de distribuire factura apare pe două rânduri cu același număr: consumul (suma minus penalitățile, cu categoria facturii) și „(penalități)”, cu categoria **Penalizări furnizor**. Modul penalităților se alege doar din **Mod repartizare**, pe categoria Penalizări furnizor: **Restanțieri (pondere restanță)** (implicit) sau **Din fond de penalizări** – penalitățile se plătesc din fondul de penalizări și nu intră în lista de plată. La plată, suma achitată acoperă întâi penalitățile. La Furnizori (Pasiv 5) factura rămâne o singură datorie, cu suma totală.

**Coloane listă** arată toate coloanele care pot intra în lista de plată a lunii alese. Bifezi ce vrei să apară, apoi apeși din nou **Întocmește Lista de Plată**. Coloanele disponibile:

| Grup | Coloane |
| --- | --- |
| Apartament | Nr., Bloc, Scara, Apartament, Proprietar, Persoane, Cota parte (%) |
| Apă rece / apă caldă (mod Consum apă) | index vechi apometre, index nou apometre, citit apometre (mc), diferența repartizată (mc), total (mc), valoare (lei). Cu mai multe apometre de același tip, indexurile apar despărțite prin „ / ”. |
| Agent termic | total (mc), valoare (lei) |
| Încălzire pe tip | SET / suprafață (mp), tip încălzire, valoare (lei) |
| Alte categorii | valoarea în lei; apar și categoriile cu valori importate fără factură și majorările de fonduri |
| Totaluri | Cheltuieli garaj / boxe, Total cheltuieli lună, Restanță, Penalizări, Fonduri restante preluate, TOTAL DE PLATĂ |
| Fonduri (informativ) | Fond rulment achitat la început de lună, Fond rulment neachitat, Fond reparații achitat la început de lună, Fond reparații neachitat |

Coloanele de fonduri de la sfârșit sunt doar informative. Fondurile restante preluate la deschidere și ratele majorărilor intră în TOTAL DE PLATĂ. Rata unei majorări devine datorie când se emite lista lunii ei. „Neachitat” înseamnă restantul preluat la început plus majorările de fond încă neîncasate. Coloanele cu indexuri și cele de fonduri sunt debifate la început; le bifezi când vrei să apară. Cu **Grup** poți aduna mai multe coloane de valoare într-una singură.

## 7.2 Liste și documente lunare

Lista de plată, explicațiile listei (fișa de calcul), centralizatorul facturilor lunii și celelalte documente lunare, gata de tipărit. Bifezi documentele și apeși **Vizualizează** sau **Tipărește**; dacă luna nu e încă repartizată, programul o repartizează singur. Butonul **Întocmește Lista de Plată** este doar în Facturi în curs de distribuire. Documentele poartă aceleași nume ca în Documente și Registre contabile: Situația soldurilor activ / pasiv (cod 14-6-30/d), Buget anual și execuție, Raport semestrial venituri / cheltuieli.

## 7.3 Majorări de fonduri

Sumă fixă pe apartament, după numărul de camere (și spații comerciale). Alegi fondul, scopul, hotărârea adunării generale, prima lună de plată și numărul de rate, apoi **Salvează majorarea**.

## 7.4 Citire index lunar

Luna cheltuielilor este cea aleasă în Facturi în curs de distribuire (afișată în căsuța galbenă). Pagina are trei butoane și, dedesubt, contoarele generale.

**Citire index apartamente** – formular apartament cu apartament

1. Alegi apartamentul din listă sau mergi cu **Anterior** / **Următorul** / **Următorul necompletat**.
2. Pentru fiecare apometru: indexul vechi apare singur, scrii **indexul nou**; consumul se calculează. Fără apometre: scrii consumul direct, în mc, la apă rece și apă caldă.
3. Bifa **Nelocuit**, dacă e cazul.
4. **Salvează și treci la următorul** (sau tasta Enter).
5. Rândul de jos arată mereu câte apartamente sunt necompletate și care.
6. **Paușal** pentru necompletate: numărul de persoane × 5,1 mc apă rece și × 6,3 mc apă caldă (valori modificabile). **Aplică paușalul la necompletate** le completează pe toate odată, după confirmare.
7. **Închide citirea** salvează citirile; dacă mai sunt apartamente necompletate, programul te avertizează.

**Apartament nelocuit:** nu e cerut la completare și nu primește paușal. Fără citiri are consum 0. Dacă primește sau nu diferența de apă stabilești în Setări listă de plată. Bifa rămâne valabilă și în lunile următoare, până o debifezi.

**Contoare generale** – câte un tab pentru fiecare contor din Structură

1. Indexul anterior vine din luna trecută sau din indexul inițial.
2. Scrii **indexul nou** după care facturează furnizorul și apeși **Salvează indexul contorului**.
3. Programul arată consumul contorului, suma consumurilor apartamentelor din zona lui și **diferența** (mc și %), plus istoricul pe ultimele 12 luni.
4. Un index nou mai mic decât cel anterior e refuzat.

## 7.5 Setări listă de plată

Sub-tab în Avizier (înainte era un buton în Citire index lunar). Alegi sus luna de la care se aplică setările. Setările se aplică din luna aleasă și în toate lunile următoare, până le schimbi.

| Setare | Valori |
| --- | --- |
| Mod de împărțire a diferenței, apă rece și apă caldă (separat) | Pe persoană, Pe apartament (egal), Proporțional cu consumul, Cota parte indiviză, Suprafață utilă, SET (energo-termică), Număr de camere |
| Primește diferența: apartamentul cu consum zero / cu zero persoane / nelocuit | Bifat = da |
| % din costul încălzirii plătit de debranșați | 0–100 |
| % din cost pentru debranșați și coloane (la parțial debranșat = coloane) | 0–100 |
| % din costul pe mp al celor branșați plătit de cei cu centrală proprie | 0–100 (0 = nu plătesc) |

Exemplu centrala proprie: la 25 %, dacă un branșat plătește 4 lei/mp, un apartament de 50 mp cu centrală proprie plătește 50 × 1 = 50 lei. Restul facturii se împarte la branșați.

Tot aici, pentru toate lunile (nu doar din luna aleasă):

| Setare | Valori |
| --- | --- |
| Zile până la scadență | 1–120 (implicit 15); scadența = data afișării listei + aceste zile |
| Afișare după ultima factură / Contestare după afișare (zile) | termenele legale (implicit 5 și 10), tipărite pe centralizator |
| Program de încasare | text tipărit sus pe lista de plată și pe centralizator (gol = nu se tipărește) |
| Cheltuieli Garaj / Boxă: sumă fixă pe garaj, procent din factură, hotărârea adunării generale | vezi 7.5a |

Toate se salvează cu **Salvează setările**.

## 7.5a Cheltuieli Garaj / Boxă

Pentru garajele și boxele (tipul **Garaj / boxă**). Cum plătesc curentul asociației se alege o singură dată, pentru toate garajele, în **Facturi în curs de distribuire → Mod repartizare**, la categoria **Garaj / Boxă**. Suma fixă, procentul și hotărârea adunării generale se scriu în **Avizier → Setări listă de plată → Cheltuieli Garaj / Boxă**.

| Mod (categoria Garaj / Boxă) | Ce plătește lunar fiecare garaj |
| --- | --- |
| Nu folosește curent | nimic din factura de curent (implicit) |
| Contor separat | kWh citiți la garaj × prețul pe kWh (suma facturii de curent / consumul contorului general de energie electrică din aceeași lună) |
| Sumă fixă | suma fixă pe garaj din Setări listă de plată (hotărâtă de adunarea generală) |
| Procent din factură | procentul din Setări listă de plată, din factura de curent, împărțit în mod egal la toate garajele |

Se aplică facturilor cu categoria **Energie electrică spații comune**. Factura se înregistrează o singură dată, ca de obicei. În Avizier → Facturi în curs de distribuire apare un rând separat, cu același număr, categoria **Garaj / Boxă** și modul „Pe garaje / boxe”; restul facturii se împarte normal, după modul categoriei. Dacă luna are mai multe facturi de curent pentru aceeași zonă, prețul și procentul se calculează pe totalul lor. La Furnizori factura rămâne o singură datorie. În lista de plată suma fiecărui garaj intră în coloana **Cheltuieli garaj / boxe** a apartamentului de care ține (vezi capitolul 5).

Pentru garajele cu contor, indexul se scrie lunar în **Citire index lunar → tabul Contoare garaje** (index anterior, index nou, **Salvează indexul garajului**); tabul apare doar dacă există cel puțin un garaj cu contor separat. Tot acolo vezi consumul, prețul pe kWh și suma fiecărui garaj. Prețul pe kWh are nevoie și de indexul contorului general de energie electrică din aceeași lună.

**Întocmește Lista de Plată se oprește**, cu mesaj, dacă un garaj cu contor nu are indexul lunii, dacă lipsește consumul contorului general de energie electrică, dacă suma fixă sau procentul nu sunt setate, dacă o factură pusă pe Garaj / Boxă nu are garaje la care să se aplice sau dacă partea garajelor depășește factura de curent (de exemplu un index greșit). Același avertisment apare cu roșu în Facturi în curs de distribuire.

## 7.6 Import citiri și valori

Butonul **Importă citiri** preia fișierul de la firma de citire (de exemplu DECOR PRESS).

1. **Alege fișierul...** Programul găsește singur foaia cu tabelul și rândul cu titluri (și titluri pe două rânduri). Le poți schimba și apăsa **Recitește**.
2. Verifică potrivirea celor 14 coloane. Ce nu există în fișier rămâne „nu există în fișier”. Fără coloană de bloc / scară, le poți scrie în căsuțele de jos.
3. **Previzualizează**: pentru fiecare rând vezi apartamentul găsit sau NEGĂSIT. Rândul de totaluri se sare. Când același număr de apartament apare pe mai multe scări, decide numele proprietarului.
4. **Apartament negăsit sau greșit**: selectezi rândul, alegi dedesubt apartamentul și apeși **Atribuie** (sau „(nu se importă)” ca să lași rândul deoparte).
5. **Importă**.

**Ce se importă**

| Ce conține fișierul | Ce face programul |
| --- | --- |
| Un rând pe apometru (tip, serie, index nou, consum) | Găsește apometrul după serie și îi actualizează indexul nou |
| Consum pe apartament, apartament cu un singur apometru de acel tip | Index nou = index vechi + consum |
| Consum pe apartament, apartament cu mai multe apometre de același tip | Consumul rămâne pe apartament; mesaj că indexurile rămân de completat |
| Valori în lei: apă rece, apă caldă, căldură (repartitoare / citire la distanță), serviciu citire | Intră direct în lista de plată a fiecărui apartament, în locul repartizării facturii |

**Comparația cu facturile:** la valori în lei, o fereastră arată pe fiecare categorie totalul importat față de factura lunii (cu furnizorul): **EGALE** sau **DIFERITE**, cu diferența, plus totalul apă rece + caldă. **Da** folosești valorile importate, **Nu** anulezi importul. Diferența apare și la atenționările listei. Pentru comparație, factura trebuie trecută la categoria potrivită (capitolul 6).

## 7.7 Trimitere email

Trimite documentele lunii prin email (SMTP).

# 8. Tab 8 – Importuri

Un singur loc pentru toate importurile din fișiere externe. Fiecare import arată întâi o previzualizare cu starea fiecărui rând (se importă / motivul pentru care nu se importă); nimic nu se scrie până nu apeși **Importă acum**. Potrivirea coloanelor se ține minte pentru importul următor.

- **Proprietari și solduri de început**, **Citiri apometre și valori**, **Chitanțe / încasări** deschid importurile din ecranele lor (3. Proprietari → Import date, Avizier → Citire index lunar, Contabilitate → Emite chitanțe / Încasări); butoanele din acele ecrane rămân.
- **Facturi furnizori**: din Excel / CSV (potrivirea coloanelor: furnizor, CUI, număr, dată, scadență, sumă, categorie, observații) sau din fișiere XML e-Factura descărcate din SPV și dezarhivate (poți alege mai multe odată; fișierele de semnătură sunt sărite). Furnizorul se găsește după CUI sau denumire; dacă nu există, se adaugă în Registru furnizor cu CUI-ul din fișier. Fără scadență: data facturii plus zilele alese; fără categorie: categoria implicită a furnizorului sau cea aleasă. Luna cheltuielilor este luna datei facturii. Nu se importă: factura care există deja (același furnizor, număr și dată), data în viitor sau în perioada blocată, categoriile plătite din fond (le introduci manual). Nota de credit (suma negativă) se importă cu minus. Facturile din PDF nu se importă; le introduci manual.
- **Extras bancar**: exportul din bancă (Excel / CSV), cu data, suma (o coloană cu semn sau două coloane intrări / ieșiri), detalii, plătitor / beneficiar, CUI sau cont, referință. Alegi contul bancar al extrasului. Intrările devin încasări prin bancă pe apartamente, găsite după numărul apartamentului din detalii (ap 12, bl 7A, sc B) și după numele proprietarului; suma acoperă întâi cea mai veche lună datorată, ce rămâne devine avans. Ieșirile devin plăți pe facturile furnizorilor: furnizorul după CUI sau denumire (și cu puncte, ex. R.A.J.A.), factura după numărul ei din detalii, după suma unei facturi sau suma tuturor facturilor neachitate. În previzualizare selectezi o tranzacție nepotrivită, alegi dedesubt apartamentul sau factura și apeși **Atribuie** (sau „nu se importă”). Comisioanele bancare nu se importă: le înregistrezi ca bon fiscal. Tranzacțiile importate deja nu se importă a doua oară; plata se sare dacă soldul contului la data ei nu ajunge.

- **Facturi direct din SPV (ANAF e-Factura)**: descarcă facturile primite în Spațiul Privat Virtual pe CUI-ul asociației în lucru și le trece prin importul de facturi XML (aceeași previzualizare). Pașii:
  1. **O singură dată, pe anaf.ro:** Servicii online → Înregistrare pentru API-uri (profil OAuth), autentificare cu tokenul, serviciul E-Factura, Callback URL `https://localhost/anaf` (sau altă adresă https, aceeași ca în program). Copiezi în program **Client ID** și **Client Secret** și apeși **Salvează**.
  2. **O singură dată, autorizarea:** **Deschide pagina ANAF de autentificare**, alegi certificatul; browserul ajunge pe o pagină care nu se deschide (normal). Copiezi toată adresa din bara de adrese (conține `code=...`), o lipești în program și apeși **Obține accesul** în cel mult 60 de secunde. Accesul ține 90 de zile și se reînnoiește singur până la un an; după aceea refaci pasul.
  3. **Oricând:** alegi numărul de zile (1–60; ANAF păstrează mesajele 60 de zile) și apeși **Descarcă și previzualizează**. Facturile descărcate deja nu se mai cer de la ANAF.

  Certificatul tău vede doar CUI-urile pentru care ai drept în SPV (reprezentant / împuternicit). Datele de acces și arhivele descărcate stau doar pe acest calculator, în `%APPDATA%\RegistruCentral`, nu în fișierele asociațiilor. Accesul dat de ANAF acoperă tot serviciul e-Factura (și trimiterea de facturi); programul doar descarcă.

# 9. Tab 6 – Personal și Tab 7 – Documente

**Personal:** angajații asociației, pontajul lunar, statul de plată, contractele (de muncă cu fișa postului, de mandat pentru membrii aleși), registrul contractelor și adeverințele.

**Documente:** documentele asociației generate din datele introduse (fișe, rapoarte, procese-verbale etc.). Pe fiecare document apar doar persoanele care au dreptul să îl semneze. Fiecare buton face foaia documentului și deschide previzualizarea; de acolo tipărești. Butoanele sunt așezate pe trei coloane:

- **Apartament** (stânga): **Fișa apartamentului**, **Penalizări – explicație pe apartament**, **Fișa apometre**.
- **Restanțe** (mijloc): **Lista restanțierilor**, **Centralizator restanțe**, **Notificare de restanță – un apartament**, **Notificări – toți restanțierii**.
- **Alte documente** (dreapta): recuperare creanțe, adeverință lipsă datorii, termene legale, conducere și corespondență, proces-verbal de predare-primire.

**Fișa apometre:** alegi apartamentul în fereastră și primești, pentru fiecare apometru montat (denumire, tip, serie), istoricul lunar: luna, indexul vechi, indexul nou și consumul, cu totalul consumului. Indexul vechi este cel scris la citire; dacă lipsește, se ia indexul nou al lunii anterioare (prima lună: indexul inițial al apometrului).

**Alegerea apartamentului:** **Fișa apartamentului**, **Fișa apometre**, **Notificare de restanță – un apartament** și **Adeverință lipsă datorii (art. 33)** deschid fiecare fereastra lor, în care alegi apartamentul fără să schimbi tabul. Scrii în căsuța de căutare numele proprietarului (sau o parte din el) ori numărul apartamentului, iar lista se filtrează pe loc; dublu clic pe apartament sau butonul **Previzualizează …** face documentul. La notificări (un apartament sau **Notificări – toți restanțierii**) tot în fereastră scrii **Termenul de plată în notificare (zile)**; programul îl ține minte pentru asociație. **Renunță** închide fereastra.

Rapoartele strict contabile (raportul semestrial, bugetul și execuția, excedentul / deficitul, plaja chitanțelor) sunt în Contabilitate → Registre contabile (vezi 6.2).

Aceste două taburi vor fi detaliate pe măsură ce lucrăm la ele.

# 10. Probleme frecvente și soluții

| Problema | Soluția |
| --- | --- |
| „Is not supported in Protected View” sau formularul nu pornește | Folderul REG CENTRAL V3 trebuie să fie Trusted Location: Excel → File → Options → Trust Center → Trusted Locations. Apoi Enable Content. |
| Excel nu pornește: lipsește AppvIsvSubsystems64.dll | Antivirusul a șters fișiere Office. Reparați Office (Apps → Microsoft Office → Modify → Quick Repair) sau refaceți legăturile lipsă. |
| Nu știu dacă am ultima versiune | Versiunea apare în dreapta jos, sub Închide, și în titlul ferestrei. |
| Tabul Contabilitate nu apare după completarea proprietarilor | Rezolvat în 3.4: taburile se actualizează imediat după salvare. |
| Importul găsește apartamentul greșit sau NEGĂSIT | Verifică coloana Apartament; la mai multe blocuri sau scări alege coloanele Bloc / Scară sau scrie-le în căsuțele de sub ele. |
| La import, apometrul nu e găsit după serie | Trece seria apometrului în Proprietari → Apometre, exact ca în fișierul firmei de citire. |
| Totalul importat diferă de factură | Verifică categoria facturii în Contabilitate. Diferența poate fi reală (de exemplu apa rece pentru prepararea apei calde, facturată de RAJA și inclusă de firma de citire la apa caldă). |

# 11. Istoricul versiunilor

| Versiune | Data | Ce s-a schimbat |
| --- | --- | --- |
| 3.56 | 03.12.2026 | Contabilitate: Situația soldurilor activ / pasiv are fereastră pe ecran, în Registre contabile: Ziua, grila Activ / Pasiv cu Detalii... pe fiecare rând, totaluri și corelație, căsuțe pentru casă și conturi, Verifică, Validează și blochează, Tipărește, Opțiuni. Cu Ziua = prima zi a lunii de început arată bilanțul de deschidere (casa și conturile se scriu aici, Alte solduri de deschidere, validare); la altă zi, soldurile din extrase se scriu în căsuțe în loc de ferestre de întrebare. Punctele 2 și 4 din Setări contabile s-au mutat aici. |
| 3.55 | 03.12.2026 | Proprietari: sumarul de sus are un rând nou cu tipurile de încălzire (câte proprietăți sunt branșate, debranșate, parțial debranșate, cu centrală proprie, cu contract furnizor), actualizat după fiecare salvare. |
| 3.54 | 28.11.2026 | Documente: butoanele pe trei coloane (Apartament, Restanțe, Alte documente); document nou **Fișa apometre** (istoricul indexurilor fiecărui apometru al apartamentului); butonul „Înapoi la Contabilitate” a fost scos. |
| 3.53 | 28.11.2026 | Butonul **Întocmește Lista de Plată** (fost Repartizează luna); în listă intră doar facturile repartizate; **Anulează repartizarea** pentru factura aleasă. Categoria nouă **Garaj / Boxă**: modul ei (cum plătesc garajele curentul) e același pentru toate garajele; facturile puse pe ea se împart egal la garaje. Setări listă de plată primește zilele până la scadență, termenele legale, programul de încasare și Cheltuieli Garaj / Boxă (sumă fixă, procent, hotărâre); Setări contabile le pierde (secțiunile renumerotate). |
| 3.52 | 28.11.2026 | Facturi în curs de distribuire: două tabele, **Facturi de repartizat** și **Facturi repartizate** (cu „În listă”: Da / NU, refă lista); categoria, modul și „Se aplică la” se aleg aici, cu butonul **Repartizează**. Mod repartizare păstrează doar modurile pe categorie, Curent garaje / boxe și programul de încasare. Repartizează luna se oprește înainte de orice întrebare dacă o factură nu are categorie. |
| 3.51 | 28.11.2026 | Proprietari: **Adaugă garaj / boxă** pornește de la apartamentul ales și leagă garajul direct de el; suprafața garajului nu mai este obligatorie; **Transfer garaj / boxă, proprietar nou** mută garajul pe alt apartament. Coloana **Nume proprietar** pe un singur rând. **Curent garaje / boxe** s-a mutat în Avizier → Mod repartizare. Mesaj „Repartizare oprită” când o factură nu are categorie; categoria se poate alege și în perioadă validată. |
| 3.50 | 28.11.2026 | Garajele / boxele nu mai au rând propriu în lista de plată: cheltuielile lor intră în coloana nouă **Cheltuieli garaj / boxe** de pe rândul apartamentului proprietarului (Proprietari → **Aparține apartamentului**); un garaj fără apartament rămâne pe rând separat. |
| 3.49 | 27.11.2026 | Proprietari: **Adaugă garaj / boxă** (pentru garaje construite după înființare), **Schimbă proprietarul** (vânzare, cu istoric în ISTORIC_PROPRIETARI) și **Preia proprietarul de la alta proprietate**. Setarea curentului garajelor se mută din Avizier → Setări listă de plată în Proprietari → **Curent garaje / boxe >>**. |
| 3.48 | 27.11.2026 | Semnăturile președintelui, cenzorului și administratorului apar pe același rând, în trei coloane, în toate rapoartele și registrele (registre contabile, liste, centralizatoare, fișa apartamentului, adeverința, inventarul, bugetul, plaja chitanțelor, pontajul, statul de plată, fișa furnizorului). |
| 3.47 | 27.11.2026 | Toate ferestrele de mesaj, de întrebare și de alegere a fișierului au butoanele în română: OK, Anulează, Da, Nu, Deschide; la alegerea fișierului și eticheta Fișier. Textele rămase în engleză au fost traduse (clic, Stare). |
| 3.46 | 27.11.2026 | Registre contabile: fiecare registru deschide o fereastră cu perioada, contul bancar (la registrul băncii) și apartamentul cu căutare după nume sau număr (doar la registrele care se pot filtra pe apartament); selecțiile nu mai stau deasupra butoanelor. |
| 3.45 | 27.11.2026 | Documente: fișa, notificarea și adeverința deschid fiecare o fereastră în care alegi apartamentul, cu căutare după nume sau număr; termenul de plată al notificărilor se scrie în fereastra notificării și se ține minte pe asociație. |
| 3.44 | 27.11.2026 | Calendar la căsuțele de dată: dublu clic sau F4 deschide calendarul. Datele se pot scrie și zz/ll/aaaa, zz,ll,aaaa sau zz-ll-aaaa. |
| 3.43 | 27.11.2026 | Verificarea textelor: fără abrevieri în mesaje și documente (de exemplu, bloc / scara / apartament, maximum, punctul 4), datele se scriu peste tot zz.ll.aaaa, Retipărește în loc de Reimprimă, Salariu brut, formatul de tipărire „3 exemplare pe A4 orizontal”; etichete și butoane lărgite sau scurtate ca să nu fie tăiate. |
| 3.42 | 27.11.2026 | Curent folosit de garaje / boxe: contor separat, sumă fixă sau procent din factură (Setări listă de plată → Curent garaje, Citire index lunar → Contoare garaje); partea garajelor apare separat în Avizier. |
| 3.41 | 27.11.2026 | Avizier: luna cheltuielilor se alege doar în Facturi în curs de distribuire; în Liste și documente lunare, Citire index lunar și Trimitere email apare doar ca informare. |
| 3.40 | 27.11.2026 | Facturi / Bon fiscal: câmpul „Din care penalități (lei)” – o factură cu consum și penalități se înregistrează o singură dată; penalitățile apar separat în Avizier, cu categoria Penalizări furnizor. Mod repartizare nou: „Din fond de penalizări”. |
| 3.39 | 27.11.2026 | Închide salvează și închide doar asociația și Registrul central (celelalte fișiere Excel rămân deschise). Texte fără prescurtări pe ecrane (Scara, Apartament, Număr, Întreținere, Fond rulment, Fond reparații, Penalizări, Actualizează etc.). Ecranul se redesenează la schimbarea taburilor și subtaburilor, fără urme ale ecranului anterior. |
| 3.38 | 27.11.2026 | Avizier → Facturi în curs de distribuire: coloana Mod repartizare; facturile fără mod stabilit apar ca NESTABILIT, cu atenționare cu roșu sub listă și întrebare înainte de Repartizează luna. |
| 3.37 | 27.11.2026 | Raportul semestrial venituri / cheltuieli, Bugetul anual și execuția, Excedent / deficit și Plaja chitanțelor folosite se mută din Documente în Contabilitate → Registre contabile, grupul Situații și rapoarte contabile; butoanele rămase în Documente sunt reașezate, cu texte complete. |
| 3.36 | 26.11.2026 | Asociația în lucru se afișează jos, în mijloc, doar pentru informare (fără listă de alegere); altă asociație se alege din tabul 1. Asociație. |
| 3.35 | 26.11.2026 | Situația soldurilor activ / pasiv: formularul pe orizontală (landscape), încadrat pe o pagină; cheile de control nu se mai tipăresc, apar pe ecran doar dacă nu se verifică; întrebare dacă se tipăresc și detaliile. Toate tipăririle sunt alb-negru (fără culori de fundal, text negru). |
| 3.34 | 26.11.2026 | Debitori: mai mulți, fiecare cu numele, suma și motivul; dispoziție de tip **Recuperare de la debitor** (casa sau banca cresc, debitorul scade); **Scoatere din evidență** cu hotărârea adunării generale, acoperită dintr-un fond ales, cu anulare; „bani lipsă la preluare” devine debitor; în situația soldurilor fiecare debitor apare cu ce mai are de dat. |
| 3.33 | 26.11.2026 | Setări contabile → Bilanț de deschidere → **Alte solduri de deschidere**: facturile furnizorilor neachitate la preluare (din Facturi, adunate automat), sume speciale, fond de penalizări, debitori și diferența la preluare (cu procesul-verbal); toate intră în verificarea deschiderii și în situația soldurilor. După validarea deschiderii nu se mai pot introduce operații cu data dinaintea lunii de început. |
| 3.32 | 26.11.2026 | Atenționarea „Încasări în numerar nedepuse în cont” nu mai poate depăși soldul casei la sfârșitul zilei precedente (scade și plățile făcute din casă). |
| 3.31 | 26.11.2026 | Contabilitate: „Registre plăți și încasări” devine „Registre contabile” și primește butonul Situația soldurilor activ / pasiv (cod 14-6-30/d), mutat din Documente; data situației și validarea apar într-o fereastră care se deschide doar la apăsarea butonului. |
| 3.30 | 26.11.2026 | Importul de chitanțe și importul de citiri: apartamentul negăsit (sau greșit) se alege din listă în previzualizare, cu **Atribuie**; datele de forma „24 Nov 26” se înțeleg; numărul apartamentului se ia și din texte ca „Ap. 13”, iar numele fără prefixe ca „[Propr]”. |
| 3.29 | 25.11.2026 | 8. Importuri: facturi direct din SPV (ANAF e-Factura), cu autorizare OAuth o singură dată cu certificatul calificat. |
| 3.28 | 25.11.2026 | Tab nou 8. Importuri (toate importurile; nou: facturi furnizori din Excel / CSV sau XML e-Factura, extras bancar cu potrivire automată și atribuire); Avizier: „Facturi lunare” devine „Facturi în curs de distribuire”, „Setări listă de plată” devine sub-tab. |
| 3.27 | 25.11.2026 | Import chitanțe din Excel sau CSV (Emite chitanțe / Încasări); în fereastra Încasează: Emite și tipărește / Emite fără tipărire. |
| 3.26 | 25.11.2026 | Seria și primul număr al chitanțelor, cu reluare anuală, în Setări contabile; raport „Plaja chitanțelor folosite” în Documente. |
| 3.25 | 25.11.2026 | Chitanța se tipărește (previzualizare) imediat la emitere; format nou implicit: 3 exemplare ale chitanței pe A4 landscape. |
| 3.24 | 25.11.2026 | Facturi / Bon fiscal: tabel mărit, luna cheltuielilor = luna din data facturii, opțiunile plății se deschid din Pune plata, Corectează plățile sub el, butoanele Fișa furnizor și Înapoi la încasări eliminate; facturi de penalități împărțite restanțierilor după ponderea restanței; factură cu același număr și dată se adaugă separat, după confirmare. |
| 3.23 | 25.11.2026 | Categoria cheltuielii poate lipsi la înregistrare (Facturi / Bon fiscal, Registru furnizor) și se alege pe factură în Mod repartizare; explicația modului Încălzire (pe tip) cu procentele asociației. |
| 3.22 | 25.11.2026 | Categoria nouă e doar a asociației curente și se creează din Mod repartizare; modul și „Se aplică la” se aleg pe fiecare factură în Mod repartizare, inclusiv apartamente alese individual; furnizor necunoscut pe factură: avertizare și adăugare în registru; etichetă „Categorie cheltuială implicită”. |
| 3.21 | 25.11.2026 | Înregistrarea facturilor s-a mutat în Contabilitate → Facturi / Bon fiscal (formular în stânga, plata în dreapta); Avizier → Facturi lunare arată facturile lunii doar pentru consultare; categorie nouă cu mod de repartizare implicit, pentru toate asociațiile. |
| 3.20 | 25.11.2026 | Registru furnizor: raport facturi și plăți pentru furnizorii bifați, pe toată perioada sau pe un interval, câte o pagină pe furnizor, landscape, potrivit pe lățimea paginii. |
| 3.19 | 24.11.2026 | Fără dubluri: Registru-jurnal, Registru-inventar și „Registre plăți și încasări / fonduri” au ieșit din Documente (sunt în Contabilitate → Registre); „Repartizează luna” e doar în Facturi lunare; documentele lunare au aceleași nume ca în Documente; foaia JURNAL_ nu se mai face; foile de lucru ale registrelor sunt ascunse. |
| 3.18 | 24.11.2026 | Registrele contabile se vizualizează și se tipăresc pe toată perioada, o lună, un interval sau un apartament, pe formularele cu codul lor: registrul-jurnal 14-1-1/A, registrul-inventar 14-1-2, registrul unic de venituri și cheltuieli, registrele fondurilor 14-6-25/a–d, registrul de casă 14-4-7A (zilnic, două exemplare), registrele casei și ale fiecărui cont. |
| 3.17 | 21.11.2026 | Factura se poate aplica unui bloc sau unei scări; data afișării listei se alege; restanța = doar scadența depășită (lista curentă apare separat); ratele majorărilor devin datorie la emiterea listei; fondurile restante preluate intră în TOTAL DE PLATĂ; categorii noi; încasările prin bancă au documentul băncii în loc de chitanță. |
| 3.16 | 21.11.2026 | Corecturi după testul unei luni complete pe o asociație nouă: fișier nou gol, scadența de la data afișării listei, valorile implicite din Setări contabile salvate, lista lunilor la facturi, textul facturilor pe lista pentru avizier, cota în tabelul proprietarilor, potrivirea „Datorie lună curentă” la import, numerotarea notificărilor. |
| 3.15 | 21.11.2026 | Situația soldurilor activ / pasiv (14-6-30/d) la orice dată, cu cheile de control, detaliile fiecărui rând și validare cu extrasele de cont; după validare operațiile până la acea dată sunt blocate. |
| 3.14 | 21.11.2026 | Facturile plătite din fond se împart pe apartamentele alese (sau pe toate, după cota parte); restituire avans către proprietar; restituire de la furnizor; notă de credit cu sumă negativă. |
| 3.13 | 21.11.2026 | Contabilitate: fiecare cont bancar are registrul lui și se alege la încasări și plăți; transfer între conturi; depunerea și ridicarea pe contul ales; plățile nu pot depăși soldul; plata din fond împărțită pe apartamentele alese; tipul documentului la plata facturilor. |
| 3.12 | 21.11.2026 | Coloane listă arată toate coloanele listei de plată: indexuri vechi și noi ale apometrelor, fondurile achitate și neachitate (informativ), categoriile importate și majorările. Antete fără prescurtări (Apartament, Persoane, Cota parte). |
| 3.11 | 21.11.2026 | Import citiri și valori din fișierul firmei de citire, cu potrivirea coloanelor; consum în mc cu actualizarea indexurilor; valori în lei direct în lista de plată, cu comparație față de facturi; categoria nouă Citire apometre / repartitoare. Vechiul import automat a fost scos. |
| 3.10 | 21.11.2026 | Procent din costul încălzirii pentru apartamentele cu centrală proprie; procentele acceptă virgulă. |
| 3.9 | 20.11.2026 | Setări listă de plată (modul de împărțire a diferenței, cine primește diferența, procente încălzire), valabile și în lunile următoare; bifa Nelocuit se salvează mereu. |
| 3.8 | 20.11.2026 | Formular de citire apartament cu apartament, verificarea necompletatelor, paușal 5,1 / 6,3 mc pe persoană. |
| 3.7 | 20.11.2026 | Taburi pentru contoarele generale: index nou, diferența față de apartamente, istoric 12 luni. |
| 3.6 | 20.11.2026 | Index pe fiecare apometru; Apometre cu index vechi / nou / consum și alegerea lunii. |
| 3.5 | 20.11.2026 | Registru furnizor: coloana Categorie și filtru pe categorie. |
| 3.4 | 20.11.2026 | Luna soldurilor în Preluare solduri; datoria lunii curente înaintea restanței; taburile se actualizează imediat. |
| 3.3 | 20.11.2026 | Subtaburi în Proprietari (Date, Preluare solduri, Apometre, Import date); Următorul necompletat extins. |
| 3.2 | 20.11.2026 | Versiunea afișată în formular; luni în litere; virgula și punctul = zecimale. |
