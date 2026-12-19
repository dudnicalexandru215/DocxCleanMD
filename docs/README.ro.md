# DocxClean MD — documentație (RO)

**Română** · [Русский](README.ru.md)

Curățare și standardizare documente Word (.docx) generate cu AI sau
python-docx, după standardul academic din Republica Moldova.

![Fereastra principală DocxClean MD](images/main-window.png)

## Funcții

- Curățare „AI slop” & XML (culori, umbrire, markdown, caractere invizibile);
- **Scanare AI fără modificări** (butonul „Scanează urme AI”) + curățare
  profundă a invizibilelor/ascunselor (comutatorul „Șterge și textul
  invizibil sau ascuns și reviziile” din „Setări”, fila Curățare);
- Standard academic RM: A4, Times New Roman 12 pt, interlat 1.5, alineat
  1.25 cm, titluri H1/H2/H3 numerotate (fără „Capitol/Subcapitol”), TOC
  automat, numerotare pagini jos/centru (pagina de titlu fără număr), cod
  Courier New 10 pt, limba ro-RO, bibliografie cu indent suspendat;
- Diacritice corecte: ş ţ cu sedilă devin ș ț cu virgulă în tot documentul
  (textul marcat ca turcă rămâne neatins);
- **Export PDF** prin Microsoft Word, cu cuprinsul și paginile actualizate
  (opțiunea din „Setări”, fila Curățare, merge doar dacă Word e instalat);
- Lista **„De verificat manual”** după curățare: figuri fără legendă, tabele
  fără titlu, surse din bibliografie necitate, trimiteri [N] fără sursă,
  titluri care sar un nivel, secțiuni goale, lipsa Introducerii/Concluziilor;
- **Generator foaie de titlu** (butonul „Generează foaia de titlu”).

Descrierea detaliată a detectării AI este în
[README-ul principal](../README.md).

> Notă onestă: curățarea elimină urme **tehnice** (invizibile, metadate,
> revizii). Nu garantează niciun scor la detectoare AI — acestea judecă
> stilul textului — și nu înlocuiește obligația de a declara folosirea
> instrumentelor AI acolo unde regulamentul o cere.

## Instalare

### Varianta A — program gata făcut (fără Python)

1. Descărcați din **Releases** pe GitHub installerul
   `Setup_DocxCleanMD.exe` (instalare clasică Next → Next → Finish) sau
   executabilul portabil `DocxCleanMD.exe` (un singur fișier, Python nu
   este necesar).
2. Rulați programul — necesită Windows 10/11 x64.
3. La prima pornire, lângă program se creează fișierul local de setări
   `docxclean_settings.json`. Câmpurile foii de titlu sunt inițial goale —
   completați-le o singură dată, se salvează automat.

### Varianta B — din sursă

Necesită Python 3.10+ (la instalare bifați „Add Python to PATH”):

```
git clone https://github.com/dudnicalexandru215/DocxCleanMD.git
cd DocxCleanMD
pip install -r requirements.txt
python main.py
```

Arhiva ZIP a repo-ului (Code → Download ZIP) este și ea potrivită, dar
pentru actualizări este mai comod `git pull`.

### Build .exe și installer

```
build.bat
```

produce `dist\DocxCleanMD.exe` și, dacă Inno Setup 6/7 e instalat,
instalatorul `Output\Setup_DocxCleanMD_<versiune>.exe` (versiunea se ia din
`docxclean\core\config.py`). Instalatorul pune programul pentru utilizatorul
curent, fără drepturi de administrator, și poate adăuga comanda „Curata cu
DocxClean MD” în meniul clic dreapta pe fișierele .docx. CI-ul construiește
același instalator la fiecare push (artefactul `DocxCleanMD-setup` din
pagina run-ului din GitHub Actions).

### Aplicația Android

Folderul `mobile/` împachetează aceeași pagină într-o aplicație Android cu
[Capacitor](https://capacitorjs.com) 9 (Android 8.0 sau mai nou). Totul
rulează pe telefon, fără internet. Documentul curățat se salvează prin
foaia „Trimite” (Fișiere, Drive, Telegram etc.). Un .docx se poate deschide
direct din altă aplicație: „Deschide cu” sau „Trimite” → DocxClean MD. CI-ul construiește APK-ul
la fiecare push (artefactul `DocxCleanMD-android`); se instalează din
fișier, cu „Permite instalarea din această sursă”. APK-ul e semnat cu cheia
de test, deci nu e pentru Google Play.

Build local (Node 24, Android Studio cu SDK 37):

```
cd mobile
npm ci
npm run sync
npx cap open android
```

`python mobile/make_icons.py` reface iconurile din `assets/icon.png`.

### Versiunea pentru telefon (browser)

Folderul `web/` conține o pagină care rulează același cod Python direct în
browser, prin [Pyodide](https://pyodide.org). Documentul nu se trimite
nicăieri: se procesează pe telefon. După prima deschidere pagina merge și
fără internet și se poate adăuga pe ecranul principal („Adaugă pe ecranul
de pornire”). Paginile sunt ca la PC, cu navigarea jos: Acasă, Curățare,
Verificare, Grupe, iar în „Mai mult” Activitate, Reguli și Setări. Stilul
(Windows 11/10/7/XP), tema și accentul se aleg în Setări. Grupele, studenții
și lucrările lor stau pe telefon (IndexedDB), fiecare student cu dosarul lui.
Lipsesc exportul PDF (are nevoie de Word), fișierele .ppt și scanările
(au nevoie de PowerPoint și Tesseract); celelalte formate de la Verificare merg.

```
python web/build_site.py
python web/serve.py
```

Prima comandă pune în `web/_site` pagina, Pyodide 314.0.8 și modulele din
`docxclean/` (fără `gui.py`, `pdf_export.py`, `integration.py` și
`single_instance.py`, care au nevoie de Windows) și iconițele Fluent. A doua o deschide la
http://127.0.0.1:8000. Pentru telefon, conținutul lui `web/_site` se pune
pe orice hosting static cu HTTPS (GitHub Pages, Netlify). CI-ul îl
construiește la fiecare push (artefactul `DocxCleanMD-web`).

## Utilizare

Fereastra are navigarea în stânga, ca aplicațiile Windows. Documentele
adăugate sunt aceleași pe toate paginile: ce ai tras la Curățare se vede și
la Verificare și la Comparare.

1. **Acasă**: cele patru acțiuni, documentele recente și ce rulează acum.
2. **Curățare** și **Verificare**: tabelul documentelor (ca în Explorer, cu
   bife și sortare după risc) și panoul cu detaliile documentului ales.
   Butoanele lucrează pe documentele bifate sau, dacă nu e bifat niciunul,
   pe toate. Se acceptă .docx, .doc, .odt, .rtf, .txt și .md (la Verificare
   și .pdf, .pptx). **Originalul nu se modifică**: lângă el apare
   `<nume>_Curat.docx`. Din panoul de detalii: „Înainte și după” (fiecare
   schimbare se poate respinge), „Anulează curățarea”, vizualizatorul
   verificării (locurile marcate, „ignoră” pe fals pozitive, observațiile
   profesorului, export PDF).
3. **Comparare**: matricea textului comun dintre lucrări și două versiuni
   ale aceleiași lucrări (revizii Word).
4. **Grupe**: grupe și studenți. Fiecare student are folderul lui
   (`Documente\DocxClean MD\Grupe\<grupă>\<student>`) cu toate lucrările;
   verificarea se ține minte, iar lucrarea scrisă în alt stil decât celelalte
   ale aceluiași student e semnalată (de la trei lucrări verificate).
   **Arhiva:** fiecare lucrare verificată se compară cu toate lucrările din Grupe
   (fără celelalte ale aceluiași student) și cu folderul
   `Documente\DocxClean MD\Arhiva`, unde se pun lucrările din anii trecuți
   (butonul „Arhiva lucrărilor” din Grupe îl creează și îl deschide). Rezultatul
   intră și în raportul HTML, și în copia .docx. Bibliografia și citatele cu
   trimitere la sursă nu se numără (ca în Turnitin). Pe lângă procentul textului
   identic se vede și cel „reformulat”: aceleași cuvinte de conținut în altă
   ordine sau cu alte terminații. Literele chirilice sau grecești care arată ca
   cele latine („а” în loc de „a”) nu ascund copierea, iar în raport cuvintele
   astfel scrise sunt marcate, la fel ca textul alb, ascuns sau de 1-2 pt.
   **Grupe arhivate:** butonul „Arhivează” scoate grupa din lucru (pe PC și pe
   telefon apare la „Arhivate”), dar lucrările ei se compară în continuare cu
   cele noi, ca să se vadă o lucrare din anii trecuți predată din nou.
   O grupă arhivată se poate readuce în lucru sau exporta ca .zip.
   **Internet:** dacă e pornită în Reguli, câteva propoziții din lucrare se caută
   exact în Wikipedia (română sau rusă, după limba lucrării), iar raportul are
   pentru fiecare un link „Caută în Google”. Bucățile acestea pleacă pe
   internet, de aceea opțiunea e oprită la instalare. Google nu are un API
   gratuit, așa că acolo căutarea o face profesorul, cu un clic.
   **Raportul** are data, versiunea programului și setările folosite.
   **Teme:** fiecare grupă are lista ei de teme (de exemplu „Laborator 1”), iar
   fiecare student are câte un subfolder pentru fiecare temă. Pe pagina grupei
   alegi tema: verificarea și matricea iau ultima lucrare a fiecărui student la
   tema aceea, iar cine n-a predat apare „nepredată”.
   **Proprietățile fișierului:** raportul arată autorul din proprietățile .docx,
   minutele de editare și reviziile, și spune când autorul nu seamănă cu numele
   studentului, când fișierul a fost editat sub 10 minute sau are o singură
   salvare. Sunt semne de verificat, nu dovezi.
   **Text prea scurt:** sub 300 de cuvinte (se schimbă în Reguli, 0 oprește)
   programul întreabă înainte de verificare, iar raportul spune că semnele sunt
   mai puțin sigure.
   **Ortografia:** „Greșeală de scriere” marchează și cuvintele care nu sunt în
   dicționarul românesc Rospell (cel din LibreOffice), cu o sugestie. Numele
   proprii, abrevierile și adresele web se sar. Termenii IT în engleză
   („markdown”, „middleware”, „commit-urile”) sunt cunoscuți dintr-o listă de
   aproape 4 650 de termeni; alți termeni de specialitate pot apărea ca necunoscuți. Ortografia se oprește separat în Reguli, de exemplu
   pentru lucrări în engleză. Tot în Reguli, „Cuvintele mele” sunt cuvintele pe
   care ortografia nu le marchează: nume de persoane, firme, termeni.
   **Grupe rusofone:** fiecare grupă are limba lucrărilor (Română sau Русский),
   aleasă pe pagina grupei pe PC și pe telefon. La o grupă rusofonă ortografia
   folosește dicționarul rusesc, regulile despre diacritice și linia lungă (—)
   nu se aplică, ghilimelele cerute sunt «…», iar metodica cere Введение,
   Заключение, Список литературы și legende „Рисунок 1.1”, „Таблица 1”.
   Lucrările verificate fără grupă primesc limba după alfabetul textului.
5. **Foaia de titlu**: formularul și pagina A4 alături, cu șabloane.
6. **Reguli**: ce marchează verificarea și lista ta de expresii.
7. **Activitate**: coada de lucru (pauză, anulare) și istoricul.

Sarcinile rulează pe rând, în coadă; fereastra nu se blochează. Esc închide
orice dialog, Enter pornește butonul principal al paginii.

## Integrare cu Windows

Toate se aleg în instalator (pasul „Aspect” și opțiunile de integrare) și
se schimbă din Setări › Integrare cu Windows, fără drepturi de administrator:

- submeniul **DocxClean MD** la clic dreapta pe .docx, .doc și .odt:
  Curăță, Verifică greșelile, Adaugă foaia de titlu, Deschide;
- programul apare în **„Deschide cu”** (Word rămâne programul implicit);
- **pornirea cu Windows** lângă ceas: clic pe iconiță deschide fereastra,
  meniul ei are fereastra mini și ieșirea. Cât timp pornirea cu Windows e
  activă, crucea ferestrei doar o ascunde lângă ceas;
- **fereastra mini**: o zonă mică deasupra altor programe, documentul tras
  în stânga se curăță, cel din dreapta se verifică;
- **folderul urmărit**: documentele noi puse în el se curăță singure;
- **notificări** în colțul ecranului când lucrul se termină și fereastra
  nu e în față.

Programul rulează o singură dată: comenzile din Explorer pornite cât e deja
deschis îi trimit lui fișierele.

## Ce aveți voie să modificați / Ce nu trebuie atins

### Utilizatorului programului

✅ **Aveți voie:**

- să schimbați profilul de formatare (sau să faceți unul propriu),
  comutatoarele de curățare, textul de antet, folderul pentru rezultate;
- să completați câmpurile foii de titlu — se salvează doar local;
- să editați liber documentul primit `*_Curat.docx`;
- să ștergeți `docxclean_settings.json` — aplicația îl recreează
  (se resetează doar valorile salvate).

❌ **Nu trebuie atins / nu se recomandă:**

- să așteptați rescrierea fișierului `.docx` original — se creează mereu
  copia `*_Curat.docx`;
- să editați `.exe`-ul (este un fișier compilat; modificările se fac doar
  în sursă);
- să dezinstalați manual programul din folder — folosiți „Programe
  instalate” în Windows (installerul șterge și fișierul de setări de lângă
  exe).

### Dezvoltatorului / celui care face fork repo-ului

✅ **Aveți voie și este indicat:**

- să modificați logica în `docxclean\`, să adăugați verificări în `tests\`;
- să schimbați imaginea aplicației: puneți una nouă în
  `assets\icon.png` și recompilați — iconurile `assets\icon.ico`,
  `assets\img_small.png` se generează cu `tools\make_icon.py`, nu se
  editează manual;
- să adăugați dependențe în `requirements.txt`;
- să actualizați documentația din `docs\` și capturile din
  `docs\images\`.

❌ **Nu trebuie atins / nu va fi comis:**

- `dist\`, `build\`, `Output\`, `__pycache__\`, `node_modules\` — artefacte
  generate (deja în `.gitignore`); .exe-urile se publică prin GitHub
  Releases, nu în repo;
- `docxclean_settings.json` — conține date personale de pe foaia de titlu
  (nume, grupă etc.); în repo rămâne doar modelul gol
  `docxclean_settings.example.json`;
- ieșirile testelor (`tests\02_test_rulare\`, `tests\03_raport\`,
  `tests\_ai_detect_rulare\`, `tests\_standard_rulare\`) — se recreează la
  fiecare rulare, iar raportul conține căi absolute;
- fixturele `tests\01_intrari\*.docx` editate manual — regenerați-le cu
  `tests\genereaza_documente_ai.py`;
- parole, tokeni, chei API sau date personale în cod.

### Mistake-Finder (pentru profesor sau înainte de predare)

Butonul „Găsește greșelile (Mistake-Finder)” nu schimbă documentul. Lângă el
apar două fișiere:

- `<nume>_Verificare.html`: pagina lucrării cu locurile marcate pe culori
  (urme AI, stil tipic AI, semne de copiere, greșeli de scriere), cu numere
  și lista lor la final; se deschide singură în browser;
- `<nume>_Verificare.docx`: aceeași lucrare, cu locurile evidențiate și
  comentarii Word pe margine.

Ce caută: caractere invizibile, marcaje de citare și resturi de chat,
Markdown rămas (`##`, `**`), formule tipice textului generat, ş/ţ cu
sedilă, cuvinte fără diacritice („si”, „dupa”), spații duble, ghilimele
drepte, cuvinte repetate, bucăți de text cu alt font, altă culoare sau
fundal decât restul (semn de copy-paste). Verdictul e scris simplu, de
exemplu „Risc ridicat de text generat, 12 locuri marcate”. La mai multe
documente se deschide `Verificare_rezumat.html`: un tabel cu verdictul și
numărul de semne pe tipuri, cele mai riscante sus. Pe lângă formatele de
la curățare se verifică (doar textul; amprenta .docx nu se verifică pentru ele):
- .pdf, .pptx, .odp, iar .ppt prin PowerPoint sau LibreOffice;
- .html, .htm, .epub și caietele Jupyter .ipynb (codul rămâne bloc de cod);
- .tex, fără comenzile LaTeX;
- codul sursă (.py, .cs, .js, .java, .cpp, .sql, .php și altele) și .zip cu
  proiectul întreg: fiecare fișier apare cu calea lui, iar `node_modules`,
  `bin`, `obj`, `.git` și `venv` se sar; lucrările de laborator se compară
  între studenți și cu arhiva;
- scanările (PDF fără text) și pozele .png, .jpg, .tif prin
  [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki), dacă e
  instalat cu limbile română și rusă.

Tot în modul Verificare sunt două comparări, fără internet:

- **Compară lucrările** (cel puțin două documente): fiecare lucrare cu
  fiecare. Procentul arată cât din lucrarea mai scurtă se regăsește în
  cealaltă, în secvențe de 6 cuvinte identice (fără majuscule și
  diacritice). Textul pe care îl au jumătate din lucrări (foaia de titlu,
  enunțul temei) nu se numără. Rezultatul e `Comparare_grup.html`, cu
  bucățile comune evidențiate una lângă alta.
- **Compară două versiuni** (exact două documente): versiunea veche e cea
  modificată mai demult. Se salvează `<nou>_Comparare.docx` cu diferențele
  ca revizii Word (inserat / șters), ca la „Revizuire > Comparare”;
  „Acceptă toate” dă exact versiunea nouă.

Se poate trage în fereastră și un folder întreg: se iau toate .docx din
el și din subfoldere. La pornire programul verifică pe GitHub Releases
dacă există o versiune nouă (o cerere, fără date despre utilizator);
se oprește din „Setări”, fila General.

## Profiluri de formatare

Formatarea academică se ia din profilul ales în „Setări”, fila Formatare:
font, mărimea textului, a titlurilor și a tabelelor, interlinia, alineatul
și marginile. Profilurile incluse (tabelul de mai jos, toate cu Times New
Roman 12, interlinie 1.5, alineat 1.25 cm) nu se schimbă; „Fă o copie”
creează unul propriu, care se poate modifica, de exemplu Arial 14 cu
interlinie 1.0. Valorile în afara limitelor (font 8–20 pt, interlinie 1–3,
margini 5–50 mm) nu se acceptă.

## Preseturi de margini (A4)

Ordinea valorilor: stânga / dreapta / sus / jos, în milimetri.

| Preset | Stânga | Dreapta | Sus | Jos |
|---|---|---|---|---|
| **Colegiul Tehnic Feroviar (30/10/20/20) — implicit** | 30 mm | 10 mm | 20 mm | 20 mm |
| Universal (25/15/20/20) | 25 mm | 15 mm | 20 mm | 20 mm |
| USM/CNAA (30/15/25/25) | 30 mm | 15 mm | 25 mm | 25 mm |

Profilul ales se salvează în setări și se restaurează la următoarea pornire.

## Foaia de titlu

Structură conformă «Model Raport proiect», IP Colegiul Tehnic Feroviar
din Bălți: TNR 14 pt, bold, centrat, interlat single; după foaia de
titlu — page break; pagina de titlu nu se numerotează. Dacă documentul
conține deja o foaie de titlu, aplicația cere confirmare înainte de
înlocuire. Câmpurile completate ultima dată (cu excepția „Nota”) se
salvează în setările locale. Câmpurile „Instituția”, „Tipul lucrării”,
„Subtitlu”, „Orașul” și „Anul” au valori implicite pentru Colegiul Tehnic
Feroviar și se pot schimba pentru alte instituții. În dreapta formularului
se vede previzualizarea paginii înainte de inserare.

## Setări

Pagina „Setări” (sau Ctrl+,) are categorii în stânga și căutare: Aspect
(stilul Windows 11/10/7/XP, tema, accentul, mărimea 100/125/150%), Curățare,
Formatare (profilul), Fișiere, Verificare, Foaia de titlu, Integrare cu
Windows și General (actualizări, export/import, resetare). Schimbările se
salvează imediat. La prima pornire trei pași scurți aleg stilul, pentru cine
e programul (student sau profesor) și integrarea cu Windows.

Fișier: `docxclean_settings.json`, lângă exe/script, altfel în
`%APPDATA%\DocxCleanMD\`. Are câmpul `version`; setările vechi (1.2.0 și
mai devreme, fără `version`) se mută automat în forma nouă la prima pornire,
iar valorile stricate devin cele implicite.
Fișierul este local și **nu se versionează**; modelul fără date personale
este `docxclean_settings.example.json`.

## Structura proiectului

Codul e împărțit pe ce face. `core` nu depinde de celelalte pachete: îl
folosesc toate. Între `clean`, `check`, `compare` și `workspace` au rămas câteva
legături, acolo unde o parte chiar o folosește pe alta: curățarea profundă ia
urmele AI din `check/ai_traces.py`, verificarea arată rezultatul arhivei din
`compare`, arhiva citește grupele din `workspace`. Interfața de PC (`ui`) și
telefonul (`web_api.py`) le apelează pe toate; telefonul încarcă aceleași module
Python, fără `ui`.

```
main.py                         punctul de intrare (pornește interfața)
docxclean\core\                 citirea documentelor și utilitarele comune
  config.py                     constante, preseturi de margini, setări JSON, jurnal
  formats.py                    .odt/.odp, .html, .epub, .ipynb, .tex, cod sursă și .zip
  homoglyphs.py                 litere latine și chirilice amestecate
  ocr.py                        scanări și poze prin Tesseract
  office.py                     Word și PowerPoint instalate, calea PowerShell
  paragraphs.py                 titluri, cod și bibliografie: citirea comună a paragrafelor
  profiles.py                   profilurile de formatare (font, mărimi, margini)
  readers.py                    citirea .txt/.md/.pdf/.pptx și conversia .doc/.odt/.rtf/.ppt
  text_clean.py                 curățarea textului: invizibile Unicode, markdown, ghilimele
  xml_utils.py                  utilitare OOXML: rPr/pPr, metadate, stiluri, watermark-uri
docxclean\clean\                curățarea
  ai_clean.py                   pasul 1: curățare AI slop și XML
  batch.py                      procesarea mai multor documente, comună modurilor
  pipeline.py                   procesarea unui fișier, salvarea *_Curat.docx
  rm_standard.py                pasul 2: standardul academic RM
  title_page.py                 generatorul foii de titlu
docxclean\check\                verificarea
  ai_traces.py                  scanarea urmelor AI și pașii curățării profunde
  file_info.py                  autorul, datele și timpul de editare din .docx
  finder.py                     Mistake-Finder: căutarea locurilor marcate
  report.py                     Mistake-Finder: raportul HTML și copia .docx cu comentarii
  spelling.py                   ortografia (Hunspell în Python, dicționare ro și ru)
  web_check.py                  fraze căutate pe Wikipedia, linkuri Google
docxclean\compare\              compararea
  archive.py                    compararea cu lucrările din anii trecuți
  review.py                     „Înainte și după”: schimbările curățării, respinse la cerere
  similarity.py                 compararea lucrărilor grupei și a două versiuni
docxclean\workspace\            grupe, setări, activitate
  groups.py                     grupe și studenți: un folder pentru fiecare student
  history.py                    istoricul rulărilor (pagina Activitate)
  settings.py                   settings.json cu versiune și migrarea setărilor vechi
docxclean\                      aplicația
  gui.py                        punctul de intrare: argumente (--clean, --check, --title, --tray, --mini)
  integration.py                meniul din Explorer, „Deschide cu”, pornirea cu Windows
  single_instance.py            a doua pornire trimite fișierele programului deschis
docxclean\ui\                   interfața de PC (customtkinter)
  dialogs.py                    raportul scanării AI
  icons.py                      iconițele Fluent (assets\icons, licență MIT)
  main_window.py                fereastra: navigarea, coada de lucru, bara de stare
  mini.py                       fereastra mini și folderul urmărit
  settings_window.py            formularele din Setări (curățare, formatare, fișiere...)
  theme.py                      stilurile Windows 11/10/7/XP, culori, fonturi, butoane
  tray.py                       iconița de lângă ceas (Shell_NotifyIcon, fără pachete)
  widgets.py                    piesele comune ale paginilor, notificarea din colț
  pages\                        paginile (Acasă, Curățare, Verificare, Comparare, Grupe,
                                Foaia de titlu, Reguli, Activitate, Setări, vizualizator,
                                Înainte și după, prima pornire)
assets\fonts\                   IBM Plex Sans (licență OFL) pentru interfață
pyproject.toml                  configurare ruff și pytest
build.bat                       build PyInstaller (onefile)
DocxCleanMD.spec                specificația PyInstaller
requirements.txt                dependențe runtime
requirements-dev.txt            build, teste, ruff (pip install -r requirements-dev.txt)
assets\                         icon.png (sursă), icon.ico, img_small.png
tools\make_icon.py              generează iconurile din assets\icon.png
tools\js-icon\                  converter JS vechi (alternativă fără Pillow)
installer\installer.iss         script Inno Setup
tests\                          teste + fixture-uri (01_intrari\)
docs\                           această documentație (RO/RU) + capturi
docxclean_settings.example.json model gol de setări
```

## Teste

```
python tests\genereaza_documente_ai.py   # regenerarea fixture-urilor
python tests\ruleaza_teste.py            # rularea aplicației peste fixture-uri + raport
python tests\testeaza_ai_detect.py       # scanare/curățare AI profundă
python tests\testeaza_standard.py        # editare după standard
python tests\verifica_rapid.py           # verificare rapidă de regresie
python -m pytest                         # toate testele de mai sus + teste unitare și GUI
```

## Licență

MIT — vezi [LICENSE](../LICENSE).
