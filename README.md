<img width="1920" height="176" alt="PowerPoint 2019 Moje Makra9" src="https://github.com/user-attachments/assets/5b0c8dd2-e5f0-498f-862c-19a397947b61" />


# PowerPoint - DODATKI (Moje Makra)

Dodatki VBA do PowerPointa: wstążka **Moje Makra** z 27 przyciskami do wyrównywania wymiarów, eksportu, wstawiania plików z pamięcią źródła, pracy z obrazem i tłem, logo, spisu treści, porządkowania slajdów, formatowania tła, tworzenia slajdów z folderu i dopasowywania obrazów do siatki.

Działa na Windows. Testowane na PowerPoint 2019.

> Opis w tym README odpowiada wstążce ze zrzutu ekranu oraz wklejonemu kodowi VBA. Jeśli Twój przycisk zachowuje się inaczej, sprawdź, czy masz tę samą wersję `makra.ppam`.

---

## Spis treści

- [Wymagania](#wymagania)
- [Pliki w repozytorium](#pliki-w-repozytorium)
- [Instalacja](#instalacja)
- [Zanim klikniesz: kopia zapasowa](#zanim-klikniesz-kopia-zapasowa)
- [Mapa wstążki](#mapa-wstążki)
- [1. Wymiary: szerokość, wysokość, rozmiar](#1-wymiary-szerokość-wysokość-rozmiar)
- [2. Eksport](#2-eksport)
- [3. Pliki z pamięcią źródła](#3-pliki-z-pamięcią-źródła)
- [4. Tekst](#4-tekst)
- [5. Obraz i kadr](#5-obraz-i-kadr)
- [6. Siatka i widok](#6-siatka-i-widok)
- [7. Formatuj i tło slajdu](#7-formatuj-i-tło-slajdu)
- [8. Logo, elementy, spis treści, wzorzec](#8-logo-elementy-spis-treści-wzorzec)
- [9. Formatuj tło i slajdy z folderu](#9-formatuj-tło-i-slajdy-z-folderu)
- [10. Dopasuj obrazy do siatki](#10-dopasuj-obrazy-do-siatki)
- [Czego nie da się zrobić: limity ogólne](#czego-nie-da-się-zrobić-limity-ogólne)
- [Uwagi dla deweloperów](#uwagi-dla-deweloperów)

---

## Wymagania

- Windows. Makra używają Windows API (`user32`, `kernel32`), `WScript.Shell`, PowerShell, `tar` i `ADODB.Stream`. Na macOS nie zadziałają.
- PowerPoint na komputer (wersja desktopowa). Nie działa w PowerPoint Online, w aplikacjach mobilnych ani w przeglądarce.
- Włączone makra. Bez tego wstążka się pokaże, ale przyciski nic nie zrobią albo pokażą ostrzeżenie o zablokowanych makrach.
- Dodatek wczytany jako `makra` (patrz: Instalacja).
- Do niektórych funkcji potrzebne są formularze VBA w dodatku: `frmLogo`, `frmMultiZamiana`, `frmPostep`, `frmHistoria`. Jeśli któregoś brakuje w Twoim pliku `.ppam`, dany przycisk się wycofa albo pokaże pusty komunikat.

## Pliki w repozytorium

| Plik | Do czego |
| --- | --- |
| `makra.ppam` | Dodatek do wczytania w PowerPoint. To jest wersja, której używasz na co dzień. |
| `makra.pptm` | Prezentacja z kodem źródłowym makr. Tu edytujesz VBA (Alt+F11). |
| `README.md` | Ten opis. |

## Instalacja

1. Wrzuć oba pliki do folderu dodatków:
   `C:\Users\<TwojaNazwaUżytkownika>\AppData\Roaming\Microsoft\AddIns`
2. Otwórz PowerPoint.
3. Wybierz: Plik, Opcje, Dodatki.
4. Na dole, przy Zarządzaj, wybierz `Dodatki programu PowerPoint` i kliknij Przejdź.
5. W oknie Dodatki zaznacz checkbox przy `makra` i kliknij Zamknij.
6. Zrestartuj PowerPoint.
7. Powinna pojawić się zakładka **Moje Makra**.

Jeśli zakładka się nie pojawia, sprawdź: czy plik jest w dobrym folderze, czy checkbox `makra` jest zaznaczony, czy makra nie są zablokowane przez zasady bezpieczeństwa i czy nie masz otwartego PowerPointa z innego folderu dodatków.

## Zanim klikniesz: kopia zapasowa

Kilka przycisków niszczy dane w sposób nieodwracalny albo trudny do cofnięcia:

- **Obrazek Jako Tło** usuwa oryginalny obrazek z bieżącego slajdu.
- **Wypełnij i Przesuń Kadr** zamienia Freeform / kształt / grupę na płaski PNG.
- **Eksportuj Do Wideo MP4** może usunąć przejścia ze wszystkich slajdów.
- **Znajdź i Zamień Tekst** zmienia tekst w całej prezentacji, także we wzorcach.
- **Logo Wszędzie / Usuń Tło / Siatka** usuwają kształty po nazwie.
- **Utwórz Slajdy z Folderu** w trybie Utwórz od nowa usuwa wszystkie istniejące slajdy. Domyślny przycisk w oknie wyboru to Tak, więc sam Enter usuwa wszystko.
- **Utwórz Spis Treści** usuwa całe stare slajdy spisu i buduje je od nowa. Wszystko, co dopisałeś ręcznie na slajdzie spisu, zniknie.
- **Dopasuj Obrazy do Siatki** nadpisuje pozycję, rozmiar, obrót i przycięcie wszystkich obrazków na bieżącym slajdzie. Oryginalne ustawienia kadru przepadną.

Zasada: przed tymi operacjami zrób kopię pliku (Ctrl+C, Ctrl+V w Eksploratorze plików) i pracuj na kopii. Cofnij (Ctrl+Z) nie zawsze przywróci wszystko, a w przypadku tła i przejść cofnięcie jest zawodne.

---

## Mapa wstążki

Kolejność przycisków na wstążce **Moje Makra**, od lewej do prawej:

| Nr | Przycisk | Makro w kodzie |
| --- | --- | --- |
| 1 | Zapisz Szerokość | `ZapiszSzerokosc` |
| 2 | Zastosuj Szerokość | `ZastosujSzerokosc` |
| 3 | Zapisz Wysokość | `ZapiszWysokosc` |
| 4 | Zastosuj Wysokość | `ZastosujWysokosc` |
| 5 | Zapamiętaj Rozmiar | `ZapamietajRozmiar` |
| 6 | Zastosuj Rozmiar | `DopasujRozmiar` |
| 7 | Eksportuj Slajdy Pojedynczo | `EksportujSlajdy_Wybor_Formaty` |
| 8 | Eksportuj Do Wideo MP4 | `EksportujWideoMP4` |
| 9 | Wstaw plik (z pamięcią) | `WstawPlikZPamiecia` / `PrzechwycWklejanie` |
| 10 | Odczytaj dane pliku | `OdczytajTagiZaznaczenia` |
| 11 | Odczytaj historię plików | `PokazHistoriePlikow` |
| 12 | Znajdź i Zamień Tekst | `MultiZamiana_Okno` |
| 13 | Dopasuj Zdjęcie (paski) | `DopasujCaleZdjecie` |
| 14 | Wypełnij i Przesuń Kadr | `WypelnijSlajdIPrzesunKadrWszystko` |
| 15 | Siatka | `SiatkaNaWierzch` |
| 16 | Usuń Siatkę | `UsunSiatkeZeSlajdu` |
| 17 | Widok 100% | `DopasujDoOkna` |
| 18 | Formatuj | `FormatujObrazWideoKsztaltTekst` / `FormatKsztaltuIOkienkoZaznaczania` |
| 19 | Obrazek Jako Tło | `UstawObrazekJakoTloSlajdow` |
| 20 | Usuń Tło | `UsunTloZeSlajdow` |
| 21 | Logo Wszędzie | `Logo` |
| 22 | Lista Elementów | Wspólny mechanizm `WypakujElementySlajdu` |
| 23 | Utwórz Spis Treści | `UtworzSpisTresci` |
| 24 | Wzorzec Slajdów | `PrzejdzDoWidokuWzorcaSlajdow` |
| 25 | Formatuj Tło | `FormatujTlo` |
| 26 | Utwórz Slajdy z Folderu | `UtworzSlajdyZFolderu` |
| 27 | Dopasuj Obrazy do Siatki | `DopasujObrazyDoSiatkiWierzch` |

Poniżej każdy przycisk jest opisany osobno, w tej samej kolejności: co robi, jak użyć, co się stanie i czego się nie da.

---

## 1. Wymiary: szerokość, wysokość, rozmiar

Te 6 przycisków służy do wyrównywania wymiarów dwóch lub więcej elementów hurtem. Działają w parach Zapisz / Zastosuj. Zapamiętana wartość trzymana jest tylko w pamięci sesji PowerPointa, nie jest zapisywana w pliku.

### 1. Zapisz Szerokość

- **Co robi:** Zapisuje wizualną szerokość zaznaczonego obiektu do zmiennej `zapamietanaSzerokosc`.
- **Jak użyć:** Zaznacz dokładnie jeden obiekt. Kliknij przycisk. Pojawi się komunikat z zapamiętaną wartością w punktach (pt).
- **Jak liczy szerokość przy obrocie:** Jeśli obiekt jest obrócony o 45-135 stopni albo 225-315 stopni, za szerokość wizualną uznawana jest jego wysokość `Height`, bo obrazek leży na boku. Przy innych kątach brana jest normalna `Width`.
- **Limity / czego nie da się:**
  - Nie działa bez zaznaczenia ani przy zaznaczeniu tekstu. Musi być zaznaczony kształt.
  - Nie działa na więcej niż jednym obiekcie. Przy dwóch i więcej pokaże błąd Za dużo elementów.
  - Nie uwzględnia obrotu o np. 30 stopni. Taki obrazek traktowany jest jak nieodwrócony.
  - Granica 45 stopni jest ostra: dokładnie 45 stopni liczy się jeszcze jako nieodwrócony.
  - Zapisana wartość znika po restarcie PowerPointa, po resecie VBA albo po zamknięciu projektu. Nie jest zapisywana w prezentacji.
  - Kolejne Zapisz nadpisuje poprzednią wartość. Nie ma listy kilku szerokości.
  - Nie zapisuje pozycji, tylko sam wymiar.

### 2. Zastosuj Szerokość

- **Co robi:** Ustawia szerokość zaznaczonych obiektów na zapamiętaną szerokość, z zachowaniem proporcji.
- **Jak użyć:** Najpierw kliknij Zapisz Szerokość na wzorcu. Potem zaznacz jeden obiekt (klik) albo wiele (Shift+klik). Kliknij Zastosuj Szerokość.
- **Jak działa:** Ustawia `LockAspectRatio = True`, więc drugi wymiar skaluje się sam. Środek obiektu zostaje w miejscu: makro zapamiętuje środek, zmienia wymiar i przywraca obiekt na ten sam środek. Przy obiekcie obróconym na bok zmienia `Height` zamiast `Width`, bo to właśnie jest jego wizualna szerokość.
- **Limity / czego nie da się:**
  - Nie działa, jeśli wcześniej nie zapisano szerokości. Pokaże Brak zapisanej szerokości.
  - Nie przywraca poprzedniego ustawienia `LockAspectRatio`. Po zastosowaniu proporcje zostają zablokowane.
  - Nie działa na kształtach w grupie tak jak Zapamiętaj Rozmiar. Bierze `ShapeRange`, nie `ChildShapeRange`.
  - Nie wyrównuje pozycji, tylko wymiar. Obiekty nie ustawiają się w jednej linii.
  - Nie sprawdza, czy obiekt po przeskalowaniu wyjdzie poza slajd.
  - Nie działa na zaznaczeniu tekstu ani na zaznaczeniu slajdów w Sortowaniu slajdów.

### 3. Zapisz Wysokość

- **Co robi:** Zapisuje wizualną wysokość zaznaczonego obiektu do zmiennej `zapamietanaWysokosc`.
- **Jak użyć:** Zaznacz dokładnie jeden obiekt. Kliknij przycisk. Komunikat pokaże wysokość w punktach.
- **Jak liczy wysokość przy obrocie:** Przy obrocie 45-135 stopni albo 225-315 stopni wizualną wysokością jest `Width` obiektu. Przy pozostałych kątach jest to normalna `Height`.
- **Limity / czego nie da się:** Te same co w Zapisz Szerokość: tylko jeden obiekt, tylko kształt, brak uwzględnienia obrotu ukośnego, wartość tylko na czas sesji, nadpisywanie poprzedniej wartości.

### 4. Zastosuj Wysokość

- **Co robi:** Ustawia wysokość zaznaczonych obiektów na zapamiętaną wysokość, z zachowaniem proporcji.
- **Jak użyć:** Najpierw Zapisz Wysokość na wzorcu, potem zaznacz jeden albo wiele obiektów i kliknij Zastosuj Wysokość.
- **Jak działa:** Blokuje proporcje, zapamiętuje środek, zmienia wymiar i przywraca środek. Przy obiekcie obróconym na bok zmienia `Width` zamiast `Height`.
- **Limity / czego nie da się:**
  - Nie działa bez wcześniejszego Zapisz Wysokość.
  - Zostawia `LockAspectRatio = True`.
  - Nie wyrównuje pozycji, nie ustawia obiektów w rzędzie ani w kolumnie.
  - Nie działa na zaznaczeniu tekstu ani na grupach tak jak para Rozmiar.
  - Nie chroni przed wyjściem poza slajd.

### 5. Zapamiętaj Rozmiar

- **Co robi:** Zapisuje oba wymiary wzorca: szerokość i wysokość (`mSavedW`, `mSavedH`).
- **Jak użyć:** Zaznacz dokładnie jeden obiekt wzorcowy. Kliknij przycisk. Komunikat pokaże wymiary w centymetrach.
- **Jak działa:** Obsługuje też kształt wewnątrz grupy (`ChildShapeRange`). Bierze surowe `Width` i `Height` kształtu, bez przeliczania obrotu wizualnego.
- **Limity / czego nie da się:**
  - Nie uwzględnia obrotu wizualnego. Przy obrazku obróconym o 90 stopni zapisze `Width` i `Height` tak, jak je trzyma PowerPoint, a nie tak, jak je widać.
  - Zapisuje tylko jedną parę wymiarów. Kolejne Zapamiętaj nadpisuje poprzednią.
  - Wartość znika po restarcie PowerPointa albo resecie VBA. Nie jest zapisywana w pliku.
  - Nie zapisuje pozycji, rotacji, formatowania ani proporcji.
  - Nie działa na zaznaczeniu tekstu ani na wielu obiektach.

### 6. Zastosuj Rozmiar

- **Co robi:** Ustawia dokładnie zapamiętaną szerokość i wysokość na zaznaczonych obiektach.
- **Jak użyć:** Najpierw Zapamiętaj Rozmiar na wzorcu. Potem zaznacz jeden albo wiele obiektów i kliknij Zastosuj Rozmiar. Potwierdź ostrzeżenie przyciskiem OK.
- **Jak działa:** Najpierw pokazuje ostrzeżenie, że ustawi oba wymiary dokładnie. Jeśli docelowy obrazek ma inne proporcje niż wzorzec, zostanie rozciągnięty albo ściśnięty i może wyglądać nienaturalnie. Dla pól tekstowych wyłącza `AutoSize = Dopasuj kształt do tekstu`, żeby PowerPoint nie nadpisał wysokości. Na chwilę wyłącza blokadę proporcji, ustawia `Width` i `Height`, potem przywraca pierwotne ustawienie `LockAspectRatio` danego obiektu.
- **Limity / czego nie da się:**
  - Nie zachowuje proporcji. To jest celowe: ustawia dokładnie oba wymiary. Jeśli chcesz zachować proporcje, użyj pary Szerokość albo Wysokość, nie Rozmiar.
  - Nie zachowuje środka. Obiekt rośnie od lewego górnego rogu (`Left`, `Top` się nie zmieniają), więc wizualnie może się przesunąć.
  - Nie uwzględnia obrotu wizualnego.
  - Nie działa bez wcześniejszego Zapamiętaj Rozmiar.
  - Ostrzeżenie pojawia się za każdym razem. Nie da się go wyłączyć bez edycji kodu.
  - Nie wyrównuje pozycji. Do wyrównania pozycji użyj wbudowanych narzędzi PowerPointa.

---

## 2. Eksport

### 7. Eksportuj Slajdy Pojedynczo

- **Co robi:** Eksportuje wybrane slajdy, każdy osobno, do PPTX, PDF, MP4 i/lub do folderu z wypakowanymi elementami. Domyślnie PowerPoint nie ma takiego eksportu.
- **Jak użyć:**
  1. Zapisz prezentację na dysku (Ctrl+S). Bez zapisanej ścieżki makro się zatrzyma.
  2. Kliknij przycisk.
  3. Wybierz slajdy: 1 - Wszystkie, 2 - Pojedynczy slajd, 3 - Zakres od-do, 4 - Wybrane w Sortowaniu slajdów. Przy opcji 4 zaznacz slajdy w Widok, Sortowanie slajdów (Ctrl+klik). Jeśli nic nie zaznaczysz, weźmie bieżący slajd.
  4. Wybierz folder zapisu.
  5. Wybierz formaty, możesz kilka naraz, np. `1,4`: 1 - PPTX, 2 - PDF, 3 - MP4, 4 - Wypakuj elementy slajdu do folderu.
  6. Jeśli wybrałeś PDF, wybierz jakość: 1 - Wysoka / do druku, 2 - Ekran / standard (domyślnie).
  7. Jeśli wybrałeś MP4, wybierz rozdzielczość: 1 - Full HD 1080p, 2 - HD 720p (domyślnie), 3 - 480p. Potem wpisz czas jednego slajdu w sekundach (domyślnie 5).
  8. Czekaj na pasek postępu w procentach. Na końcu pojawi się komunikat z liczbą wyeksportowanych slajdów i folderem.
- **Jak działa technicznie:**
  - Dla każdego wybranego slajdu robi `SaveCopyAs` do pliku tymczasowego `temp_<nr>.pptx` albo `.pptm` w folderze wyjściowym, otwiera go w tle bez okna, usuwa pozostałe slajdy i usuwa nieużywane wzorce i układy. Czyszczenie wzorców jest zawsze włączone, bez pytania.
  - PDF: `ExportAsFixedFormat`, bez ramek slajdów.
  - MP4: `CreateVideo` z wybraną rozdzielczością, klatkami i jakością. Czeka do 300 sekund na slajd na zakończenie tworzenia wideo.
  - PPTX: `SaveAs` jako `Slajd_<NN>.pptx`.
  - Elementy: folder `NN_<NazwaPrezentacji>\` z podglądem slajdu `00_Podglad_slajdu.png` (1920x1080), tłem slajdu (jeśli tło jest obrazkiem), plikami tekstowymi i tabelami, danymi wykresów, kształtami jako PNG oraz oryginalnymi mediami wypakowanymi z ZIP. Na końcu tworzy `_info.txt` z podsumowaniem.
  - Media wypakowywane są z wnętrza PPTX (PPTX to ZIP): makro rozpakowuje archiwum do `temp_unzip\`, czyta `presentation.xml` i relacje slajdu, dopasowuje media do nazw kształtów i kopiuje je bez zmiany jakości. Najpierw próbuje `tar`, potem PowerShell `Expand-Archive`, potem `Shell.Application`.
- **Nazwy plików:** `Slajd_01.pdf`, `Slajd_01.mp4`, `Slajd_01.pptx`, folder elementów `01_NazwaPrezentacji\`.
- **Limity / czego nie da się:**
  - Nie wyeksportuje niczego, jeśli prezentacja nie jest zapisana na dysku.
  - Wyeksportowane pojedyncze pliki PPTX zawsze są `.pptx`, nawet jeśli źródło to `.pptm`. Makra VBA w wyeksportowanym pliku znikają. Eksport PPTX nie przenosi makr.
  - Nie zachowuje całej prezentacji w wyeksportowanym pliku. Zostaje tylko jeden slajd i tylko używany wzorzec i układ. Reszta wzorców jest usuwana.
  - Nie przenosi notatek prelegenta jako osobnego pliku. Notatki nie są eksportowane do TXT.
  - MP4 z tego przycisku nie blokuje wideo ani przejść. To robi tylko przycisk Eksportuj Do Wideo MP4. Tutaj MP4 z wideo albo z przejściami może wyjść w słabej jakości, z szarpaniem i artefaktami.
  - MP4 z jednego slajdu to jeden slajd przez ustawiony czas. Nie zachowuje klikanych przejść ani interakcji. Animacje wewnątrz slajdu zależą od osi czasu PowerPointa.
  - Wypakowanie elementów nie wyciąga plików podlinkowanych, tylko osadzonych. Jeśli obrazek jest tylko linkiem do pliku na dysku, w ZIP go nie ma i nie zostanie skopiowany.
  - Wypakowanie elementów nie wyciąga tekstu z osadzonych plików OLE (np. Word, Excel) ani z obrazków (brak OCR). Tekst z obrazka nie trafi do TXT.
  - Wypakowanie elementów nie wyciąga tekstu alternatywnego, komentarzy ani nazw slajdów. Wyciąga tekst z kształtów, tabel i tytułu wykresu oraz wartości serii wykresu.
  - Tabele trafiają do TXT z separatorem tabulacji. Formatowanie tabeli, kolory i scalone komórki się nie zachowują.
  - Kształty Freeform i AutoShape trafiają do PNG. Po wypakowaniu nie da się ich edytować jako wektorów.
  - Wybór formatów jest sprawdzany przez `InStr`, więc wpisanie np. `12` włączy format 1 i 2, a nie tylko 12. Pisz dokładnie `1`, `2`, `1,4` itd.
  - Nie działa na macOS. Wymaga Windows, `tar` albo PowerShell, `ADODB.Stream` do zapisu UTF-8 i `Scripting.FileSystemObject`.
  - Nie działa dobrze w folderze tylko do odczytu, przy bardzo długich ścieżkach ani przy zablokowanym pliku tymczasowym przez inny program.
  - Pasek postępu wymaga formularza `frmPostep`. Jeśli go nie ma w dodatku, eksport dalej działa, ale bez paska.
  - Pliki tymczasowe `temp_<nr>.pptx` i `temp_unzip\` są usuwane po eksporcie. Jeśli makro przerwie się w połowie (np. zamkniesz PowerPoint), mogą zostać w folderze wyjściowym.

Wybór co chcemy z prezentacji zapisać i jak (domyślnie PowerPoint nie ma takich opcji).

<img width="355" height="193" alt="image" src="https://github.com/user-attachments/assets/681a957b-3d94-4abf-9140-98dd7d4c84fb" />

po wyborze wybieramy folder zapisu i format zapisu (można wybrać kilka na raz) i jakość

<img width="358" height="168" alt="image" src="https://github.com/user-attachments/assets/82a8677f-fc1b-4351-8006-3aaf0a89e6ab" />

W wypadku wybrania opcji 4 Wypakuj elementy slajdu do folderu -

zostanie stworzony katalog/katalogi o numerze wybranego slajdu/ów+nazwa prezentacji i do niego zostaną wypakowane WSZYSTKIE elementy ze slajdu (nawet te których nie widać, bo na slajdzie są zakryte innymi elementami)

przykład wypakowanego slajdu nr 1:

<img width="967" height="760" alt="image" src="https://github.com/user-attachments/assets/f9db0e87-dbed-48ec-a1ea-736515733a0c" />

Wypakowuje wideo, audio, animacje gif, obrazki, tekst, kształty jako png.

### 8. Eksportuj Do Wideo MP4

- **Co robi:** Sprawdza całą prezentację i, jeśli jest bezpiecznie, otwiera wbudowane okno eksportu PowerPointa do MP4.
- **Jak użyć:** Kliknij przycisk. Jeśli nic nie blokuje, pojawi się okno Eksportuj do wideo. Tam sam wybierasz jakość, czas slajdu i miejsce zapisu.
- **Jak działa:**
  - Skanuje wszystkie slajdy. Sprawdza, czy któryś slajd ma przejście (`EntryEffect` inne niż brak) oraz czy któryś kształt jest filmem (`msoMedia` + `ppMediaTypeMovie`). Grupy sprawdza rekurencyjnie.
  - Jeśli jest wideo: blokuje całkowicie. Pokazuje krytyczny komunikat o słabej jakości, szarpaniu i artefaktach. Eksport się nie odbędzie.
  - Jeśli są tylko przejścia: pokazuje ostrzeżenie i pyta, czy usunąć przejścia ze wszystkich slajdów przed eksportem. Tak usuwa przejścia ze wszystkich slajdów. Nie oznacza rezygnacji. Jeśli wybierzesz Nie, makro się zatrzyma.
  - Jeśli nie ma ani wideo, ani przejść: od razu otwiera okno eksportu klawiszami Alt+P, 2, V, W (`SendKeys "%p2vw"`).
- **Limity / czego nie da się:**
  - Nie eksportuje samodzielnie. Tylko otwiera okno PowerPointa. Jakość, czas i plik ustawiasz ręcznie w tym oknie.
  - Nie usuwa wideo ani go nie konwertuje. Przy wideo eksport jest zablokowany, nie da się go wymusić tym przyciskiem.
  - Nie wykrywa wideo online (np. YouTube, `msoWebVideo`). Sprawdza tylko lokalne filmy `msoMedia`. Wideo z YouTube może przejść przez kontrolę i potem zepsuć eksport.
  - Nie wykrywa samego dźwięku. Plik audio (`ppMediaTypeSound`) nie blokuje eksportu, choć też może powodować problemy.
  - Nie sprawdza wideo we wzorcu slajdów, w układach ani w notatkach. Sprawdza tylko kształty na slajdach.
  - Usunięcie przejść jest nieodwracalne w praktyce. Dotyczy wszystkich slajdów, nie tylko bieżącego. Zrób kopię przed kliknięciem Tak.
  - Otwieranie okna klawiszami `SendKeys` jest kruche. Zależy od polskiej wersji językowej, układu wstążki, fokusu okna i wersji PowerPointa. Jeśli coś jest w trakcie edycji tekstu albo fokus jest gdzie indziej, skrót może nie zadziałać.
  - Nie ustawia czasu slajdu, rozdzielczości ani nazwy pliku. Nie sprawdza animacji, GIF-ów ani obrazków osobno. Komunikat w kodzie wspomina animacje i GIF-y, ale makro ich nie weryfikuje.
  - Nie działa, jeśli żaden slajd nie jest otwarty albo jeśli aktywne okno jest puste.

---

## 3. Pliki z pamięcią źródła

To jest serce dodatku do porządkowania źródeł. PowerPoint domyślnie niszczy prawdziwą nazwę pliku po wstawieniu. Te przyciski ją zachowują.

### 9. Wstaw plik (z pamięcią)

- **Co robi:** Wstawia dowolny plik z dysku albo ze schowka i zapamiętuje dla niego: prawdziwą nazwę, rozmiar, ścieżkę, źródło i adres strony, jeśli plik pochodzi z przeglądarki.
- **Jak użyć, wstawianie z dysku:** Kliknij przycisk. Wybierz plik w oknie wyboru. Plik wstawi się w lewym górnym rogu (50, 50 pt). Pojawi się komunikat z nazwą i rozmiarem.
- **Jak użyć, wklejanie ze schowka:** Ten sam przycisk przechwytuje też wklejanie (Ctrl+V / Wklej na wstążce). Skopiuj plik w Eksploratorze plików i wklej do PowerPointa albo skopiuj obrazek w przeglądarce i wklej. Makro samo rozpozna, co jest w schowku.
- **Jak działa, wstawianie z dysku:**
  - Pliki graficzne (`jpg`, `jpeg`, `png`, `gif`, `bmp`, `tif`, `tiff`, `svg`, `webp`, `emf`, `wmf`, `ico`, `heic`, `avif`) wstawiane są jako obrazek (`AddPicture`, osadzony, nie link).
  - Pliki multimedialne (`mp4`, `avi`, `wmv`, `mov`, `mkv`, `mpg`, `mpeg`, `webm`, `mp3`, `wav`, `m4a`, `wma`, `aac`, `flac`, `ogg`) wstawiane są jako obiekt multimedialny (`AddMediaObject2`, osadzony).
  - Pozostałe pliki (np. `docx`, `xlsx`, `pdf`, `zip`) wstawiane są jako obiekt OLE wyświetlany jako ikona (`AddOLEObject`, `DisplayAsIcon`).
  - Po wstawieniu makro zapisuje w tagach kształtu (`Shape.Tags`): `OriginalFileName`, `OriginalFilePath`, `OriginalFileSize`, `Wstawiono` (data i czas), `SourceURL` (jeśli plik miał znacznik strefy) i `Zrodlo`.
  - Jeśli plik był pobrany z przeglądarki i zachował się alternatywny strumień danych `Zone.Identifier` (NTFS), makro czyta z niego `HostUrl` / `ReferrerUrl` i zapisuje jako `SourceURL`.
- **Jak działa, wklejanie:**
  - Jeśli w schowku są pliki (format `CF_HDROP`, czyli kopiowanie w Eksploratorze), wstawia każdy plik po kolei, z przesunięciem 15 pt, i taguje każdy z nich.
  - Jeśli w schowku jest HTML z przeglądarki, makro wkleja normalnie (`View.Paste`), a potem taguje wklejony kształt na podstawie formatów schowka: `HTML Format`, `text/html`, `Chromium internal source URL`, `UniformResourceLocator`, `text/_moz_htmlinfo`, `text/_moz_htmlcontext`. Wyciąga z nich adres strony i adres obrazka (`<img src>`).
  - Jeśli w schowku jest tylko sam obrazek (np. Chrome, Kopiuj obraz), przeglądarka nie zapisuje adresu strony. Wtedy makro pyta w oknie o ręczne wklejenie adresu. Jeśli zostawisz puste, zapisze `obraz_ze_schowka.png` i źródło `Schowek - brak URL (Chrome Kopiuj obraz)`.
  - Jeśli edytujesz tekst, wklejanie działa normalnie jako wklejanie tekstu, bez tagowania.
- **Limity / czego nie da się:**
  - Nie działa, jeśli wstawisz plik standardowym Wstaw, Obrazy albo zwykłym Ctrl+V bez przechwytywania. Wtedy tagi się nie zapiszą. Musisz użyć tego przycisku albo przechwyconego wklejania.
  - Nie działa na przeciągnij i upuść (drag and drop) z Eksploratora. Przeciągnięty plik nie przejdzie przez tagowanie.
  - Nie działa na macOS. Używa Windows API schowka.
  - Nie zapisze źródła, jeśli plik nie ma `Zone.Identifier` (np. plik utworzony lokalnie, skopiowany przez USB, spakowany i rozpakowany w sposób, który gubi strumień ADS).
  - Nie zapisze źródła, jeśli wkleisz obrazek z programu, który nie zapisuje HTML w schowku. Wtedy zostaje tylko ręczne wpisanie adresu.
  - Nie gwarantuje, że zapisana ścieżka nadal istnieje. Jeśli przeniesiesz albo usuniesz plik źródłowy, tag nadal pokaże starą ścieżkę.
  - Rozmiar powyżej 2 GB pokaże się jako `nieznany (>2 GB)`, bo `FileLen` w VBA ma limit.
  - Tagi znikają, jeśli kształt zostanie zamieniony na PNG (np. przyciskiem Wypełnij i Przesuń Kadr), zrasteryzowany, rozgrupowany w sposób, który tworzy nowe kształty, albo skopiowany jako sam obrazek bez tagów. Tagi podróżują z kształtem przy zwykłym kopiuj-wklej w PowerPoint, ale nie przy eksporcie do PNG / PDF.
  - Przy wklejaniu kilku kształtów naraz tagowany jest tylko pierwszy kształt w zaznaczeniu.
  - Nie obsługuje wklejania tekstu sformatowanego jako tagowanego obrazu. Tekst wkleja się normalnie.
  - Przechwytywanie wklejania wymaga poprawnego powiązania w RibbonX (`<command idMso="Paste" onAction="PrzechwycWklejanie" />`). Jeśli dodatek jest wczytany inaczej, Ctrl+V może działać standardowo, bez tagowania.

### 10. Odczytaj dane pliku

- **Co robi:** Pokazuje zapamiętane dane zaznaczonego obiektu i kopiuje link do niego do schowka.
- **Jak użyć:** Zaznacz obiekt wstawiony przyciskiem Wstaw plik (z pamięcią). Kliknij Odczytaj dane pliku. Pojawi się okno z nazwą, rozmiarem, ścieżką, źródłem i stroną. Po zamknięciu pierwszego okna pojawi się drugie: Skopiowano do schowka. Wtedy wklej Ctrl+V w przeglądarce albo w notatniku.
- **Jak działa:** Czyta tagi `OriginalFileName`, `OriginalFilePath`, `OriginalFileSize`, `Zrodlo`, `SourceURL`. Do schowka kopiuje `OriginalFilePath`, a jeśli go nie ma, to `SourceURL`. Kopiowanie odbywa się przez Windows API (`CF_UNICODETEXT` + `CF_TEXT`), z ponawianiem otwierania schowka do 20 razy, bo PowerPoint może chwilowo trzymać schowek.
- **Limity / czego nie da się:**
  - Nie pokaże nic dla obiektu wstawionego standardowo. Pokaże: Ten obiekt nie posiada zapamiętanych danych (został wklejony standardowo).
  - Nie pokaże danych tła slajdu. Tło ustawione przyciskiem Obrazek Jako Tło nie ma zapisanych tagów na slajdzie, więc odczyt dla bieżącego slajdu prawie zawsze będzie pusty.
  - Pokazuje tylko pierwszy zaznaczony kształt. Przy wielu zaznaczonych obiektach reszta jest ignorowana. Przy grupie bierze pierwszy kształt-dziecko.
  - Nie sprawdza, czy ścieżka albo link nadal działają. Może skopiować nieistniejący adres.
  - Nadpisuje schowek. To jest celowe, ale stracisz to, co miałeś wcześniej w schowku.
  - Nie pokazuje danych dla obiektów we wzorcu ani w notatkach. Działa tylko na bieżącym slajdzie.
  - Nie eksportuje danych do pliku. Do tego służy Historia plików.

  <img width="337" height="180" alt="image" src="https://github.com/user-attachments/assets/72034c83-ab70-4212-aa4d-52ceabd9644a" />

  <img width="689" height="531" alt="kotki net" src="https://github.com/user-attachments/assets/2c59a30a-69fc-4b84-a76f-a2ec315b15c4" />

### 11. Odczytaj historię plików

- **Co robi:** Wypisuje wszystkie wstawione pliki z pamięcią źródła w całej prezentacji, w jednym miejscu.
- **Jak użyć:** Kliknij przycisk. Pojawi się okno historii (formularz `frmHistoria`) albo, jeśli formularza nie ma, zwykły komunikat z listą.
- **Jak działa:** Przeszukuje wszystkie slajdy i wszystkie kształty, w tym grupy (rekurencyjnie). Zbiera kształty, które mają `OriginalFileName` albo `SourceURL`. Każdy wpis to: numer na liście, data wstawienia, nazwa, rozmiar, ścieżka, źródło i strona.
- **Limity / czego nie da się:**
  - Nie pokaże plików wstawionych standardowo. Tylko te z tagami.
  - Nie pokaże, na którym slajdzie jest dany plik. Lista jest w kolejności przechodzenia slajdów, ale bez numeru slajdu przy wpisie.
  - Nie pokaże tła slajdów, plików we wzorcu ani w notatkach. Tło nie ma tagów.
  - Nie pokaże plików usuniętych ze slajdów. Historia to nie jest archiwum, tylko odczyt aktualnych tagów.
  - Ten sam plik wstawiony dwa razy pojawi się dwa razy. Nie ma deduplikacji ani wyszukiwarki.
  - Nie da się z tego okna przejść do slajdu z danym plikiem ani go otworzyć. To tylko lista.
  - Przy bardzo długiej liście i braku formularza `frmHistoria` komunikat `MsgBox` może uciąć treść.
  - Nie sortuje, nie filtruje i nie eksportuje listy do pliku. Jeśli chcesz listę w pliku, skopiuj treść ręcznie.

---

## 4. Tekst

### 12. Znajdź i Zamień Tekst

- **Co robi:** Masowa zamiana wielu par tekstów naraz, w całej prezentacji albo na wybranych slajdach. Zastępuje ręczne Ctrl+H, które w PowerPoint obsługuje tylko jedną parę na raz.
- **Jak użyć:**
  1. Kliknij przycisk. Pojawi się formularz `frmMultiZamiana`.
  2. Wpisz pary, po jednej w wierszu. Separator to `>`, Tab, `|` albo `;`. Przykład: `stary tekst > nowy tekst`.
  3. Zaznacz, czy ma rozróżniać wielkość liter i czy ma szukać całych wyrazów.
  4. W polu slajdów zostaw puste (cała prezentacja) albo wpisz np. `1,3,5` albo `1-3`.
  5. Kliknij Zamień. Na końcu pojawi się komunikat z liczbą par i liczbą wykonanych zamian.
- **Jak działa:**
  - Parsuje wiersze. Wiersz bez separatora przerywa całą operację komunikatem o błędzie formatu. Pary, w których stary i nowy tekst są takie same albo stary jest pusty, są pomijane.
  - Zakres slajdów rozumie przecinki, średniki jako przecinki i myślniki, pauzy jako myślniki. Odwrócony zakres `5-2` zamienia na `2-5`.
  - Całość jest otwierana jako jeden wpis cofania (`StartNewUndoEntry`), więc Ctrl+Z cofa całą masową zamianę naraz.
  - Zakres Cała prezentacja przeszukuje: wszystkie slajdy, notatki do slajdów, wzorce slajdów, układy niestandardowe, wzorzec notatek i wzorzec materiałów. Zakres Wybrane slajdy przeszukuje tylko te slajdy i ich notatki, bez wzorców.
  - Przeszukuje: zwykłe kształty z tekstem, grupy (rekurencyjnie), tabele (każdą komórkę), SmartArt (wszystkie węzły) i tytuł wykresu.
  - Buduje warianty szukania: cudzysłowy typograficzne (`"`, `“...”`, `„...”`, `„...“`, `”...”`), apostrofy (`'`, `’`, `‘...’`) oraz twardą spację `Chr(160)` zamiast zwykłej spacji. Dzięki temu `ala ma kota` znajdzie też `ala[NBSP]ma[NBSP]kota`.
  - Jeśli szukana fraza zawiera spację albo cudzysłów / apostrof, opcja Całe wyrazy jest automatycznie wyłączana dla tej frazy.
- **Limity / czego nie da się:**
  - Nie ma podglądu ani zamiany po jednej. Wszystko zamienia się hurtem. Nie ma przycisku Znajdź następny.
  - Nie ma wyrażeń regularnych. Szuka tylko dosłownych ciągów.
  - Nie szuka w: tekście alternatywnym, komentarzach, nazwach slajdów, hiperłączach, osadzonych plikach OLE / Excel, danych wykresu, etykietach osi, nazwach serii wykresu ani w tagach kształtów.
  - W SmartArt i w tytule wykresu opcja Całe wyrazy jest ignorowana. Zamiana odbywa się przez `TextRange2` i `InStr`, bez `WholeWords`.
  - W wykresie zamienia tylko tytuł. Nie zamienia danych, osi ani legendy.
  - Separatora nie da się użyć w szukanym tekście. Jeśli Twój tekst zawiera `>`, `|` albo `;`, wiersz podzieli się w pierwszym separatorze i zamiana będzie błędna.
  - Pary działają kaskadowo, w kolejności listy. Jeśli nowy tekst z pary 1 pasuje do starego tekstu z pary 2, para 2 zamieni go ponownie. Kolejność par ma znaczenie.
  - Jeśli nowy tekst zawiera stary tekst, makro używa pozycji `After`, żeby nie wpaść w nieskończoną pętlę, ale może pominąć nakładające się wystąpienia.
  - Licznik zamian liczy warianty osobno. Jeśli tekst występuje w wersji prostej i typograficznej, licznik może policzyć oba.
  - Formatowanie zamienionego fragmentu może się zmienić. `TextRange.Replace` przejmuje formatowanie otoczenia, a nie zachowuje dokładnie formatowania każdej litery.
  - Tekst podzielony formatowaniem w środku wyrazu (np. połowa słowa pogrubiona) może nie zostać znaleziony przez proste `Replace`, zależnie od podziału na fragmenty.
  - Bez formularza `frmMultiZamiana` przycisk nie zadziała. Formularz musi być w dodatku.
  - Przy zakresie slajdów nie przeszukuje wzorców. Jeśli tekst jest we wzorcu, a wybierzesz tylko slajdy 1-3, wzorzec się nie zmieni.

---

## 5. Obraz i kadr

### 13. Dopasuj Zdjęcie (paski)

- **Co robi:** Dopasowuje zaznaczony obrazek do slajdu tak, żeby cały był widoczny. Jeśli proporcje się nie zgadzają, po bokach albo na górze i dole zostają puste paski (tło slajdu).
- **Jak użyć:** Zaznacz jeden obiekt. Kliknij przycisk. Obrazek ustawi się na środku slajdu, z szerokością albo wysokością równą slajdowi.
- **Jak działa:** Porównuje proporcje obrazka i slajdu. Jeśli obrazek jest szerszy niż slajd, ustawia `Width = szerokość slajdu`. Jeśli jest węższy, ustawia `Height = wysokość slajdu`. Potem centruje: `Left = (szerokość slajdu - szerokość obrazka) / 2`, `Top = (wysokość slajdu - wysokość obrazka) / 2`. Ustawia `LockAspectRatio = True`.
- **Limity / czego nie da się:**
  - Nie przycina i nie wypełnia slajdu. To robi przycisk Wypełnij i Przesuń Kadr. Tutaj zawsze zostają paski, jeśli proporcje się różnią.
  - Nie resetuje wcześniejszego przycięcia. Jeśli obrazek był już przycięty, dopasuje przyciętą ramkę, nie oryginał.
  - Nie działa na wielu obiektach. Bierze tylko pierwszy zaznaczony kształt.
  - Nie uwzględnia obrotu. Przy obrazku obróconym o 90 stopni wymiary będą liczone jak dla nieodwróconego.
  - Nie sprawdza typu obiektu. Zadziała też na kształcie czy wideo, bo sprawdza tylko, czy coś jest zaznaczone.
  - Zostawia `LockAspectRatio = True`. Jeśli wcześniej było wyłączone, zostanie włączone.
  - W kodzie jest też tryb 2 (wypełnij i przytnij do slajdu), ale nie jest podłączony pod żaden przycisk. `DopasujCaleZdjecie` zawsze woła tryb 1. Tryb 2 jest martwy i nie da się go kliknąć z wstążki.

### 14. Wypełnij i Przesuń Kadr

- **Co robi:** Wypełnia cały slajd zaznaczonym obiektem (tryb okładka, cover) i od razu otwiera tryb Przytnij, żebyś mógł przesuwać kadr myszką.
- **Jak użyć:**
  1. Zaznacz dokładnie jeden obiekt.
  2. Kliknij przycisk.
  3. Jeśli to Freeform, kształt albo grupa, potwierdź ostrzeżenie o zamianie na PNG (Tak / Nie).
  4. PowerPoint otworzy tryb Przytnij (dla obrazka `PictureCrop`, dla wideo `VideoCrop`). Przeciągnij obrazek wewnątrz ramki, żeby ustawić kadr.
  5. Kliknij poza obrazkiem albo naciśnij Esc, żeby wyjść z trybu Przytnij.
- **Jak działa, obrazki i wideo (ścieżka natywna):**
  - Dotyczy: zwykły obrazek, obrazek podlinkowany, symbol zastępczy ze zdjęciem, lokalne wideo i symbol zastępczy z wideo.
  - Nie zamienia na PNG. Resetuje przycięcie do zera, odczytuje prawdziwy rozmiar obrazu (`Crop.PictureWidth` / `PictureHeight`, dla zwykłego obrazka po `ScaleWidth/Height = 1`), liczy skalę `max(szerokość slajdu / szerokość obrazu, wysokość slajdu / wysokość obrazu)`, ustawia ramkę na cały slajd (`ShapeLeft = 0`, `ShapeTop = 0`, `ShapeWidth = szerokość slajdu`, `ShapeHeight = wysokość slajdu`) i obrazek większy niż ramka, z przesunięciem 0,0. Potem blokuje proporcje i otwiera Przytnij.
  - Dzięki temu nie tracisz jakości ani edytowalności. Przycięcie jest odwracalne: możesz je wyzerować w Formatuj obraz.
- **Jak działa, Freeform i pozostałe obiekty (ścieżka PNG):**
  - Dotyczy: Freeform, kształty, grupy, wykresy, SmartArt i inne obiekty bez natywnego przycinania.
  - Najpierw pyta, czy zamienić na PNG. Jeśli wybierzesz Nie, nic się nie stanie.
  - Jeśli wybierzesz Tak, liczy wizualny prostokąt dla obróconych kształtów, wyłącza `AutoSize = Dopasuj kształt do tekstu`, skaluje kształt do trybu okładka, kopiuje go do schowka i wkleja jako PNG (`PasteSpecial ppPastePNG`). Nowy PNG przycina do całego slajdu tak samo jak obrazek, ustawia go na pierwotnej pozycji w kolejności warstw (`ZOrder`) i usuwa oryginał (stała `USUN_ORYGINAL = True`) albo go ukrywa, jeśli stała jest `False`.
  - Potem otwiera `PictureCrop` na nowym PNG.
- **Limity / czego nie da się:**
  - Nie działa bez zaznaczenia ani przy wielu zaznaczonych obiektach. Musisz najpierw zgrupować kilka obiektów ręcznie, jeśli chcesz je wypełnić razem.
  - Nie działa na wideo online (np. YouTube, `msoWebVideo`). Blokuje z komunikatem. Wideo online nie obsługuje przycinania w PowerPoint.
  - Nie działa na dźwięku ani na innych multimedialnych obiektach, które nie są filmem. Blokuje z komunikatem.
  - Nie zachowuje edytowalności po zamianie na PNG. Tracisz punkty Freeform, tekst, formatowanie kształtu, animacje, hiperłącza, tekst alternatywny i tagi (w tym tagi źródła z Wstaw plik). Tego nie da się cofnąć inaczej niż przez Cofnij.
  - Nie zachowuje jakości wektorowej po zamianie na PNG. Powiększanie takiego PNG po fakcie będzie pikselować.
  - Nadpisuje schowek (Copy). Jeśli masz coś ważnego w schowku, stracisz to.
  - Jeśli schowek jest zajęty albo `PasteSpecial` się nie uda, pokaże Błąd schowka i nic nie zmieni.
  - Nie działa na obiekcie o zerowej szerokości albo wysokości, np. idealnie prostej linii. Pokaże Nie można dopasować.
  - Nie ustawia kadru samo. Tylko otwiera tryb Przytnij. Kadr musisz ustawić ręcznie myszką. Jeśli wyjdziesz z trybu bez przesunięcia, obrazek zostanie wyśrodkowany.
  - Nie działa w widoku Sortowania slajdów ani w widoku Wzorca. Musi być widok Normalny.
  - Dla wideo przycinanie działa inaczej niż dla obrazka. Zależnie od wersji PowerPointa uchwyty Przytnij dla wideo mogą zachowywać się inaczej, a plakat wideo może się nie odświeżyć.
  - Dla symboli zastępczych odczyt rozmiaru zależy od `Crop.PictureWidth`. Jeśli PowerPoint zwróci 0, makro weźmie `Width` / `Height` ramki jako awaryjne.
  - Jeśli natywne przycięcie się nie uda (błąd), makro pokaże ostrzeżenie i wyjdzie bez zamiany na PNG. Nie próbuje wtedy ścieżki PNG.

---

## 6. Siatka i widok

### 15. Siatka

- **Co robi:** Rysuje na bieżącym slajdzie linie pomocnicze w formie siatki, na wierzchu wszystkich obiektów. Do wyrównywania kompozycji na oko.
- **Jak użyć:**
  1. Przejdź na slajd, na którym chcesz siatkę.
  2. Kliknij Siatka.
  3. Wybierz siatkę: wpisz numer 1-11 albo własny układ, np. `5x3`. Domyślnie 1, czyli 3x2.
  4. Wybierz kolor linii: wpisz cyfrę 1-10. Domyślnie 5, czyli żółty.
  5. Wybierz grubość linii w px: wpisz numer 1-6 albo wartość w px, np. `2.5`. Domyślnie 5, czyli 4 px.
  6. Siatka pojawi się na slajdzie.
- **Preset siatki:** 1 - 3x2 (domyślna), 2 - 2x2, 3 - 3x3, 4 - 4x2, 5 - 4x3, 6 - 4x4, 7 - 6x3, 8 - 8x4, 9 - 12x6, 10 - 16x9, 11 - 32x18. Własny układ rozumie `5x3`, `5 x 3`, `5*3`, `5x3` z znakiem mnożenia.
- **Kolory:** 1 - Czerwony (220,50,50), 2 - Niebieski (0,120,215), 3 - Zielony (30,150,70), 4 - Pomarańczowy (235,120,0), 5 - Żółty (255,220,0), 6 - Biały, 7 - Fioletowy, 8 - Cyjan, 9 - Szary, 10 - Czarny.
- **Grubość:** 1 - 1 px, 2 - 1,5 px, 3 - 2 px, 4 - 3 px, 5 - 4 px (domyślnie), 6 - 6 px. Własna wartość od 0 do 100 px. Przeliczenie px na punkty: `pt = px * 0.75` (przy 96 DPI).
- **Jak działa:** Najpierw usuwa starą siatkę z tego slajdu (kształty o nazwie `SiatkaWierzch`). Potem dodaje linie `AddLine` dla każdej wewnętrznej linii pionowej i poziomej. Każda linia ma kolor, grubość i przezroczystość 0.35. Każda linia jest wysyłana na wierzch (`BringToFront`).
- **Współpraca z przyciskiem 27:** Linie mają nazwę `SiatkaWierzch`, więc przycisk Dopasuj Obrazy do Siatki potrafi je policzyć i zaproponować ten sam układ jako domyślny. Nie musisz wpisywać siatki ręcznie, jeśli najpierw narysowałeś ją tym przyciskiem.
- **Limity / czego nie da się:**
  - Nie działa na wszystkich slajdach naraz. Tylko na bieżącym. Na każdym slajdzie musisz kliknąć osobno.
  - Nie jest prowadnicą PowerPointa. To są zwykłe kształty linii. Nie ma przyciągania do nich. Obiekty nie będą się do nich przyciągać.
  - Nie jest ukryta w pokazie slajdów. Siatka będzie widoczna w pokazie, w eksporcie do PDF / MP4 i na wydruku, jeśli jej nie usuniesz przyciskiem Usuń Siatkę.
  - Nie jest zablokowana. Możesz ją przypadkowo przesunąć, usunąć albo zaznaczyć. Nie ma blokady kształtu.
  - Nie zapisuje ustawień. Za każdym razem pytasz od nowa o układ, kolor i grubość.
  - Nie ma linii przerywanych, etykiet ani podziału na równe marginesy. Tylko równy podział slajdu na kolumny i wiersze.
  - Przy bardzo gęstej siatce (np. 100x100) utworzy prawie 200 linii i może zamulić slajd. Nie ma górnego limitu poza `cols >= 1` i `rows >= 1`.
  - Usuwa kształty o nazwie `SiatkaWierzch`. Jeśli masz własny kształt o takiej nazwie, zostanie usunięty.
  - Anulowanie (puste okno) po prostu wychodzi. Przy błędnym kolorze (np. litera zamiast liczby) makro wychodzi cicho, bez komunikatu, przez obsługę błędów.
  - Nie działa, jeśli nie ma aktywnego okna ani aktywnego slajdu.

### 16. Usuń Siatkę

- **Co robi:** Usuwa siatkę z bieżącego slajdu.
- **Jak użyć:** Przejdź na slajd z siatką. Kliknij Usuń Siatkę. Linie znikną.
- **Jak działa:** Usuwa wszystkie kształty o nazwie `SiatkaWierzch` na bieżącym slajdzie, od końca do początku.
- **Limity / czego nie da się:**
  - Nie usuwa siatki z innych slajdów. Musisz przejść na każdy slajd i kliknąć osobno.
  - Nie znajdzie siatki, jeśli linie zostały zgrupowane, rozgrupowane i przemianowane albo ręcznie przemianowane. Szuka tylko dokładnej nazwy `SiatkaWierzch`.
  - Nie cofa usunięcia inaczej niż przez Ctrl+Z. Po zapisaniu i zamknięciu nie da się przywrócić.
  - Nie usuwa innych linii pomocniczych. Tylko te utworzone przyciskiem Siatka.

### 17. Widok 100%

- **Co robi:** Dopasowuje slajd do okna.
- **Jak użyć:** Kliknij przycisk. Zaznaczenie zostanie odznaczone, a slajd dopasuje się do okna.
- **Jak działa:** Odznacza zaznaczenie, jeśli jakieś jest, i ustawia `View.ZoomToFit = True`. Jeśli to się nie uda, ustawia `Zoom = 85`.
- **Limity / czego nie da się:**
  - Mimo nazwy przycisku nie ustawia 100%. Ustawia dopasowanie do okna. Na dużym monitorze może to być np. 120%, a na małym 70%. Awaryjnie ustawia 85%, też nie 100%.
  - Nie przywraca poprzedniego zoomu. Nie zapamiętuje, jaki zoom był przed kliknięciem.
  - Nie działa w pokazie slajdów. Działa tylko w widoku edycji.
  - Nie działa, jeśli nie ma aktywnego okna.
  - Jeśli chcesz dokładnie 100%, ustaw je ręcznie suwakiem zoomu w prawym dolnym rogu albo w Widok, Zoom.

---

## 7. Formatuj i tło slajdu

### 18. Formatuj

- **Co robi:** Otwiera odpowiednie okno Formatuj dla tego, co jest zaznaczone, i dopilnowuje Okienka zaznaczania. Na wstążce obok siebie są dwa osobne przyciski: Formatuj i Obrazek Jako Tło. Ten opis dotyczy tylko przycisku Formatuj.
- **Makra w kodzie:** `FormatujObrazWideoKsztaltTekst` oraz `FormatKsztaltuIOkienkoZaznaczania`. Oba dotyczą formatowania zaznaczenia, więc opis poniżej łączy obie procedury.
- **Jak użyć:** Zaznacz obrazek, kształt albo ustaw kursor w tekście. Kliknij Formatuj. Pojawi się okno Formatuj albo efekty tekstowe.
- **Jak działa:**
  - Jeśli edytujesz tekst (kursor w tekście), otwiera efekty tekstowe przez menu kontekstowe: Shift+F10, potem klawisz `u`.
  - Jeśli zaznaczony jest jeden kształt tekstowy albo kształt z tekstem, zaznacza cały tekst w kształcie i otwiera efekty tekstowe tak samo.
  - Jeśli zaznaczony jest kształt, otwiera okno Formatuj kształt (`ShapeFormatDialog`) i upewnia się, że Okienko zaznaczania jest włączone (`SelectionPane`). Jeśli okienko nie jest otwarte, je otwiera.
  - W pozostałych przypadkach otwiera Formatuj obraz (`PictureFormatDialog`), a jeśli się nie uda, Formatuj kształt (`ShapeFormatDialog`).
- **Limity / czego nie da się:**
  - Nie obsługuje wielu zaznaczonych kształtów. Przy wielu kształtach pójdzie ścieżką obrazka, a nie formatowania kształtu.
  - Nie ma osobnego okna Formatuj wideo. Dla wideo też otworzy Formatuj obraz, a w razie błędu Formatuj kształt.
  - Otwieranie efektów tekstowych przez `SendKeys "+{F10}u"` jest kruche. Zależy od polskiej wersji menu kontekstowego i od tego, co jest pod klawiszem `u`. Przy innej wersji językowej albo innym układzie menu naciśnie zły element.
  - Bez zaznaczenia pokaże: Zaznacz obraz lub pole tekstowe na slajdzie. Natomiast procedura kształtu i okienka bez zaznaczenia nic nie robi, bez komunikatu.
  - Błędy w procedurze kształtu i okienka są ukrywane przez `On Error Resume Next`, więc jeśli dialog się nie otworzy, nie dowiesz się dlaczego.
  - Nie formatuje tła slajdu. Do tła służy następny przycisk, Obrazek Jako Tło, oraz przycisk 25 Formatuj Tło w sekcji 9.

### 19. Obrazek Jako Tło

- **Co robi:** Ustawia zaznaczony obrazek, kształt, Freeform albo grupę jako tło wybranych slajdów.
- **Jak użyć:**
  1. Zaznacz dokładnie jeden obiekt na slajdzie.
  2. Kliknij przycisk.
  3. Przeczytaj ostrzeżenie. Jeśli chcesz zachować oryginał, najpierw zrób kopię prezentacji.
  4. Wpisz slajdy: puste (Enter) oznacza bieżący, pojedynczy numer oznacza jeden slajd, zakres `1-3` oznacza od-do, lista `1,3,5` oznacza wybrane. Możesz łączyć, np. `1-3,5`.
  5. Kliknij OK. Tło ustawi się na wybranych slajdach, a oryginał zniknie z bieżącego slajdu, jeśli bieżący slajd był w zakresie.
- **Jak działa:**
  - Dla obrazków: dopasowuje i przycina obrazek do proporcji slajdu (tryb okładka), tak jak Wypełnij i Przesuń Kadr, ale bez otwierania trybu Przytnij.
  - Dla pozostałych obiektów: robi duplikat kształtu (`Duplicate`), skaluje duplikat do trybu okładka, eksportuje go do PNG w `%TEMP%` (`ppt_tlo_raw_...png`), wczytuje ten PNG z powrotem jako obrazek, przycina go do dokładnych proporcji slajdu i eksportuje ponownie do `ppt_tlo_...png`.
  - Potem dla każdego wybranego slajdu ustawia: `FollowMasterBackground = False`, `Background.Fill.UserPicture = plik PNG`.
  - Usuwa pliki tymczasowe w `%TEMP%`.
  - Jeśli stała `USUN_ZAZNACZONY_OBIEKT = True` i bieżący slajd jest w zakresie, usuwa oryginalny kształt.
- **Limity / czego nie da się:**
  - Nie działa na wideo ani dźwięku. Wideo i multimedia są blokowane komunikatem, bo zamiana filmu na statyczne tło PNG nie ma sensu.
  - Nie zachowuje oryginału. Oryginał jest usuwany z bieżącego slajdu, jeśli bieżący slajd jest w zakresie. Jeśli bieżący slajd nie jest w zakresie, oryginał zostaje.
  - Nie da się tła normalnie zaznaczyć, przesunąć ani zobaczyć w Okienku zaznaczania. Tło nie jest kształtem. Usunięcie tła to tylko przycisk Usuń Tło albo Projektowanie, Style tła, Formatuj tło, Resetuj tło albo Widok, Wzorzec slajdów.
  - Nie zachowuje edytowalności. Kształt staje się płaskim PNG. Tekst w kształcie przestaje być tekstem, Freeform przestaje być wektorem.
  - Nie zachowuje animacji, hiperłączy ani tagów źródła. Tło nie ma tagów, więc Odczytaj dane pliku nic o nim nie pokaże.
  - Nie współdzieli pliku tła między slajdami. Każdy wybrany slajd dostaje własną kopię obrazu tła. Plik prezentacji rośnie z liczbą slajdów.
  - Nie dopasowuje się do zmiany rozmiaru slajdu. Jeśli zmienisz rozmiar slajdu z 16:9 na 4:3, tło się rozciągnie albo zniekształci. Trzeba je ustawić od nowa.
  - Nie ma podglądu przed zastosowaniem. Nie zobaczysz, jak tło będzie wyglądać, zanim klikniesz OK.
  - Nie działa na obiekcie o zerowej szerokości albo wysokości, np. idealnie prostej linii.
  - Nie działa, jeśli folder `%TEMP%` jest niezapisywalny albo eksport kształtu do PNG się nie uda.
  - Parser zakresu zamienia średnik na przecinek i pauzy na myślnik, odwrócony zakres zamienia na rosnący. Nieprawidłowy numer albo zakres przerywa całość komunikatem Błąd zakresu.
  - Anulowanie (przycisk Anuluj) przerywa bez zmian.

### 20. Usuń Tło

- **Co robi:** Usuwa indywidualne tło z wybranych slajdów i przywraca tło wzorca.
- **Jak użyć:** Przejdź na slajd albo zaznacz slajdy w Sortowaniu slajdów. Kliknij przycisk. Wpisz slajdy (puste oznacza bieżący, `1-3` zakres, `1,3,5` wybrane) i kliknij OK.
- **Jak działa:** Dla każdego wybranego slajdu ustawia `FollowMasterBackground = True`. Slajd wraca do tła z Wzorca slajdów.
- **Limity / czego nie da się:**
  - Nie ustawia białego tła. Przywraca tło wzorca. Jeśli wzorzec ma obrazek albo kolor, ten obrazek albo kolor wróci.
  - Nie usuwa tła z całego pliku naraz bez wpisania zakresu. Puste pole oznacza tylko bieżący slajd.
  - Nie usuwa kształtów, które tylko wyglądają jak tło, ale są normalnymi kształtami na slajdzie. Usuwa tylko właściwe `Background.Fill`.
  - Nie usuwa nieużywanego obrazu tła z pliku. PowerPoint może trzymać obraz w pliku nawet po usunięciu tła.
  - Nie działa, jeśli nie ma otwartej prezentacji albo nie ma slajdów.
  - Wymuszenie czysto białego tła wymaga edycji kodu: w źródle jest zakomentowany blok, który ustawia `FollowMasterBackground = False`, `Fill.Solid`, `ForeColor = biały`.

---

## 8. Logo, elementy, spis treści, wzorzec

### 21. Logo Wszędzie

- **Co robi:** Wstawia to samo logo na wybranych slajdach, w tej samej pozycji i rozmiarze, albo usuwa logo z wybranych slajdów.
- **Jak użyć, wstawianie:**
  1. Kliknij Logo Wszędzie.
  2. Wpisz `1` (Wstaw logo).
  3. Wybierz plik logo w oknie wyboru.
  4. PowerPoint utworzy na końcu prezentacji slajd podglądu z logo na środku, szerokość 120 pt, z zachowaniem proporcji. Przejdziesz na ten slajd i pojawi się okienko `frmLogo`.
  5. Przeciągnij logo myszką i zmień rozmiar uchwytami. Proporcje zachowują się same, bo `LockAspectRatio = True`.
  6. Kliknij ZATWIERDŹ w okienku. Logo skopiuje się na docelowe slajdy w tej samej pozycji i rozmiarze.
- **Jak użyć, usuwanie:**
  1. Kliknij Logo Wszędzie.
  2. Wpisz `2` (Usuń logo).
  3. Wybierz: 1 - Usuń na wszystkich slajdach, 2 - Usuń na zakresie albo wybranych.
  4. Przy opcji 2 wpisz zakres, np. `1-3`, `1,3,10` albo `1-3,5,8-10`.
  5. Potwierdź komunikat z liczbą znalezionych logo.
- **Jak działa:**
  - Podgląd to prawdziwy slajd na końcu prezentacji, w układzie Pusty, z tagiem `LOGO_PODGLAD_SLIDE = 1`. Logo na nim ma nazwę `LOGO_PODGLAD` i tagi `LOGO_Sciezka` (ścieżka pliku) oraz `LOGO_Ratio` (stosunek wysokości do szerokości).
  - Jeśli slajd podglądu już istnieje, kliknięcie Logo Wszędzie nie zaczyna od nowa, tylko wraca na slajd podglądu i pokazuje formularz `frmLogo`.
  - Usuwanie liczy kształty o nazwach `LOGO_WSTAWIONE` albo `LOGO_PODGLAD` na wybranych slajdach, pyta o potwierdzenie i usuwa je.
  - Parser zakresu deduplikuje numery. Nieprawidłowe albo poza zakresem numery są cicho pomijane.
  - Wstawianie używa `AddPicture` z osadzeniem, nie linkiem. Logo jest kopiowane do każdego slajdu, więc plik rośnie z liczbą slajdów.
- **Limity / czego nie da się:**
  - Nie działa bez formularza `frmLogo`. Kod formularza z przyciskiem ZATWIERDŹ nie jest w wklejonym wycinku kodu. Bez formularza w dodatku wstawianie się zatrzyma.
  - Nie obsługuje plików `svg`, `webp`, `heic`, `avif`. Okno wyboru dopuszcza tylko `png`, `jpg`, `jpeg`, `gif`, `bmp`, `tif`, `emf`, `wmf`.
  - Nie wstawia logo do wzorca. Logo to kształt na każdym slajdzie osobno, nie element wzorca. Jeśli dodasz nowy slajd po wstawieniu logo, nowy slajd logo nie będzie miał.
  - Nie aktualizuje logo po zmianie. Jeśli chcesz inne logo, musisz usunąć stare i wstawić nowe. Nie ma opcji Zamień logo.
  - Nie znajdzie logo do usunięcia, jeśli je przemianujesz, zgrupujesz albo wkleisz standardowym Ctrl+V. Usuwanie szuka tylko dokładnych nazw `LOGO_WSTAWIONE` i `LOGO_PODGLAD`.
  - Slajd podglądu zostaje w prezentacji, jeśli zamkniesz formularz bez zatwierdzenia albo zamkniesz PowerPoint. Trzeba go usunąć ręcznie, inaczej pojawi się w pokazie, w eksporcie i na wydruku.
  - Usuwanie nie usuwa pustego slajdu podglądu. Usuwa tylko kształt logo. Pusty slajd po podglądzie może zostać.
  - Pozycja i rozmiar są brane z podglądu 1:1. Jeśli przesuniesz logo poza slajd na podglądzie, na wszystkich slajdach też będzie poza slajdem.
  - Nie działa, jeśli prezentacja nie ma slajdów.
  - Zmienne globalne `gSciezkaLogo`, `gSlajdy`, `gRatio` znikają po resecie VBA. Po resecie trzeba zacząć od nowa.

### 22. Lista Elementów

- **Co robi:** Wypakowuje wszystkie elementy slajdu do folderu: podgląd, teksty, tabele, dane wykresów, kształty jako PNG oraz oryginalne media (obrazki, wideo, audio) bez zmiany jakości.
- **Jak użyć:** Wybierz slajd albo slajdy i kliknij przycisk. Wybierz folder. W folderze pojawią się podfoldery `NN_<NazwaPrezentacji>\` z plikami.
- **Co znajdziesz w folderze:**
  - `00_Podglad_slajdu.png` (1920x1080), podgląd całego slajdu.
  - `00_Tlo_slajdu.png`, jeśli tło slajdu jest obrazkiem.
  - Pliki tekstowe: `NN_01_Tekst_<NazwaKształtu>.txt` dla każdego kształtu z tekstem.
  - Tabele: `NN_01_Tabela_<Nazwa>.txt`, wiersze z separatorem tabulacji.
  - Wykresy: `NN_01_WykresDane_<Nazwa>.txt`, z nazwami serii i wartościami.
  - Kształty Freeform i AutoShape: `NN_01_Ksztalt_<Nazwa>.png`.
  - Media oryginalne: `NN_01_<NazwaKształtu>.<ext>`, np. `01_01_Zdjecie.jpg`, `01_02_Film.mp4`, `01_03_Dzwiek.mp3`.
  - `_info.txt` z podsumowaniem: źródło, data, liczba mediów z ZIP, liczba kształtów PNG i liczba plików tekstowych.
- **Jak działa:** To ten sam mechanizm, co opcja 4 w Eksportuj Slajdy Pojedynczo (`WypakujElementySlajdu`). Rozpakowuje PPTX jako ZIP, czyta relacje slajdu i kopiuje media z `ppt\media\` pod nazwami kształtów. Grupy przeszukuje rekurencyjnie.
- **Limity / czego nie da się:**
  - Nie wyciąga plików tylko podlinkowanych. Tylko osadzone media są w ZIP.
  - Nie wyciąga tekstu z obrazków (brak OCR), z plików OLE ani z danych osadzonego Excela poza wartościami serii wykresu.
  - Nie zachowuje formatowania tabel ani tekstu. Tekst trafia do TXT bez pogrubień, kolorów i rozmiarów.
  - Nie wyciąga komentarzy, tekstu alternatywnego, nazw slajdów ani notatek.
  - Kształty Freeform i AutoShape trafiają do PNG, nie do wektora. Nie da się ich edytować jako kształtów po wypakowaniu.
  - Nie wyciąga elementów ze wzorca ani z notatek. Tylko z samego slajdu.
  - Nazwy plików są czyszczone z niedozwolonych znaków (`\ / : * ? " < > |`) i obcinane do 60 znaków. Długie nazwy kształtów mogą się powtarzać.
  - Uwaga do kodu: w wklejonym wycinku nie ma osobnej procedury startowej tylko dla tego przycisku. Opis oparty jest na wspólnym mechanizmie `WypakujElementySlajdu`, używanym też przez Eksportuj Slajdy Pojedynczo. Jeśli Twój przycisk woła inną procedurę, sprawdź jej nazwę w RibbonX.

### 23. Utwórz Spis Treści

- **Co robi:** Tworzy na początku prezentacji 1 albo więcej slajdów Spis treści z numerowaną listą tytułów wszystkich pozostałych slajdów, z hiperłączami do tych slajdów i przyciskiem Odśwież. Przy dużej liczbie slajdów sam dzieli spis na kolumny i na kolejne slajdy spisu.
- **Jak użyć:** Kliknij przycisk. Pojawią się slajdy spisu na początku. W pokazie slajdów kliknij tytuł na liście, żeby przejść do slajdu. Żeby odświeżyć spis po zmianie tytułów albo kolejności, kliknij przycisk Odśwież spis treści na pierwszym slajdzie spisu (w pokazie) albo kliknij przycisk Utwórz Spis Treści na wstążce.
- **Jak działa:**
  - Najpierw zbiera wpisy PRZED usunięciem starego spisu. Dla każdego slajdu, który nie jest spisem, zapisuje `SlideID` i tytuł w formacie `01.  Tytuł`.
  - Potem usuwa WSZYSTKIE stare slajdy spisu, od końca. Stary spis rozpoznaje po tagu `TOC_Spis = 1` albo po kształcie o nazwie `TOC_Lista*` lub `TOC_Odswiez` (funkcja `CzyToSpis`). Nie rozpoznaje go po tytule.
  - Parametry układu: margines lewy 50, prawy 50, góra 110, rezerwa dolna 70 na przycisk, odstęp między kolumnami 30. Szerokość użyteczna to szerokość slajdu minus 100, wysokość użyteczna to wysokość slajdu minus 110 minus 70.
  - Wybiera układ: próbuje po kolei 1 kolumnę z Calibri 18, 2 kolumny z Calibri 16, 3 kolumny z Calibri 14. Bierze najmniejszą liczbę kolumn, która mieści wszystko na 1 slajdzie spisu (funkcja `PoliczSlajdy`). Jeśli żaden układ nie mieści się na 1 slajdzie, zostaje przy 3 kolumnach i 14 pt i tworzy więcej slajdów spisu.
  - Szerokość kolumny: `(szerokość użyteczna - (liczba kolumn - 1) * 30) / liczba kolumn`.
  - Najpierw tworzy WSZYSTKIE slajdy spisu, żeby indeksy docelowe były stabilne. Wstawia je na pozycjach 1 do N w układzie Tylko tytuł, z tagiem `TOC_Spis = 1`. Pierwszy ma tytuł `Spis treści`, kolejne `Spis treści (cd.)`. Tytuł ma czcionkę Calibri.
  - Potem wypełnia slajdy kolumna po kolumnie. Dla każdej kolumny dopasowuje, ile kolejnych wpisów się zmieści (funkcja `DopasujDoKolumny`), i tworzy osobne pole tekstowe o nazwie `TOC_Lista_<nr slajdu spisu>_<nr kolumny>`, na pozycji `50 + (kolumna - 1) * (szerokość kolumny + 30)`, góra 110, szerokość kolumny, wysokość użyteczna. Pole ma `WordWrap = True`, `AutoSize = ppAutoSizeNone`, marginesy 0.
  - Buduje listę: dla każdego slajdu poza spisem bierze tytuł z kształtu tytułu (pierwsza linia) albo, jeśli tytułu nie ma, z pierwszego kształtu z tekstem (pierwsza linia, obcięta do 80 znaków + `...`), albo `Slajd X (bez tytułu)`.
  - Format wpisu: `01.  Tytuł`, jeden akapit na slajd. Czcionka Calibri w wybranym rozmiarze 18, 16 albo 14, odstęp po akapicie 6, kolor niebieski RGB(5,99,193).
  - Każdy akapit dostaje hiperłącze do slajdu docelowego (`SubAddress = SlideID,SlideIndex,Nazwa bez przecinków`).
  - Przycisk Odśwież jest tylko na pierwszym slajdzie spisu. To zaokrąglony prostokąt w prawym dolnym rogu (170x32, pozycja: szerokość slajdu minus 210, wysokość slajdu minus 50), z tekstem Odśwież spis treści, białym pogrubionym 12, wypełnieniem niebieskim. Kliknięcie w pokazie woła makro `UtworzSpisTresci`.
  - Na końcu pokazuje komunikat: Spis treści gotowy. Wpisów: N, kolumn: K, slajdów spisu: M.
- **Limity / czego nie da się:**
  - Nie aktualizuje się sam. To zwykłe slajdy, nie pole automatyczne. Po zmianie tytułu, dodaniu albo usunięciu slajdu musisz kliknąć Odśwież albo uruchomić makro ponownie.
  - Maksymalnie 3 kolumny i minimalna czcionka 14. Poniżej 14 nie schodzi. Jeśli spis nadal się nie mieści, tworzy kolejne slajdy spisu o tytule `Spis treści (cd.)`.
  - Wysokość wpisu jest szacowana, nie mierzona (funkcja `WysokoscWpisu`: znaki w linii to szerokość kolumny podzielona przez `czcionka * 0.55`, minimum 10 znaków, linie to długość tekstu podzielona przez znaki w linii plus 1, wysokość to linie razy `czcionka * 1.35 + 6`). Przy bardzo długich słowach bez spacji albo szerokich znakach kolumna może wyjść inaczej niż w szacunku.
  - Nie uwzględnia ukrytych slajdów osobno. Ukryte slajdy też trafią do spisu.
  - Nie uwzględnia nazw sekcji ani numerów slajdów. Numeracja to kolejna liczba 01, 02, 03, bez związku z numerem slajdu po wstawieniu spisu.
  - Nie działa przycisk Odśwież w wyeksportowanym PPTX bez makr. PPTX gubi VBA, więc przycisk nic nie zrobi. Działa tylko w pliku z makrami (`.pptm` / `.ppam`) i przy włączonych makrach.
  - Nie działa przycisk Odśwież w widoku edycji tak jak w pokazie. W edycji kliknięcie przycisku zaznacza kształt, a nie uruchamia makro. Odświeżanie w edycji to przycisk na wstążce.
  - Ręczne poprawki spisu znikną po odświeżeniu. Odświeżenie usuwa całe slajdy spisu i buduje je od nowa, więc zniknie też wszystko, co dopisałeś ręcznie na slajdzie spisu.
  - Slajd o tytule `Spis treści`, ale bez tagu i bez kształtu spisu, nie zostanie potraktowany jako stary spis. Zostanie potraktowany jako zwykły slajd, trafi do listy, a nowy spis zostanie wstawiony przed nim.
  - Nie obsługuje tytułów z przecinkami w nazwie slajdu w sposób, który by je zachował w łączu. Przecinki w nazwie są usuwane z `SubAddress`, żeby nie zepsuć parsowania.
  - Nie działa w pustej prezentacji. Pokaże Prezentacja jest pusta. Jeśli nie ma innych slajdów do wypisania, pokaże Brak innych slajdów do wypisania.

### 24. Wzorzec Slajdów

- **Co robi:** Przechodzi do widoku Wzorca slajdów.
- **Jak użyć:** Kliknij przycisk. PowerPoint przełączy się na Wzorzec slajdów. Żeby wrócić, wybierz Widok, Normalny albo kliknij Zamknij widok wzorca.
- **Jak działa:** Wysyła klawisze Alt+O, V (`SendKeys "%ov"`), czyli skrót wstążki Widok, Wzorzec slajdów w polskiej wersji językowej.
- **Limity / czego nie da się:**
  - Nie używa bezpośredniego API (`View.SlideMaster`). To tylko symulacja klawiszy. Zależy od polskiej wersji językowej, układu wstążki, fokusu okna i wersji PowerPointa.
  - Nie działa, jeśli edytujesz tekst albo jesteś w pokazie slajdów. Klawisze mogą wtedy wpisać literę albo nic nie zrobić.
  - Nie przechodzi do konkretnego wzorca ani układu. Otwiera widok wzorca ogólnie.
  - Nie ma przycisku Powrót. Powrót to standardowy przycisk PowerPointa Zamknij widok wzorca.
  - Nie działa, jeśli nie ma aktywnego okna.

---

## 9. Formatuj tło i slajdy z folderu

### 25. Formatuj Tło

- **Co robi:** Otwiera wbudowane okno Formatuj tło dla bieżącego slajdu. Samo nic nie ustawia, tylko otwiera panel, w którym wybierasz tło ręcznie.
- **Jak użyć:** Przejdź na slajd. Kliknij Formatuj Tło. Pojawi się panel Formatuj tło. Tam wybierasz wypełnienie: pełny kolor, gradient, obrazek, wzór albo teksturę, oraz opcje Ukryj grafikę tła i Zastosuj do wszystkich.
- **Jak działa:** Woła `Application.CommandBars.ExecuteMso "SlideBackgroundFormatDialog"`. Jeśli to się nie uda, próbuje zapasowego `ExecuteMso "FormatBackground"`. Błędy są ukrywane przez `On Error Resume Next`.
- **Makro w kodzie:** `FormatujTlo`
```vba
Public Sub FormatujTlo()
    On Error Resume Next
    Application.CommandBars.ExecuteMso "SlideBackgroundFormatDialog"
    If Err.Number <> 0 Then
        Err.Clear
        Application.CommandBars.ExecuteMso "FormatBackground"
    End If
    On Error GoTo 0
End Sub
```
- **Limity / czego nie da się:**
  - Nie ustawia tła samo. Nie wstawia obrazka jako tła ani nie usuwa tła. Do wstawienia obrazka jako tła służy Obrazek Jako Tło, do usunięcia Usuń Tło.
  - Nie formatuje zaznaczonego kształtu. To nie jest Formatuj kształt. Do kształtu służy przycisk Formatuj.
  - Nie ma parametrów ani zapamiętywania. Za każdym razem otwiera ten sam panel.
  - Jeśli panel się nie otworzy (np. brak fokusu okna albo inny widok), makro wyjdzie cicho, bez komunikatu, przez `On Error Resume Next`.
  - Nie działa w pokazie slajdów. Działa tylko w widoku edycji.

### 26. Utwórz Slajdy z Folderu

- **Makro w kodzie:** `UtworzSlajdyZFolderu`
- **Co robi:** Tworzy po jednym slajdzie na każdy obrazek i każde wideo z wybranego folderu, każdy dopasowany do slajdu z zachowaniem proporcji, na czarnym tle. Domyślnie PowerPoint nie ma takiego wsadowego tworzenia slajdów z folderu.
- **Jak użyć:**
  1. Kliknij przycisk.
  2. Wybierz, co zrobić z obecną prezentacją: Tak to 1. Utwórz od nowa (usuń wszystkie istniejące slajdy), Nie to 2. Dołącz do istniejącej (dopisz nowe slajdy na końcu), Anuluj to przerwij bez zmian. Domyślnie wybrana jest opcja 1, więc sam Enter usunie wszystkie slajdy. Przed kliknięciem Tak zrób kopię pliku.
  3. Wybierz folder w oknie wyboru. Skanowany jest tylko ten folder, bez podfolderów.
  4. Czekaj. Na końcu pojawi się komunikat z liczbą znalezionych plików, obrazków, wideo i błędów.
- **Jak działa:**
  - Pytanie na początku to `MsgBox` Tak / Nie / Anuluj z domyślnym przyciskiem Tak. Anuluj pokazuje Anulowano. Nic nie zmieniono. i wychodzi.
  - Wybór folderu to `FileDialog(msoFileDialogFolderPicker)`. Jeśli nic nie wybierzesz, pokaże Anulowano. Nie wybrano katalogu. i wyjdzie.
  - W trybie od nowa usuwa wszystkie slajdy, od końca do początku, przed skanowaniem.
  - Skanuje tylko wybrany katalog, bez rekurencji. Zbiera pliki z rozszerzeniami obrazków: `JPG`, `JPEG`, `PNG`, `BMP`, `GIF`, `TIF`, `TIFF`, `WEBP`, `HEIC`, `HEIF`, `JPE`, `JFIF`, oraz wideo: `MP4`, `MOV`, `AVI`, `WMV`, `MKV`, `MPG`, `MPEG`, `M4V`, `WEBM`, `3GP`. Sprawdzanie rozszerzenia jest bez rozróżniania wielkości liter. Uwaga: komunikat o braku plików wymienia krótszą listę niż kod, kod sprawdza pełną listę powyżej.
  - Sortuje pliki naturalnie, po samej nazwie pliku (funkcja `KluczNaturalny`): każda liczba w nazwie jest dopisywana zerami z lewej do 10 cyfr, więc kolejność to 1, 2, 3, ..., 10, 11, a nie 1, 10, 11, 2. Przykład: `kot_2.jpg` przed `kot_10.jpg`. Porównanie bez rozróżniania wielkości liter.
  - Dla każdego pliku tworzy na końcu nowy slajd w układzie Pusty i ustawia mu czarne tło (`Fill.Solid`, RGB 0,0,0), żeby paski przy dopasowaniu wyglądały jak w filmie.
  - Obrazek: wstawia jako osadzony (`AddPicture`, `SaveWithDocument = True`, rozmiar oryginalny), liczy skalę `min(szerokość slajdu / szerokość obrazka, wysokość slajdu / wysokość obrazka)`, ustawia nowy rozmiar i centruje. Tryb dopasuj (fit): cały obrazek widoczny, przy innych proporcjach zostają czarne paski. Ustawia `LockAspectRatio = True`.
  - Wideo: proporcje czyta z metadanych pliku przez `Shell.Application` i `GetDetailsOf` (kolumny 30-35, szuka zapisu w stylu `1920 x 1080`). Jeśli się nie uda, przyjmuje 16:9. Wstawia jako obiekt multimedialny (`AddMediaObject2`), dopasowuje do slajdu z zachowaniem proporcji i centruje. Dodaje efekt odtwarzania po kliknięciu: `AddEffect(msoAnimEffectMediaPlay, Trigger:=msoAnimTriggerOnPageClick)`. Wideo nie gra samo, tylko po kliknięciu w pokazie.
  - Nie dokleja żadnych etykiet, tytułów ani nazw plików na slajdach.
  - Na końcu pokazuje komunikat: tryb, katalog, liczba znalezionych plików, liczba slajdów w prezentacji, liczba obrazków, wideo i błędów (pominiętych).
- **Limity / czego nie da się:**
  - Tryb Utwórz od nowa jest nieodwracalny w praktyce. Usuwa wszystkie slajdy bez dodatkowego pytania Czy na pewno. Domyślny przycisk to Tak, więc Enter usuwa wszystko. Zrób kopię przed kliknięciem.
  - Nie skanuje podfolderów. Pliki w podfolderach są ignorowane, nawet jeśli mają dobre rozszerzenie.
  - Nie obsługuje plików audio (np. `MP3`, `WAV`), dokumentów (`PDF`, `DOCX`, `XLSX`) ani plików bez rozszerzenia. Takie pliki są pomijane, bez komunikatu.
  - Nie zapisuje tagów źródła. W przeciwieństwie do Wstaw plik (z pamięcią) nie zapisuje `OriginalFileName`, `OriginalFilePath` ani `SourceURL`. Odczytaj dane pliku i Odczytaj historię plików tych slajdów nie zobaczą.
  - Nie wstawia nazwy pliku na slajd. Po utworzeniu nie widać, z którego pliku jest slajd, chyba że poznasz po treści.
  - Błąd wstawiania nie usuwa pustego slajdu. Slajd jest tworzony przed wstawianiem, więc plik, którego PowerPoint nie obsłuży (np. `HEIC`, `MKV`, `WEBM` w danej wersji), zostawi pusty czarny slajd. Licznik błędów go policzy, ale slajd zostanie.
  - Licznik Utworzono slajdów w komunikacie końcowym to `Slides.Count` całej prezentacji. W trybie Dołącz do istniejącej wlicza też stare slajdy, a nie tylko nowe.
  - Proporcje wideo zależą od metadanych Windows. Jeśli Eksplorator nie zwróci wymiarów, makro przyjmie 16:9 i wideo o innych proporcjach może zostać źle dopasowane.
  - Wideo gra tylko po kliknięciu. Nie ma autoplay ani odtwarzania automatycznego po przejściu slajdu.
  - Sortowanie jest sortowaniem bąbelkowym. Przy bardzo dużym folderze (setki plików) może chwilę potrwać. Nie ma paska postępu ani przycisku Anuluj w trakcie tworzenia.
  - Nie działa bez otwartej prezentacji. Nie sprawdza, czy prezentacja jest zapisana, i nie wymaga zapisanej ścieżki.
  - Czarne tło to tło pojedynczego slajdu, nie wzorzec. Jeśli zmienisz wzorzec, te slajdy nadal będą miały czarne tło.

---

## 10. Dopasuj obrazy do siatki

### 27. Dopasuj Obrazy do Siatki

- **Makro w kodzie:** `DopasujObrazyDoSiatkiWierzch`
- **Co robi:** Układa wszystkie obrazki na bieżącym slajdzie w równej siatce, po jednym obrazku w jednej komórce, z zachowaniem proporcji. Każdy obrazek jest wyśrodkowany w swojej komórce. Tryb dopasuj (fit): cały obrazek jest widoczny, bez przycinania i bez rozciągania, więc przy innych proporcjach niż komórka w komórce zostaną puste marginesy.
- **Jak użyć:**
  1. Przejdź na slajd z obrazkami. Jeśli chcesz, najpierw kliknij Siatka i narysuj siatkę na tym slajdzie, makro samo ją wykryje i zaproponuje ten sam układ.
  2. Kliknij Dopasuj Obrazy do Siatki.
  3. Wybierz siatkę: jeśli siatka została wykryta, potwierdź zaproponowany układ albo wpisz inny. Jeśli nie została wykryta, wpisz numer 1-11 albo własny układ, np. `3x2`. Domyślnie 1, czyli 3x2.
  4. Podaj wewnętrzny odstęp wokół obrazka w punktach (pt). Domyślnie 0. Odstęp jest odejmowany z każdej strony komórki.
  5. Wybierz sortowanie: 1 - Po pozycji na slajdzie, 2 - Alfabetycznie / numerycznie po nazwie. Domyślnie 1.
  6. Obrazki wskoczą do komórek. Siatka, jeśli była narysowana, zostanie na miejscu.
- **Preset siatki:** Te same co w przycisku Siatka: 1 - 3x2 (domyślna), 2 - 2x2, 3 - 3x3, 4 - 4x2, 5 - 4x3, 6 - 4x4, 7 - 6x3, 8 - 8x4, 9 - 12x6, 10 - 16x9, 11 - 32x18. Własny układ rozumie `5x3`, `5 x 3`, `5*3`, `5×3` i wielką literę `X`, np. `5X3`. Uwaga: sam numer `1` to preset 3x2, a nie siatka 1x1. Żeby dostać 1x1, wpisz `1x1`. Własny układ dopuszcza od 1x1 do 50x50.
- **Jak działa:**
  - Zbiera tylko obrazki z bieżącego slajdu: kształty o typie `msoPicture` albo `msoLinkedPicture`, z pominięciem kształtów o nazwie `SiatkaWierzch`. Jeśli na slajdzie nie ma ani jednego takiego obrazka, pokaże Na aktywnym slajdzie nie znaleziono żadnych obrazów. i wyjdzie.
  - Wykrywa siatkę z linii: liczy kształty o nazwie `SiatkaWierzch`. Linia, której `Width < Height`, to linia pionowa, linia, której `Height < Width`, to linia pozioma. Liczba kolumn to liczba linii pionowych + 1, liczba wierszy to liczba linii poziomych + 1. Nie sprawdza, gdzie dokładnie stoją linie ani czy są równo rozstawione, tylko je liczy. Jeśli siatka była zgrupowana, rozgrupowana albo ręcznie przemianowana, nie zostanie wykryta.
  - Siatka dzieli cały slajd od krawędzi do krawędzi, bez marginesów zewnętrznych. Szerokość komórki to `szerokość slajdu / liczba kolumn`, wysokość komórki to `wysokość slajdu / liczba wierszy`. Wewnętrzny rozmiar komórki to komórka minus 2 razy odstęp (po odstępie z każdej strony). Jeśli po odjęciu odstępu zostanie 2 pt albo mniej w którymś wymiarze, makro pokaże Podany odstęp jest zbyt duży dla wybranej siatki. i wyjdzie bez zmian.
  - Sortuje obrazki przed ułożeniem. Tryb 1, po pozycji: porównuje środek obrazka, wierszami od góry do dołu i w wierszu od lewej do prawej, z tolerancją 60 pt na środek w pionie. Jeśli środki dwóch obrazków różnią się w pionie o więcej niż 60 pt, wyżej jest ten wyżej, jeśli o 60 pt albo mniej, decyduje pozycja w poziomie. Tryb 2, naturalnie po nazwie: porównuje prefiks nazwy bez rozróżniania wielkości liter, a potem pierwszą liczbę w nazwie jako liczbę, więc kolejność to 1, 2, ..., 10, a nie 1, 10, 2. Przy tym samym prefiksie nazwa bez liczby jest przed nazwą z liczbą. Akceptuje też wpisanie `alfabetycznie` albo `numerycznie` zamiast `2`.
  - Dla każdego obrazka, po kolei, liczy komórkę: wiersz `(i - 1) \ liczba kolumn`, kolumna `(i - 1) Mod liczba kolumn`, i środek komórki. Potem zeruje obrót (`Rotation = 0`) i przycięcie (`CropLeft / CropTop / CropRight / CropBottom = 0`), ustawia `LockAspectRatio = True`, liczy skalę `min(wewnętrzna szerokość komórki / szerokość obrazka, wewnętrzna wysokość komórki / wysokość obrazka)` i skaluje przez `ScaleWidth`, a na końcu centruje środek obrazka dokładnie w środku komórki.
  - Siatki nie rusza: linii `SiatkaWierzch` nie przesuwa, nie usuwa ani nie zmienia ich kolejności warstw. Jeśli siatka była na wierzchu, po ułożeniu obrazków nadal będzie na wierzchu.
- **Limity / czego nie da się:**
  - Nie działa na wszystkich slajdach naraz. Tylko na bieżącym. Na każdym slajdzie musisz kliknąć osobno.
  - Nie bierze obrazków w grupie, obrazków w symbolach zastępczych, wykresów, SmartArt, kształtów z wypełnieniem obrazkiem ani wideo. Liczy tylko kształty najwyższego poziomu o typie `msoPicture` albo `msoLinkedPicture`. Obrazek w grupie zostanie pominięty, nawet jeśli go widać na slajdzie.
  - Nie przycina i nie wypełnia komórki. To jest tryb dopasuj, a nie okładka. Jeśli obrazek ma inne proporcje niż komórka, w komórce zostaną puste pasy. Żeby wypełnić komórkę, użyj Wypełnij i Przesuń Kadr na pojedynczym obrazku.
  - Nie zachowuje oryginalnej pozycji, rozmiaru, obrotu ani przycięcia. Wszystko jest nadpisywane. Oryginalny kadr przepada, jeśli nie masz kopii prezentacji. Cofnij (Ctrl+Z) przywróci zmiany tylko do zapisania i zamknięcia, tak jak przy innych operacjach na kształtach.
  - Nie ma marginesów zewnętrznych ani różnego odstępu z każdej strony. Komórki zaczynają się od krawędzi slajdu, a jeden odstęp wewnętrzny dotyczy wszystkich czterech stron każdego obrazka.
  - Nie ma podglądu. Nie zobaczysz układu przed zastosowaniem. Dopiero po kliknięciu obrazki wskoczą do komórek.
  - Nie ma ponowienia przy błędnym wpisie. Puste okno siatki albo odstępu przerywa makro, błędny format siatki albo odstęp poza zakresem 0-200 pt pokazuje komunikat i przerywa makro. Żeby spróbować jeszcze raz, musisz kliknąć przycisk od nowa. Wyjątek to sortowanie: puste okno albo Anuluj w oknie sortowania nie przerywa, tylko wybiera tryb 1, po pozycji.
  - Sortowanie po pozycji ma sztywną tolerancję 60 pt. Przy bardzo gęstej siatce i małych komórkach dwa różne wiersze mogą wpaść w tę tolerancję i zostać potraktowane jako jeden wiersz. Przy bardzo rozrzuconych obrazkach wiersz może zostać podzielony.
  - Sortowanie naturalne patrzy tylko na pierwszą liczbę w nazwie. Kolejne liczby w nazwie nie mają znaczenia, a przy tym samym prefiksie i tej samej liczbie decyduje zwykłe porównanie całej nazwy.
  - Jeśli obrazków jest więcej niż komórek, nadmiarowe obrazki zostaną bez zmian, a makro pokaże komunikat z liczbą obrazków i liczbą komórek i przerwie pętlę. Jeśli obrazków jest mniej niż komórek, puste komórki zostaną puste. Nie ma wypełniania ani duplikowania.
  - Nie sprawdza, czy obrazek jest ukryty. Ukryty obrazek też zostanie zebrany, posortowany i ułożony w komórce, i może zająć komórkę widocznemu obrazkowi.
  - Nie działa bez aktywnego okna ani aktywnego slajdu. W takim przypadku wychodzi cicho, bez komunikatu.
  - Zostawia `LockAspectRatio = True`. Jeśli wcześniej było wyłączone, zostanie włączone.
  - Nie zapisuje ustawień. Za każdym razem pytasz od nowa o siatkę, odstęp i sortowanie.

---

## Czego nie da się zrobić: limity ogólne

- **Nie ma wersji na macOS, na telefon ani na PowerPoint Online.** Cały dodatek to VBA + Windows API. W przeglądarce i na Macu nie zadziała.
- **Nie ma cofania dla wszystkiego.** Cofnij (Ctrl+Z) działa dla części operacji na kształtach, ale nie przywróci wiarygodnie: usuniętych przejść, tła, zamiany kształtu na PNG, usuniętej siatki po zapisaniu ani masowej zamiany po zapisaniu i zamknięciu.
- **Nie ma zapamiętywania między sesjami.** Zapamiętana szerokość, wysokość, rozmiar i ostatnie pary zamiany trzymane są w zmiennych modułu. Po restarcie PowerPointa znikają.
- **Nie ma pracy w tle ani wsadowej na wielu plikach.** Każde makro działa na bieżącej prezentacji. Nie przetworzy folderu z prezentacjami. Wyjątek to Utwórz Slajdy z Folderu, które przetwarza folder z obrazkami i wideo, ale tylko do jednej bieżącej prezentacji.
- **Nie ma obsługi błędów z komunikatem dla wszystkiego.** Część makr używa `On Error Resume Next` i wychodzi cicho. Jeśli przycisk nic nie robi, to często oznacza ukryty błąd, brak formularza albo brak zaznaczenia.
- **Nie ma ochrony przed nadpisaniem.** Eksport nadpisuje pliki o tych samych nazwach (`Slajd_01.pdf` itd.) bez pytania. Tło nadpisuje poprzednie tło. Siatka usuwa starą siatkę. Spis treści usuwa stare slajdy spisu. Utwórz Slajdy z Folderu w trybie od nowa usuwa wszystkie slajdy.
- **Nie ma logów.** Nie ma pliku dziennika z tym, co makro zrobiło. Jedyny ślad to komunikaty na ekranie i `_info.txt` przy wypakowaniu elementów.
- **Nie da się odzyskać źródła pliku, który nie był wstawiony tym dodatkiem.** Jeśli plik był wstawiony standardowo, jego prawdziwa nazwa jest już stracona. Dodatek nie czyta historii Eksploratora ani przeglądarki wstecz.
- **Nie da się wstawić pliku jako linku z pamięcią.** Wstawianie zawsze osadza plik (`SaveWithDocument = True`), nie linkuje. Jeśli chcesz link, musisz użyć standardowego Wstawiania, ale wtedy bez tagów.
- **Nie da się zamienić wideo na tło, wideo online na PNG ani dźwięku na obrazek.** Te ścieżki są celowo zablokowane, bo PowerPoint ich nie obsługuje.
- **Nie da się wyciągnąć tekstu z obrazka ani z pliku OLE.** Wypakowanie elementów nie robi OCR i nie otwiera osadzonych dokumentów.
- **Nie da się ustawić tła ani logo we wzorcu tym dodatkiem.** Tło to tło slajdu, logo to kształt na slajdzie. Wzorzec trzeba edytować ręcznie w widoku Wzorca slajdów.
- **Nie da się wymusić eksportu MP4 z wideo tym przyciskiem.** Przycisk Eksportuj Do Wideo MP4 blokuje wideo. Jeśli musisz wyeksportować prezentację z wideo, użyj wbudowanego eksportu PowerPointa ręcznie albo przycisku Eksportuj Slajdy Pojedynczo (z ryzykiem słabej jakości).
- **Nie da się otworzyć panelu Formatuj tło i jednocześnie ustawić tła jednym kliknięciem.** Przycisk Formatuj Tło tylko otwiera panel. Ustawienie tła to osobna ręczna czynność w panelu.
- **Nie da się utworzyć slajdów z folderu z zachowaniem źródła pliku.** Przycisk Utwórz Slajdy z Folderu nie zapisuje tagów źródła, nie skanuje podfolderów i w trybie od nowa usuwa wszystkie slajdy bez dodatkowego potwierdzenia.
- **Nie da się dopasować do siatki obrazków w grupie, symboli zastępczych, wideo ani kształtów.** Przycisk Dopasuj Obrazy do Siatki bierze tylko obrazki najwyższego poziomu (`msoPicture` / `msoLinkedPicture`) na bieżącym slajdzie.
- **Nie da się dopasować do siatki z marginesami zewnętrznymi ani z wypełnieniem komórki.** Przycisk Dopasuj Obrazy do Siatki dzieli cały slajd od krawędzi do krawędzi i dopasowuje obrazek do komórki bez przycinania, więc przy innych proporcjach zostają puste pasy.

---

## Uwagi dla deweloperów

### RibbonX i przechwytywanie wklejania

Jeśli używasz przechwytywania wklejania, w RibbonX musi być:

```xml
<command idMso="Paste" onAction="PrzechwycWklejanie" />
```

i procedura musi mieć nagłówek bez `control As IRibbonControl`:

```vba
Public Sub PrzechwycWklejanie()
```

a nie:

```vba
Sub PrzechwycWklejanie(control As IRibbonControl, ByRef cancelDefault As Boolean)
```

Inaczej przechwytywanie nie zadziała. To samo dotyczy innych procedur wołanych z wstążki bez `control`.

### Makra a lista makr (Alt+F8)

Jeśli wyciągniesz kod z `.ppam` i wkleisz go do `.pptx` albo `.pptm`, makra mogą nie pojawić się na liście Alt+F8, dopóki nie usuniesz z nagłówków `(control As IRibbonControl)`.

Jeśli procedura ma nagłówek w stylu:

```vba
Sub PokazHistoriePlikow(Optional control As IRibbonControl)
```

to żeby była widoczna na liście, wstaw wrapper:

```vba
Sub PokazHistoriePlikow()
    PokazHistoriePlikow
End Sub
```

### Własne ikony i edytor wstążki

- Do edycji wstążki: Office RibbonX Editor.
- Własne ikony: ustaw `idMso=""` na ikonę z galerii Office 2010 Add-In: Icons Gallery.
- Ikony w tym dodatku używają wbudowanych `idMso`. Jeśli zmienisz `idMso`, ikona może zniknąć.

### Jak wyciągnąć kod VBA z pliku `.ppam`

```bash
pip install oletools
olevba "sciezka\do\pliku.ppam" > kod_vba.txt
```

albo:

```bash
olevba -c "sciezka\do\pliku.ppam" > kod_vba.txt
```

albo z pliku `vbaProject.bin` wyciągniętego ze środka archiwum `.ppam` (`.ppam` to ZIP):

```bash
olevba -c "sciezka\do\vbaProject.bin" > kod_vba.txt
```

### Inny prosty sposób na pliki użyte w prezentacji

Jeśli chcesz tylko dostać się do plików użytych w prezentacji, bez dodatku: zmień rozszerzenie pliku z `.pptx` na `.zip`, wypakuj archiwum i zajrzyj do podkatalogu `MEDIA` (w środku `ppt\media\`). Dostaniesz oryginalne obrazki, wideo i audio, ale bez nazw kształtów, bez tekstów i bez informacji, który plik jest na którym slajdzie. Dodatek robi to samo, ale z nazwami i podziałem na slajdy.

---

## Licencja i kontakt

Dodatek jest udostępniony tak, jak jest, bez gwarancji. Przed użyciem na ważnej prezentacji przetestuj go na kopii.

Jeśli znajdziesz błąd, dopisz: wersję PowerPointa, wersję Windows, dokładny przycisk, co było zaznaczone i co się pojawiło na ekranie. Bez tego trudno odtworzyć błąd, bo część makr wychodzi cicho.
