# Money Maker

Dashboard do śledzenia osobistego portfela inwestycyjnego w Excelu (Microsoft 365, Windows).
Wszystkie kwoty w PLN.

Repozytorium zawiera **tylko kod makr**. Skoroszyt `Money Money.xlsm` z danymi
portfela nie jest tu przechowywany (patrz `.gitignore`).


## Aplikacja webowa (w budowie)

Folder [`app/`](app/) – aplikacja „Money Money” na telefon i komputer (React + Supabase + Cloudflare Pages),
plan: [`APP_PLAN.md`](APP_PLAN.md), uruchomienie: [`app/DEPLOY.md`](app/DEPLOY.md). Excel działa dalej równolegle.

## Zawartość

Kod VBA jest podzielony na 9 modułów (każdy poniżej limitu ok. 64 KB na moduł):

| Plik | Opis |
|---|---|
| `vba/PortfelKursy.bas` | Ustawienia (stałe, kolory), kursy z Yahoo, aktualizacja przy otwarciu, historia portfela. |
| `vba/PortfelTransakcje.bas` | Arkusz „Nowe transakcje”, zapis do rejestru, dodawanie nowych instrumentów. |
| `vba/PortfelWidoki.bas` | Instalator, Dashboard, arkusz Dane, przyciski, motyw. |
| `vba/PortfelHistoria.bas` | Odtworzenie historii wartości portfela z eksportów brokerów. |
| `vba/PortfelSzczegoly.bas` | Arkusz Szczegóły: ostatnia sesja, mapa portfela, skąd zysk, sektory i kraje. |
| `vba/PortfelSpolka.bas` | Arkusz Sprawdź spółkę: analiza akcji i ETF-ów (zwroty, spadki, dywidendy). |
| `vba/PortfelAnaliza.bas` | Arkusz Analiza: porównanie z S&P 500 i WIG, notowania indeksów z Yahoo. |
| `vba/PortfelDywidendy.bas` | Arkusz Dywidendy, automat dywidend z Yahoo, szacunek podatku Belki. |
| `vba/PortfelImport.bas` | Import historii z Trading 212 (CSV) i XTB (XLSX). |

Pliki `.bas` są zapisane w kodowaniu **Windows-1250** z końcami linii CRLF, bo tak importuje je
edytor VBA. Na GitHubie polskie znaki w podglądzie mogą wyglądać źle, ale pobrany plik
(*Download raw file*) jest poprawny.

## Arkusze skoroszytu

- **Dashboard** (ciemny motyw): kafelki z wartością portfela, zyskiem, stopą zwrotu, wpłatami, gotówką i dywidendami z 12 miesięcy; wykres wartości na tle wpłat; skład portfela według klasy i waluty; zysk/strata każdej pozycji; tabela pozycji z filtrem (Wszystkie / Akcje / ETF-y) i wyszukiwarką.
- **Dywidendy**: otrzymane dywidendy (łącznie, w tym roku, ostatnie 12 miesięcy, średnio miesięcznie, stopa od kosztu), wykres z 24 miesięcy, tabela spółek i historia wypłat; z boku szacunek podatku Belki.
- **Analiza**: portfel na tle S&P 500 i WIG (w złotych): wniosek jednym zdaniem, tabela porównania, wykres i wyniki miesiąc po miesiącu.
- **Nowe transakcje**: wpisywanie operacji (kupno, sprzedaż, wpłata, wypłata, dywidenda) i przycisk ZAPISZ TRANSAKCJE.
- **Transakcje**: rejestr wszystkich operacji; liczy jednostki, koszt średni, gotówkę i zrealizowany wynik.
- **Notowania**: kursy instrumentów i walut (Yahoo, potem `STOCKHISTORY`, potem cena zapasowa).
- **Pozycje** (ukryty): stan każdej pozycji.
- **Dane** (ukryty): tabela `HistoriaPortfela` i liczby, z których korzysta Dashboard.

## Instalacja / aktualizacja makr

1. Zrób kopię zapasową `Money Money.xlsm`.
2. Otwórz plik, włącz makra, naciśnij **Alt+F11**.
3. Usuń wszystkie moduły z folderu *Modules* (prawy klik → *Remove* → „Nie” przy pytaniu o eksport).
4. **File → Import File…** → kolejno 6 plików z katalogu `vba/`.
5. **Debug → Compile VBAProject** (bez komunikatów).
6. W Excelu **Alt+F8** → `InstallPortfolioTools` → *Uruchom*.
7. Zapisz plik (**Ctrl+S**).

Instalator można uruchamiać ponownie: nie usuwa transakcji ani historii. Dashboard i Analiza są
budowane od nowa, a przy pierwszym uruchomieniu tabela historii jest przenoszona z Dashboardu
do ukrytego arkusza Dane.

## Wpisywanie transakcji

Arkusz **Nowe transakcje**, jeden wiersz = jedna operacja, potem **ZAPISZ TRANSAKCJE**.

| Typ | Instrument | Liczba jednostek | Kwota (PLN) |
|---|---|---|---|
| Kupno | NVIDIA | 0,1620 | 99,99 |
| Sprzedaż | Apple | 0,2 | 250,00 |
| Wpłata | | | 500,00 |
| Dywidenda | Coca-Cola | | 4,12 |

- Kwota to zawsze suma w PLN (ile zapłaciłeś / dostałeś / ile wpłynęło).
- Przy pierwszym kupnie nowego tickera wybierz też giełdę (GPW, NASDAQ, NYSE, Xetra, LSE) i klasę (Akcje / ETF-y).
- Jeśli któryś wiersz ma błąd, nic nie jest zapisywane, a opis pojawia się w kolumnie *Status*.

## Kursy

- Pobierane przy otwarciu pliku (bez komunikatu) i przyciskiem **AKTUALIZUJ KURSY**.
- Źródło: nieoficjalne API Yahoo Finance (kursy mogą być opóźnione). Gdy Yahoo nie odpowie,
  używany jest kurs zamknięcia z `STOCKHISTORY`, a potem cena zapasowa.
- Spółki z Londynu notowane w pensach (np. National Grid) są przeliczane na GBP.
- Po każdej udanej aktualizacji do tabeli `HistoriaPortfela` (arkusz Dane) dopisywany jest wpis (jeden dziennie).

## Aktualizacja makr jednym kliknięciem

Moduł `vba/Aktualizator.bas` wstawia się raz, ręcznie. Potem **Alt+F8 → AktualizujMakra** pobiera
z tego repozytorium (gałąź `main`) listę `vba/moduly.txt` i wszystkie wymienione w niej pliki `.bas`,
podmienia moduły `Portfel*` w skoroszycie i uruchamia `InstallPortfolioTools`.

Wymaga jednorazowo: *Plik → Opcje → Centrum zaufania → Ustawienia Centrum zaufania → Ustawienia makr →*
**„Ufaj dostępowi do modelu obiektowego projektu VBA”**.

## Analiza (portfel na tle rynku)

- Porównanie z dwoma indeksami, domyślnie **S&P 500** (`^GSPC`) i **WIG** (`WIG.WA`), oba przeliczone na złote
  (kurs waluty z tego samego dnia). Nazwy i symbole Yahoo można zmienić w komórkach `I7:J8`
  (np. `WIG20.WA`, `^NDX`); notowania pobierają się przy każdej aktualizacji kursów (tabela `Benchmarki` w arkuszu Dane).
- **Zwrot portfela (TWR)**: zwroty między kolejnymi wpisami historii, z wyłączeniem wpłat i wypłat,
  mnożone łańcuchowo, więc można go uczciwie porównać ze zwrotem indeksu.
- **„Ile miałbyś dziś”**: na starcie historii cała wartość portfela trafia do indeksu, a każda kolejna
  wpłata/wypłata kupuje/sprzedaje jego jednostki po cenie z tego dnia.
- Na górze jedno zdanie z wnioskiem, pod nim tabela porównania, wykres zwrotu od początku i tabela
  okres po okresie (miesiąc albo rok, komórka `G33`).
- Analiza obejmuje okres od pierwszego wpisu w historii (19.11.2026); wcześniejszej historii wartości nie ma.

## Porządek w pliku

Instalator (`OrganizeWorkbook`) układa karty: Dashboard, Szczegóły, Analiza, Dywidendy, Sprawdź spółkę,
Nowe transakcje; arkusze techniczne (Notowania, Pozycje, Transakcje, Dane, Historia operacji) są ukryte
(prawy klik na karcie > Odkryj). Usuwa też ukryte nazwy `_xlpm.*` z błędem `#NAME?` (pozostałości po formułach LET)
i pusty arkusz Obligacje. Kolumny tabeli historii portfela liczą poprzedni wiersz przez `INDEX` zamiast ulotnego
`OFFSET`, więc nie przeliczają się przy każdej zmianie w pliku.

## Wczytanie eksportów (historia, dywidendy, transakcje)

Jeden przycisk zamiast dawnych IMPORT TRADING 212 / IMPORT XTB: te same pliki zasilają dywidendy, wyniki sprzedaży
(Belka), nowe transakcje w rejestrze i historię wartości portfela.


Przycisk **WCZYTAJ EKSPORTY** (arkusz Analiza, makro `WczytajEksporty`): wybierasz eksporty (CSV z Trading 212,
XLSX z XTB; można wszystkie naraz albo po kolei). Operacje zapisują się w ukrytym arkuszu **Historia operacji**
(tabela `OperacjeHistoria`); kolejne pliki są dopisywane, powtórzone operacje pomijane. Wycena zawsze
liczy się ze wszystkich zapisanych operacji: na koniec każdego miesiąca jednostki × kurs zamknięcia z Yahoo
(w PLN) + gotówka, oraz wpłaty netto. Wynik trafia do `HistoriaPortfela` (godzina 23:59 = punkt odtworzony)
i do tabeli `WycenaMiesieczna` w arkuszu Historia operacji. Bez wybierania plików makro przelicza z zapisanych operacji.
Pliki są czytane tylko lokalnie.

## Szczegóły portfela (arkusz Szczegóły)

Przycisk SZCZEGÓŁY na Dashboardzie (moduł `PortfelSzczegoly`); wszystko formułami, odświeża się przy aktualizacji kursów:
- **Ostatnia sesja:** zmiana portfela w zł i % od poprzedniego zamknięcia (Yahoo `previousClose`, zapisywane w
  `Notowania!Y`) i po 3 pozycje, które najbardziej zyskały i straciły.
- **Mapa portfela:** kafelki od największej pozycji (z udziałem), kolor wg zwrotu od zakupu.
- **Skąd zysk:** dla portfela i każdej pozycji: koszt, wartość, zysk z kursu (z walutą), otrzymane dywidendy, razem.
- **Sektory i kraje:** tabela `SektoryKraje` wypełniana wstępnie (popularne spółki, giełda), do poprawienia ręcznie;
  podział wartości portfela wg sektora i kraju. Nowe pozycje: przycisk DOPISZ NOWE SPÓŁKI.

## Kalendarz dywidend i cel (arkusz Dywidendy, pod wykresem 24 miesięcy)

- **Kalendarz na 12 miesięcy:** wypłaty z ostatnich 12 miesięcy (data ustalenia prawa) przesunięte o rok, przy obecnej
  liczbie jednostek, netto w PLN (tabela `KalendarzDywidend` w arkuszu Dane, odświeżana razem z dywidendami przy
  aktualizacji kursów). Wykres miesięczny, suma 12 miesięcy i lista 8 najbliższych wypłat.
- **Cel:** dywidendy miesięcznie i wartość portfela. Wpisujesz cele, dopłatę miesięczną (puste = średnia z ostatnich
  12 miesięcy z historii) i zakładany zwrot roczny (domyślnie 7%). Pokazuje postęp (pasek) i szacowany miesiąc
  osiągnięcia celu (funkcja NPER); dla dywidend przy dzisiejszej stopie dywidendy portfela.

## Sprawdź spółkę (akcje i ETF-y)

Arkusz **Sprawdź spółkę** (moduł `PortfelSpolka`, przycisk SPRAWDŹ SPÓŁKĘ na Dashboardzie): symbol Yahoo w `C4`
(lista swoich pozycji albo dowolny, np. `KO`, `XTB.WA`, `VWCE.DE`) i przycisk SPRAWDŹ. Dane: miesięczne notowania
z ~11 lat z dywidendami (Yahoo). Pokazuje: cenę i zakres 52 tygodni; średni roczny zwrot z dywidendami z 1/3/5/10 lat
w walucie i w złotych na tle S&P 500 (SPY z dywidendami, w PLN); największy spadek i czas odrabiania; dywidendy
(stopa z 12 mies., wykres rocznych kwot z 10 lat, średni wzrost z 5 lat, lata wypłat i podwyżek z rzędu,
częstotliwość, ETF akumulujący/dystrybucyjny); Twoją pozycję (jednostki, wartość, zysk, stopa od kosztu,
otrzymane dywidendy, dochód z dywidend na rok, stopa od kosztu za 5 i 10 lat) i krótkie sygnały faktów. Bez wskaźników wyceny.

Ocena „x/6” (wzorowana na Simply Wall St) w dwóch obszarach, każdy test spełnia / nie spełnia:
- **Dywidenda:** stopa > 2%, wypłaty ≥ 10 lat z rzędu, podwyżki ≥ 5 lat z rzędu, wzrost dywidendy w 5 lat > 3% rocznie,
  brak obniżki w 10 lat, stopa wyższa niż jej średnia z 5 lat (dla ETF akumulującego: nie dotyczy).
- **Długi termin:** 5 i 10 lat lepiej niż S&P 500 w złotych, 10 lat na plusie, największy spadek płytszy niż 40%,
  odrobiony w mniej niż 2 lata, kurs nie więcej niż 15% pod szczytem z 10 lat.

**Lista obserwowanych** (kolumny J:Q tego arkusza): symbole w kolumnie J, przycisk ODŚWIEŻ LISTĘ liczy dla każdego
oba wyniki x/6, stopę i wzrost dywidendy, zwrot z 5 lat w złotych i największy spadek.

## Dywidendy i podatek Belki

- **Automatycznie**: raz dziennie (przy aktualizacji kursów) makro pobiera z Yahoo dywidendy na akcję
  z ostatnich 5 lat i liczy: dywidenda na akcję × liczba jednostek w dniu ustalenia prawa (ex-date) × kurs waluty,
  minus podatek u źródła. Wyniki trafiają do tabeli `DywidendyHistoria` (arkusz Dane) ze źródłem
  „automatycznie (szacunek)”. To tylko statystyki: gotówka się nie zmienia.
- **Wypłaty otrzymane** (wpisane przez użytkownika albo typ Dywidenda w rejestrze) mają pierwszeństwo:
  automat liczy tylko dywidendy z ex-date po ostatniej wpisanej wypłacie danej spółki.
- **Pozycje z salda początkowego** nie mają daty zakupu; panel „Od kiedy masz akcje” w arkuszu Dywidendy
  mówi automatowi, od kiedy liczyć ich dywidendy wstecz. Bez daty automat liczy od dnia instalacji.
- **Prognoza na 12 miesięcy** = dywidendy na akcję z ostatnich 12 miesięcy × obecna liczba jednostek, netto.
  Z niej liczone są stopa dywidendy portfela i stopa od kosztu.
- Kursy walut do przeliczenia dywidend są bieżące (szacunek).
- **Podatek Belki (szacunek, dodatek)**: 19% od zrealizowanego wyniku ze sprzedaży w wybranym roku oraz dopłata
  do dywidend zagranicznych. Kwotę brutto i podatek pobrany u źródła wylicza się ze stawek w tabeli założeń
  (domyślnie PLN 19%, USD 15%, GBP 0%, EUR 0%; można je zmienić). Urząd liczy koszt metodą FIFO i po kursach NBP,
  więc wynik to tylko orientacja; do PIT-38 służy PIT-8C od brokera.

## Import z Trading 212

**WCZYTAJ EKSPORTY** (arkusz Analiza) wczytuje pliki CSV z historii konta
(Trading 212 → Historia → Eksportuj; można zaznaczyć kilka plików naraz):

- **dywidendy** z całej historii → tabela `DywidendyHistoria` (kwota netto i podatek pobrany u źródła),
- **wynik sprzedaży** sprzed dnia salda początkowego → tabela `WynikiSprzedazy` (do szacunku podatku Belki),
- **zakupy, sprzedaże, wpłaty i wypłaty** po dniu salda początkowego → rejestr w arkuszu Transakcje
  (wcześniejsze operacje są już w saldzie początkowym). Nowe spółki są dodawane automatycznie.
  Wydatki kartą są liczone jako wypłata z portfela, a cashback jako wpłata.

Każdy zaimportowany wiersz ma klucz (kolumna S w Transakcjach, kolumna „Klucz” w tabelach), więc ponowny
import tych samych plików niczego nie dubluje. Dzień salda początkowego jest zapisany w `Dane!AB32`.

## Import z XTB

**WCZYTAJ EKSPORTY** wczytuje też pliki XLSX z historii rachunków XTB (zwykły, IKE, IKZE):

- **dywidendy** → `DywidendyHistoria` ze źródłem „XTB”, „XTB IKE” albo „XTB IKZE”
  (IKE i IKZE są pomijane w szacunku podatku Belki),
- **zamknięte pozycje** z rachunku zwykłego sprzed dnia salda → `WynikiSprzedazy`,
- **zakupy, sprzedaże, wpłaty i wypłaty** po dniu salda → rejestr transakcji.
  Przelewy między rachunkami XTB (np. wpłata na IKE z rachunku zwykłego) są pomijane.

Oba importy rozpoznają operacje wpisane wcześniej ręcznie w „Nowe transakcje” (ta sama operacja,
instrument, liczba jednostek i kwota) i dopisują do nich klucz zamiast dodawać drugi wiersz.
