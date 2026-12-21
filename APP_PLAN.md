# Aplikacja „Money Money” – plan, etap 1

Status: etapy 1–3 zbudowane (kod w `app/`, uruchomienie: `app/DEPLOY.md`). Etap 2: Dywidendy (kalendarz, prognoza, cel) i Analiza (S&P 500 TR i mWIG40TR w PLN). Etap 3: Sprawdź spółkę (ocena x/6, obserwowane), Szczegóły (ostatnia sesja, mapa, sektory i kraje, skąd zysk), ręczne transakcje (zakładka Dane) i instalacja na telefonie (PWA).

Aplikacja webowa (telefon + komputer) z prywatną bazą i logowaniem. Excel działa dalej, dopóki aplikacja
nie przejmie wszystkich funkcji. W repozytorium jest tylko kod – żadnych danych ani kluczy.

## Zakres etapu 1

1. **Logowanie** – e-mail i hasło, jedno konto (rejestracja nowych kont wyłączona).
2. **Import eksportów** – CSV z Trading 212 i XLSX z XTB (rachunek, IKE, IKZE). Pliki są czytane w przeglądarce,
   do bazy trafiają tylko operacje. Powtórzone operacje są pomijane (te same klucze co w Excelu), więc można
   wgrywać pliki po kolei i na nowo.
3. **Instrumenty** – lista spółek i ETF-ów z importu z symbolem Yahoo (zgadywanym jak w Excelu), nazwą i klasą
   (akcja / ETF). Symbol można poprawić ręcznie.
4. **Dashboard** – wartość portfela, zysk, stopa zwrotu, wpłaty netto, gotówka, dywidendy z 12 miesięcy;
   wykres wartości i wpłat od pierwszej wpłaty (02.2024); skład wg klasy i waluty; tabela pozycji;
   zysk/strata każdej pozycji.

Poza etapem 1 (kolejne etapy): kalendarz i cel dywidend, porównanie z S&P 500 i mWIG40, Sprawdź spółkę,
Szczegóły (sesja, mapa, sektory), ręczne dodawanie transakcji, instalacja na ekranie telefonu (PWA).

## Ekrany

| Ekran | Telefon | Komputer |
|---|---|---|
| Logowanie | e-mail + hasło | to samo |
| Dashboard | kafelki w 2 kolumnach, wykres, lista pozycji (karty) | kafelki w rzędzie, wykres + skład obok, tabela pozycji |
| Import | wybór plików, podsumowanie: nowe / pominięte, okres i liczba operacji wg brokera | to samo |
| Instrumenty | lista z edycją symbolu Yahoo, nazwy i klasy | tabela |

Nawigacja: na telefonie pasek na dole (Dashboard, Import, Instrumenty), na komputerze pasek u góry.
Ciemny motyw jak w Excelu, język polski, kwoty w złotych.

## Jak liczony jest portfel

Wszystko wprost z operacji – bez zapisywania punktów raz dziennie jak w Excelu:

- **Jednostki** każdej pozycji na dowolny dzień = suma kupna − sprzedaży do tego dnia.
- **Gotówka** = suma przepływów w każdej walucie (wpłaty, kupno, sprzedaż, dywidendy, odsetki, opłaty,
  wymiany walut, wydatki kartą), przeliczona na PLN.
- **Wpłaty netto** = wpłaty − wypłaty (wydatki kartą jak wypłata, cashback jak wpłata – jak w Excelu, wariant A);
  przelewy między rachunkami XTB (IKE/IKZE) się znoszą.
- **Wartość** na dzień = jednostki × kurs zamknięcia (Yahoo, w PLN po kursie waluty z tego dnia) + gotówka.
- **Koszt pozycji** = średni koszt zakupu w PLN (z kwot z eksportu), przy sprzedaży zmniejszany proporcjonalnie.
- **Stopa zwrotu** jak w Analizie: zwroty dzienne bez wpływu wpłat i wypłat, mnożone łańcuchowo.

Kontrola poprawności: dla eksportów do 26.11.2026 wynik musi się zgadzać z Excelem
(gotówka ok. 28 zł, wpłaty netto ok. 10 906 zł, liczba akcji każdej pozycji).

## Struktura danych (Supabase / Postgres)

Każda tabela ma `user_id` i regułę dostępu „tylko właściciel” (RLS).

- **instruments** – `key` (np. `T212:AAPL`, `XTB:PZU.PL`), `name`, `yahoo_symbol`, `currency`, `kind`
  (akcja / etf), `sector`, `country` (dwie ostatnie na później).
- **operations** – `op_key` (unikalny – chroni przed duplikatami), `broker` (T212 / XTB), `account`
  (zwykły / IKE / IKZE), `date`, `type` (buy, sell, deposit, withdrawal, dividend, dividend_tax, interest, tax, fee,
  fx, card, cashback, transfer, other), `instrument_key`, `units`, `amount` + `currency` (przepływ gotówki ze znakiem),
  `deposit` (wpływ na wpłaty netto, w walucie operacji – przeliczany na PLN kursem z dnia), `withholding`,
  `price_pln` (cena z transakcji – zapas do wyceny).
- **imports** – historia wgranych plików: nazwa, broker, data, liczba nowych i pominiętych operacji.

Kursy nie są w bazie: pobiera je mała funkcja na Cloudflare (`/api/quote`, `/api/history`) z Yahoo
i zapamiętuje na krótko (bieżące ~15 min, historyczne ~24 h).

## Technologia

- `app/` w tym repozytorium: React + TypeScript (Vite), wykresy Recharts, odczyt CSV (PapaParse) i XLSX (SheetJS).
- Supabase (darmowy plan): logowanie + baza.
- Cloudflare Pages (darmowy plan): hosting + funkcje do kursów z Yahoo.
- Testy (Vitest) dla importu i obliczeń portfela na przykładowych plikach (bez Twoich danych w repozytorium).

## Co robisz Ty (raz, ok. 15 minut – dostaniesz instrukcję krok po kroku)

1. Supabase: konto, nowy projekt, wklejenie gotowego pliku `schema.sql`, założenie swojego użytkownika,
   wyłączenie rejestracji. Skopiowanie adresu projektu i klucza publicznego („anon”).
2. Cloudflare: konto, nowy projekt Pages połączony z repozytorium na GitHubie, wpisanie dwóch zmiennych
   (adres i klucz z Supabase).
3. Otwarcie adresu aplikacji, zalogowanie, wgranie eksportów, porównanie z Excelem.

## Kolejność pracy w etapie 1

1. Szkielet aplikacji, motyw, nawigacja, logowanie.
2. Import T212 i XTB + testy na przykładowych plikach; po mojej stronie sprawdzenie na Twoich plikach
   lokalnie (bez wysyłania ich gdziekolwiek) – zgodność z Excelem.
3. Funkcje kursów (Cloudflare) i silnik portfela (jednostki, gotówka, wpłaty, wartość, koszt, stopa zwrotu).
4. Dashboard (telefon i komputer).
5. Plik `schema.sql` i instrukcja wdrożenia.
