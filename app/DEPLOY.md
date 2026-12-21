# Uruchomienie aplikacji Money Money (raz, ok. 15 minut)

Potrzebne są dwa darmowe konta: **Supabase** (baza danych i logowanie) i **Cloudflare** (strona i pobieranie kursów).
Do repozytorium nie trafiają żadne Twoje dane ani hasła – klucze wpisujesz tylko w ustawieniach Cloudflare.

## 1. Supabase – baza i logowanie

1. Wejdź na <https://supabase.com>, załóż konto (np. przez GitHub) i kliknij **New project**.
   - Nazwa: `money-money`, region: **Europe** (albo Frankfurt), hasło do bazy: **Generate a password** i zapisz.
   - **Data access**: zaznacz wszystkie trzy opcje (Enable Data API, Grant API access to new tables automatically,
     Enable RLS on new tables automatically).
2. Gdy projekt się utworzy: menu po lewej **SQL Editor → New query**. Otwórz plik
   [`app/supabase/schema.sql`](supabase/schema.sql) z repozytorium, skopiuj całość, wklej i kliknij **Run**.
   Powinno pojawić się „Success. No rows returned”.
3. **Authentication → Users → Add user → Create new user**: wpisz swój e-mail i hasło (to będzie logowanie
   do aplikacji), zaznacz **Auto Confirm User**.
4. **Authentication → Sign In / Providers** (albo **Settings**): wyłącz **Allow new users to sign up**,
   żeby nikt inny nie mógł założyć konta.
5. **Project Settings → API** (albo **Data API / API Keys**) – skopiuj dwie rzeczy:
   - **Project URL** (np. `https://abcd1234.supabase.co`),
   - klucz **anon public** albo **publishable** (długi ciąg znaków). Ten klucz jest publiczny z założenia –
     dostęp do danych i tak wymaga zalogowania, a reguły w bazie pokazują każdemu tylko jego wiersze.
     **Nie** kopiuj klucza `service_role` / `secret`.

## 2. Cloudflare – strona i kursy

Projekt typu **Worker** (Cloudflare tworzy go domyślnie). Konfiguracja jest w pliku `app/wrangler.jsonc`.

1. Wejdź na <https://dash.cloudflare.com>, załóż konto.
2. **Workers & Pages → Create → Import a repository** i wybierz repozytorium `Money-maker`
   (Cloudflare poprosi o dostęp do GitHuba – wystarczy to jedno repozytorium). Nazwa projektu: `money-maker`.
3. Ustawienia budowania (przy tworzeniu albo później: projekt → **Settings → Build**):
   - **Root directory (Path):** `app`,
   - **Build command:** `npm run build`,
   - **Deploy command:** `npx wrangler deploy`.
4. **Build variables** (Settings → Build → **Variables and secrets** dla budowania – nie mylić ze zmiennymi
   Workera w Settings → Variables and Secrets): dodaj dwie zwykłe zmienne (typ Text):
   - `VITE_SUPABASE_URL` = Project URL z Supabase,
   - `VITE_SUPABASE_ANON_KEY` = klucz anon / publishable z Supabase.
5. **Deployments → Retry build** (albo nowe wysłanie zmian do GitHuba). Po 1–2 minutach aplikacja działa pod adresem
   w stylu `https://money-maker.TWOJA-NAZWA.workers.dev` (widoczny w Overview / Domains).

(Projekt typu **Pages** też zadziała: root `app`, build `npm run build`, output `dist`, te same dwie zmienne.)

## 3. Pierwsze uruchomienie

1. Otwórz adres aplikacji, zaloguj się e-mailem i hasłem z kroku 1.3.
2. **Import**: przeciągnij (albo wybierz) wszystkie eksporty naraz – 3 pliki CSV z Trading 212 i 3 pliki XLSX z XTB
   (wypakowane z ZIP) – i kliknij **Zapisz**.
3. **Dashboard**: porównaj z Excelem – wpłaty netto ok. 10 906 zł, gotówka ok. 28 zł, liczba akcji każdej pozycji.
4. Jeśli przy którejś pozycji jest gwiazdka (brak kursu z Yahoo), popraw jej symbol w zakładce **Instrumenty**.

Na telefonie: otwórz ten sam adres w przeglądarce i zaloguj się. (Instalacja jako aplikacja na ekranie
głównym – w kolejnym etapie.)

## Aktualizacje

Każda zmiana wysłana do repozytorium na GitHubie (gałąź `main`) wdraża się w Cloudflare sama w 1–2 minuty.

## Gdy coś nie działa

- **„Aplikacja nie ma jeszcze połączenia z bazą”** – brakuje zmiennych `VITE_SUPABASE_URL` / `VITE_SUPABASE_ANON_KEY`
  w **Build variables** w Cloudflare albo nie było ponownego budowania po ich dodaniu.
- **„Zły e-mail albo hasło”** – sprawdź użytkownika w Supabase (Authentication → Users), czy jest potwierdzony.
- **Wszystkie pozycje z gwiazdką** – Yahoo nie odpowiada funkcji `/api/...` na Cloudflare. Otwórz w przeglądarce
  `https://TWOJ-ADRES/api/quote?symbols=KO` i wyślij mi wynik.
