import { lazy, Suspense, useEffect, useState } from 'react';
import type { Session } from '@supabase/supabase-js';
import { supabase } from './lib/supabase';
import { usePortfolio } from './usePortfolio';
import Login from './pages/Login';
import Dashboard from './pages/Dashboard';
import { InstallButton, IosInstallHint } from './components/Install';
import NavIcon from './components/NavIcon';
// Import (z biblioteką do plików Excel) i Instrumenty ładują się dopiero po wejściu na ekran.
const ImportPage = lazy(() => import('./pages/ImportPage'));
const Instruments = lazy(() => import('./pages/Instruments'));
const Dividends = lazy(() => import('./pages/Dividends'));
const Analysis = lazy(() => import('./pages/Analysis'));
const StockCheck = lazy(() => import('./pages/StockCheck'));
const Details = lazy(() => import('./pages/Details'));
const ManualEntry = lazy(() => import('./pages/ManualEntry'));

type Tab = 'dashboard' | 'details' | 'dividends' | 'analysis' | 'stock' | 'import' | 'manual' | 'instruments';
const TABS: { id: Tab; label: string; short?: string }[] = [
  { id: 'dashboard', label: 'Dashboard', short: 'Start' },
  { id: 'details', label: 'Szczegóły', short: 'Detale' },
  { id: 'dividends', label: 'Dywidendy' },
  { id: 'analysis', label: 'Analiza' },
  { id: 'stock', label: 'Spółka' },
  { id: 'import', label: 'Dane' },
];
/** Zakładka "Dane": import, ręczne operacje i instrumenty. */
const DATA_TABS: { id: Tab; label: string }[] = [
  { id: 'import', label: 'Import' },
  { id: 'manual', label: 'Dodaj ręcznie' },
  { id: 'instruments', label: 'Instrumenty' },
];
const isData = (t: Tab) => DATA_TABS.some((d) => d.id === t);

function tabFromHash(): Tab {
  const h = window.location.hash.replace('#', '');
  return ([...TABS, ...DATA_TABS].find((t) => t.id === h)?.id ?? 'dashboard') as Tab;
}

export default function App() {
  const [session, setSession] = useState<Session | null>(null);
  const [ready, setReady] = useState(false);
  const [tab, setTab] = useState<Tab>(tabFromHash());
  const portfolio = usePortfolio(!!session);

  useEffect(() => {
    if (!supabase) {
      setReady(true);
      return;
    }
    supabase.auth.getSession().then(({ data }) => {
      setSession(data.session);
      setReady(true);
    });
    const { data } = supabase.auth.onAuthStateChange((_e, s) => setSession(s));
    return () => data.subscription.unsubscribe();
  }, []);

  useEffect(() => {
    const onHash = () => setTab(tabFromHash());
    window.addEventListener('hashchange', onHash);
    return () => window.removeEventListener('hashchange', onHash);
  }, []);

  const go = (t: Tab) => {
    window.location.hash = t;
    setTab(t);
    window.scrollTo(0, 0);
  };

  if (!supabase) {
    return (
      <div className="login">
        <div className="panel">
          <h1>Money Money</h1>
          <p className="muted">
            Aplikacja nie ma jeszcze połączenia z bazą. Ustaw zmienne <code>VITE_SUPABASE_URL</code> i{' '}
            <code>VITE_SUPABASE_ANON_KEY</code> (instrukcja: <code>app/DEPLOY.md</code>).
          </p>
        </div>
      </div>
    );
  }
  if (!ready) return null;
  if (!session) return <Login />;

  return (
    <div className="app">
      <header className="topbar">
        <div className="brand">
          <img src="/icon.svg" alt="" />
          Money Money
        </div>
        <nav className="nav">
          {TABS.map((t) => (
            <button key={t.id} className={tab === t.id || (t.id === 'import' && isData(tab)) ? 'active' : ''} onClick={() => go(t.id)}>
              {t.label}
            </button>
          ))}
        </nav>
        <div className="spacer" />
        <InstallButton />
        <button className="btn hide-mobile" onClick={() => void portfolio.reload()} disabled={portfolio.loading || portfolio.pricing}>
          {portfolio.pricing ? 'Pobieram kursy…' : 'Odśwież'}
        </button>
        <button className="btn" onClick={() => void supabase!.auth.signOut()}>
          Wyloguj
        </button>
      </header>
      <main className="main">
        {portfolio.error && <div className="notice bad" style={{ marginBottom: 12 }}>Błąd: {portfolio.error}</div>}
        {tab === 'dashboard' && <IosInstallHint />}
        {tab === 'dashboard' && <Dashboard p={portfolio} onImport={() => go('import')} />}
        <Suspense fallback={<div className="empty muted">Wczytywanie…</div>}>
          {tab === 'details' && <Details p={portfolio} />}
          {tab === 'dividends' && <Dividends p={portfolio} />}
          {tab === 'analysis' && <Analysis p={portfolio} />}
          {tab === 'stock' && <StockCheck p={portfolio} />}
          {isData(tab) && (
            <div className="subnav">
              {DATA_TABS.map((t) => (
                <button key={t.id} className={tab === t.id ? 'active' : ''} onClick={() => go(t.id)}>
                  {t.label}
                </button>
              ))}
            </div>
          )}
          {tab === 'import' && <ImportPage p={portfolio} />}
          {tab === 'manual' && <ManualEntry p={portfolio} />}
          {tab === 'instruments' && <Instruments p={portfolio} />}
        </Suspense>
      </main>
      <nav className="bottom-nav">
        {TABS.map((t) => (
          <button key={t.id} className={tab === t.id || (t.id === 'import' && isData(tab)) ? 'active' : ''} onClick={() => go(t.id)} aria-label={t.label}>
            <NavIcon id={t.id} />
            <span>{t.short ?? t.label}</span>
          </button>
        ))}
      </nav>
    </div>
  );
}
