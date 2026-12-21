import { useEffect, useState } from 'react';

// Instalacja aplikacji na ekranie głównym: Chrome / Edge / Android dają własne okno instalacji,
// iPhone (Safari) - tylko z menu Udostępnij, więc pokazujemy krótką podpowiedź.
interface InstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed' }>;
}

let deferred: InstallPromptEvent | null = null;
const listeners = new Set<() => void>();
if (typeof window !== 'undefined') {
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferred = e as InstallPromptEvent;
    listeners.forEach((l) => l());
  });
  window.addEventListener('appinstalled', () => {
    deferred = null;
    listeners.forEach((l) => l());
  });
}

const standalone = () =>
  window.matchMedia?.('(display-mode: standalone)').matches || (navigator as Navigator & { standalone?: boolean }).standalone === true;

export function InstallButton() {
  const [, setTick] = useState(0);
  useEffect(() => {
    const l = () => setTick((t) => t + 1);
    listeners.add(l);
    return () => {
      listeners.delete(l);
    };
  }, []);
  if (!deferred || standalone()) return null;
  return (
    <button
      className="btn"
      onClick={() => {
        const e = deferred;
        if (!e) return;
        void e.prompt().then(() => e.userChoice).finally(() => {
          deferred = null;
          setTick((t) => t + 1);
        });
      }}
    >
      Zainstaluj
    </button>
  );
}

const HINT_KEY = 'mm.installHint.dismissed';

export function IosInstallHint() {
  const [show, setShow] = useState(() => {
    try {
      const ios = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
      return ios && !standalone() && localStorage.getItem(HINT_KEY) !== '1';
    } catch {
      return false;
    }
  });
  if (!show) return null;
  return (
    <div className="notice install-hint">
      <div>
        <b>Money Money jak aplikacja:</b> w Safari stuknij <b>Udostępnij</b> (kwadrat ze strzałką) → <b>Do ekranu początkowego</b>. Otworzy się na pełnym ekranie, bez
        paska przeglądarki.
      </div>
      <button
        className="btn small-btn"
        onClick={() => {
          try {
            localStorage.setItem(HINT_KEY, '1');
          } catch {
            /* bez zapamiętania */
          }
          setShow(false);
        }}
      >
        OK
      </button>
    </div>
  );
}
