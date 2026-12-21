import { useState, type FormEvent } from 'react';
import { supabase } from '../lib/supabase';

export default function Login() {
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const submit = async (e: FormEvent) => {
    e.preventDefault();
    if (!supabase) return;
    setBusy(true);
    setError(null);
    const { error: err } = await supabase.auth.signInWithPassword({ email: email.trim(), password });
    if (err) setError(err.message === 'Invalid login credentials' ? 'Zły e-mail albo hasło.' : err.message);
    setBusy(false);
  };

  return (
    <div className="login">
      <form className="panel" onSubmit={submit}>
        <div className="brand" style={{ fontSize: 20 }}>
          <img src="/icon.svg" alt="" style={{ width: 32, height: 32 }} />
          Money Money
        </div>
        <p className="muted" style={{ margin: 0 }}>Zaloguj się, żeby zobaczyć swój portfel.</p>
        <label>
          <div className="small muted">E-mail</div>
          <input className="input" type="email" autoComplete="email" value={email} onChange={(e) => setEmail(e.target.value)} required />
        </label>
        <label>
          <div className="small muted">Hasło</div>
          <input className="input" type="password" autoComplete="current-password" value={password} onChange={(e) => setPassword(e.target.value)} required />
        </label>
        {error && <div className="notice bad">{error}</div>}
        <button className="btn primary" type="submit" disabled={busy}>
          {busy ? 'Logowanie…' : 'Zaloguj'}
        </button>
      </form>
    </div>
  );
}
