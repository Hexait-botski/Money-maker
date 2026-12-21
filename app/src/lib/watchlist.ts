import { supabase } from './supabase';

/** Lista obserwowanych symboli Yahoo - w profilu użytkownika (ta sama na telefonie i komputerze). */
export async function loadWatchlist(): Promise<string[]> {
  if (!supabase) return [];
  const { data } = await supabase.auth.getUser();
  const w = data.user?.user_metadata?.watchlist;
  return Array.isArray(w) ? w.filter((s): s is string => typeof s === 'string') : [];
}

export async function saveWatchlist(list: string[]): Promise<void> {
  if (!supabase) return;
  const { error } = await supabase.auth.updateUser({ data: { watchlist: list } });
  if (error) throw error;
}
