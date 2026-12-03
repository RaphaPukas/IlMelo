import React, { useState, useEffect, useMemo, useRef, useContext, createContext } from 'react';
import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import { supabase, supabaseConfigured } from './supabaseClient.js';
import { Car, Wrench, UserRound, CalendarClock, BarChart3, Plus, ChevronRight, ChevronLeft, ChevronDown, Gauge, Fuel, Palette, StickyNote, Trash2, Check, Search, MoreVertical, FileSpreadsheet, X as XIcon, Armchair, ClipboardList, Layers, AlertTriangle, MapPin, User, Calendar, Hash, Home, Wrench as WrenchHub, BedDouble, Building2, Users, Wallet, LogOut, ShieldCheck, Mail, Lock, Eye, EyeOff, UserCog, Image as ImageIcon, BookOpen, RefreshCw, Package, ExternalLink, FileText, Droplet, Menu, BellOff } from 'lucide-react';

/* Adattamento per l'uso fuori da Claude: window.storage (solo per gli artifact)
   e' sostituito con un piccolo wrapper sopra il localStorage del browser,
   con la stessa identica interfaccia (get/set restituiscono {value}). */
const storage = {
  get: async (key) => {
    const v = localStorage.getItem('manutenzione:' + key);
    if (v === null) throw new Error('not found');
    return { value: v };
  },
  set: async (key, value) => {
    localStorage.setItem('manutenzione:' + key, value);
    return { value };
  },
};

// Riferimento condiviso per lo stato "lista": riusarlo (invece di creare
// ogni volta un nuovo oggetto {name:'list'}) evita che i reset automatici
// di vista generino voci fantasma nella cronologia del tasto indietro.
const LIST_VIEW = { name: 'list' };

/* =========================================================================
   TASTO INDIETRO DEL TELEFONO — invece di uscire dall'app, torna alla
   schermata precedente (schermata > tab > dettaglio > form).
   Ogni livello di navigazione (screen, tab, view, openId, ecc.) si registra
   con useBackable(valore, setValore): ad ogni cambiamento viene creata una
   voce nella cronologia del browser; quando l'utente preme "indietro" la
   voce piu' recente viene ripristinata senza uscire dalla pagina.
   Se non c'e' piu' nulla da annullare (si e' alla schermata Home), il tasto
   indietro esce normalmente dall'app, come ci si aspetta.
   ========================================================================= */
const __backStack = [];
const __skipPushFor = new Set();

function __pushBack(setValue, previous) {
  __backStack.push({ setValue, previous });
  try { window.history.pushState({ appNav: true, depth: __backStack.length }, ''); } catch (e) {}
}

function __popBack() {
  if (__backStack.length === 0) return false;
  const { setValue, previous } = __backStack.pop();
  __skipPushFor.add(setValue);
  setValue(previous);
  return true;
}

function useBackable(value, setValue) {
  const prevRef = useRef(value);
  const firstRun = useRef(true);
  useEffect(() => {
    if (firstRun.current) { firstRun.current = false; prevRef.current = value; return; }
    if (__skipPushFor.has(setValue)) {
      __skipPushFor.delete(setValue);
      prevRef.current = value;
      return;
    }
    if (value !== prevRef.current) {
      __pushBack(setValue, prevRef.current);
      prevRef.current = value;
    }
  }, [value, setValue]);
}

// Da usare nei pulsanti "Indietro"/"Annulla" dentro l'app: cosi' si comportano
// esattamente come il tasto indietro del telefono e restano sincronizzati
// con la cronologia del browser.
function goBack() {
  if (__backStack.length > 0) { window.history.back(); }
}

// Da usare quando un'azione deve saltare piu' di un livello in un colpo solo
// (es: eliminare un elemento dalla sua scheda di modifica raggiunta da un
// dettaglio — il dettaglio sottostante non avrebbe piu' senso una volta che
// l'elemento non esiste piu', quindi si salta dritti alla destinazione finale).
let __suppressPopstateCount = 0;
function goBackMulti(n, setValue, finalValue) {
  if (__backStack.length === 0) return;
  n = Math.min(n, __backStack.length);
  for (let i = 0; i < n; i++) __backStack.pop();
  __skipPushFor.add(setValue);
  setValue(finalValue);
  __suppressPopstateCount += n;
  try { window.history.go(-n); } catch (e) {}
}


function useHardwareBack() {
  useEffect(() => {
    const handler = () => {
      if (__suppressPopstateCount > 0) { __suppressPopstateCount--; return; }
      __popBack();
    };
    window.addEventListener('popstate', handler);
    return () => window.removeEventListener('popstate', handler);
  }, []);
}


/* =========================================================================
   SEZIONE CONDIVISA — usata da tutti i moduli (Mezzi, Carrozzine, futuri)
   ========================================================================= */

const fmtDate = (iso) => { if (!iso) return '—'; const [y, m, d] = iso.split('-'); return `${d}/${m}/${y}`; };

function Pill({ style, children, sz }) {
  const s = style || { bg: '#EEE', fg: '#666' };
  return (
    <span style={{ background: s.bg, color: s.fg, fontSize: sz || 11, fontWeight: 700, padding: '3px 9px', borderRadius: 999, whiteSpace: 'nowrap', display: 'inline-block' }}>
      {children}
    </span>
  );
}

function Card({ theme, children, onClick, style }) {
  return (
    <div onClick={onClick} style={{ background: theme.surface, borderRadius: 14, border: `1px solid ${theme.line}`, padding: 14, cursor: onClick ? 'pointer' : 'default', ...style }}>
      {children}
    </div>
  );
}

function Empty({ theme, icon: Icon, text }) {
  return (
    <div style={{ textAlign: 'center', padding: '60px 24px', color: theme.muted }}>
      <Icon size={30} style={{ opacity: 0.35, marginBottom: 10 }} />
      <div style={{ fontSize: 14 }}>{text}</div>
    </div>
  );
}

function ConfirmDelete({ theme, message, onConfirm, onCancel }) {
  return (
    <div onClick={onCancel} style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.5)', zIndex: 90, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 24 }}>
      <div onClick={(e) => e.stopPropagation()} style={{ background: '#fff', borderRadius: 16, padding: 20, maxWidth: 320, width: '100%' }}>
        <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 8, color: theme.ink }}>Confermi l'eliminazione?</div>
        <div style={{ fontSize: 13.5, color: theme.muted, marginBottom: 20 }}>{message || 'L\'azione non si puo\' annullare.'}</div>
        <div style={{ display: 'flex', gap: 10 }}>
          <button onClick={onCancel} style={{ flex: 1, padding: '11px', borderRadius: 10, border: `1px solid ${theme.line}`, background: '#fff', color: theme.ink, fontWeight: 600, fontSize: 14 }}>Annulla</button>
          <button onClick={onConfirm} style={{ flex: 1, padding: '11px', borderRadius: 10, border: 'none', background: theme.danger, color: '#fff', fontWeight: 700, fontSize: 14 }}>Elimina</button>
        </div>
      </div>
    </div>
  );
}

function RenameDialog({ theme, label, currentName, onSave, onCancel }) {
  const [nuovoNome, setNuovoNome] = useState(currentName);
  const valido = nuovoNome.trim() && nuovoNome.trim() !== currentName;
  return (
    <div onClick={onCancel} style={{ position:'fixed', inset:0, background:'rgba(0,0,0,0.5)', zIndex:90, display:'flex', alignItems:'center', justifyContent:'center', padding:24 }}>
      <div onClick={e => e.stopPropagation()} style={{ background:'#fff', borderRadius:16, padding:20, maxWidth:320, width:'100%' }}>
        <div style={{ fontWeight:700, fontSize:16, marginBottom:6, color:theme.ink }}>Rinomina {label}</div>
        <div style={{ fontSize:12.5, color:theme.muted, marginBottom:14 }}>Valore attuale: <b>{currentName}</b><br/>Tutti gli elementi con questo nome verranno aggiornati.</div>
        <input
          autoFocus
          value={nuovoNome}
          onChange={e => setNuovoNome(e.target.value)}
          style={{ width:'100%', boxSizing:'border-box', padding:'11px 12px', borderRadius:10, border:`1.5px solid ${theme.line}`, fontSize:15, outline:'none', color:theme.ink, marginBottom:16 }}
        />
        <div style={{ display:'flex', gap:10 }}>
          <button onClick={onCancel} style={{ flex:1, padding:'11px', borderRadius:10, border:`1px solid ${theme.line}`, background:'#fff', color:theme.ink, fontWeight:600, fontSize:14 }}>Annulla</button>
          <button onClick={() => valido && onSave(nuovoNome.trim())} style={{ flex:1, padding:'11px', borderRadius:10, border:'none', background:theme.primary, color:'#fff', fontWeight:700, fontSize:14, opacity:valido?1:0.4 }}>Salva</button>
        </div>
      </div>
    </div>
  );
}


function SectionLabel({ theme, children }) {
  return <div style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 700, fontSize: 12.5, textTransform: 'uppercase', letterSpacing: '0.05em', color: theme.primary, margin: '18px 2px 8px' }}>{children}</div>;
}

// Filtri per categoria: nascono dalle specializzazioni dei tecnici, quindi si modificano cambiando la specializzazione.
function specializzazioniTecnici(tecnici) {
  return [...new Set((tecnici || []).map(t => (t.specializzazione || '').trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b));
}
// Categorie dei tecnici: letture e modifiche dalla tabella categorie_tecnici.
function useCategorieTecnici() {
  const istanzaId = useRef(Math.random().toString(36).slice(2)).current;
  const [categorie, setCategorie] = useState([]);
  const carica = async () => {
    const { data } = await supabase.from('categorie_tecnici').select('nome').order('nome');
    setCategorie((data || []).map(r => r.nome));
  };
  useEffect(() => {
    carica();
    const ch = supabase.channel('categorie-tecnici-' + istanzaId)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'categorie_tecnici' }, () => carica())
      .subscribe();
    return () => { supabase.removeChannel(ch); };
  }, []);
  const aggiungi = async (nome) => {
    const n = (nome || '').trim();
    if (!n) return;
    await supabase.from('categorie_tecnici').insert({ nome: n });
    carica();
  };
  const rinomina = async (vecchio, nuovo) => {
    const n = (nuovo || '').trim();
    if (!n || n === vecchio) return;
    await supabase.from('categorie_tecnici').update({ nome: n }).eq('nome', vecchio);
    await supabase.from('tecnici').update({ specializzazione: n }).eq('specializzazione', vecchio);
    carica();
  };
  const elimina = async (nome) => {
    await supabase.from('categorie_tecnici').delete().eq('nome', nome);
    await supabase.from('tecnici').update({ specializzazione: '' }).eq('specializzazione', nome);
    carica();
  };
  return { categorie, aggiungi, rinomina, elimina };
}
function unioneCategorie(categorie, tecnici) {
  return [...new Set([...(categorie || []), ...specializzazioniTecnici(tecnici)])].sort((a, b) => a.localeCompare(b));
}
function FiltroCategoria({ opzioni, valore, onChange, colore, gestione }) {
  const [gestisci, setGestisci] = useState(false);
  const [nuova, setNuova] = useState('');
  const stile = (attivo) => ({ border:'none', borderRadius:999, padding:'5px 12px', fontSize:12, fontWeight:700, cursor:'pointer', whiteSpace:'nowrap', flexShrink:0, background: attivo ? colore : '#F2EEF8', color: attivo ? '#fff' : colore });
  return (
    <>
      <div style={{ display:'flex', gap:6, overflowX:'auto', paddingBottom:10, alignItems:'center' }}>
        <button type="button" onClick={() => onChange('')} style={stile(!valore)}>Tutti</button>
        {opzioni.map(o => <button key={o} type="button" onClick={() => onChange(valore === o ? '' : o)} style={stile(valore === o)}>{o}</button>)}
        {gestione && <button type="button" onClick={() => setGestisci(!gestisci)} title="Gestisci le categorie" style={{ border:`1.5px solid ${colore}`, borderRadius:999, padding:'4px 10px', fontSize:12, background:'#fff', cursor:'pointer', flexShrink:0 }}>⚙️</button>}
      </div>
      {gestione && gestisci && (
        <div style={{ background:'#fff', border:'1px solid #E2E0D2', borderRadius:12, padding:10, marginBottom:10 }}>
          <div style={{ fontWeight:700, fontSize:12.5, marginBottom:8 }}>Categorie dei tecnici</div>
          {opzioni.map(o => (
            <div key={o} style={{ display:'flex', gap:6, marginBottom:6, alignItems:'center' }}>
              <input defaultValue={o} onBlur={e => { if (e.target.value.trim() !== o) gestione.rinomina(o, e.target.value); }} style={{ flex:1, padding:'6px 8px', borderRadius:8, border:'1.5px solid #E2E0D2', fontSize:13 }} />
              <button type="button" onClick={() => gestione.elimina(o)} title="Elimina categoria" style={{ background:'none', border:'none', color:'#B71C1C', fontWeight:700, fontSize:16, cursor:'pointer' }}>✕</button>
            </div>
          ))}
          <div style={{ display:'flex', gap:6, marginTop:6 }}>
            <input value={nuova} onChange={e => setNuova(e.target.value)} placeholder="Nuova categoria" style={{ flex:1, padding:'6px 8px', borderRadius:8, border:'1.5px solid #E2E0D2', fontSize:13 }} />
            <button type="button" onClick={() => { gestione.aggiungi(nuova); setNuova(''); }} style={{ padding:'6px 12px', borderRadius:8, border:'none', background:colore, color:'#fff', fontWeight:700, fontSize:12 }}>Aggiungi</button>
          </div>
        </div>
      )}
    </>
  );
}

// Officine e tecnici: stessi dati della scheda Struttura, con telefono ed email toccabili.
function OfficineMezzi({ tecnici, onBack }) {
  const cat = useCategorieTecnici();
  const [filtroCat, setFiltroCat] = useState('');
  const lista = [...(tecnici || [])].filter(t => !filtroCat || (t.specializzazione || '').trim() === filtroCat).sort((a, b) => (a.nome || '').localeCompare(b.nome || ''));
  return (
    <>
      <TopBar theme={MEZZI_COLORS} title="Officine e tecnici" subtitle={`${lista.length} in anagrafica`} onBack={onBack} backIcon={ChevronLeft} />
      <div style={{ padding: 14 }}>
        <FiltroCategoria opzioni={unioneCategorie(cat.categorie, tecnici)} valore={filtroCat} onChange={setFiltroCat} colore={MEZZI_COLORS.primary} gestione={cat} />
        {lista.length === 0 && <Empty theme={MEZZI_COLORS} icon={Users} text="Nessun tecnico o officina registrata." />}
        <div style={{ display:'flex', flexDirection:'column', gap:9 }}>
          {lista.map(t => {
            const tel = t.telefono || t.tel || '';
            return (
              <Card theme={MEZZI_COLORS} key={t.id}>
                <div style={{ fontWeight:700, fontSize:14 }}>{t.nome}</div>
                <div style={{ fontSize:12, color:MEZZI_COLORS.muted, marginTop:2 }}>{[t.tipo, t.specializzazione].filter(Boolean).join(' · ')}</div>
                <div style={{ display:'flex', gap:14, marginTop:8, flexWrap:'wrap' }}>
                  {tel && <a href={`tel:${String(tel).replace(/\s+/g, '')}`} style={{ color:MEZZI_COLORS.primary, fontWeight:700, fontSize:13 }}>📞 {tel}</a>}
                  {t.email && <a href={`mailto:${t.email}`} style={{ color:MEZZI_COLORS.primary, fontWeight:700, fontSize:13 }}>✉️ {t.email}</a>}
                </div>
              </Card>
            );
          })}
        </div>
      </div>
    </>
  );
}

function StatCard({ theme, label, value, accent, onClick }) {
  return (
    <div onClick={onClick} style={{ background: theme.surface, border: `1px solid ${theme.line}`, borderRadius: 14, padding: '13px 14px', borderLeft: `4px solid ${accent}`, cursor: onClick ? 'pointer' : 'default' }}>
      <div style={{ fontSize: 10.5, color: theme.muted, textTransform: 'uppercase', letterSpacing: '0.04em', marginBottom: 4 }}>{label}</div>
      <div style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: 19, color: theme.ink }}>{value}</div>
    </div>
  );
}

function InfoRow({ theme, icon: Icon, label, value }) {
  return (
    <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
      <Icon size={13} color={theme.muted} style={{ flexShrink: 0 }} />
      <div style={{ minWidth: 0 }}>
        <div style={{ fontSize: 10, color: theme.muted, textTransform: 'uppercase', letterSpacing: '0.03em' }}>{label}</div>
        <div style={{ fontWeight: 600, fontSize: 13, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{value || '—'}</div>
      </div>
    </div>
  );
}

function TopBar({ theme, title, subtitle, onBack, backIcon: BackIcon = ChevronLeft, right }) {
  return (
    <div style={{ background: theme.primary, padding: '18px 18px 16px', color: '#fff', position: 'sticky', top: 0, zIndex: 10 }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
        {onBack && (
          <button onClick={onBack} style={{ background: 'rgba(255,255,255,0.12)', border: 'none', borderRadius: 999, width: 32, height: 32, display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#fff', flexShrink: 0 }}>
            <BackIcon size={18} />
          </button>
        )}
        <div style={{ minWidth: 0, flex: 1 }}>
          <div style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: 20, lineHeight: 1.15, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{title}</div>
          {subtitle && <div style={{ fontSize: 12.5, opacity: 0.75, marginTop: 2 }}>{subtitle}</div>}
        </div>
        {right}
      </div>
    </div>
  );
}

function MenuButton({ onClick }) {
  return (
    <button onClick={onClick} style={{ background: 'rgba(255,255,255,0.12)', border: 'none', borderRadius: 999, width: 34, height: 34, display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#fff', flexShrink: 0 }}>
      <MoreVertical size={19} />
    </button>
  );
}

function MenuSheet({ theme, onClose, onExport, exportTitle, exportSub }) {
  return (
    <div style={{ position: 'fixed', inset: 0, zIndex: 40, display: 'flex', alignItems: 'flex-end' }}>
      <div onClick={onClose} style={{ position: 'absolute', inset: 0, background: 'rgba(20,24,26,0.45)' }} />
      <div style={{ position: 'relative', width: '100%', maxWidth: 480, margin: '0 auto', background: '#fff', borderRadius: '18px 18px 0 0', padding: '10px 16px calc(20px + env(safe-area-inset-bottom))', boxShadow: '0 -8px 24px rgba(0,0,0,0.18)' }}>
        <div style={{ width: 36, height: 4, background: theme.line, borderRadius: 999, margin: '4px auto 14px' }} />
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10 }}>
          <span style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: 16 }}>Menu</span>
          <button onClick={onClose} style={{ background: theme.bg, border: 'none', borderRadius: 999, width: 30, height: 30, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <XIcon size={16} color={theme.muted} />
          </button>
        </div>
        <button onClick={onExport} style={{ width: '100%', display: 'flex', alignItems: 'center', gap: 12, background: theme.bg, border: `1px solid ${theme.line}`, borderRadius: 12, padding: '13px 14px', textAlign: 'left' }}>
          <div style={{ width: 36, height: 36, borderRadius: 10, background: '#DCEEE3', display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0 }}>
            <FileSpreadsheet size={18} color={theme.ok} />
          </div>
          <div>
            <div style={{ fontWeight: 700, fontSize: 14 }}>{exportTitle || 'Esporta in Excel'}</div>
            <div style={{ fontSize: 12, color: theme.muted, marginTop: 1 }}>{exportSub || 'Scarica i dati in .xlsx'}</div>
          </div>
        </button>
      </div>
    </div>
  );
}

function BottomNav({ theme, tab, setTab, items, badges }) {
  return (
    <div style={{ position: 'fixed', bottom: 0, left: 0, right: 0, background: '#fff', borderTop: `1px solid ${theme.line}`, display: 'flex', paddingBottom: 'env(safe-area-inset-bottom)', zIndex: 20 }}>
      {items.map(([key, Icon, label]) => {
        const active = tab === key;
        const badge = badges && badges[key];
        return (
          <button key={key} onClick={() => setTab(key)} style={{ flex: 1, background: 'none', border: 'none', padding: '9px 0 8px', display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 3, color: active ? theme.primary : theme.muted }}>
            <span style={{ position: 'relative', display: 'inline-flex' }}>
              <Icon size={21} strokeWidth={active ? 2.4 : 2} />
            </span>
            <span style={{ fontSize: 10.5, fontWeight: active ? 700 : 500 }}>{label}{!!badge && <span style={{ color: '#C0392B', fontWeight: 800, fontSize: 12, marginLeft: 4 }}>{badge > 99 ? '99+' : badge}</span>}</span>
          </button>
        );
      })}
    </div>
  );
}

const GLOBAL_FONTS = `
  @import url('https://fonts.googleapis.com/css2?family=Archivo:wght@700;800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');
  * { box-sizing: border-box; }
`;


/* ---------- design tokens ---------- */
/* =========================================================================
   AUTENTICAZIONE E RUOLI (Supabase)
   ========================================================================= */
// ============================================================
//  SISTEMA NOTIFICHE
// ============================================================

const NOTIFICA_TIPI = {
  intervento_struttura:  { label: 'Interventi Struttura',  modulo: 'struttura',  emoji: '🏥' },
  anomalia_mezzi:        { label: 'Anomalie Mezzi',        modulo: 'mezzi',      emoji: '🚗' },
  segnalazione_carrozzine: { label: 'Segnalazione Carrozzine', modulo: 'carrozzine', emoji: '♿' },
};

async function inviaNotifica({ tipo, titolo, corpo, linkId, inviata_da }) {
  const id = `N-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const modulo = NOTIFICA_TIPI[tipo]?.modulo || 'sistema';
  try {
    // 1. Salva nel database
    await supabase.from('notifiche').insert({ id, tipo, modulo, titolo, corpo, link_id: linkId, inviata_da });
    // 2. Chiama la Edge Function per spedire le push (anche app chiuse)
    const { data: sessionData } = await supabase.auth.getSession();
    const token = sessionData?.session?.access_token || import.meta.env.VITE_SUPABASE_ANON_KEY;
    await fetch(`${import.meta.env.VITE_SUPABASE_URL}/functions/v1/push-notification`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': `Bearer ${token}`
      },
      body: JSON.stringify({ record: { id, tipo, titolo, corpo, link_id: linkId, inviata_da } })
    });
  } catch (e) {
    if (process.env.NODE_ENV === 'development') console.warn('inviaNotifica failed:', e);
  }
}

function useNotifications(userId, role) {
  const isAdmin = role === 'admin';
  const [notifiche, setNotifiche] = useState([]);
  const [lette, setLette] = useState(new Set());
  const [iscrizioni, setIscrizioni] = useState([]);

  useEffect(() => {
    if (!userId) return;
    let mounted = true;

    // Carica iscrizioni dell'utente corrente
    supabase.from('notifica_iscrizioni').select('tipo').eq('user_id', userId)
      .then(({ data }) => { if (mounted && data) setIscrizioni(data.map(r => r.tipo)); });

    // Carica ultime 50 notifiche
    supabase.from('notifiche').select('*').order('created_at', { ascending: false }).limit(50)
      .then(({ data }) => { if (mounted && data) setNotifiche(data); });

    // Carica quelle lette
    supabase.from('notifiche_lette').select('notifica_id').eq('user_id', userId)
      .then(({ data }) => { if (mounted && data) setLette(new Set(data.map(r => r.notifica_id))); });

    // Realtime: nuova notifica
    const ch = supabase.channel('notifiche-live')
      .on('postgres_changes', { event: 'INSERT', schema: 'public', table: 'notifiche' }, (payload) => {
        if (!mounted) return;
        setNotifiche(prev => [payload.new, ...prev]);
        // NON mostrare notifica browser al mittente stesso
        if (payload.new.inviata_da === userId) return;
        playNotificationSound();
        // Notifica browser (admin vede sempre; altri solo se iscritti)
        const shouldNotify = isAdmin || iscrizioni.includes(payload.new.tipo);
        if (shouldNotify && typeof Notification !== 'undefined' && Notification.permission === 'granted') {
          new Notification(payload.new.titolo, {
            body: payload.new.corpo || '',
            icon: '/apple-touch-icon.png',
          });
        }
      })
      .subscribe();

    return () => { mounted = false; supabase.removeChannel(ch); };
  }, [userId, isAdmin]);

  async function markaLetta(notificaId) {
    if (lette.has(notificaId)) return;
    setLette(prev => new Set([...prev, notificaId]));
    try {
      await supabase.from('notifiche_lette').insert({ user_id: userId, notifica_id: notificaId });
    } catch (e) {
      if (process.env.NODE_ENV === 'development') console.warn('markaLetta failed:', e);
    }
  }

  async function markaTutte() {
    const target = notifiche.filter(
      n => (isAdmin || iscrizioni.includes(n.tipo)) && !lette.has(n.id)
    );
    if (!target.length) return;
    setLette(prev => new Set([...prev, ...target.map(n => n.id)]));
    try {
      await supabase.from('notifiche_lette').insert(
        target.map(n => ({ user_id: userId, notifica_id: n.id }))
      );
    } catch (e) {
      if (process.env.NODE_ENV === 'development') console.warn('markaTutte failed:', e);
    }
  }

  const mie = notifiche.filter(n => isAdmin || iscrizioni.includes(n.tipo));
  const nonLette = mie.filter(n => !lette.has(n.id)).length;

  return { notifiche: mie, lette, nonLette, iscrizioni, markaLetta, markaTutte, reload: () => {} };
}

const NotificheContext = createContext(null);
function useNotificheCtx() { return useContext(NotificheContext); }

function NotificationBell({ onOpenNotification }) {
  const ctx = useNotificheCtx();
  const [aperto, setAperto] = useState(false);

  async function richiediPermesso() {
    if (typeof Notification === 'undefined') return;
    let permission = Notification.permission;
    if (permission === 'default') {
      permission = await Notification.requestPermission();
    }
    if (permission === 'granted' && typeof registerPush === 'function') {
      await registerPush();
    }
  }

  if (!ctx) return null;
  const { notifiche, lette, nonLette, markaLetta, markaTutte } = ctx;

  return (
    <>
      <button
        onClick={() => { setAperto(true); richiediPermesso(); }}
        style={{ position: 'relative', background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: 10, width: 36, height: 36, display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#fff', cursor: 'pointer' }}
      >
        🔔
        {nonLette > 0 && (
          <span style={{ position: 'absolute', top: -4, right: -4, background: '#C0392B', color: '#fff', fontSize: 10, fontWeight: 700, minWidth: 16, height: 16, borderRadius: 999, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '0 3px', border: '2px solid #1C2321' }}>
            {nonLette > 99 ? '99+' : nonLette}
          </span>
        )}
      </button>

      {aperto && (
        <div onClick={() => setAperto(false)} style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.5)', zIndex: 80, display: 'flex', flexDirection: 'column', justifyContent: 'flex-end' }}>
          <div onClick={e => e.stopPropagation()} style={{ background: '#fff', color: '#111', borderRadius: '20px 20px 0 0', maxHeight: '75vh', display: 'flex', flexDirection: 'column', fontFamily: 'Inter, sans-serif' }}>
            <div style={{ padding: '16px 16px 8px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #EEE' }}>
              <span style={{ fontWeight: 700, fontSize: 16 }}>Notifiche</span>
              <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
                {nonLette > 0 && <button onClick={markaTutte} style={{ background: '#F1EEF8', border: '1px solid #DDD5EA', borderRadius: 8, padding: '6px 9px', color: '#5E3A8A', fontSize: 12.5, fontWeight: 700, cursor: 'pointer' }}>Segna tutte lette</button>}
                <button onClick={() => setAperto(false)} aria-label="Chiudi notifiche" style={{ background: '#F1EEF8', border: '1px solid #DDD5EA', borderRadius: 8, width: 30, height: 30, display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 18, color: '#3E3150', cursor: 'pointer' }}>✕</button>
              </div>
            </div>
            <div style={{ overflowY: 'auto', flex: 1, padding: '8px 0' }}>
              {notifiche.length === 0 && <div style={{ padding: '32px 16px', textAlign: 'center', color: '#888', fontSize: 14 }}>Nessuna notifica ricevuta.</div>}
              {notifiche.map(n => {
                const isLetta = lette.has(n.id);
                const info = NOTIFICA_TIPI[n.tipo] || { emoji: '📣' };
                return (
                  <div key={n.id} onClick={async () => {
                    await markaLetta(n.id);
                    setAperto(false);
                    if (onOpenNotification) onOpenNotification(n);
                  }}
                    style={{ padding: '12px 16px', borderBottom: '1px solid #F5F5F5', background: isLetta ? '#fff' : '#F8F4FF', cursor: 'pointer', display: 'flex', gap: 12, alignItems: 'flex-start' }}>
                    <span style={{ fontSize: 22, flexShrink: 0 }}>{info.emoji}</span>
                    <div style={{ minWidth: 0 }}>
                      <div style={{ fontWeight: isLetta ? 500 : 700, fontSize: 14, marginBottom: 2, color: '#111' }}>{n.titolo}</div>
                      {n.corpo && <div style={{ fontSize: 12.5, color: '#444', marginBottom: 4 }}>{n.corpo}</div>}
                      <div style={{ fontSize: 11.5, color: '#555' }}>
                        {n.inviata_da && `Da: ${n.inviata_da} · `}
                        {new Date(n.created_at).toLocaleString('it-IT', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' })}
                      </div>
                    </div>
                    {!isLetta && <div style={{ width: 8, height: 8, borderRadius: 999, background: '#5E3A8A', flexShrink: 0, marginTop: 6 }} />}
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}
    </>
  );
}

function GestioneNotificheScreen({ onHome, myUserId }) {
  const [utenti, setUtenti] = useState([]);
  const [iscrizioni, setIscrizioni] = useState([]); // [{user_id, tipo}]
  const [busy, setBusy] = useState(false);

  useEffect(() => {
    supabase.from('profiles').select('id,email,nome,cognome,role').order('email')
      .then(({ data }) => data && setUtenti(data));
    supabase.from('notifica_iscrizioni').select('*')
      .then(({ data }) => data && setIscrizioni(data));
  }, []);

  function isIscritto(userId, tipo) {
    return iscrizioni.some(r => r.user_id === userId && r.tipo === tipo);
  }

  async function toggleIscrizione(userId, tipo) {
    setBusy(true);
    if (isIscritto(userId, tipo)) {
      await supabase.from('notifica_iscrizioni').delete().eq('user_id', userId).eq('tipo', tipo);
      setIscrizioni(prev => prev.filter(r => !(r.user_id === userId && r.tipo === tipo)));
    } else {
      await supabase.from('notifica_iscrizioni').insert({ user_id: userId, tipo });
      setIscrizioni(prev => [...prev, { user_id: userId, tipo }]);
    }
    setBusy(false);
  }

  const tipi = Object.entries(NOTIFICA_TIPI);

  return (
    <div style={{ minHeight: '100vh', background: '#F2EEF8', fontFamily: 'Inter, sans-serif', color: '#1E1530', maxWidth: 480, margin: '0 auto' }}>
      <TopBar theme={{ primary: '#5E3A8A', line: '#DDD8EE', ink: '#1E1530', muted: '#7A6A9A', bg: '#F2EEF8' }}
        title="Gestione notifiche" subtitle="Chi riceve cosa" onBack={onHome} />
      <div style={{ padding: 16 }}>
        <div style={{ fontSize: 12.5, color: '#7A6A9A', marginBottom: 14, lineHeight: 1.5 }}>
          Seleziona per ogni utente quali tipologie di notifica riceverà. Le spunte attive ricevono notifiche push/in-app quando viene inviata una segnalazione.
        </div>
        {utenti.map(u => {
          const nome = (u.nome || u.cognome) ? `${u.nome || ''} ${u.cognome || ''}`.trim() : u.email;
          return (
            <div key={u.id} style={{ background: '#fff', border: '1px solid #DDD8EE', borderRadius: 14, padding: 14, marginBottom: 10 }}>
              <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 2 }}>{nome}</div>
              <div style={{ fontSize: 12, color: '#7A6A9A', marginBottom: 10 }}>{u.email} · {u.role}</div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                {tipi.map(([tipo, info]) => (
                  <label key={tipo} style={{ display: 'flex', alignItems: 'center', gap: 10, cursor: 'pointer' }}>
                    <input
                      type="checkbox"
                      checked={isIscritto(u.id, tipo)}
                      onChange={() => toggleIscrizione(u.id, tipo)}
                      disabled={busy}
                      style={{ width: 18, height: 18, accentColor: '#5E3A8A' }}
                    />
                    <span style={{ fontSize: 13.5 }}>{info.emoji} {info.label}</span>
                  </label>
                ))}
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

const RoleContext = createContext({ role: 'lettore', email: '', nome: '', cognome: '', userId: null, permessi: new Set(), gruppoIds: [] });
function nomeVisualizzato({ nome, cognome, email }) {
  const n = `${nome || ''} ${cognome || ''}`.trim();
  return n || email;
}
function usePermessi() {
  const ctx = useContext(RoleContext);
  const isAdmin = ctx.role === 'admin';
  // Motore permessi granulari: l'admin ha sempre accesso completo;
  // per tutti gli altri, il permesso deve essere presente nell'insieme
  // calcolato dai gruppi a cui l'utente appartiene (vedi useAuth()).
  // Estendibile a qualunque chiave "modulo.scheda" senza toccare questa funzione.
  const hasPermission = (chiave) => {
    if (isAdmin) return true;
    if (!chiave) return true;
    return !!(ctx.permessi && ctx.permessi.has(chiave));
  };
  return {
    role: ctx.role,
    email: ctx.email,
    nome: ctx.nome,
    cognome: ctx.cognome,
    userId: ctx.userId,
    gruppoIds: ctx.gruppoIds || [],
    nomeVisualizzato: nomeVisualizzato(ctx),
    puoScrivere: true,
    puoEliminare: isAdmin,
    isAdmin,
    hasPermission,
  };
}

function traduciErroreAuth(msg) {
  const m = (msg || '').toLowerCase();
  if (m.includes('invalid login credentials')) return 'Email o password non corretti.';
  if (m.includes('already registered') || m.includes('already exists') || m.includes('user already')) return 'Esiste gia\' un account con questa email.';
  if (m.includes('password') && (m.includes('character') || m.includes('least'))) return 'La password deve avere almeno 6 caratteri.';
  if (m.includes('rate limit')) return 'Troppi tentativi: riprova tra qualche minuto.';
  if (m.includes('invalid') && m.includes('email')) return 'Indirizzo email non valido.';
  if (m.includes('network') || m.includes('fetch')) return 'Problema di connessione: controlla la rete e riprova.';
  return msg || 'Si e\' verificato un errore, riprova.';
}

function useAuth() {
  const [session, setSession] = useState(undefined); // undefined = non ancora verificato
  const [profile, setProfile] = useState(null);
  const [profileLoading, setProfileLoading] = useState(true);
  const [passwordRecovery, setPasswordRecovery] = useState(false);
  const [permessi, setPermessi] = useState(new Set());
  const [gruppoIds, setGruppoIds] = useState([]);

  useEffect(() => {
    let mounted = true;
    supabase.auth.getSession().then(({ data }) => { if (mounted) setSession(data.session ?? null); });
    const { data: listener } = supabase.auth.onAuthStateChange((event, s) => {
      if (event === 'PASSWORD_RECOVERY') setPasswordRecovery(true);
      setSession(s ?? null);
    });
    return () => { mounted = false; listener.subscription.unsubscribe(); };
  }, []);

  useEffect(() => {
    let mounted = true;
    if (session === undefined) return undefined;
    if (session === null) { setProfile(null); setPermessi(new Set()); setGruppoIds([]); setProfileLoading(false); return undefined; }
    setProfileLoading(true);
    (async () => {
      const [profRes, guRes] = await Promise.all([
        supabase.from('profiles').select('*').eq('id', session.user.id).single(),
        supabase.from('gruppi_utenti').select('gruppo_id').eq('user_id', session.user.id),
      ]);
      if (!mounted) return;
      setProfile(profRes.error ? null : profRes.data);

      const ids = (guRes.data || []).map(r => r.gruppo_id);
      setGruppoIds(ids);
      if (ids.length === 0) {
        setPermessi(new Set());
        setProfileLoading(false);
        return;
      }
      const { data: gpData } = await supabase.from('gruppi_permessi').select('permesso_chiave').in('gruppo_id', ids);
      if (!mounted) return;
      setPermessi(new Set((gpData || []).map(r => r.permesso_chiave)));
      setProfileLoading(false);
    })();
    return () => { mounted = false; };
  }, [session]);

  async function refreshProfile() {
    if (!session) return;
    const { data, error } = await supabase.from('profiles').select('*').eq('id', session.user.id).single();
    if (!error) setProfile(data);
  }

  return {
    session,
    profile,
    permessi,
    gruppoIds,
    refreshProfile,
    passwordRecovery,
    clearPasswordRecovery: () => setPasswordRecovery(false),
    authLoading: session === undefined || (session !== null && profileLoading),
    signOut: () => supabase.auth.signOut(),
  };
}

const MANSIONARIO_BUCKET = 'mansionario';
const pCard = { background: '#FFFFFF', borderRadius: 14, padding: 16, marginBottom: 14, border: '1px solid #E3DED2' };
const pBtn = { background: '#E8E3D8', border: 'none', borderRadius: 10, padding: '9px 14px', fontWeight: 700, fontSize: 13, color: '#1F2A2E', cursor: 'pointer' };
const pBtnPrimario = { ...pBtn, background: '#1F2A2E', color: '#FFFFFF' };
const pBtnPericolo = { ...pBtn, background: '#FBE3E1', color: '#A3352A' };
const pInput = { width: '100%', boxSizing: 'border-box', border: '1px solid #D8D2C4', borderRadius: 10, padding: '9px 11px', fontSize: 14, background: '#FFFFFF', marginTop: 4 };
const pTitolo = { fontWeight: 800, fontSize: 15, marginBottom: 10, color: '#1F2A2E' };
const lunediDi = (d) => { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };
const isoLocale = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const dataIt = (iso) => (iso ? iso.split('-').reverse().join('/') : '');

function SezioneProfilo({ ctx }) {
  const [nome, setNome] = useState(ctx.nome || '');
  const [cognome, setCognome] = useState(ctx.cognome || '');
  const [email, setEmail] = useState(ctx.email || '');
  const [modifica, setModifica] = useState(false);
  const [msg, setMsg] = useState('');
  const conferma = async () => {
    setMsg('');
    const { error } = await supabase.from('profiles').update({ nome, cognome }).eq('id', ctx.userId);
    if (error) { setMsg('Errore: ' + error.message); return; }
    if (email && email !== ctx.email) {
      const { error: e2 } = await supabase.auth.updateUser({ email });
      if (e2) { setMsg('Errore email: ' + e2.message); return; }
      setMsg('Dati salvati. Controlla la mail del nuovo indirizzo per confermare il cambio.');
    } else {
      setMsg('Dati salvati.');
    }
    setModifica(false);
  };
  return (
    <div style={pCard}>
      <div style={pTitolo}>Profilo</div>
      {[['Nome', nome, setNome], ['Cognome', cognome, setCognome], ['Email', email, setEmail]].map(([l, v, set]) => (
        <label key={l} style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 10 }}>
          {l}
          <input value={v} disabled={!modifica} onChange={e => set(e.target.value)} style={pInput} />
        </label>
      ))}
      {!modifica
        ? <button type="button" onClick={() => setModifica(true)} style={pBtn}>Modifica</button>
        : <button type="button" onClick={conferma} style={pBtnPrimario}>Conferma modifica</button>}
      {msg && <div style={{ marginTop: 10, fontSize: 13 }}>{msg}</div>}
    </div>
  );
}

function SezioneMansionario({ userId }) {
  const [righe, setRighe] = useState([]);
  const [urls, setUrls] = useState({});
  const [data, setData] = useBozza('mansionario-data', '');
  const [note, setNote] = useBozza('mansionario-note', '');
  const [file, setFile] = useState(null);
  const [msg, setMsg] = useState('');
  const [occupato, setOccupato] = useState(false);
  const [selezionato, setSelezionato] = useState(null);
  const [noteLocali, setNoteLocali] = useState({});
  const oggiIso = isoLocale(new Date());
  const addGiorni = (iso, n) => { const d = new Date(iso + 'T00:00:00'); d.setDate(d.getDate() + n); return isoLocale(d); };
  const minimoIso = addGiorni(oggiIso, -21);
  const carica = async () => {
    // Pulizia: le settimane finite da oltre 2 settimane (inizio + 7 + 14 giorni) vengono eliminate, insieme alla foto.
    const { data: vecchie } = await supabase.from('mansionario').select('id, foto_path').eq('user_id', userId).lt('data_inizio', minimoIso);
    if (vecchie && vecchie.length) {
      const percorsi = vecchie.map(x => x.foto_path).filter(Boolean);
      if (percorsi.length) await supabase.storage.from(MANSIONARIO_BUCKET).remove(percorsi);
      await supabase.from('mansionario').delete().in('id', vecchie.map(x => x.id));
    }
    const { data: r, error } = await supabase.from('mansionario').select('*').eq('user_id', userId).gte('data_inizio', minimoIso).order('data_inizio', { ascending: true });
    if (error) { setMsg('Errore: ' + error.message); return; }
    setRighe(r || []);
    const mappa = {};
    for (const x of (r || [])) {
      if (x.foto_path) {
        const { data: s } = await supabase.storage.from(MANSIONARIO_BUCKET).createSignedUrl(x.foto_path, 3600);
        if (s) mappa[x.id] = s.signedUrl;
      }
    }
    setUrls(mappa);
  };
  useEffect(() => { carica(); }, [userId]);
  const aggiungi = async () => {
    if (!data) { setMsg('Scegli la data di inizio della settimana.'); return; }
    if (!file) { setMsg('Scegli una foto.'); return; }
    setOccupato(true); setMsg('');
    const estensione = (file.name.split('.').pop() || 'jpg').toLowerCase();
    const percorso = `${userId}/${Date.now()}.${estensione}`;
    const { error: e1 } = await supabase.storage.from(MANSIONARIO_BUCKET).upload(percorso, file, { contentType: file.type });
    if (e1) { setMsg('Errore caricamento: ' + e1.message); setOccupato(false); return; }
    const { error: e2 } = await supabase.from('mansionario').insert({ user_id: userId, data_inizio: data, note, foto_path: percorso });
    if (e2) { setMsg('Errore salvataggio: ' + e2.message); setOccupato(false); return; }
    setData(''); setNote(''); setFile(null); setOccupato(false); setMsg('Settimana aggiunta.');
    carica();
  };
  const salvaNote = async (x) => {
    const testo = noteLocali[x.id] !== undefined ? noteLocali[x.id] : (x.note || '');
    const { error } = await supabase.from('mansionario').update({ note: testo }).eq('id', x.id);
    setMsg(error ? 'Errore salvataggio nota: ' + error.message : 'Nota salvata nel mansionario.');
    carica();
  };
  const elimina = async (x) => {
    if (!window.confirm('Eliminare questa settimana?')) return;
    if (x.foto_path) await supabase.storage.from(MANSIONARIO_BUCKET).remove([x.foto_path]);
    await supabase.from('mansionario').delete().eq('id', x.id);
    if (selezionato === x.id) setSelezionato(null);
    carica();
  };
  const attuale = righe.filter(x => x.data_inizio <= oggiIso && addGiorni(x.data_inizio, 7) > oggiIso).pop() || null;
  const altreFuture = righe.filter(x => x.data_inizio > oggiIso);
  const passate = righe.filter(x => x !== attuale && addGiorni(x.data_inizio, 7) <= oggiIso && x.data_inizio >= addGiorni(oggiIso, -14));
  const grande = righe.find(x => x.id === selezionato) || attuale || altreFuture[0] || null;
  const miniatura = (x) => (
    <button key={x.id} type="button" onClick={() => setSelezionato(x.id)} style={{ flex: '0 0 auto', width: 108, border: grande && grande.id === x.id ? '2px solid #1F2A2E' : '1px solid #D8D2C4', background: '#FFFFFF', borderRadius: 10, padding: 5, cursor: 'pointer', textAlign: 'center' }}>
      {urls[x.id]
        ? <img src={urls[x.id]} alt="" style={{ width: '100%', height: 72, objectFit: 'cover', borderRadius: 6, display: 'block' }} />
        : <div style={{ height: 72, background: '#EEE9DD', borderRadius: 6 }} />}
      <div style={{ fontSize: 11, fontWeight: 700, marginTop: 4, color: '#1F2A2E' }}>{dataIt(x.data_inizio)}</div>
    </button>
  );
  const dettaglio = (x) => (
    <div style={pCard}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8, gap: 8 }}>
        <div style={{ fontWeight: 800 }}>Settimana dal {dataIt(x.data_inizio)}{x === attuale ? ' · in corso' : ''}</div>
        <button type="button" onClick={() => elimina(x)} style={pBtnPericolo}>Elimina</button>
      </div>
      {urls[x.id] && <img src={urls[x.id]} alt="" style={{ width: '100%', borderRadius: 10, marginBottom: 10 }} />}
      <textarea value={noteLocali[x.id] !== undefined ? noteLocali[x.id] : (x.note || '')} onChange={e => setNoteLocali({ ...noteLocali, [x.id]: e.target.value })} rows={3} placeholder="Note" style={{ ...pInput, resize: 'vertical' }} />
      <button type="button" onClick={() => salvaNote(x)} style={{ ...pBtnPrimario, marginTop: 8 }}>Salva nel mansionario</button>
    </div>
  );
  return (
    <div>
      <div style={pCard}>
        <div style={pTitolo}>Aggiungi settimana</div>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 10 }}>
          Data di inizio
          <input type="date" value={data} onChange={e => setData(e.target.value)} style={pInput} />
        </label>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 10 }}>
          Foto della mansione
          <input type="file" accept="image/*" onChange={e => setFile(e.target.files && e.target.files[0] ? e.target.files[0] : null)} style={{ ...pInput, padding: 7 }} />
        </label>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 10 }}>
          Note
          <textarea value={note} onChange={e => setNote(e.target.value)} rows={2} style={{ ...pInput, resize: 'vertical' }} />
        </label>
        <button type="button" onClick={aggiungi} disabled={occupato} style={pBtnPrimario}>{occupato ? 'Caricamento…' : 'Aggiungi'}</button>
      </div>
      {msg && <div style={{ marginBottom: 12, fontSize: 13 }}>{msg}</div>}
      <div style={pTitolo}>{grande && grande === attuale ? 'Settimana in corso' : 'Settimana selezionata'}</div>
      {grande ? dettaglio(grande) : <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 14 }}>Nessuna settimana programmata per la settimana in corso.</div>}
      {altreFuture.length > 0 && (
        <div>
          <div style={pTitolo}>Settimane future</div>
          <div style={{ display: 'flex', gap: 8, overflowX: 'auto', paddingBottom: 8 }}>{altreFuture.map(miniatura)}</div>
        </div>
      )}
      {passate.length > 0 && (
        <div style={{ marginTop: 10 }}>
          <div style={pTitolo}>Storico (ultime 2 settimane)</div>
          <div style={{ display: 'flex', gap: 8, overflowX: 'auto', paddingBottom: 8 }}>{passate.map(miniatura)}</div>
        </div>
      )}
    </div>
  );
}

function SezioneCodici({ userId }) {
  const [lista, setLista] = useState([]);
  const [etichetta, setEtichetta] = useBozza('codici-etichetta', '');
  const [codice, setCodice] = useBozza('codici-codice', '');
  const [msg, setMsg] = useState('');
  const carica = async () => {
    const { data, error } = await supabase.from('codici_accesso').select('*').eq('user_id', userId).order('created_at', { ascending: true });
    if (error) setMsg('Errore: ' + error.message); else setLista(data || []);
  };
  useEffect(() => { carica(); }, [userId]);
  const aggiungi = async () => {
    if (!etichetta.trim() || !codice.trim()) { setMsg('Inserisci etichetta e codice.'); return; }
    const { error } = await supabase.from('codici_accesso').insert({ user_id: userId, etichetta: etichetta.trim(), codice: codice.trim() });
    if (error) { setMsg('Errore: ' + error.message); return; }
    setEtichetta(''); setCodice(''); setMsg(''); carica();
  };
  const elimina = async (id) => {
    if (!window.confirm('Eliminare il codice?')) return;
    await supabase.from('codici_accesso').delete().eq('id', id);
    carica();
  };
  return (
    <div>
      <div style={pTitolo}>Codici di accesso</div>
      {lista.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 14 }}>Nessun codice salvato.</div>}
      {lista.map(x => (
        <div key={x.id} style={{ ...pCard, display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 10 }}>
          <div>
            <div style={{ fontSize: 12, color: '#6B6B66' }}>{x.etichetta}</div>
            <div style={{ fontWeight: 800, fontSize: 18, letterSpacing: 1, fontFamily: 'monospace' }}>{x.codice}</div>
          </div>
          <button type="button" onClick={() => elimina(x.id)} style={pBtnPericolo}>Elimina</button>
        </div>
      ))}
      <div style={pCard}>
        <div style={pTitolo}>Nuovo codice</div>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 10 }}>
          Etichetta
          <input value={etichetta} onChange={e => setEtichetta(e.target.value)} placeholder="Es. Armadio chiavi" style={pInput} />
        </label>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 10 }}>
          Codice
          <input value={codice} onChange={e => setCodice(e.target.value)} style={pInput} />
        </label>
        <button type="button" onClick={aggiungi} style={pBtnPrimario}>Aggiungi</button>
        {msg && <div style={{ marginTop: 10, fontSize: 13 }}>{msg}</div>}
      </div>
    </div>
  );
}

function SezioneNumeri({ userId, isAdmin }) {
  const [numeri, setNumeri] = useState([]);
  const [preferiti, setPreferiti] = useState(new Set());
  const [mostraAltri, setMostraAltri] = useState(false);
  const [nome, setNome] = useBozza('numeri-nome', '');
  const [interno, setInterno] = useBozza('numeri-interno', '');
  const [importante, setImportante] = useState(false);
  const [msg, setMsg] = useState('');
  const carica = async () => {
    const { data: n } = await supabase.from('numeri_importanti').select('*').order('nome', { ascending: true });
    setNumeri(n || []);
    const { data: p } = await supabase.from('numeri_preferiti').select('numero_id').eq('user_id', userId);
    setPreferiti(new Set((p || []).map(x => x.numero_id)));
  };
  useEffect(() => { carica(); }, [userId]);
  const togglePreferito = async (id) => {
    if (preferiti.has(id)) await supabase.from('numeri_preferiti').delete().eq('user_id', userId).eq('numero_id', id);
    else await supabase.from('numeri_preferiti').insert({ user_id: userId, numero_id: id });
    carica();
  };
  const toggleImportante = async (x) => {
    const { error } = await supabase.from('numeri_importanti').update({ importante: !x.importante }).eq('id', x.id);
    setMsg(error ? 'Errore: ' + error.message : '');
    carica();
  };
  const aggiungi = async () => {
    if (!nome.trim()) { setMsg('Inserisci il nome.'); return; }
    if (!/^\d{3}$/.test(interno)) { setMsg('Il numero interno deve avere 3 cifre.'); return; }
    const { error } = await supabase.from('numeri_importanti').insert({ nome: nome.trim(), interno, created_by: userId, importante: isAdmin && importante });
    if (error) { setMsg('Errore: ' + error.message); return; }
    setNome(''); setInterno(''); setImportante(false); setMsg(''); carica();
  };
  const elimina = async (x) => {
    if (!isAdmin) return;
    if (!window.confirm('Eliminare il numero?')) return;
    await supabase.from('numeri_importanti').delete().eq('id', x.id);
    carica();
  };
  const importanti = numeri.filter(x => x.importante);
  const idImportanti = new Set(importanti.map(x => x.id));
  const preferitiVis = numeri.filter(x => preferiti.has(x.id) && !idImportanti.has(x.id));
  const altri = numeri.filter(x => !idImportanti.has(x.id) && !preferiti.has(x.id));
  const riga = (x) => (
    <div key={x.id} style={{ ...pCard, padding: 12, display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 10 }}>
      <div>
        <div style={{ fontWeight: 700 }}>{x.nome}</div>
        <div style={{ fontSize: 13, color: '#6B6B66' }}>Interno {x.interno}</div>
      </div>
      <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', justifyContent: 'flex-end' }}>
        <button type="button" onClick={() => togglePreferito(x.id)} title="Preferito" style={{ ...pBtn, fontSize: 18, padding: '4px 10px' }}>{preferiti.has(x.id) ? '★' : '☆'}</button>
        {isAdmin && <button type="button" onClick={() => toggleImportante(x)} style={pBtn}>{x.importante ? 'Togli da importanti' : 'Metti tra importanti'}</button>}
        {isAdmin && <button type="button" onClick={() => elimina(x)} style={pBtnPericolo}>Elimina</button>}
      </div>
    </div>
  );
  return (
    <div>
      <div style={pTitolo}>Numeri importanti</div>
      {importanti.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 14 }}>Nessun numero importante.</div>}
      {importanti.map(riga)}
      <div style={{ ...pTitolo, marginTop: 10 }}>Preferiti</div>
      {preferitiVis.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 14 }}>Nessun preferito: usa ☆ per aggiungerne.</div>}
      {preferitiVis.map(riga)}
      <button type="button" onClick={() => setMostraAltri(!mostraAltri)} style={{ ...pBtn, width: '100%', marginBottom: 14 }}>
        {mostraAltri ? 'Nascondi gli altri numeri' : 'Visualizza altri numeri'}
      </button>
      {mostraAltri && (
        <div>
          <div style={pTitolo}>Altri numeri</div>
          {altri.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 14 }}>Nessun altro numero.</div>}
          {altri.map(riga)}
        </div>
      )}
      {isAdmin && <div style={pCard}>
        <div style={pTitolo}>Nuovo numero</div>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 10 }}>
          Nome
          <input value={nome} onChange={e => setNome(e.target.value)} style={pInput} />
        </label>
        <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 10 }}>
          Numero interno (3 cifre)
          <input value={interno} maxLength={3} inputMode="numeric" onChange={e => setInterno(e.target.value.replace(/\D/g, ''))} style={pInput} />
        </label>
        {isAdmin && (
          <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 13, marginBottom: 10 }}>
            <input type="checkbox" checked={importante} onChange={e => setImportante(e.target.checked)} />
            Numero importante per tutti
          </label>
        )}
        <button type="button" onClick={aggiungi} style={pBtnPrimario}>Aggiungi</button>
        {msg && <div style={{ marginTop: 10, fontSize: 13 }}>{msg}</div>}
      </div>}
    </div>
  );
}

const RIFIUTI_COLORS = { primary: '#33594E', primaryDeep: '#22392F', bg: '#EEF5F1', surface: '#FFFFFF', line: '#CFE0D6', ink: '#1B2A22', muted: '#5E7A6B', danger: '#C0392B', ok: '#27AE60' };
const RIFIUTI_GIORNI_LIMITE = 10;
const rGiornoDiScheda = (iso) => { if (!iso) return 1; const d = new Date(iso + 'T00:00:00'); const o = new Date(); o.setHours(0, 0, 0, 0); return Math.floor((o - d) / 864e5) + 1; };
const rStatoScheda = (s) => {
  const giorno = rGiornoDiScheda(s.data_apertura);
  const rimanenti = RIFIUTI_GIORNI_LIMITE - giorno;
  const testoGiorno = `Giorno ${giorno} di ${RIFIUTI_GIORNI_LIMITE}`;
  if (rimanenti < 0) return { testo: `${testoGiorno} · fuori norma`, sfondo: '#E53935', colore: '#FFFFFF' };
  if (rimanenti === 0) return { testo: `${testoGiorno} · ultimo giorno per il carico`, sfondo: '#E53935', colore: '#FFFFFF' };
  if (rimanenti <= 2) return { testo: `${testoGiorno} · ${rimanenti === 1 ? 'manca 1 giorno al carico' : 'carico entro 2 giorni'}`, sfondo: '#F57C00', colore: '#1F2A2E' };
  return { testo: `${testoGiorno} · carico entro ${rimanenti} giorni`, sfondo: '#FFFF66', colore: '#1F2A2E' };
};
const rInput = { ...pInput, marginTop: 4 };

const rAddGiorni = (iso, n) => { const d = new Date(iso + 'T00:00:00'); d.setDate(d.getDate() + n); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
const rColloDi = (c) => (typeof c === 'string' ? { etichetta: c, peso: '' } : { etichetta: c.etichetta || '', peso: c.peso == null ? '' : c.peso });
const rEtichette = (colli) => (colli || []).map(c => rColloDi(c).etichetta);
const rPesoTotale = (colli) => Math.round((colli || []).reduce((t, c) => t + (Number(rColloDi(c).peso) || 0), 0) * 10) / 10;
const rDataNonFutura = (iso) => (iso && iso > todayISO() ? todayISO() : iso);
const rLettera = (colli) => { const ult = rEtichette(colli).slice(-1)[0]; if (!ult || ult.length !== 1) return 'A'; return String.fromCharCode(ult.charCodeAt(0) + 1); };

function generaRifiutiXlsx(prodotti, schede) {
  const intestazioni = ['Prodotto', 'Tipologia', 'Codice EER', 'Pericoloso', 'Colli', 'Peso totale (kg)', 'Data apertura', 'Data carico', 'Data smaltimento programmata', 'Eseguito'];
  const lettera = (c) => String.fromCharCode(65 + c);
  const cella = (c, r, v) => (v === '' || v === null || v === undefined ? '' : (typeof v === 'number' ? `<c r="${lettera(c)}${r}"><v>${v}</v></c>` : `<c r="${lettera(c)}${r}" t="inlineStr"><is><t>${xmlEsc(String(v))}</t></is></c>`));
  const righe = (schede || []).map(s => {
    const p = (prodotti || []).find(x => x.id === s.prodotto_id) || {};
    const colli = Array.isArray(s.colli) ? s.colli : [];
    return [p.nome || '', s.tipologia || '', p.codice_eer || '', p.pericoloso ? 'Sì' : 'No', rEtichette(colli).join(', '), rPesoTotale(colli) || '', s.data_apertura ? dataIt(s.data_apertura) : '', s.data_carico ? dataIt(s.data_carico) : '', s.data_smaltimento_prevista ? dataIt(s.data_smaltimento_prevista) : '', s.data_carico ? 'Sì' : 'No'];
  });
  const tutte = [intestazioni, ...righe];
  const larghezze = intestazioni.map((h, c) => Math.max(10, Math.ceil(Math.max(String(h).length * 1.15, ...tutte.map(r => String(r[c] == null ? '' : r[c]).length))) + 3));
  const colsXml = `<cols>${larghezze.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>`;
  const sheetRighe = tutte.map((riga, r) => `<row r="${r + 1}">${riga.map((v, c) => cella(c, r + 1, v)).join('')}</row>`).join('');
  const enc = new TextEncoder();
  const intro = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const xmlSheet = `${intro}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${colsXml}<sheetData>${sheetRighe}</sheetData></worksheet>`;
  const xmlWb = `${intro}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Rifiuti" sheetId="1" r:id="rId1"/></sheets></workbook>`;
  const xmlWbRels = `${intro}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`;
  const xmlStili = `${intro}<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`;
  const xmlTipi = `${intro}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`;
  const xmlRels = `${intro}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`;
  return creaZip([
    { name: '[Content_Types].xml', data: enc.encode(xmlTipi) },
    { name: '_rels/.rels', data: enc.encode(xmlRels) },
    { name: 'xl/workbook.xml', data: enc.encode(xmlWb) },
    { name: 'xl/_rels/workbook.xml.rels', data: enc.encode(xmlWbRels) },
    { name: 'xl/worksheets/sheet1.xml', data: enc.encode(xmlSheet) },
    { name: 'xl/styles.xml', data: enc.encode(xmlStili) },
  ]);
}

function RifiutiModule({ onHome }) {
  const [tab, setTab] = useState('schede');
  const [prodotti, setProdotti] = useState([]);
  const [schede, setSchede] = useState([]);
  const [msg, setMsg] = useState('');
  const [modifiche, setModifiche] = useState({});
  const [aperte, setAperte] = useState({});
  const [ricerca, setRicerca] = useState('');
  const [nuovaScheda, setNuovaScheda] = useState({ prodotto_id: '', tipologia: '', data_apertura: todayISO(), note: '' });
  const [nuovoProdotto, setNuovoProdotto] = useState({ nome: '', codice_eer: '', pericoloso: false, definizione: '' });
  const [nuovaTipologia, setNuovaTipologia] = useState({});
  const [modificaProdotto, setModificaProdotto] = useState(null);
  const [dataUnica, setDataUnica] = useState('');
  const carica = async () => {
    const { data: p, error: e1 } = await supabase.from('rifiuti_prodotti').select('*').order('nome', { ascending: true });
    const { data: s, error: e2 } = await supabase.from('rifiuti_schede').select('*').order('data_apertura', { ascending: true });
    setMsg(e1 || e2 ? 'Errore: ' + (e1 || e2).message : '');
    setProdotti(p || []);
    setSchede(s || []);
  };
  useEffect(() => { carica(); }, []);
  const tipologieDi = (p) => (p && Array.isArray(p.tipologie) ? p.tipologie : []);
  const prodottoDi = (id) => prodotti.find(x => x.id === id);
  const nomeProdotto = (id) => (prodottoDi(id) ? prodottoDi(id).nome : '—');
  const codiceProdotto = (id) => (prodottoDi(id) ? prodottoDi(id).codice_eer : '');
  const valore = (s, k) => (modifiche[s.id] && modifiche[s.id][k] !== undefined ? modifiche[s.id][k] : (s[k] || ''));
  const colliDi = (s) => (modifiche[s.id] && modifiche[s.id].colli !== undefined ? modifiche[s.id].colli : (Array.isArray(s.colli) ? s.colli : []));
  const cambia = (id, k, v) => setModifiche({ ...modifiche, [id]: { ...(modifiche[id] || {}), [k]: v } });
  const salvaScheda = async (s) => {
    const base = {
      data_apertura: rDataNonFutura(valore(s, 'data_apertura') || s.data_apertura),
      data_carico: valore(s, 'data_carico') || null,
      data_smaltimento_prevista: valore(s, 'data_smaltimento_prevista') || null,
      note: valore(s, 'note') || null,
    };
    const completi = {
      ...base,
      data_smaltito: valore(s, 'data_smaltito') || null,
      tipologia: valore(s, 'tipologia') || null,
      colli: colliDi(s).map(rColloDi).filter(c => c.etichetta.trim() !== '').map(c => ({ etichetta: c.etichetta.trim(), peso: c.peso === '' ? null : Number(c.peso) })),
    };
    let { error } = await supabase.from('rifiuti_schede').update(completi).eq('id', s.id);
    let avviso = '';
    if (error && /does not exist|colonna|column/i.test(error.message)) {
      // Una colonna manca nel database: salvo almeno le date, cosi' la scheda passa alle caricate.
      ({ error } = await supabase.from('rifiuti_schede').update(base).eq('id', s.id));
      avviso = ' Colli, tipologia e data di smaltimento non sono stati salvati: esegui gli script rifiuti_aggiornamento.sql e rifiuti_smaltimento.sql su Supabase.';
    }
    if (error) { window.alert('Salvataggio non riuscito: ' + error.message); return; }
    const nuove = { ...modifiche }; delete nuove[s.id]; setModifiche(nuove);
    setMsg('Scheda salvata.' + avviso); carica();
  };
  const salvaSmaltito = async (s) => {
    const data = valore(s, 'data_smaltito') || todayISO();
    const { error } = await supabase.from('rifiuti_schede').update({ data_smaltito: data }).eq('id', s.id);
    if (error) { setMsg('Errore: ' + error.message); return; }
    setMsg('Collo segnato come smaltito.'); carica();
  };
  const apriScheda = async () => {
    if (!nuovaScheda.prodotto_id) { setMsg('Scegli il prodotto.'); return; }
    const { error } = await supabase.from('rifiuti_schede').insert({ prodotto_id: nuovaScheda.prodotto_id, tipologia: nuovaScheda.tipologia || null, data_apertura: nuovaScheda.data_apertura || todayISO(), colli: [], note: nuovaScheda.note || null });
    if (error) { setMsg('Errore: ' + error.message); return; }
    setNuovaScheda({ prodotto_id: '', tipologia: '', data_apertura: todayISO(), note: '' });
    setMsg('Scheda aperta.'); carica();
  };
  const eliminaScheda = async (s) => {
    if (!window.confirm("Eliminare questa scheda? L'operazione non può essere annullata.")) return;
    await supabase.from('rifiuti_schede').delete().eq('id', s.id);
    carica();
  };
  const aggiungiProdotto = async () => {
    if (!nuovoProdotto.nome.trim() || !nuovoProdotto.codice_eer.trim()) { setMsg('Inserisci nome e codice.'); return; }
    const { error } = await supabase.from('rifiuti_prodotti').insert({ nome: nuovoProdotto.nome.trim(), codice_eer: nuovoProdotto.codice_eer.trim(), pericoloso: nuovoProdotto.pericoloso, definizione: (nuovoProdotto.definizione || '').trim() || null, tipologie: [] });
    if (error) { setMsg('Errore: ' + error.message); return; }
    setNuovoProdotto({ nome: '', codice_eer: '', pericoloso: false, definizione: '' });
    setMsg('Prodotto aggiunto.'); carica();
  };
  const eliminaProdotto = async (p) => {
    if (!window.confirm('Eliminare il prodotto? Eliminerà anche le sue schede.')) return;
    await supabase.from('rifiuti_prodotti').delete().eq('id', p.id);
    carica();
  };
  const salvaProdotto = async () => {
    const m = modificaProdotto;
    if (!m || !m.nome.trim() || !m.codice_eer.trim()) { setMsg('Inserisci nome e codice.'); return; }
    const { error } = await supabase.from('rifiuti_prodotti').update({ nome: m.nome.trim(), codice_eer: m.codice_eer.trim(), pericoloso: !!m.pericoloso, definizione: (m.definizione || '').trim() || null }).eq('id', m.id);
    if (error) { setMsg('Errore: ' + error.message); return; }
    setModificaProdotto(null); setMsg('Prodotto salvato.'); carica();
  };
  const aggiungiTipologia = async (p) => {
    const testo = (nuovaTipologia[p.id] || '').trim();
    if (!testo) return;
    const { error } = await supabase.from('rifiuti_prodotti').update({ tipologie: [...tipologieDi(p), testo] }).eq('id', p.id);
    if (error) { setMsg('Errore: ' + error.message); return; }
    setNuovaTipologia({ ...nuovaTipologia, [p.id]: '' }); carica();
  };
  const rimuoviTipologia = async (p, t) => {
    const { error } = await supabase.from('rifiuti_prodotti').update({ tipologie: tipologieDi(p).filter(x => x !== t) }).eq('id', p.id);
    if (error) { setMsg('Errore: ' + error.message); return; }
    carica();
  };
  const daCaricare = schede.filter(s => !s.data_carico);
  const caricate = schede.filter(s => s.data_carico && !s.data_smaltito).slice().reverse();
  const smaltite = schede.filter(s => s.data_smaltito).slice().reverse();
  const colonneMancanti = schede.length > 0 && schede.some(x => !('colli' in x)) ? 'colli e tipologia (script rifiuti_aggiornamento.sql)' : (schede.length > 0 && schede.some(x => !('data_smaltito' in x)) ? 'data di smaltimento (script rifiuti_smaltimento.sql)' : '');
  const inScadenza = daCaricare.filter(s => RIFIUTI_GIORNI_LIMITE - rGiornoDiScheda(s.data_apertura) <= 1);
  const aggiornaAperture = async (nuovaData) => {
    const calcolate = daCaricare.map(s => nuovaData(s));
    const riportate = calcolate.some(d => d && d > todayISO());
    const risultati = await Promise.all(daCaricare.map((s, i) => supabase.from('rifiuti_schede').update({ data_apertura: rDataNonFutura(calcolate[i]) }).eq('id', s.id)));
    const errore = risultati.find(r => r.error);
    setMsg(errore ? 'Errore: ' + errore.error.message : (riportate ? 'Alcune date erano nel futuro: riportate a oggi.' : 'Date aggiornate.'));
    carica();
  };
  const q = ricerca.trim().toLowerCase();
  const testiScheda = (s) => { const p = prodottoDi(s.prodotto_id); return [p ? p.nome : '', p ? p.codice_eer : '', s.tipologia || '', ...(p ? tipologieDi(p) : []), ...rEtichette(s.colli)].map(x => String(x || '').toLowerCase()); };
  const risultatiSchede = q ? schede.filter(s => testiScheda(s).some(t => t.includes(q))) : [];
  const lunedi = new Date().getDay() === 1 && daCaricare.length > 0;
  const prodottiFiltrati = prodotti.filter(p => !q || [p.nome, p.codice_eer, p.definizione].filter(Boolean).some(x => x.toLowerCase().includes(q)) || tipologieDi(p).some(t => t.toLowerCase().includes(q)));
  const campoScheda = (s, k, etichetta, tipo) => (
    <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>
      {etichetta}
      <input type={tipo || 'text'} value={valore(s, k)} onChange={e => cambia(s.id, k, e.target.value)} style={{ ...rInput, ...(k === 'data_apertura' && rStatoScheda(s).sfondo !== '#FFFF66' ? { background: rStatoScheda(s).sfondo, color: rStatoScheda(s).colore } : {}) }} />
    </label>
  );
  const schedaCard = (s, modo = 'aperta') => {
    const stato = rStatoScheda(s);
    const aperta = !!aperte[s.id];
    const colli = colliDi(s);
    const tipologie = tipologieDi(prodottoDi(s.prodotto_id));
    return (
      <div key={s.id} style={{ ...pCard, padding: 0, overflow: 'hidden' }}>
        <button type="button" onClick={() => setAperte({ ...aperte, [s.id]: !aperta })} style={{ width: '100%', border: 'none', background: 'transparent', padding: 12, textAlign: 'left', cursor: 'pointer', color: '#1F2A2E' }}>
          <div style={{ fontWeight: 800 }}>{nomeProdotto(s.prodotto_id)}{s.tipologia ? ` · ${s.tipologia}` : ''}</div>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8, marginTop: 6 }}>
            {!s.data_carico ? <span style={{ background: stato.sfondo, color: stato.colore, borderRadius: 6, padding: '3px 8px', fontWeight: 700, fontSize: 12 }}>{stato.testo}</span> : <span />}
            <ChevronDown size={18} style={{ transform: aperta ? 'rotate(180deg)' : 'none', transition: 'transform .2s', flexShrink: 0 }} />
          </div>
          <div style={{ fontSize: 12, color: '#6B6B66', fontFamily: 'monospace', marginTop: 6 }}>{codiceProdotto(s.prodotto_id)}{colli.length ? ` · colli ${rEtichette(colli).join(', ')}${rPesoTotale(colli) ? ` · ${rPesoTotale(colli)} kg` : ''}` : ''}</div>
        </button>
        {aperta && (
          <div style={{ padding: '0 12px 12px' }}>
            <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>
              Tipologia
              <select value={valore(s, 'tipologia')} onChange={e => cambia(s.id, 'tipologia', e.target.value)} style={rInput}>
                <option value="">—</option>
                {tipologie.map(t => <option key={t} value={t}>{t}</option>)}
              </select>
            </label>
            {campoScheda(s, 'data_apertura', 'Data apertura del collo', 'date')}
            {campoScheda(s, 'data_carico', 'Data di carico nel registro', 'date')}
            {campoScheda(s, 'data_smaltimento_prevista', 'Smaltimento programmato', 'date')}
            <div style={{ fontSize: 12, color: '#6B6B66', marginBottom: 4 }}>Colli</div>
            {colli.map((c, i) => { const cc = rColloDi(c); return (
              <div key={i} style={{ display: 'flex', gap: 6, marginBottom: 6, alignItems: 'center' }}>
                <input value={cc.etichetta} onChange={e => cambia(s.id, 'colli', colli.map((x, j) => (j === i ? { ...rColloDi(x), etichetta: e.target.value } : x)))} style={{ ...rInput, marginTop: 0, width: 80 }} />
                <input type="number" step="0.1" min="0" placeholder="kg" value={cc.peso} onChange={e => cambia(s.id, 'colli', colli.map((x, j) => (j === i ? { ...rColloDi(x), peso: e.target.value } : x)))} style={{ ...rInput, marginTop: 0, width: 90 }} />
                <button type="button" onClick={() => cambia(s.id, 'colli', colli.filter((_, j) => j !== i))} style={pBtnPericolo}>✕</button>
              </div>
            ); })}
            <button type="button" onClick={() => cambia(s.id, 'colli', [...colli, { etichetta: rLettera(colli), peso: '' }])} style={{ ...pBtn, marginBottom: 10 }}>+ Aggiungi collo</button>
            <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>
              Note
              <input value={valore(s, 'note')} onChange={e => cambia(s.id, 'note', e.target.value)} style={rInput} />
            </label>
            {modo === 'caricata' && (
              <div style={{ ...pCard, background: '#F4F1EA', padding: 10, marginBottom: 8 }}>
                <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>
                  Data di smaltimento
                  <input type="date" value={valore(s, 'data_smaltito') || todayISO()} onChange={e => cambia(s.id, 'data_smaltito', e.target.value)} style={rInput} />
                </label>
                <button type="button" onClick={() => salvaSmaltito(s)} style={pBtnPrimario}>Smaltito</button>
              </div>
            )}
            <div style={{ display: 'flex', gap: 8, marginTop: 4 }}>
              <button type="button" onClick={() => salvaScheda(s)} style={pBtnPrimario}>Salva scheda</button>
              {modo !== 'smaltita' && <button type="button" onClick={() => eliminaScheda(s)} style={pBtnPericolo}>Elimina</button>}
            </div>
          </div>
        )}
      </div>
    );
  };
  return (
    <div style={{ fontFamily: "'Archivo', sans-serif", color: '#1F2A2E' }}>
      <TopBar theme={RIFIUTI_COLORS} title="Rifiuti" subtitle="Smaltimento e codici EER" onBack={onHome} backIcon={Home} />
      {lunedi && <div style={{ background: '#FFFF66', color: '#1F2A2E', borderRadius: 12, padding: '10px 12px', fontWeight: 700, fontSize: 13, margin: '12px 16px 0' }}>Promemoria del lunedì: controlla date rifiuti e apertura colli.</div>}
      <div style={{ display: 'flex', gap: 8, padding: '12px 16px 0', alignItems: 'center' }}>
        <input value={ricerca} onChange={e => setRicerca(e.target.value)} placeholder="Cerca: prodotto, codice, tipologia, collo" style={{ ...rInput, marginTop: 0, flex: 1 }} />
        <button type="button" onClick={() => scaricaXlsx(generaRifiutiXlsx(prodotti, schede), 'rifiuti-' + todayISO() + '.xlsx')} style={pBtn}>Esporta Excel</button>
      </div>
      {q && (
        <div style={{ ...pCard, margin: '12px 16px 0', padding: 12 }}>
          <div style={pTitolo}>Risultati per "{ricerca.trim()}"</div>
          {prodottiFiltrati.length === 0 && risultatiSchede.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66' }}>Nessun risultato.</div>}
          {prodottiFiltrati.map(p => (
            <div key={'p' + p.id} style={{ borderTop: '1px solid #EEE9DD', padding: '8px 0', fontSize: 13 }}>
              <div style={{ fontWeight: 700 }}>{p.nome}{p.pericoloso ? ' · pericoloso' : ''}</div>
              <div style={{ fontFamily: 'monospace' }}>{p.codice_eer}</div>
              {tipologieDi(p).length > 0 && <div style={{ color: '#6B6B66' }}>Tipologie: {tipologieDi(p).join(', ')}</div>}
            </div>
          ))}
          {risultatiSchede.map(s => (
            <div key={'s' + s.id} style={{ borderTop: '1px solid #EEE9DD', padding: '8px 0', fontSize: 13 }}>
              <div style={{ fontWeight: 700 }}>{nomeProdotto(s.prodotto_id)}{s.tipologia ? ` · ${s.tipologia}` : ''}</div>
              <div style={{ fontFamily: 'monospace' }}>{codiceProdotto(s.prodotto_id)}</div>
              <div style={{ color: '#6B6B66' }}>{s.data_carico ? 'Caricata' : 'Da caricare'}{Array.isArray(s.colli) && s.colli.length ? ` · colli ${rEtichette(s.colli).join(', ')}` : ''}</div>
            </div>
          ))}
        </div>
      )}
      <div style={{ display: 'flex', gap: 6, padding: '12px 16px' }}>
        {[['schede', 'Schede'], ['caricate', 'Schede caricate'], ['smaltite', 'Schede smaltite'], ['prodotti', 'Prodotti e codici']].map(([k, l]) => (
          <button key={k} type="button" onClick={() => setTab(k)} style={{ border: 'none', borderRadius: 999, padding: '8px 14px', fontWeight: 700, fontSize: 13, cursor: 'pointer', background: tab === k ? '#1F2A2E' : '#E8E3D8', color: tab === k ? '#FFFFFF' : '#1F2A2E' }}>{l}</button>
        ))}
      </div>
      <div style={{ padding: '4px 16px 40px', maxWidth: 640, margin: '0 auto' }}>
        {msg && <div style={{ marginBottom: 12, fontSize: 13 }}>{msg}</div>}
        {tab === 'schede' && (
          <div>
            {colonneMancanti && (
              <div style={{ background: '#E53935', color: '#FFFFFF', borderRadius: 12, padding: '10px 12px', fontWeight: 700, fontSize: 13, marginBottom: 12 }}>
                Colli non salvabili: nel database manca {colonneMancanti}. Eseguilo su Supabase e ricarica.
              </div>
            )}
            {inScadenza.length > 0 && (
              <div style={{ background: '#F57C00', color: '#1F2A2E', borderRadius: 12, padding: '10px 12px', fontWeight: 700, fontSize: 13, marginBottom: 12 }}>
                Attenzione: {inScadenza.length} {inScadenza.length === 1 ? 'collo richiede' : 'colli richiedono'} il carico entro domani.
              </div>
            )}
            <div style={{ ...pCard, marginBottom: 12 }}>
              <div style={pTitolo}>Date di apertura</div>
              <div style={{ fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>Valgono per tutte le {daCaricare.length} schede da caricare.</div>
              <button type="button" onClick={() => aggiornaAperture(sc => rAddGiorni(sc.data_apertura, 10))} style={{ ...pBtn, width: '100%', marginBottom: 10 }}>Sposta tutte di 10 giorni</button>
              <div style={{ display: 'flex', gap: 8 }}>
                <input type="date" value={dataUnica} onChange={e => setDataUnica(e.target.value)} style={{ ...rInput, marginTop: 0, flex: 1 }} />
                <button type="button" disabled={!dataUnica} onClick={() => aggiornaAperture(() => dataUnica)} style={pBtnPrimario}>Data unica</button>
              </div>
            </div>
            <div style={pTitolo}>Da caricare</div>
            {daCaricare.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 14 }}>Nessuna scheda aperta.</div>}
            {daCaricare.map(schedaCard)}
            <div style={{ ...pCard, marginTop: 10 }}>
              <div style={pTitolo}>Apri nuova scheda</div>
              <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>
                Prodotto
                <select value={nuovaScheda.prodotto_id} onChange={e => setNuovaScheda({ ...nuovaScheda, prodotto_id: e.target.value, tipologia: '' })} style={rInput}>
                  <option value="">Scegli…</option>
                  {prodotti.map(p => <option key={p.id} value={p.id}>{p.nome}</option>)}
                </select>
              </label>
              <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>
                Tipologia
                <select value={nuovaScheda.tipologia} onChange={e => setNuovaScheda({ ...nuovaScheda, tipologia: e.target.value })} style={rInput}>
                  <option value="">—</option>
                  {tipologieDi(prodottoDi(nuovaScheda.prodotto_id)).map(t => <option key={t} value={t}>{t}</option>)}
                </select>
              </label>
              <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>
                Data apertura del collo
                <input type="date" value={nuovaScheda.data_apertura} onChange={e => setNuovaScheda({ ...nuovaScheda, data_apertura: e.target.value })} style={rInput} />
              </label>
              <button type="button" onClick={apriScheda} style={pBtnPrimario}>Apri scheda</button>
            </div>
          </div>
        )}
        {tab === 'caricate' && (
          <div>
            <div style={pTitolo}>Schede caricate</div>
            {caricate.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66' }}>Nessuna scheda caricata.</div>}
            {caricate.map(s => schedaCard(s, 'caricata'))}
          </div>
        )}
        {tab === 'smaltite' && (
          <div>
            <div style={pTitolo}>Colli smaltiti</div>
            {smaltite.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66' }}>Nessun collo smaltito.</div>}
            {smaltite.map(s => schedaCard(s, 'smaltita'))}
          </div>
        )}
        {tab === 'prodotti' && (
          <div>
            {prodottiFiltrati.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 14 }}>Nessun prodotto.</div>}
            {prodottiFiltrati.map(p => (
              <div key={p.id} style={{ ...pCard, padding: 12 }}>
                <div style={{ fontWeight: 700 }}>{p.nome}{p.pericoloso ? ' · pericoloso' : ''}</div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8, marginTop: 4 }}>
                  <div style={{ fontFamily: 'monospace', fontWeight: 700 }}>{p.codice_eer}</div>
                  <div style={{ display: 'flex', gap: 6 }}>
                    <button type="button" onClick={() => setModificaProdotto({ ...p, definizione: p.definizione || '' })} style={pBtn}>Modifica</button>
                    <button type="button" onClick={() => eliminaProdotto(p)} style={pBtnPericolo}>Elimina</button>
                  </div>
                </div>
                {p.definizione && <div style={{ fontSize: 12.5, color: '#4A4A46', marginTop: 6 }}>{p.definizione}</div>}
                {modificaProdotto && modificaProdotto.id === p.id && (
                  <div style={{ marginTop: 10, borderTop: '1px solid #EEE9DD', paddingTop: 10 }}>
                    <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>Nome<input value={modificaProdotto.nome} onChange={e => setModificaProdotto({ ...modificaProdotto, nome: e.target.value })} style={rInput} /></label>
                    <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>Codice EER<input value={modificaProdotto.codice_eer} onChange={e => setModificaProdotto({ ...modificaProdotto, codice_eer: e.target.value })} style={rInput} /></label>
                    <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>Definizione<textarea value={modificaProdotto.definizione || ''} onChange={e => setModificaProdotto({ ...modificaProdotto, definizione: e.target.value })} rows={3} style={{ ...rInput, resize: 'vertical' }} /></label>
                    <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 13, marginBottom: 10 }}><input type="checkbox" checked={!!modificaProdotto.pericoloso} onChange={e => setModificaProdotto({ ...modificaProdotto, pericoloso: e.target.checked })} />Rifiuto pericoloso</label>
                    <div style={{ display: 'flex', gap: 8 }}>
                      <button type="button" onClick={salvaProdotto} style={pBtnPrimario}>Salva modifica</button>
                      <button type="button" onClick={() => setModificaProdotto(null)} style={pBtn}>Annulla</button>
                    </div>
                  </div>
                )}
                <div style={{ marginTop: 10 }}>
                  <select defaultValue="" style={rInput}>
                    <option value="" disabled>{tipologieDi(p).length ? `Tipologie (${tipologieDi(p).length})` : 'Nessuna tipologia'}</option>
                    {tipologieDi(p).map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, marginTop: 8 }}>
                  {tipologieDi(p).map(t => (
                    <span key={t} style={{ background: '#E8E3D8', borderRadius: 999, padding: '3px 6px 3px 10px', fontSize: 12, display: 'inline-flex', alignItems: 'center', gap: 6 }}>
                      {t}
                      <button type="button" onClick={() => rimuoviTipologia(p, t)} style={{ border: 'none', background: 'transparent', cursor: 'pointer', fontWeight: 700 }}>✕</button>
                    </span>
                  ))}
                </div>
                <div style={{ display: 'flex', gap: 6, marginTop: 8 }}>
                  <input value={nuovaTipologia[p.id] || ''} onChange={e => setNuovaTipologia({ ...nuovaTipologia, [p.id]: e.target.value })} placeholder="Nuova tipologia" style={{ ...rInput, marginTop: 0, flex: 1 }} />
                  <button type="button" onClick={() => aggiungiTipologia(p)} style={pBtnPrimario}>Aggiungi</button>
                </div>
              </div>
            ))}
            <div style={{ ...pCard, marginTop: 10 }}>
              <div style={pTitolo}>Nuovo prodotto</div>
              <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>Nome del prodotto<input value={nuovoProdotto.nome} onChange={e => setNuovoProdotto({ ...nuovoProdotto, nome: e.target.value })} style={rInput} /></label>
              <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>Codice EER<input value={nuovoProdotto.codice_eer} onChange={e => setNuovoProdotto({ ...nuovoProdotto, codice_eer: e.target.value })} placeholder="es. 6 cifre" style={rInput} /></label>
              <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>Definizione<textarea value={nuovoProdotto.definizione} onChange={e => setNuovoProdotto({ ...nuovoProdotto, definizione: e.target.value })} rows={3} placeholder="Descrizione del prodotto" style={{ ...rInput, resize: 'vertical' }} /></label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 13, marginBottom: 10 }}><input type="checkbox" checked={nuovoProdotto.pericoloso} onChange={e => setNuovoProdotto({ ...nuovoProdotto, pericoloso: e.target.checked })} />Rifiuto pericoloso</label>
              <button type="button" onClick={aggiungiProdotto} style={pBtnPrimario}>Aggiungi prodotto</button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

const CARTA_BUCKET = 'documenti';
const CONVENZIONE_VUOTA = { nome: '', categoria: '', sconto: '', indirizzo: '', telefono: '', note: '' };
// Markdown minimo: titoli, elenchi, tabelle, grassetto, paragrafi. Nessun HTML grezzo.
function renderMarkdown(testo) {
  const inline = (t) => t.split(/(\*\*[^*]+\*\*)/g).map((p, i) => (p.startsWith('**') && p.endsWith('**') ? <strong key={i}>{p.slice(2, -2)}</strong> : p));
  const righe = String(testo || '').replace(/\r/g, '').split('\n');
  const out = []; let i = 0; let k = 0;
  while (i < righe.length) {
    const r = righe[i].trim();
    if (!r) { i++; continue; }
    if (r.startsWith('|')) {
      const tab = [];
      while (i < righe.length && righe[i].trim().startsWith('|')) { tab.push(righe[i].trim()); i++; }
      const celle = (l) => l.replace(/^\||\|$/g, '').split('|').map(c => c.trim());
      const corpo = tab.filter(l => !/^\|?\s*:?-{2,}/.test(l));
      const [head, ...body] = corpo.map(celle);
      out.push(<div key={k++} style={{ overflowX: 'auto', margin: '8px 0' }}><table style={{ borderCollapse: 'collapse', width: '100%', fontSize: 13 }}>
        <thead><tr>{(head || []).map((c, j) => <th key={j} style={{ textAlign: 'left', borderBottom: '2px solid #DEDBCE', padding: '6px 8px' }}>{inline(c)}</th>)}</tr></thead>
        <tbody>{body.map((r2, x) => <tr key={x}>{r2.map((c, j) => <td key={j} style={{ borderBottom: '1px solid #EEE9DD', padding: '6px 8px', verticalAlign: 'top' }}>{inline(c)}</td>)}</tr>)}</tbody>
      </table></div>);
      continue;
    }
    if (/^[-*]\s/.test(r)) {
      const voci = [];
      while (i < righe.length && /^\s*[-*]\s/.test(righe[i])) { voci.push(righe[i].trim().replace(/^[-*]\s/, '')); i++; }
      out.push(<ul key={k++} style={{ margin: '6px 0', paddingLeft: 20 }}>{voci.map((v, j) => <li key={j} style={{ marginBottom: 4 }}>{inline(v)}</li>)}</ul>);
      continue;
    }
    const h = r.match(/^(#{1,3})\s+(.*)$/);
    if (h) {
      const dim = h[1].length === 1 ? 17 : h[1].length === 2 ? 15 : 14;
      out.push(<div key={k++} style={{ fontWeight: 800, fontSize: dim, margin: '12px 0 6px' }}>{inline(h[2])}</div>);
      i++; continue;
    }
    out.push(<p key={k++} style={{ margin: '6px 0', fontSize: 13.5, lineHeight: 1.5 }}>{inline(r)}</p>);
    i++;
  }
  return out;
}
function SezioneCarta({ isAdmin }) {
  const [documenti, setDocumenti] = useState({});
  const [testoCarta, setTestoCarta] = useState('');
  const [convenzioni, setConvenzioni] = useState([]);
  const [ricerca, setRicerca] = useState('');
  const [modifica, setModifica] = useState(null);
  const [form, setForm] = useState(CONVENZIONE_VUOTA);
  const [msg, setMsg] = useState('');
  const [occupato, setOccupato] = useState(false);
  const [immagineTessera, setImmagineTessera] = useState('');
  const carica = async () => {
    const { data: d } = await supabase.from('documenti_struttura').select('*');
    const mappa = {};
    (d || []).forEach(x => { mappa[x.chiave] = x; });
    setDocumenti(mappa);
    if (mappa.carta_testo) {
      const { data: f } = await supabase.storage.from(CARTA_BUCKET).download(mappa.carta_testo.percorso);
      setTestoCarta(f ? await f.text() : '');
    } else setTestoCarta('');
    if (mappa.tessera_foto) {
      const { data: u } = await supabase.storage.from(CARTA_BUCKET).createSignedUrl(mappa.tessera_foto.percorso, 3600);
      setImmagineTessera(u ? u.signedUrl : '');
    } else setImmagineTessera('');
    const { data: c } = await supabase.from('convenzioni_dipendenti').select('*').order('categoria', { ascending: true }).order('nome', { ascending: true });
    setConvenzioni(c || []);
  };
  useEffect(() => { carica(); }, []);
  const apriDocumento = async (chiave) => {
    const doc = documenti[chiave];
    if (!doc) return;
    const { data, error } = await supabase.storage.from(CARTA_BUCKET).createSignedUrl(doc.percorso, 3600);
    if (error || !data) { setMsg('Impossibile aprire il documento.'); return; }
    window.open(data.signedUrl, '_blank');
  };
  const caricaDocumento = async (chiave, e, accetta, estensione) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = '';
    if (!file) return;
    const ok = accetta.some(t => (t.endsWith('/*') ? file.type.startsWith(t.slice(0, -1)) : file.type === t)) || (estensione && file.name.toLowerCase().endsWith(estensione));
    if (!ok) { setMsg('Tipo di file non valido per questa sezione.'); return; }
    setOccupato(true); setMsg('');
    const percorso = `${chiave}-${Date.now()}-${file.name.replace(/[^\w.-]/g, '_')}`;
    const { error: e1 } = await supabase.storage.from(CARTA_BUCKET).upload(percorso, file, { contentType: file.type || 'text/markdown' });
    if (e1) { setOccupato(false); setMsg('Errore: ' + e1.message); return; }
    const vecchio = documenti[chiave] && documenti[chiave].percorso;
    const { error: e2 } = await supabase.from('documenti_struttura').upsert({ chiave, nome_file: file.name, percorso, aggiornato_il: new Date().toISOString() });
    if (e2) { setOccupato(false); setMsg('Errore: ' + e2.message); return; }
    if (vecchio) { try { await supabase.storage.from(CARTA_BUCKET).remove([vecchio]); } catch (err) { /* non bloccante */ } }
    setOccupato(false); setMsg('Caricato.'); carica();
  };
  const salvaConvenzione = async () => {
    if (!form.nome.trim()) { setMsg("Inserisci il nome dell'esercente."); return; }
    const dati = { nome: form.nome.trim(), categoria: form.categoria.trim() || null, sconto: form.sconto.trim() || null, indirizzo: form.indirizzo.trim() || null, telefono: form.telefono.trim() || null, note: form.note.trim() || null };
    const { error } = modifica ? await supabase.from('convenzioni_dipendenti').update(dati).eq('id', modifica) : await supabase.from('convenzioni_dipendenti').insert(dati);
    if (error) { setMsg('Errore: ' + error.message); return; }
    setForm(CONVENZIONE_VUOTA); setModifica(null); setMsg('Convenzione salvata.'); carica();
  };
  const eliminaConvenzione = async (id) => {
    if (!window.confirm('Eliminare questa convenzione?')) return;
    const { error } = await supabase.from('convenzioni_dipendenti').delete().eq('id', id);
    if (error) { setMsg('Errore: ' + error.message); return; }
    carica();
  };
  const q = ricerca.trim().toLowerCase();
  const filtrate = convenzioni.filter(c => !q || [c.nome, c.categoria, c.indirizzo].filter(Boolean).some(x => x.toLowerCase().includes(q)));
  const campo = (k, etichetta, tipo) => (
    <label style={{ display: 'block', fontSize: 12, color: '#6B6B66', marginBottom: 8 }}>
      {etichetta}
      <input value={form[k]} onChange={e => setForm({ ...form, [k]: e.target.value })} type={tipo || 'text'} style={{ ...rInput, marginTop: 4 }} />
    </label>
  );
  const bottoneCarica = (chiave, etichetta, accetta, estensione) => isAdmin && (
    <label style={{ ...pBtnPrimario, display: 'inline-block', cursor: occupato ? 'wait' : 'pointer', opacity: occupato ? 0.6 : 1, marginRight: 8 }}>
      {etichetta}
      <input type="file" accept={accetta.join(',') + (estensione ? ',' + estensione : '')} onChange={e => caricaDocumento(chiave, e, accetta, estensione)} disabled={occupato} style={{ display: 'none' }} />
    </label>
  );
  return (
    <div>
      {msg && <div style={{ marginBottom: 10, fontSize: 13 }}>{msg}</div>}
      <div style={{ ...pCard, marginBottom: 12 }}>
        <div style={pTitolo}>PDF della carta dei servizi</div>
        {documenti.carta_servizi ? <div style={{ fontSize: 13, marginBottom: 8 }}><div style={{ fontWeight: 700 }}>{documenti.carta_servizi.nome_file}</div></div> : <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 8 }}>Nessun PDF caricato.</div>}
        {documenti.carta_servizi && <button type="button" onClick={() => apriDocumento('carta_servizi')} style={{ ...pBtn, marginRight: 8 }}>Apri PDF</button>}
        {bottoneCarica('carta_servizi', documenti.carta_servizi ? 'Sostituisci PDF' : 'Carica PDF', ['application/pdf'])}
      </div>
      <div style={{ ...pCard, marginBottom: 12 }}>
        <div style={pTitolo}>Foto della tessera</div>
        {immagineTessera ? <img src={immagineTessera} alt="Tessera" style={{ maxWidth: '100%', borderRadius: 10, display: 'block', marginBottom: 8 }} /> : <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 8 }}>Nessuna foto caricata.</div>}
        {bottoneCarica('tessera_foto', immagineTessera ? 'Sostituisci foto' : 'Carica foto', ['image/*'])}
      </div>
      <div style={{ ...pCard, marginBottom: 12 }}>
        <div style={pTitolo}>Testo della carta dei servizi</div>
        {testoCarta ? <div>{renderMarkdown(testoCarta)}</div> : <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 8 }}>Nessun testo caricato.</div>}
        {bottoneCarica('carta_testo', testoCarta ? 'Sostituisci testo' : 'Carica testo (.md)', ['text/markdown', 'text/plain'], '.md')}
      </div>
      <div style={pCard}>
        <div style={pTitolo}>Convenzioni per i dipendenti</div>
        <input value={ricerca} onChange={e => setRicerca(e.target.value)} placeholder="Cerca per nome, categoria o indirizzo" style={{ ...rInput, marginTop: 0, marginBottom: 10 }} />
        {filtrate.length === 0 && <div style={{ fontSize: 13, color: '#6B6B66' }}>Nessuna convenzione.</div>}
        {filtrate.map(c => (
          <div key={c.id} style={{ borderTop: '1px solid #EEE9DD', padding: '8px 0', fontSize: 13 }}>
            <div style={{ fontWeight: 700 }}>{c.nome}{c.sconto ? ` · ${c.sconto}` : ''}</div>
            {c.categoria && <div style={{ color: '#6B6B66' }}>{c.categoria}</div>}
            {c.indirizzo && <div>{c.indirizzo}</div>}
            {c.telefono && <div>Tel. {c.telefono}</div>}
            {c.note && <div style={{ color: '#4A4A46' }}>{c.note}</div>}
            {isAdmin && (
              <div style={{ display: 'flex', gap: 8, marginTop: 6 }}>
                <button type="button" onClick={() => { setModifica(c.id); setForm({ nome: c.nome || '', categoria: c.categoria || '', sconto: c.sconto || '', indirizzo: c.indirizzo || '', telefono: c.telefono || '', note: c.note || '' }); }} style={pBtn}>Modifica</button>
                <button type="button" onClick={() => eliminaConvenzione(c.id)} style={pBtnPericolo}>Elimina</button>
              </div>
            )}
          </div>
        ))}
        {isAdmin && (
          <div style={{ borderTop: '1px solid #EEE9DD', marginTop: 10, paddingTop: 10 }}>
            <div style={pTitolo}>{modifica ? 'Modifica convenzione' : 'Nuova convenzione'}</div>
            {campo('nome', 'Esercente')}
            {campo('categoria', 'Categoria (es. Abbigliamento, Farmacia)')}
            {campo('sconto', 'Sconto (es. 10%)')}
            {campo('indirizzo', 'Indirizzo')}
            {campo('telefono', 'Telefono', 'tel')}
            {campo('note', 'Note')}
            <div style={{ display: 'flex', gap: 8 }}>
              <button type="button" onClick={salvaConvenzione} style={pBtnPrimario}>{modifica ? 'Salva modifica' : 'Aggiungi'}</button>
              {modifica && <button type="button" onClick={() => { setModifica(null); setForm(CONVENZIONE_VUOTA); }} style={pBtn}>Annulla</button>}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

function PannelloUtente({ onClose }) {
  const ctx = useContext(RoleContext);
  const [tab, setTab] = useState('profilo');
  const tabs = [['profilo', 'Profilo'], ['mansionario', 'Mansionario'], ['codici', 'Codici accesso'], ['numeri', 'Numeri importanti'], ['carta', 'Carta dei servizi']];
  return (
    <div style={{ position: 'fixed', inset: 0, background: '#F4F1EA', zIndex: 60, overflowY: 'auto', fontFamily: "'Archivo', sans-serif", color: '#1F2A2E' }}>
      <div style={{ background: '#1F2A2E', color: '#FFFFFF', padding: '16px 18px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
        <div style={{ fontWeight: 800, fontSize: 20 }}>Pannello utente</div>
        <button type="button" onClick={onClose} style={{ background: 'rgba(255,255,255,0.14)', border: 'none', color: '#FFFFFF', borderRadius: 10, padding: '8px 14px', fontWeight: 700, cursor: 'pointer' }}>Chiudi</button>
      </div>
      <div style={{ display: 'flex', gap: 6, padding: '12px 16px', overflowX: 'auto' }}>
        {tabs.map(([k, l]) => (
          <button key={k} type="button" onClick={() => setTab(k)} style={{ border: 'none', borderRadius: 999, padding: '8px 14px', fontWeight: 700, fontSize: 13, whiteSpace: 'nowrap', cursor: 'pointer', background: tab === k ? '#1F2A2E' : '#E8E3D8', color: tab === k ? '#FFFFFF' : '#1F2A2E' }}>{l}</button>
        ))}
      </div>
      <div style={{ padding: '4px 16px 40px', maxWidth: 640, margin: '0 auto' }}>
        {tab === 'profilo' && <SezioneProfilo ctx={ctx} />}
      {tab === 'carta' && <SezioneCarta isAdmin={ctx.role === 'admin'} />}
        {tab === 'mansionario' && <SezioneMansionario userId={ctx.userId} />}
        {tab === 'codici' && <SezioneCodici userId={ctx.userId} />}
        {tab === 'numeri' && <SezioneNumeri userId={ctx.userId} isAdmin={ctx.role === 'admin'} />}
      </div>
    </div>
  );
}


function AuthScreen() {
  const [mode, setMode] = useState('login'); // 'login' | 'signup'
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [showPw, setShowPw] = useState(false);
  const [error, setError] = useState('');
  const [info, setInfo] = useState('');
  const [busy, setBusy] = useState(false);

  async function handleSubmit(e) {
    e.preventDefault();
    if (busy) return;
    setError(''); setInfo('');
    if (mode === 'reset') {
      if (!email.trim()) { setError('Inserisci la tua email.'); return; }
      setBusy(true);
      const { error } = await supabase.auth.resetPasswordForEmail(email.trim(), { redirectTo: window.location.href });
      if (error) setError(traduciErroreAuth(error.message));
      else setInfo('Se l\'indirizzo e\' registrato, ti abbiamo mandato un\'email con le istruzioni per scegliere una nuova password.');
      setBusy(false);
      return;
    }
    if (!email.trim() || !password) { setError('Inserisci email e password.'); return; }
    setBusy(true);
    if (mode === 'login') {
      const { error } = await supabase.auth.signInWithPassword({ email: email.trim(), password });
      if (error) setError(traduciErroreAuth(error.message));
    } else {
      const { data, error } = await supabase.auth.signUp({ email: email.trim(), password });
      if (error) setError(traduciErroreAuth(error.message));
      else if (!data.session) setInfo('Account creato: controlla la tua email per confermarlo, poi accedi. Un admin dovra\' assegnarti il ruolo giusto.');
      else setInfo('Account creato. Un admin dovra\' assegnarti il ruolo giusto prima che tu possa modificare i dati.');
    }
    setBusy(false);
  }

  const inputStyle = {
    width: '100%', boxSizing: 'border-box', padding: '12px 12px 12px 40px', borderRadius: 10,
    border: '1.5px solid #3A423F', background: '#222B27', color: '#fff', fontSize: 15, outline: 'none',
  };

  const titolo = mode === 'login' ? 'Accedi per continuare' : mode === 'signup' ? 'Crea un nuovo account' : 'Recupera la password';

  return (
    <div style={{ minHeight: '100vh', background: '#1C2321', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', padding: 24, fontFamily: 'Inter, sans-serif', color: '#fff' }}>
      <style>{GLOBAL_FONTS}</style>
      <div style={{ width: '100%', maxWidth: 360 }}>
        <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', marginBottom: 28 }}>
          <div style={{ width: 52, height: 52, borderRadius: 14, background: 'rgba(255,255,255,0.12)', display: 'flex', alignItems: 'center', justifyContent: 'center', marginBottom: 14 }}>
            <WrenchHub size={26} />
          </div>
          <div style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: 24 }}>Manutenzione</div>
          <div style={{ fontSize: 13, opacity: 0.6, marginTop: 4 }}>{titolo}</div>
        </div>

        <form onSubmit={handleSubmit}>
          <div style={{ position: 'relative', marginBottom: 12 }}>
            <Mail size={16} style={{ position: 'absolute', left: 13, top: 14, opacity: 0.5 }} />
            <input type="email" autoComplete="email" placeholder="Email" value={email} onChange={(e) => setEmail(e.target.value)} style={inputStyle} />
          </div>
          {mode !== 'reset' && (
            <div style={{ position: 'relative', marginBottom: 8 }}>
              <Lock size={16} style={{ position: 'absolute', left: 13, top: 14, opacity: 0.5 }} />
              <input type={showPw ? 'text' : 'password'} autoComplete={mode === 'login' ? 'current-password' : 'new-password'} placeholder="Password" value={password} onChange={(e) => setPassword(e.target.value)} style={{ ...inputStyle, paddingRight: 40 }} />
              <button type="button" onClick={() => setShowPw(!showPw)} style={{ position: 'absolute', right: 10, top: 10, background: 'none', border: 'none', color: '#fff', opacity: 0.6, padding: 4 }}>
                {showPw ? <EyeOff size={17} /> : <Eye size={17} />}
              </button>
            </div>
          )}

          {mode === 'login' && (
            <button
              type="button"
              onClick={() => { setMode('reset'); setError(''); setInfo(''); }}
              style={{ display: 'block', marginLeft: 'auto', background: 'none', border: 'none', color: '#8FA69D', fontSize: 12.5, padding: '2px 2px 14px' }}
            >
              Password dimenticata?
            </button>
          )}

          {error && (
            <div style={{ display: 'flex', gap: 8, alignItems: 'flex-start', background: 'rgba(178,58,46,0.18)', color: '#F5A896', padding: '10px 12px', borderRadius: 10, fontSize: 12.5, marginBottom: 12 }}>
              <AlertTriangle size={15} style={{ flexShrink: 0, marginTop: 1 }} /> {error}
            </div>
          )}
          {info && (
            <div style={{ display: 'flex', gap: 8, alignItems: 'flex-start', background: 'rgba(76,122,79,0.2)', color: '#A9D6AC', padding: '10px 12px', borderRadius: 10, fontSize: 12.5, marginBottom: 12 }}>
              <Check size={15} style={{ flexShrink: 0, marginTop: 1 }} /> {info}
            </div>
          )}

          <button type="submit" disabled={busy} style={{ width: '100%', background: '#fff', color: '#1C2321', border: 'none', borderRadius: 10, padding: '13px', fontWeight: 700, fontSize: 15, marginTop: 4, opacity: busy ? 0.6 : 1 }}>
            {busy ? 'Un attimo…' : mode === 'login' ? 'Accedi' : mode === 'signup' ? 'Crea account' : 'Invia email di ripristino'}
          </button>
        </form>

        {mode === 'reset' ? (
          <button
            onClick={() => { setMode('login'); setError(''); setInfo(''); }}
            style={{ width: '100%', background: 'none', border: 'none', color: '#B7C7C1', fontSize: 13, marginTop: 18, padding: 8 }}
          >
            Torna al login
          </button>
        ) : (
          <button
            onClick={() => { setMode(mode === 'login' ? 'signup' : 'login'); setError(''); setInfo(''); }}
            style={{ width: '100%', background: 'none', border: 'none', color: '#B7C7C1', fontSize: 13, marginTop: 18, padding: 8 }}
          >
            {mode === 'login' ? 'Non hai un account? Registrati' : 'Hai gia\' un account? Accedi'}
          </button>
        )}
      </div>
    </div>
  );
}

function NewPasswordScreen({ onDone }) {
  const [password, setPassword] = useState('');
  const [password2, setPassword2] = useState('');
  const [showPw, setShowPw] = useState(false);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);

  const inputStyle = {
    width: '100%', boxSizing: 'border-box', padding: '12px 40px 12px 40px', borderRadius: 10,
    border: '1.5px solid #3A423F', background: '#222B27', color: '#fff', fontSize: 15, outline: 'none',
  };

  async function handleSubmit(e) {
    e.preventDefault();
    if (busy) return;
    setError('');
    if (password.length < 6) { setError('La password deve avere almeno 6 caratteri.'); return; }
    if (password !== password2) { setError('Le due password non coincidono.'); return; }
    setBusy(true);
    const { error } = await supabase.auth.updateUser({ password });
    setBusy(false);
    if (error) { setError(traduciErroreAuth(error.message)); return; }
    onDone();
  }

  return (
    <div style={{ minHeight: '100vh', background: '#1C2321', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', padding: 24, fontFamily: 'Inter, sans-serif', color: '#fff' }}>
      <style>{GLOBAL_FONTS}</style>
      <div style={{ width: '100%', maxWidth: 360 }}>
        <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', marginBottom: 28 }}>
          <div style={{ width: 52, height: 52, borderRadius: 14, background: 'rgba(255,255,255,0.12)', display: 'flex', alignItems: 'center', justifyContent: 'center', marginBottom: 14 }}>
            <Lock size={24} />
          </div>
          <div style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: 22, textAlign: 'center' }}>Scegli una nuova password</div>
        </div>
        <form onSubmit={handleSubmit}>
          <div style={{ position: 'relative', marginBottom: 12 }}>
            <Lock size={16} style={{ position: 'absolute', left: 13, top: 14, opacity: 0.5 }} />
            <input type={showPw ? 'text' : 'password'} autoComplete="new-password" placeholder="Nuova password" value={password} onChange={(e) => setPassword(e.target.value)} style={inputStyle} />
            <button type="button" onClick={() => setShowPw(!showPw)} style={{ position: 'absolute', right: 10, top: 10, background: 'none', border: 'none', color: '#fff', opacity: 0.6, padding: 4 }}>
              {showPw ? <EyeOff size={17} /> : <Eye size={17} />}
            </button>
          </div>
          <div style={{ position: 'relative', marginBottom: 12 }}>
            <Lock size={16} style={{ position: 'absolute', left: 13, top: 14, opacity: 0.5 }} />
            <input type={showPw ? 'text' : 'password'} autoComplete="new-password" placeholder="Ripeti la password" value={password2} onChange={(e) => setPassword2(e.target.value)} style={inputStyle} />
          </div>
          {error && (
            <div style={{ display: 'flex', gap: 8, alignItems: 'flex-start', background: 'rgba(178,58,46,0.18)', color: '#F5A896', padding: '10px 12px', borderRadius: 10, fontSize: 12.5, marginBottom: 12 }}>
              <AlertTriangle size={15} style={{ flexShrink: 0, marginTop: 1 }} /> {error}
            </div>
          )}
          <button type="submit" disabled={busy} style={{ width: '100%', background: '#fff', color: '#1C2321', border: 'none', borderRadius: 10, padding: '13px', fontWeight: 700, fontSize: 15, marginTop: 4, opacity: busy ? 0.6 : 1 }}>
            {busy ? 'Un attimo…' : 'Salva la nuova password'}
          </button>
        </form>
      </div>
    </div>
  );
}

const RUOLI = ['admin', 'operatore', 'lettore'];
const RUOLO_LABEL = { admin: 'Admin', operatore: 'Operatore', lettore: 'Sola lettura' };
const RUOLO_STYLE = {
  admin: { bg: '#F7DCD9', fg: '#A3352A' },
  operatore: { bg: '#FBEDD2', fg: '#8A5A00' },
  lettore: { bg: '#E8E5DC', fg: '#5B564A' },
};

function UtentiScreen({ onHome, myUserId }) {
  const { isAdmin } = usePermessi();
  const [profiles, setProfiles] = useState(null);
  const [error, setError] = useState('');
  const [savingId, setSavingId] = useState(null);
  const [deletingId, setDeletingId] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);

  useEffect(() => {
    let mounted = true;
    supabase.from('profiles').select('*').order('email').then(({ data, error }) => {
      if (!mounted) return;
      if (error) setError(error.message); else setProfiles(data);
    });
    return () => { mounted = false; };
  }, []);

  async function cambiaRuolo(id, nuovoRuolo) {
    setError('');
    setSavingId(id);
    const prev = profiles;
    setProfiles((p) => p.map((u) => (u.id === id ? { ...u, role: nuovoRuolo } : u)));
    const { error } = await supabase.from('profiles').update({ role: nuovoRuolo }).eq('id', id);
    if (error) { setProfiles(prev); setError('Non sono riuscito a salvare: ' + error.message); }
    setSavingId(null);
  }

  async function eliminaUtente(user) {
    setError('');
    setDeletingId(user.id);
    setConfirmDeleteId(null);

    try {
      const { data, error: invokeError } = await supabase.functions.invoke('delete-user', {
        body: { user_id: user.id }
      });

      if (invokeError) {
        setError('Errore nell\'eliminazione: ' + (invokeError.message || JSON.stringify(invokeError)));
        setDeletingId(null);
        return;
      }

      // Successo: rimuovi dalla lista locale
      setProfiles((p) => p.filter((u) => u.id !== user.id));
      setError('');
      setDeletingId(null);
    } catch (err) {
      setError('Errore: ' + (err.message || String(err)));
      setDeletingId(null);
    }
  }

  return (
    <div style={{ minHeight: '100vh', background: HUB_COLORS.bg, fontFamily: 'Inter, sans-serif', color: HUB_COLORS.ink, maxWidth: 480, margin: '0 auto' }}>
      <style>{GLOBAL_FONTS}</style>
      <TopBar theme={HUB_COLORS} title="Gestione utenti" subtitle={profiles ? `${profiles.length} account` : 'Caricamento…'} onBack={onHome} backIcon={Home} />
      <div style={{ padding: 14 }}>
        <p style={{ fontSize: 12, color: HUB_COLORS.muted, marginTop: 0, marginBottom: 14 }}>
          Admin: accesso completo. Operatore: puo\' aggiungere e modificare, non eliminare. Sola lettura: puo\' solo consultare.
          Il tuo ruolo non e\' modificabile da qui: chiedi a un altro admin.
        </p>
        {error && <div style={{ background: '#F7DCD9', color: '#A3352A', padding: '10px 12px', borderRadius: 10, fontSize: 12.5, marginBottom: 12 }}>{error}</div>}
        {!profiles && <div style={{ textAlign: 'center', color: HUB_COLORS.muted, padding: 30 }}>Caricamento…</div>}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {profiles && profiles.map((u) => {
            const isMe = u.id === myUserId;
            const canDelete = isAdmin && myUserId && !isMe; // Solo admin, non se stesso
            return (
              <div key={u.id} style={{ background: HUB_COLORS.surface, border: `1px solid ${HUB_COLORS.line}`, borderRadius: 14, padding: 14 }}>
                <div style={{ fontWeight: 700, fontSize: 14, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                  {(u.nome || u.cognome) ? `${u.nome || ''} ${u.cognome || ''}`.trim() : (u.email || '(email non disponibile)')}
                  {isMe && <span style={{ fontWeight: 500, color: HUB_COLORS.muted }}> (tu)</span>}
                </div>
                {(u.nome || u.cognome) && u.email && (
                  <div style={{ fontSize: 11.5, color: HUB_COLORS.muted, marginTop: 1 }}>{u.email}</div>
                )}
                <div style={{ display: 'flex', gap: 6, marginTop: 10, flexWrap: 'wrap' }}>
                  {RUOLI.map((r) => (
                    <button
                      key={r}
                      disabled={savingId === u.id || isMe}
                      onClick={() => cambiaRuolo(u.id, r)}
                      title={isMe ? 'Non puoi modificare il tuo stesso ruolo' : ''}
                      style={{
                        border: 'none', borderRadius: 999, padding: '6px 12px', fontSize: 12, fontWeight: 700,
                        cursor: isMe ? 'not-allowed' : 'pointer',
                        background: u.role === r ? RUOLO_STYLE[r].fg : RUOLO_STYLE[r].bg,
                        color: u.role === r ? '#fff' : RUOLO_STYLE[r].fg,
                        opacity: (savingId === u.id || isMe) ? 0.5 : 1,
                      }}
                    >
                      {RUOLO_LABEL[r]}
                    </button>
                  ))}
                  {canDelete && (
                    <button
                      disabled={deletingId === u.id}
                      onClick={() => setConfirmDeleteId(u.id)}
                      style={{
                        border: 'none', borderRadius: 999, padding: '6px 12px', fontSize: 12, fontWeight: 700,
                        cursor: 'pointer',
                        background: '#F7DCD9',
                        color: '#A3352A',
                        opacity: deletingId === u.id ? 0.5 : 1,
                      }}
                    >
                      {deletingId === u.id ? 'Eliminando…' : 'Elimina'}
                    </button>
                  )}
                </div>
              </div>
            );
          })}
        </div>

        {/* Modal di conferma eliminazione */}
        {confirmDeleteId && profiles && (
          <div style={{
            position: 'fixed', top: 0, left: 0, right: 0, bottom: 0,
            background: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center',
            zIndex: 1000, padding: 14
          }}>
            <div style={{
              background: HUB_COLORS.surface, borderRadius: 16, padding: 20,
              maxWidth: 360, boxShadow: '0 4px 20px rgba(0,0,0,0.2)'
            }}>
              <div style={{ fontSize: 16, fontWeight: 700, marginBottom: 12, color: HUB_COLORS.ink }}>
                Elimina account?
              </div>
              {(() => {
                const u = profiles.find(x => x.id === confirmDeleteId);
                return u ? (
                  <>
                    <div style={{ fontSize: 13, color: HUB_COLORS.muted, marginBottom: 4 }}>
                      {(u.nome || u.cognome) ? `${u.nome || ''} ${u.cognome || ''}`.trim() : '(senza nome)'}
                    </div>
                    <div style={{ fontSize: 13, color: HUB_COLORS.muted, marginBottom: 14 }}>
                      {u.email}
                    </div>
                  </>
                ) : null;
              })()}
              <div style={{ fontSize: 12.5, color: '#A3352A', background: '#F7DCD9', padding: 10, borderRadius: 8, marginBottom: 16, lineHeight: 1.4 }}>
                ⚠️ L'eliminazione dell'account è definitiva e non può essere annullata.
              </div>
              <div style={{ display: 'flex', gap: 10 }}>
                <button
                  onClick={() => setConfirmDeleteId(null)}
                  disabled={deletingId === confirmDeleteId}
                  style={{
                    flex: 1, padding: 12, borderRadius: 10, border: `1.5px solid ${HUB_COLORS.line}`,
                    background: '#fff', fontWeight: 600, fontSize: 13, cursor: 'pointer'
                  }}
                >
                  Annulla
                </button>
                <button
                  onClick={() => eliminaUtente(profiles.find(x => x.id === confirmDeleteId))}
                  disabled={deletingId === confirmDeleteId}
                  style={{
                    flex: 1, padding: 12, borderRadius: 10, border: 'none',
                    background: '#A3352A', color: '#fff', fontWeight: 700, fontSize: 13,
                    cursor: deletingId === confirmDeleteId ? 'not-allowed' : 'pointer',
                    opacity: deletingId === confirmDeleteId ? 0.6 : 1
                  }}
                >
                  {deletingId === confirmDeleteId ? 'Eliminando…' : 'Elimina'}
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}


function GruppiScreen({ onHome }) {
  const [gruppi, setGruppi] = useState([]);
  const [utenti, setUtenti] = useState([]);
  const [permessi, setPermessi] = useState([]);
  const [membri, setMembri] = useState([]);
  const [gruppiPermessi, setGruppiPermessi] = useState([]);
  const [selectedId, setSelectedId] = useState(null);
  const [nuovoNome, setNuovoNome] = useState('');
  const [nuovaDescrizione, setNuovaDescrizione] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const [salvato, setSalvato] = useState(false);
  const [moduliAperti, setModuliAperti] = useState({});

  async function loadAll() {
    setError('');
    const [g, u, p, m, gp] = await Promise.all([
      supabase.from('gruppi').select('*').order('nome'),
      supabase.from('profiles').select('id,email,nome,cognome,role').order('email'),
      supabase.from('permessi').select('*').order('nome'),
      supabase.from('gruppi_utenti').select('*'),
      supabase.from('gruppi_permessi').select('*'),
    ]);

    const firstError = [g, u, p, m, gp].find(r => r.error)?.error;

    if (firstError) {
      setError(firstError.message);
      return;
    }

    setGruppi(g.data || []);
    setUtenti(u.data || []);
    setPermessi(p.data || []);
    setMembri(m.data || []);
    setGruppiPermessi(gp.data || []);
  }

  useEffect(() => {
    loadAll();
  }, []);

  const selected = gruppi.find(g => g.id === selectedId) || null;

  const selectedMembers = new Set(
    membri
      .filter(m => m.gruppo_id === selectedId)
      .map(m => m.user_id)
  );

  const selectedPermissions = new Set(
    gruppiPermessi
      .filter(gp => gp.gruppo_id === selectedId)
      .map(gp => gp.permesso_chiave)
  );

  const [permessiModificati, setPermessiModificati] = useState(new Set());

  useEffect(() => {
    if (!selectedId) {
      setPermessiModificati(new Set());
      return;
    }

    setPermessiModificati(
      new Set(
        gruppiPermessi
          .filter(gp => gp.gruppo_id === selectedId)
          .map(gp => gp.permesso_chiave)
      )
    );

    setSalvato(false);
  }, [selectedId, gruppiPermessi]);

  async function creaGruppo() {
    const nome = nuovoNome.trim();
    if (!nome) return;

    setBusy(true);
    setError('');
    setSalvato(false);

    const { data, error } = await supabase
      .from('gruppi')
      .insert({
        nome,
        descrizione: nuovaDescrizione.trim() || null
      })
      .select()
      .single();

    if (error) {
      setError(error.message);
    } else {
      setGruppi(prev =>
        [...prev, data].sort((a, b) =>
          a.nome.localeCompare(b.nome)
        )
      );
      setSelectedId(data.id);
      setNuovoNome('');
      setNuovaDescrizione('');
    }

    setBusy(false);
  }

  async function toggleUtente(userId) {
    if (!selectedId || busy) return;

    setBusy(true);
    setError('');
    setSalvato(false);

    const exists = membri.some(
      m => m.gruppo_id === selectedId && m.user_id === userId
    );

    const result = exists
      ? await supabase
          .from('gruppi_utenti')
          .delete()
          .eq('gruppo_id', selectedId)
          .eq('user_id', userId)
      : await supabase
          .from('gruppi_utenti')
          .insert({
            gruppo_id: selectedId,
            user_id: userId
          });

    if (result.error) {
      setError(result.error.message);
    } else {
      setMembri(prev =>
        exists
          ? prev.filter(
              m =>
                !(m.gruppo_id === selectedId &&
                  m.user_id === userId)
            )
          : [
              ...prev,
              {
                gruppo_id: selectedId,
                user_id: userId
              }
            ]
      );
    }

    setBusy(false);
  }

  function togglePermesso(chiave) {
    if (!selectedId || busy) return;

    setSalvato(false);

    setPermessiModificati(prev => {
      const next = new Set(prev);

      if (next.has(chiave)) {
        next.delete(chiave);
      } else {
        next.add(chiave);
      }

      return next;
    });
  }

  async function salvaGruppo() {
    if (!selected) return;

    setBusy(true);
    setError('');
    setSalvato(false);

    const { data, error } = await supabase
      .from('gruppi')
      .update({
        nome: selected.nome.trim(),
        descrizione: selected.descrizione?.trim() || null,
      })
      .eq('id', selected.id)
      .select()
      .single();

    if (error) {
      setError(error.message);
      setBusy(false);
      return;
    }

    const { error: deleteError } = await supabase
      .from('gruppi_permessi')
      .delete()
      .eq('gruppo_id', selected.id);

    if (deleteError) {
      setError(deleteError.message);
      setBusy(false);
      return;
    }

    const nuoviPermessi = Array.from(permessiModificati).map(
      chiave => ({
        gruppo_id: selected.id,
        permesso_chiave: chiave
      })
    );

    if (nuoviPermessi.length > 0) {
      const { error: insertError } = await supabase
        .from('gruppi_permessi')
        .insert(nuoviPermessi);

      if (insertError) {
        setError(insertError.message);
        setBusy(false);
        return;
      }
    }

    setGruppi(prev =>
      prev
        .map(g => g.id === data.id ? data : g)
        .sort((a, b) => a.nome.localeCompare(b.nome))
    );

    setGruppiPermessi(prev => [
      ...prev.filter(gp => gp.gruppo_id !== selected.id),
      ...nuoviPermessi
    ]);

    setSalvato(true);
    setBusy(false);

    window.setTimeout(() => {
      setSalvato(false);
    }, 2500);
  }

  async function eliminaGruppo() {
    if (!selected) return;

    if (
      !window.confirm(
        `Eliminare il gruppo "${selected.nome}"? Gli utenti non verranno eliminati.`
      )
    ) {
      return;
    }

    setBusy(true);
    setError('');
    setSalvato(false);

    const { error } = await supabase
      .from('gruppi')
      .delete()
      .eq('id', selected.id);

    if (error) {
      setError(error.message);
    } else {
      setGruppi(prev =>
        prev.filter(g => g.id !== selected.id)
      );

      setMembri(prev =>
        prev.filter(m => m.gruppo_id !== selected.id)
      );

      setGruppiPermessi(prev =>
        prev.filter(gp => gp.gruppo_id !== selected.id)
      );

      setSelectedId(null);
      setPermessiModificati(new Set());
    }

    setBusy(false);
  }

  const nomeUtente = (u) =>
    ((u.nome || u.cognome)
      ? `${u.nome || ''} ${u.cognome || ''}`.trim()
      : u.email);

  const permessiPerModulo = useMemo(() => {
    const map = {};

    for (const p of permessi) {
      const [modulo] = p.chiave.split('.');

      if (!map[modulo]) {
        map[modulo] = [];
      }

      map[modulo].push(p);
    }

    for (const modulo of Object.keys(map)) {
      map[modulo].sort((a, b) => {
        const azA = a.chiave.split('.')[1];
        const azB = b.chiave.split('.')[1];

        if (azA === 'visualizza') return -1;
        if (azB === 'visualizza') return 1;

        if (azA === 'riepilogo') return 1;
        if (azB === 'riepilogo') return -1;

        return a.chiave.localeCompare(b.chiave);
      });
    }

    return map;
  }, [permessi]);

  const MODULO_ORDINE = {
    mezzi: 1,
    carrozzine: 2,
    struttura: 3,
    procedure: 4
  };

  const moduliOrdinati = Object.keys(permessiPerModulo).sort(
    (a, b) => {
      const oa = MODULO_ORDINE[a] || 99;
      const ob = MODULO_ORDINE[b] || 99;

      if (oa !== ob) return oa - ob;

      return a.localeCompare(b);
    }
  );

  function toggleModulo(modulo) {
    setModuliAperti(prev => ({
      ...prev,
      [modulo]: !prev[modulo]
    }));
  }

  function renderPermesso(p) {
    return (
      <label
        key={p.chiave}
        style={{
          display: 'flex',
          alignItems: 'center',
          gap: 10,
          padding: '9px 4px',
          borderBottom: `1px solid ${HUB_COLORS.line}`,
          cursor: 'pointer'
        }}
      >
        <input
          type="checkbox"
          checked={permessiModificati.has(p.chiave)}
          onChange={() => togglePermesso(p.chiave)}
          disabled={busy}
          style={{
            width: 18,
            height: 18,
            flexShrink: 0
          }}
        />

        <span
          style={{
            flex: 1,
            fontSize: 13.5
          }}
        >
          <b>{p.nome}</b>

          {p.descrizione && (
            <span
              style={{
                display: 'block',
                fontSize: 11.5,
                color: HUB_COLORS.muted,
                marginTop: 2
              }}
            >
              {p.descrizione}
            </span>
          )}
        </span>
      </label>
    );
  }

  return (
    <div
      style={{
        minHeight: '100vh',
        background: HUB_COLORS.bg,
        fontFamily: 'Inter, sans-serif',
        color: HUB_COLORS.ink,
        maxWidth: 480,
        margin: '0 auto'
      }}
    >
      <style>{GLOBAL_FONTS}</style>

      <div
        style={{
          background: HUB_COLORS.primary,
          padding: '18px 18px 16px',
          color: '#fff'
        }}
      >
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: 10
          }}
        >
          <button
            onClick={onHome}
            style={{
              background: 'rgba(255,255,255,0.12)',
              border: 'none',
              borderRadius: 999,
              width: 32,
              height: 32,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              color: '#fff',
              flexShrink: 0
            }}
          >
            <Home size={18} />
          </button>

          <div
            style={{
              minWidth: 0,
              flex: 1
            }}
          >
            <div
              style={{
                fontFamily: "'Archivo', sans-serif",
                fontWeight: 800,
                fontSize: 20,
                lineHeight: 1.15
              }}
            >
              Gruppi e permessi
            </div>

            {gruppi.length > 0 && (
              <div
                style={{
                  fontSize: 12.5,
                  opacity: 0.75,
                  marginTop: 2
                }}
              >
                {gruppi.length} gruppi
              </div>
            )}
          </div>
        </div>
      </div>

      <div style={{ padding: 14 }}>
        {error && (
          <div
            style={{
              background: '#F7DCD9',
              color: '#A3352A',
              padding: '10px 12px',
              borderRadius: 10,
              fontSize: 12.5,
              marginBottom: 12
            }}
          >
            {error}
          </div>
        )}

        {salvato && (
          <div
            style={{
              background: '#DCEEE3',
              color: '#1F6B45',
              padding: '10px 12px',
              borderRadius: 10,
              fontSize: 12.5,
              marginBottom: 12,
              display: 'flex',
              alignItems: 'center',
              gap: 7,
              fontWeight: 700
            }}
          >
            <Check size={15} />
            Modifiche salvate
          </div>
        )}

        <Card
          theme={HUB_COLORS}
          style={{ marginBottom: 12 }}
        >
          <div
            style={{
              fontWeight: 800,
              fontSize: 15,
              marginBottom: 8
            }}
          >
            Nuovo gruppo
          </div>

          <input
            value={nuovoNome}
            onChange={e => setNuovoNome(e.target.value)}
            placeholder="Es. Manutentori"
            style={{
              width: '100%',
              boxSizing: 'border-box',
              padding: '10px 12px',
              borderRadius: 10,
              border: `1.5px solid ${HUB_COLORS.line}`,
              fontSize: 14,
              marginBottom: 8,
              outline: 'none'
            }}
          />

          <input
            value={nuovaDescrizione}
            onChange={e => setNuovaDescrizione(e.target.value)}
            placeholder="Descrizione (facoltativa)"
            style={{
              width: '100%',
              boxSizing: 'border-box',
              padding: '10px 12px',
              borderRadius: 10,
              border: `1.5px solid ${HUB_COLORS.line}`,
              fontSize: 14,
              marginBottom: 10,
              outline: 'none'
            }}
          />

          <button
            onClick={creaGruppo}
            disabled={!nuovoNome.trim() || busy}
            style={{
              width: '100%',
              padding: 11,
              border: 0,
              borderRadius: 10,
              background: '#1C2321',
              color: '#fff',
              fontWeight: 700,
              opacity:
                (!nuovoNome.trim() || busy) ? 0.5 : 1
            }}
          >
            <Plus
              size={15}
              style={{
                verticalAlign: '-2px',
                marginRight: 5
              }}
            />
            Crea gruppo
          </button>
        </Card>

        {gruppi.length > 0 && (
          <div
            style={{
              display: 'flex',
              gap: 7,
              overflowX: 'auto',
              paddingBottom: 10
            }}
          >
            {gruppi.map(g => (
              <button
                key={g.id}
                onClick={() => setSelectedId(g.id)}
                style={{
                  flexShrink: 0,
                  border: `1.5px solid ${
                    selectedId === g.id
                      ? '#1C2321'
                      : HUB_COLORS.line
                  }`,
                  borderRadius: 999,
                  padding: '7px 12px',
                  background:
                    selectedId === g.id
                      ? '#1C2321'
                      : '#fff',
                  color:
                    selectedId === g.id
                      ? '#fff'
                      : HUB_COLORS.ink,
                  fontWeight: 700,
                  fontSize: 12
                }}
              >
                {g.nome}
              </button>
            ))}
          </div>
        )}

        {selected && (
          <>
            <Card
              theme={HUB_COLORS}
              style={{ marginBottom: 12 }}
            >
              <div
                style={{
                  fontWeight: 800,
                  fontSize: 15,
                  marginBottom: 8
                }}
              >
                Impostazioni gruppo
              </div>

              <input
                value={selected.nome}
                onChange={e =>
                  setGruppi(prev =>
                    prev.map(g =>
                      g.id === selected.id
                        ? {
                            ...g,
                            nome: e.target.value
                          }
                        : g
                    )
                  )
                }
                style={{
                  width: '100%',
                  boxSizing: 'border-box',
                  padding: '10px 12px',
                  borderRadius: 10,
                  border: `1.5px solid ${HUB_COLORS.line}`,
                  fontSize: 14,
                  marginBottom: 8,
                  outline: 'none'
                }}
              />

              <textarea
                value={selected.descrizione || ''}
                onChange={e =>
                  setGruppi(prev =>
                    prev.map(g =>
                      g.id === selected.id
                        ? {
                            ...g,
                            descrizione: e.target.value
                          }
                        : g
                    )
                  )
                }
                rows={2}
                placeholder="Descrizione"
                style={{
                  width: '100%',
                  boxSizing: 'border-box',
                  padding: '10px 12px',
                  borderRadius: 10,
                  border: `1.5px solid ${HUB_COLORS.line}`,
                  fontSize: 14,
                  marginBottom: 10,
                  outline: 'none',
                  resize: 'vertical'
                }}
              />

              <div
                style={{
                  display: 'flex',
                  gap: 8
                }}
              >
                <button
                  onClick={salvaGruppo}
                  disabled={busy}
                  style={{
                    flex: 1,
                    padding: 10,
                    border: 0,
                    borderRadius: 10,
                    background: '#1C2321',
                    color: '#fff',
                    fontWeight: 700,
                    opacity: busy ? 0.6 : 1
                  }}
                >
                  {busy ? 'Salvataggio…' : 'Salva modifiche'}
                </button>

                <button
                  onClick={eliminaGruppo}
                  disabled={busy}
                  style={{
                    padding: '10px 14px',
                    border: 0,
                    borderRadius: 10,
                    background: '#C0392B',
                    color: '#fff',
                    fontWeight: 700,
                    opacity: busy ? 0.6 : 1
                  }}
                >
                  Elimina
                </button>
              </div>
            </Card>

            <Card
              theme={HUB_COLORS}
              style={{ marginBottom: 12 }}
            >
              <div
                style={{
                  fontWeight: 800,
                  fontSize: 15,
                  marginBottom: 4
                }}
              >
                Utenti del gruppo
              </div>

              <div
                style={{
                  fontSize: 12,
                  color: HUB_COLORS.muted,
                  marginBottom: 10
                }}
              >
                Un utente può appartenere a più gruppi.
              </div>

              {utenti.map(u => (
                <label
                  key={u.id}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: 10,
                    padding: '8px 0',
                    borderBottom:
                      `1px solid ${HUB_COLORS.line}`,
                    cursor: 'pointer'
                  }}
                >
                  <input
                    type="checkbox"
                    checked={selectedMembers.has(u.id)}
                    onChange={() => toggleUtente(u.id)}
                    disabled={busy}
                    style={{
                      width: 18,
                      height: 18
                    }}
                  />

                  <span
                    style={{
                      flex: 1,
                      fontSize: 13.5
                    }}
                  >
                    <b>{nomeUtente(u)}</b>

                    <span
                      style={{
                        color: HUB_COLORS.muted
                      }}
                    >
                      {' · '}
                      {RUOLO_LABEL[u.role] || u.role}
                    </span>
                  </span>
                </label>
              ))}
            </Card>

            <Card theme={HUB_COLORS}>
              <div
                style={{
                  fontWeight: 800,
                  fontSize: 15,
                  marginBottom: 4
                }}
              >
                Permessi del gruppo
              </div>

              <div
                style={{
                  fontSize: 12,
                  color: HUB_COLORS.muted,
                  marginBottom: 12
                }}
              >
                Seleziona i permessi. Le modifiche vengono
                applicate quando premi “Salva modifiche”.
              </div>

              {moduliOrdinati.map(modulo => {
                const aperto = !!moduliAperti[modulo];
                const numeroPermessi =
                  permessiPerModulo[modulo].length;

                return (
                  <div
                    key={modulo}
                    style={{
                      marginBottom: 10,
                      borderRadius: 12,
                      overflow: 'hidden',
                      border:
                        `1px solid ${HUB_COLORS.line}`
                    }}
                  >
                    <button
                      type="button"
                      onClick={() => toggleModulo(modulo)}
                      style={{
                        width: '100%',
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 10,
                        padding: '11px 13px',
                        border: 'none',
                        background: '#5B5550',
                        color: '#fff',
                        cursor: 'pointer',
                        textAlign: 'left'
                      }}
                    >
                      <span
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: 9,
                          minWidth: 0
                        }}
                      >
                        <span
                          style={{
                            fontFamily: "'Archivo', sans-serif",
                            fontWeight: 800,
                            fontSize: 13.5,
                            textTransform: 'uppercase',
                            letterSpacing: '0.06em'
                          }}
                        >
                          {modulo}
                        </span>

                        <span
                          style={{
                            fontSize: 10.5,
                            opacity: 0.75
                          }}
                        >
                          {numeroPermessi}
                        </span>
                      </span>

                      {aperto
                        ? <ChevronDown size={17} />
                        : <ChevronRight size={17} />
                      }
                    </button>

                    {aperto && (
                      <div
                        style={{
                          background: '#fff',
                          padding: '2px 10px 6px'
                        }}
                      >
                        {permessiPerModulo[modulo].map(
                          renderPermesso
                        )}
                      </div>
                    )}
                  </div>
                );
              })}

              <button
                onClick={salvaGruppo}
                disabled={busy}
                style={{
                  width: '100%',
                  marginTop: 8,
                  padding: 12,
                  border: 0,
                  borderRadius: 10,
                  background: '#1C2321',
                  color: '#fff',
                  fontWeight: 800,
                  fontSize: 14,
                  opacity: busy ? 0.6 : 1
                }}
              >
                {busy ? 'Salvataggio…' : 'Salva modifiche'}
              </button>

              {salvato && (
                <div
                  style={{
                    marginTop: 10,
                    background: '#DCEEE3',
                    color: '#1F6B45',
                    padding: '9px 12px',
                    borderRadius: 9,
                    fontSize: 12.5,
                    textAlign: 'center',
                    fontWeight: 700
                  }}
                >
                  Modifiche salvate
                </div>
              )}
            </Card>
          </>
        )}

        {gruppi.length === 0 && (
          <Empty
            theme={HUB_COLORS}
            icon={Users}
            text="Nessun gruppo creato. Crea il primo gruppo, ad esempio “Manutentori”."
          />
        )}
      </div>
    </div>
  );
}

function ProfiloScreen({ onHome, profile, onSaved }) {
  const [nome, setNome] = useState(profile?.nome || '');
  const [cognome, setCognome] = useState(profile?.cognome || '');
  const [busy, setBusy] = useState(false);
  const [errore, setErrore] = useState('');
  const [salvato, setSalvato] = useState(false);

  async function salva() {
    setBusy(true); setErrore(''); setSalvato(false);
    const { error } = await supabase.rpc('update_my_profile', { p_nome: nome, p_cognome: cognome });
    setBusy(false);
    if (error) { setErrore(traduciErroreDati(error.message)); return; }
    setSalvato(true);
    onSaved();
  }

  return (
    <div style={{ minHeight: '100vh', background: HUB_COLORS.bg, fontFamily: 'Inter, sans-serif', color: HUB_COLORS.ink, maxWidth: 480, margin: '0 auto' }}>
      <style>{GLOBAL_FONTS}</style>
      <TopBar theme={HUB_COLORS} title="Il tuo profilo" subtitle={profile?.email} onBack={onHome} backIcon={Home} />
      <div style={{ padding: 16 }}>
        <p style={{ fontSize: 12.5, color: HUB_COLORS.muted, marginTop: 0, marginBottom: 18 }}>
          Nome e cognome vengono mostrati al posto dell'email nell'app (es. nelle segnalazioni). Il ruolo non si cambia da qui.
        </p>
        <label style={{ display: 'block', marginBottom: 14 }}>
          <span style={{ display: 'block', fontSize: 12, fontWeight: 600, color: HUB_COLORS.muted, marginBottom: 5, textTransform: 'uppercase', letterSpacing: '0.04em' }}>Nome</span>
          <input
            value={nome} onChange={(e) => setNome(e.target.value)} placeholder="Es. Mario"
            style={{ width: '100%', boxSizing: 'border-box', padding: '11px 12px', borderRadius: 10, border: `1.5px solid ${HUB_COLORS.line}`, fontSize: 15, background: '#FCFBF7', color: HUB_COLORS.ink, outline: 'none' }}
          />
        </label>
        <label style={{ display: 'block', marginBottom: 18 }}>
          <span style={{ display: 'block', fontSize: 12, fontWeight: 600, color: HUB_COLORS.muted, marginBottom: 5, textTransform: 'uppercase', letterSpacing: '0.04em' }}>Cognome</span>
          <input
            value={cognome} onChange={(e) => setCognome(e.target.value)} placeholder="Es. Rossi"
            style={{ width: '100%', boxSizing: 'border-box', padding: '11px 12px', borderRadius: 10, border: `1.5px solid ${HUB_COLORS.line}`, fontSize: 15, background: '#FCFBF7', color: HUB_COLORS.ink, outline: 'none' }}
          />
        </label>
        {errore && <div style={{ background: '#F7DCD9', color: '#A3352A', padding: '10px 12px', borderRadius: 10, fontSize: 12.5, marginBottom: 12 }}>{errore}</div>}
        {salvato && <div style={{ background: '#DCEEE3', color: '#1F6B45', padding: '10px 12px', borderRadius: 10, fontSize: 12.5, marginBottom: 12 }}>Salvato.</div>}
        <button
          onClick={salva}
          disabled={busy}
          style={{ width: '100%', background: HUB_COLORS.ink || '#1C2321', color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, opacity: busy ? 0.6 : 1 }}
        >
          {busy ? 'Salvataggio…' : 'Salva'}
        </button>
      </div>
    </div>
  );
}

/* =========================================================================
   DATI CONDIVISI (Supabase) — un'unica hook riusabile per ogni tabella:
   carica le righe, le tiene sincronizzate in tempo reale con chi altro e'
   collegato, ed espone save/remove che scrivono sul database.
   ========================================================================= */
function useSupaTable(table, idKey, seed, dateFields = []) {
  const istanzaId = useRef(Math.random().toString(36).slice(2)).current;
  const [rows, setRows] = useState(seed || []);
  const [ready, setReady] = useState(false);
  const [error, setError] = useState('');

  useEffect(() => {
    let mounted = true;
    setReady(false);
    supabase.from(table).select('*').then(({ data, error }) => {
      if (!mounted) return;
      if (error) { setError(error.message); setRows(seed || []); }
      else { setRows(data || []); setError(''); }
      setReady(true);
    });
    // Se un'altra persona collegata modifica questa tabella, mi aggiorno da solo
    const channel = supabase
      .channel(`sync-${table}-${istanzaId}`)
      .on('postgres_changes', { event: '*', schema: 'public', table }, () => {
        supabase.from(table).select('*').then(({ data }) => { if (mounted && data) setRows(data); });
      })
      .subscribe();
    return () => { mounted = false; supabase.removeChannel(channel); };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [table]);

  async function save(record) {
    setError('');
    // Le colonne data non accettano stringa vuota: una data non compilata
    // deve arrivare come NULL, altrimenti Postgres la rifiuta.
    const pulito = { ...record };
    dateFields.forEach((f) => { if (pulito[f] === '') pulito[f] = null; });
    delete pulito.days;
    const { data, error } = await supabase.from(table).upsert(pulito).select().single();
    if (error) { const msg = traduciErroreDati(error.message); setError(msg); return { error: { message: msg } }; }
    setRows((prev) => (prev.some((r) => r[idKey] === data[idKey]) ? prev.map((r) => (r[idKey] === data[idKey] ? data : r)) : [...prev, data]));
    return { data };
  }

  async function remove(record) {
    setError('');
    const { error } = await supabase.from(table).delete().eq(idKey, record[idKey]);
    if (error) { const msg = traduciErroreDati(error.message); setError(msg); return { error: { message: msg } }; }
    setRows((prev) => prev.filter((r) => r[idKey] !== record[idKey]));
    return {};
  }

  async function reload() {
    const { data, error: err } = await supabase.from(table).select('*');
    if (!err && data) setRows(data);
  }

  return { rows, setRows, ready, error, setError, save, remove, reload };
}

function traduciErroreDati(msg) {
  const m = (msg || '').toLowerCase();
  if (m.includes('row-level security') || m.includes('permission denied')) return 'Non hai i permessi per questa operazione (il tuo ruolo non lo consente).';
  if (m.includes('duplicate key')) return 'Esiste gia\' un elemento con questo identificativo.';
  if (m.includes('network') || m.includes('fetch failed') || m.includes('failed to fetch')) return 'Problema di connessione: controlla la rete e riprova.';
  return msg || 'Si e\' verificato un errore, riprova.';
}

const MEZZI_COLORS = {
  bg: '#F4F1E8',
  surface: '#FFFFFF',
  ink: '#20262B',
  muted: '#6B7280',
  line: '#E4DFD1',
  primary: '#25454F',
  primaryDeep: '#152C33',
  amber: '#D98E04',
  danger: '#B23A2E',
  ok: '#3C7A5C',
  plateBand: '#1A4D8F',
};

const TIPI_MANUTENZIONE = [
  'Tagliando Ordinario', 'Cambio Pneumatici', 'Revisione', 'Cambio Freni', 'Cambio Olio',
  'Riparazione Motore', 'Sostituzione Filtri', 'Controllo Climatizzatore', 'Pulizia Interna', 'Autolavaggio',
];

const MEZZI_FOTO_BUCKET = 'mezzi-foto';

async function caricaFotoMezzi(recordId, file) {
  const ext = (file.name.split('.').pop() || 'jpg').toLowerCase().replace(/[^a-z0-9]/g, '');
  const path = `${recordId}/${Date.now()}-${Math.random().toString(36).slice(2, 8)}.${ext}`;
  const { error } = await supabase.storage.from(MEZZI_FOTO_BUCKET).upload(path, file, { upsert: false });
  if (error) throw error;
  return path;
}
async function urlFirmateMezzi(paths) {
  if (!paths?.length) return {};
  const { data } = await supabase.storage.from(MEZZI_FOTO_BUCKET).createSignedUrls(paths, 3600);
  const map = {};
  (data || []).forEach(d => { if (d.signedUrl && d.path) map[d.path] = d.signedUrl; });
  return map;
}

function MezziFotoPicker({ fotoEsistenti, onRemoveEsistente, fotoNuove, onAddNuove, onRemoveNuova }) {
  const [urls, setUrls] = useState({});
  const [zoom, setZoom] = useState(null);
  const fileInputRef = useRef(null);
  const anteprimeNuove = useMemo(() => fotoNuove.map(f => URL.createObjectURL(f)), [fotoNuove]);
  useEffect(() => {
    return () => { anteprimeNuove.forEach(url => URL.revokeObjectURL(url)); };
  }, [anteprimeNuove]);
  const chiave = (fotoEsistenti || []).join(',');
  useEffect(() => {
    let m = true;
    urlFirmateMezzi(fotoEsistenti || []).then(u => { if (m) setUrls(u); });
    return () => { m = false; };
  }, [chiave]);

  const thumbStyle = { position: 'relative', width: 72, height: 72, borderRadius: 10, overflow: 'hidden', background: MEZZI_COLORS.bg, border: `1px solid ${MEZZI_COLORS.line}`, flexShrink: 0, cursor: 'pointer' };
  const xStyle = { position: 'absolute', top: 2, right: 2, background: 'rgba(0,0,0,0.55)', border: 'none', borderRadius: 999, width: 20, height: 20, color: '#fff', display: 'flex', alignItems: 'center', justifyContent: 'center' };

  return (
    <div style={{ marginBottom: 14 }}>
      <span style={{ display: 'block', fontSize: 12, fontWeight: 600, color: MEZZI_COLORS.muted, marginBottom: 8, textTransform: 'uppercase', letterSpacing: '0.04em' }}>Fotografie</span>
      <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
        {(fotoEsistenti || []).map((p, i) => (
          <div key={i} style={thumbStyle} onClick={() => urls[p] && setZoom(urls[p])}>
            {urls[p] && <img src={urls[p]} alt="" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />}
            <button type="button" onClick={e => { e.stopPropagation(); onRemoveEsistente(p); }} style={xStyle}><XIcon size={12} /></button>
          </div>
        ))}
        {fotoNuove.map((file, i) => (
          <div key={`n${i}`} style={thumbStyle} onClick={() => setZoom(anteprimeNuove[i])}>
            <img src={anteprimeNuove[i]} alt="" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
            <button type="button" onClick={e => { e.stopPropagation(); onRemoveNuova(i); }} style={xStyle}><XIcon size={12} /></button>
          </div>
        ))}
        <button type="button" onClick={() => fileInputRef.current?.click()}
          style={{ width: 72, height: 72, borderRadius: 10, border: `1.5px dashed ${MEZZI_COLORS.line}`, background: 'none', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', color: MEZZI_COLORS.muted, gap: 3, flexShrink: 0 }}>
          <Plus size={18} /><span style={{ fontSize: 10 }}>Aggiungi</span>
        </button>
        <input ref={fileInputRef} type="file" accept="image/*" multiple style={{ display: 'none' }}
          onChange={e => { onAddNuove(Array.from(e.target.files || [])); e.target.value = ''; }} />
      </div>
      {zoom && (
        <div onClick={() => setZoom(null)} style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.9)', zIndex: 100, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 20 }}>
          <button onClick={() => setZoom(null)} style={{ position: 'absolute', top: 16, right: 16, background: 'rgba(255,255,255,0.15)', border: 'none', borderRadius: 999, width: 38, height: 38, color: '#fff', display: 'flex', alignItems: 'center', justifyContent: 'center' }}><XIcon size={18} /></button>
          <img src={zoom} alt="" style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain', borderRadius: 6 }} onClick={e => e.stopPropagation()} />
        </div>
      )}
    </div>
  );
}

const STATI_MANUTENZIONE = ['Completato', 'In Garanzia', 'Programmato', 'In Attesa Ricambi'];
const STATI_EFFETTUATI = ['Completato', 'In Garanzia'];
const STATI_PROGRAMMATI = ['Programmato', 'In Attesa Ricambi'];
const PRIORITA_MAINT = ['Alta', 'Media', 'Bassa'];
const PRIORITA_STYLE = {
  'Alta':  { bg: '#F7DCD9', fg: '#A3352A' },
  'Media': { bg: '#FDF3D0', fg: '#8A6000' },
  'Bassa': { bg: '#DCEEE3', fg: '#1F6B45' },
};
const TIPI_VEICOLO = ['Auto', 'Furgone', 'Pulmino'];
const CARBURANTI = ['Benzina', 'Diesel', 'GPL', 'Metano', 'Elettrico', 'Ibrido'];
const TIPI_GOMME = ['Invernali', 'Estive', 'Quattro stagioni'];

// Ritorna null | { tipo: 'invernali'|'estive', livello: 'giallo'|'rosso', testo: string }
function alertGomme(tipologiaGomme) {
  if (tipologiaGomme === 'Quattro stagioni') return null;
  const now = new Date();
  const md = (now.getMonth() + 1) * 100 + now.getDate();
  // Autunno: giallo 16-30 ottobre, arancione 31 ottobre-14 novembre, rosso dal 15 novembre (obbligo) finché montate le estive.
  // Primavera: giallo 1-15 aprile, arancione 16-30 aprile, rosso dal 1 maggio finché montate le invernali.
  const gialloInv    = (md >= 1016 && md <= 1030);
  const arancioneInv = (md >= 1031 && md <= 1114);
  const rossoInv     = (md >= 1115 || md <= 414);
  const gialloEst    = (md >= 401 && md <= 415);
  const arancioneEst = (md >= 416 && md <= 430);
  const rossoEst     = (md >= 501 && md <= 1014);
  const avviso = (tipo, livello, testo) => ({ tipo, livello, testo });
  const estive = tipologiaGomme === 'Estive';
  const invernali = tipologiaGomme === 'Invernali';
  if (estive || !invernali) {
    if (arancioneInv) return avviso('invernali', 'arancione', 'Montare pneumatici invernali!');
    if (gialloInv)    return avviso('invernali', 'giallo', 'Prenota cambio stagionale!');
    if (rossoInv)     return avviso('invernali', 'rosso', 'Montare pneumatici invernali');
  }
  if (invernali || !estive) {
    if (arancioneEst) return avviso('estive', 'arancione', 'Montare pneumatici estivi!');
    if (gialloEst)    return avviso('estive', 'giallo', 'Prenota cambio stagionale!');
    if (rossoEst)     return avviso('estive', 'rosso', 'Montare pneumatici estivi');
  }
  return null;
}


const SEED_VEHICLES = [
  { id: 'v1', targa: 'FV-460-MV', marca: 'Fiat', modello: 'Panda', tipo: 'Auto', anno: 2019, km: 87500, carburante: 'Benzina', colore: 'Bianco', assicurazione: '2026-04-23', revisione: '2026-07-07', bollo: '2026-09-25', note: '' },
  { id: 'v2', targa: 'EV-388-FY', marca: 'Volkswagen', modello: 'Polo', tipo: 'Auto', anno: 2020, km: 177651, carburante: 'Diesel', colore: 'Bianco', assicurazione: '2026-09-05', revisione: '2028-07-31', bollo: '2026-04-08', note: 'Mezzo di rappresentanza' },
  { id: 'v3', targa: 'FG-762-VS', marca: 'Fiat', modello: 'Panda Van', tipo: 'Auto', anno: 2018, km: 125000, carburante: '', colore: 'Bianco', assicurazione: '2027-01-03', revisione: '2026-03-24', bollo: '2026-06-07', note: 'Officina mobile' },
  { id: 'v4', targa: 'EY-466-NZ', marca: 'Renault', modello: 'Kangoo', tipo: 'Pulmino', anno: 2021, km: 42000, carburante: '', colore: 'Bianco', assicurazione: '2026-05-08', revisione: '2027-04-13', bollo: '2026-08-06', note: '' },
  { id: 'v5', targa: '', marca: 'Renault', modello: 'Kangoo', tipo: 'Auto', anno: 2022, km: 28000, carburante: '', colore: 'Grigio', assicurazione: '2026-10-15', revisione: '2027-07-22', bollo: '2026-05-23', note: 'Auto direzione' },
  { id: 'v6', targa: 'EY-005-BS', marca: 'Renault', modello: 'Clio', tipo: 'Auto', anno: null, km: 211917, carburante: '', colore: 'Rosso', assicurazione: '', revisione: '2028-07-31', note: '' },
  { id: 'v7', targa: 'GL-936-ZA', marca: 'Fiat', modello: 'Panda', tipo: 'Auto', anno: null, km: null, carburante: '', colore: 'Bianco', assicurazione: '', revisione: '', note: '' },
  { id: 'v8', targa: 'GX-928-NA', marca: 'Fiat', modello: 'Panda', tipo: 'Auto', anno: null, km: null, carburante: '', colore: 'Bianco', assicurazione: '', revisione: '', note: '' },
  { id: 'v9', targa: 'DZ-', marca: 'Fiat', modello: 'Punto', tipo: 'Auto', anno: null, km: null, carburante: '', colore: 'Bianco', assicurazione: '', revisione: '', note: '' },
  { id: 'v10', targa: 'HA-579-NV', marca: 'Fiat', modello: 'Ducato', tipo: 'Furgone', anno: null, km: null, carburante: '', colore: '', assicurazione: '', revisione: '', note: '' },
  { id: 'v11', targa: 'EY-524-BT', marca: 'Fiat', modello: 'Scudo', tipo: 'Furgone', anno: null, km: null, carburante: '', colore: '', assicurazione: '', revisione: '', note: '' },
  { id: 'v12', targa: 'FE-859-EJ', marca: 'Volkswagen', modello: 'Crafter', tipo: 'Furgone', anno: null, km: 124378, carburante: '', colore: '', assicurazione: '', revisione: '2028-07-31', note: '' },
  { id: 'v13', targa: 'GR-191-TH', marca: 'Dacia', modello: 'Duster', tipo: 'Auto', anno: null, km: null, carburante: '', colore: '', assicurazione: '', revisione: '', note: '' },
  { id: 'v14', targa: 'EN-', marca: 'Fiat', modello: 'Panda', tipo: 'Auto', anno: 2017, km: 198000, carburante: 'Benzina', colore: 'Bianco', assicurazione: '2026-03-19', revisione: '2026-05-28', bollo: '2027-01-13', note: 'Trasporto merci pesanti' },
];

const SEED_MAINTS = [
  { id: 'm1', targa: 'GR-191-TH', data: '2026-05-07', km: null, tipo: 'Cambio Pneumatici', descrizione: 'Pneumatici Estivi', officina: '', costo: null, stato: 'Programmato' },
  { id: 'm2', targa: 'HA-579-NV', data: '2026-05-04', km: null, tipo: 'Cambio Pneumatici', descrizione: 'Pneumatici Estivi', officina: 'ENI Via Torino', costo: null, stato: 'Completato' },
  { id: 'm3', targa: 'FV-460-MV', data: '2026-04-23', km: null, tipo: 'Pulizia Interna', descrizione: 'Aspirazione abitacolo', officina: 'Melo', costo: null, stato: 'Completato' },
  { id: 'm4', targa: 'EV-388-FY', data: '2026-04-23', km: null, tipo: 'Pulizia Interna', descrizione: 'Cambio pneumatici stagionale', officina: 'Melo', costo: null, stato: 'Completato' },
  { id: 'm5', targa: 'EV-388-FY', data: '2026-07-14', km: null, tipo: 'Revisione', descrizione: '', officina: 'Riparazioni Dario', costo: 64.75, stato: 'Completato' },
];

const DEFAULT_PARAMS = { ivaRate: 22, urgentDays: 30, mediumDays: 45 };
const MEZZI_NAV_ITEMS = [
  ['veicoli', Car, 'Veicoli'],
  ['manutenzioni', Wrench, 'Interventi'],
  ['segnalazioni', AlertTriangle, 'Segnala'],
  ['scadenze', CalendarClock, 'Scadenze'],
  ['dashboard', BarChart3, 'Riepilogo'],
];
// Permesso di accesso al modulo Mezzi nel suo complesso (gate d'ingresso,
// distinto dai permessi sulle singole schede qui sotto).
const MEZZI_MODULO_PERMESSO = 'mezzi.visualizza';

// Permesso granulare richiesto per ogni scheda del modulo Mezzi.
// Chiavi allineate esattamente a quelle gia' presenti in "permessi" su Supabase.
// Per aggiungere una nuova scheda basta aggiungerla qui + a MEZZI_NAV_ITEMS:
// il motore permessi (usePermessi().hasPermission) non va toccato.
const MEZZI_TAB_PERMESSI = {
  veicoli: 'mezzi.veicoli',
  manutenzioni: 'mezzi.interventi',
  segnalazioni: 'mezzi.segnala',
  mie_segnalazioni: 'mezzi.mie_segnalazioni',
  scadenze: 'mezzi.scadenze',
  dashboard: 'mezzi.riepilogo',
};

/* ---------- helpers ---------- */
const uid = () => Math.random().toString(36).slice(2, 10);
const todayISO = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`; };
const fmtEuro = (n) => n == null || n === '' ? '—' : Number(n).toLocaleString('it-IT', { style: 'currency', currency: 'EUR' });
const fmtKm = (n) => n == null || n === '' ? '—' : `${Number(n).toLocaleString('it-IT')} km`;
const daysUntil = (iso) => { if (!iso) return null; const d = new Date(iso + 'T00:00:00'); const t = new Date(); t.setHours(0, 0, 0, 0); return Math.round((d - t) / 86400000); };
function nomeMezzo(v) { return v.gomme?.nominativo || [v.marca, v.modello].filter(Boolean).join(' '); }
const vehicleLabel = (v) => v ? `${nomeMezzo(v)}${v.targa ? ' · ' + v.targa : ''}` : '—';
const urgencyOf = (days, params) => {
  if (days == null) return null;
  if (days <= params.urgentDays) return 'urgent';
  if (days <= params.mediumDays) return 'medium';
  return 'ok';
};
const URGENCY_STYLE = {
  urgent: { bg: '#FBEAE7', fg: MEZZI_COLORS.danger, label: 'Urgente' },
  medium: { bg: '#FBF1DC', fg: '#9A6B03', label: 'Attenzione' },
  ok: { bg: '#E7F3EC', fg: MEZZI_COLORS.ok, label: 'OK' },
};

/* ---------- small UI atoms ---------- */
function Plate({ targa, size = 'md' }) {
  const has = targa && targa.trim() && !targa.trim().endsWith('-');
  const dims = size === 'sm' ? { h: 22, fs: 11, band: 7 } : { h: 28, fs: 14, band: 9 };
  return (
    <span
      style={{
        display: 'inline-flex', alignItems: 'stretch', height: dims.h,
        borderRadius: 5, overflow: 'hidden', border: '1.5px solid #0F2F52',
        boxShadow: '0 1px 0 rgba(0,0,0,0.08)', flexShrink: 0,
      }}
    >
      <span style={{ width: dims.band, background: MEZZI_COLORS.plateBand, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
        <span style={{ width: 4, height: 4, borderRadius: 999, background: '#FFD23F' }} />
      </span>
      <span
        style={{
          fontFamily: "'IBM Plex Mono', monospace", fontWeight: 600, fontSize: dims.fs,
          letterSpacing: '0.03em', background: '#FBFBF6', color: has ? '#12181C' : '#B0AB9C',
          padding: '0 8px', display: 'flex', alignItems: 'center', whiteSpace: 'nowrap',
        }}
      >
        {has ? targa : 'senza targa'}
      </span>
    </span>
  );
}

function Field({ label, children }) {
  return (
    <label style={{ display: 'block', marginBottom: 14 }}>
      <span style={{ display: 'block', fontSize: 12, fontWeight: 600, color: MEZZI_COLORS.muted, marginBottom: 5, textTransform: 'uppercase', letterSpacing: '0.04em' }}>{label}</span>
      {children}
    </label>
  );
}

const inputStyle = {
  width: '100%', boxSizing: 'border-box', padding: '11px 12px', borderRadius: 10,
  border: `1.5px solid ${MEZZI_COLORS.line}`, fontSize: 15, fontFamily: 'Inter, sans-serif',
  background: '#FCFBF7', color: MEZZI_COLORS.ink, outline: 'none',
};

function FAB({ onClick, label, visible }) {
  const { isAdmin } = usePermessi();
  if (!isAdmin && !visible) return null;
  return (
    <button
      onClick={onClick}
      style={{
        position: 'fixed', right: 18, bottom: 84, background: MEZZI_COLORS.amber, color: '#241900',
        border: 'none', borderRadius: 999, height: 52, padding: '0 20px 0 16px',
        display: 'flex', alignItems: 'center', gap: 7, fontWeight: 700, fontSize: 14.5,
        boxShadow: '0 6px 16px rgba(217,142,4,0.4)', zIndex: 20,
      }}
    >
      <Plus size={20} strokeWidth={2.6} /> {label}
    </button>
  );
}

/* ---------- Vehicles ---------- */
// Excel vero (.xlsx) con regole di formattazione condizionale: i colori si ricalcolano da soli quando si apre il file.
const CRC_TAB = (() => { const t = []; for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); t[n] = c >>> 0; } return t; })();
function crc32(bytes) { let c = 0xFFFFFFFF; for (let i = 0; i < bytes.length; i++) c = CRC_TAB[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
function creaZip(files) {
  const enc = new TextEncoder();
  const parti = []; const centrali = []; let offset = 0;
  const dosData = ((2026 - 1980) << 9) | (1 << 5) | 1;
  files.forEach(f => {
    const nome = enc.encode(f.name); const dati = f.data; const crc = crc32(dati);
    const loc = new DataView(new ArrayBuffer(30));
    loc.setUint32(0, 0x04034b50, true); loc.setUint16(4, 20, true); loc.setUint16(6, 0, true); loc.setUint16(8, 0, true);
    loc.setUint16(10, 0, true); loc.setUint16(12, dosData, true); loc.setUint32(14, crc, true);
    loc.setUint32(18, dati.length, true); loc.setUint32(22, dati.length, true); loc.setUint16(26, nome.length, true); loc.setUint16(28, 0, true);
    parti.push(new Uint8Array(loc.buffer), nome, dati);
    const cen = new DataView(new ArrayBuffer(46));
    cen.setUint32(0, 0x02014b50, true); cen.setUint16(4, 20, true); cen.setUint16(6, 20, true); cen.setUint16(8, 0, true); cen.setUint16(10, 0, true);
    cen.setUint16(12, 0, true); cen.setUint16(14, dosData, true); cen.setUint32(16, crc, true); cen.setUint32(20, dati.length, true); cen.setUint32(24, dati.length, true);
    cen.setUint16(28, nome.length, true); cen.setUint16(30, 0, true); cen.setUint16(32, 0, true); cen.setUint16(34, 0, true); cen.setUint16(36, 0, true);
    cen.setUint32(38, 0, true); cen.setUint32(42, offset, true);
    centrali.push(new Uint8Array(cen.buffer), nome);
    offset += 30 + nome.length + dati.length;
  });
  const cenLen = centrali.reduce((a, b) => a + b.length, 0);
  const fine = new DataView(new ArrayBuffer(22));
  fine.setUint32(0, 0x06054b50, true); fine.setUint16(4, 0, true); fine.setUint16(6, 0, true);
  fine.setUint16(8, files.length, true); fine.setUint16(10, files.length, true); fine.setUint32(12, cenLen, true); fine.setUint32(16, offset, true); fine.setUint16(20, 0, true);
  const tutti = [...parti, ...centrali, new Uint8Array(fine.buffer)];
  const out = new Uint8Array(tutti.reduce((a, b) => a + b.length, 0));
  let pos = 0; tutti.forEach(b => { out.set(b, pos); pos += b.length; });
  return out;
}
function colonnaExcel(n) { let s = ''; n = n + 1; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }
function xmlEsc(x) { return String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function cellaXlsx(ref, val, stile) {
  const s = stile || 0;
  if (val === null || val === undefined || val === '') return `<c r="${ref}" s="${s}"/>`;
  if (typeof val === 'number' && Number.isFinite(val)) return `<c r="${ref}" s="${s}"><v>${val}</v></c>`;
  return `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(val)}</t></is></c>`;
}
function dataSeriale(iso) { const [y, m, d] = String(iso).slice(0, 10).split('-').map(Number); return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5; }
// Stato delle gomme: lo stesso avviso che compare nella scheda del mezzo (alertGomme).
function statoGommeMezzo(v) {
  const av = alertGomme(v.gomme?.montati?.tipo);
  return av ? { testo: av.testo.replace(/Montare pneumatici (invernali|estivi)!?/, 'Montare $1'), livello: av.livello } : { testo: 'OK', livello: null };
}

function generaFlottaXlsx(vehicles, maints, ricorrenti) {
  const RICORRENZE = ['Novembre', 'Febbraio', 'Maggio', 'Agosto'];
  const MESE_RICORRENZA = { Novembre: 11, Febbraio: 2, Maggio: 5, Agosto: 8 };
  const ricorrenzaDi = (data) => {
    const m = new Date(data + 'T00:00:00').getMonth() + 1;
    return RICORRENZE.reduce((best, n) => {
      const d = Math.min(Math.abs(m - MESE_RICORRENZA[n]), 12 - Math.abs(m - MESE_RICORRENZA[n]));
      return best === null || d < best.d ? { n, d } : best;
    }, null).n;
  };
  const colTrim = [['Veicolo', 's', 'mezzo'], ['Targa', 's', 'mezzo'], ['Data', 'd', 'tagliandi'], ['Km', 'i', 'tagliandi'], ['Olio rabboccato (ml)', 'i', 'tagliandi'], ['Liquido paraflu rabboccato (ml)', 'i', 'tagliandi'], ['Problemi rilevati', 's', 'tagliandi'], ['Note', 's', 'tagliandi']];
  const ricorrenzaCorrente = ricorrenzaDi(todayISO());
  const lista = vehicles || [];
  const mts = maints || [];
  const ric = ricorrenti || [];
  const dX = (x) => (x ? dataSeriale(x) : null);
  const numN = (x) => (x == null || x === '' ? null : Number(x));
  const nomeV = (v) => nomeMezzo(v) || v.targa;
  const trova = (v, prefisso) => mts.find(x => x.targa === v.targa && (x.descrizione || '').startsWith(prefisso) && x.stato === 'Programmato');
  const ultimoTrim = (v) => tagliandiDi(v, ric)[0] || null;
  const lavaggiDi = (v) => ric.filter(r => r.tipo === 'Lavaggio' && r.modulo === 'Mezzi').map(r => {
    const fatte = (r.esecuzioni || []).filter(e => e.mezzo === v.id && e.completata).map(e => (e.completataIl || '').slice(0, 10)).filter(Boolean).sort().reverse();
    return `${r.titolo}: ${fatte[0] ? fmtDate(fatte[0]) : 'mai'}`;
  }).join('; ') || null;

  // Stato delle scadenze di un mezzo: scadute, in arrivo (45 giorni), prossima scadenza
  const analisi = (v) => {
    const oggi = new Date();
    const base = new Date(oggi.getFullYear(), oggi.getMonth(), oggi.getDate());
    const giorniDa = (iso) => Math.round((new Date(iso + 'T00:00:00') - base) / 864e5);
    const voci = [];
    [['Assicurazione', v.assicurazione], ['Revisione', v.revisione], ['Tagliando', v.tagliando]].forEach(([l, d]) => { if (d) voci.push({ l, d, g: giorniDa(d) }); });
    const sd = scadenzaDistribuzione(v);
    if (sd && sd.dataScad) voci.push({ l: 'Kit distribuzione', d: sd.dataScad, g: giorniDa(sd.dataScad) });
    if (sd && sd.kmScad != null) {
      const km = Number(v.km || 0);
      if (km >= sd.kmScad) voci.push({ l: 'Kit distribuzione (km superati)', d: null, g: -1 });
      else if (km >= sd.kmScad - 5000) voci.push({ l: 'Kit distribuzione (km vicini)', d: null, g: 1 });
    }
    ['anteriore', 'posteriore'].forEach(lato => {
      const t = v.gomme?.tergicristalli?.[lato];
      if (t?.data) { const d = aggiungiMesi(t.data, 12); voci.push({ l: 'Tergicristalli ' + lato, d, g: giorniDa(d) }); }
    });
    (v.gomme?.scadenzeExtra || []).filter(x => x.data).forEach(x => voci.push({ l: x.nome, d: x.data, g: giorniDa(x.data) }));
    const scadute = voci.filter(x => x.g < 0);
    const vicine = voci.filter(x => x.g >= 0 && x.g <= 45);
    const prossima = voci.filter(x => x.d).sort((a, b) => a.g - b.g)[0];
    return {
      stato: scadute.length ? 'Fuori termine' : vicine.length ? 'In scadenza' : 'OK',
      prossima: prossima ? `${prossima.l} · ${fmtDate(prossima.d)}` : '—',
      daFare: scadute.length + vicine.length,
      dataProssima: prossima ? prossima.d : null,
      etichetta: prossima ? prossima.l : null,
    };
  };

  // Foglio Riepilogo: una riga per mezzo, con lo stato delle scadenze
  const colRiep = [
    ['Veicolo', 's', 'mezzo'], ['Targa', 's', 'mezzo'], ['Marca', 's', 'mezzo'], ['Modello', 's', 'mezzo'], ['Anno', 's', 'mezzo'], ['Km', 'i', 'mezzo'],
    ['Km aggiornati il', 'd', 'mezzo'], ['Carburante', 's', 'mezzo'], ['Paraflu', 's', 'mezzo'],
    ['Stato scadenze', 's', 'scadenze'], ['Scadenza più vicina (data · nome)', 'd', 'scadenze'], ['Stato gomme', 's', 'gomme'], ['Pneumatici da acquistare', 's', 'gomme'],
    ['Interventi da realizzare', 'i', 'interventi'], ['Lavaggio', 's', 'interventi'], ['Check eseguito', 'i', 'tagliandi'], ['Prossimo check trimestrale', 'd', 'tagliandi'], ['Appuntamenti fissati', 'i', 'interventi'], ['Priorità interventi', 'i', 'interventi'],
  ];
  const righeRiep = lista.map(v => {
    const an = analisi(v);
    const pr = prioritaAcquisto(v);
    const ut = ultimoTrim(v);
    return [nomeV(v), v.targa, v.marca, v.modello, numN(v.anno), numN(v.km), dX(v.km_aggiornato), v.carburante || null, v.paraflu || null,
      an.stato, an.dataProssima ? { serial: dX(an.dataProssima), fmt: an.etichetta } : null, (() => { const sg = statoGommeMezzo(v); return sg.livello === 'giallo' ? { testo: sg.testo, stile: 10 } : sg.livello === 'rosso' ? { testo: sg.testo, stile: 11 } : sg.livello === 'arancione' ? { testo: sg.testo, stile: 12 } : sg.testo; })(), pr ? `${pr.priorita.toUpperCase()}: set ${pr.set === 'estivi' ? 'estivo' : 'invernale'} · obbligo ${fmtDate(pr.scadenza)} · ${pr.giorni}gg` : null, riepilogoMezzo(v, mts, ric, DEFAULT_PARAMS).interventi, problemiMezzo(v, mts, ric, DEFAULT_PARAMS).lavaggio ? 'Da fare' : 'OK',
      tagliandiDi(v, ric).some(t => ricorrenzaDi(t.data) === ricorrenzaCorrente && t.data >= aggiungiMesi(todayISO(), -6)) ? 1 : 0, ut && ut.data ? dX(aggiungiMesi(ut.data, 3)) : null, mts.filter(x => x.targa === v.targa && x.appuntamento && STATI_PROGRAMMATI.includes(x.stato)).length, (() => { const aperti = mts.filter(x => x.targa === v.targa && STATI_PROGRAMMATI.includes(x.stato) && !isCambioStagionale(x) && !(x.descrizione || '').startsWith('Tagliando')); return aperti.length ? Math.max(...aperti.map(x => x.priorita === 'Alta' ? 3 : x.priorita === 'Bassa' ? 1 : 2)) : 0; })()];
  });
  const regoleRiep = [
    ['Paraflu', [['{c}2="Rosso"', 0], ['{c}2="Blu"', 7]]],
    ['Stato scadenze', [['{c}2="Fuori termine"', 0], [`AND({c}2="In scadenza",ISNUMBER(${colonnaExcel(colRiep.findIndex(c => c[0] === 'Scadenza più vicina (data · nome)'))}2),${colonnaExcel(colRiep.findIndex(c => c[0] === 'Scadenza più vicina (data · nome)'))}2>=TODAY(),${colonnaExcel(colRiep.findIndex(c => c[0] === 'Scadenza più vicina (data · nome)'))}2<=TODAY()+30)`, 5], [`AND({c}2="In scadenza",ISNUMBER(${colonnaExcel(colRiep.findIndex(c => c[0] === 'Scadenza più vicina (data · nome)'))}2),${colonnaExcel(colRiep.findIndex(c => c[0] === 'Scadenza più vicina (data · nome)'))}2>TODAY()+30,${colonnaExcel(colRiep.findIndex(c => c[0] === 'Scadenza più vicina (data · nome)'))}2<=TODAY()+45)`, 4], ['{c}2="OK"', 3]]],
    ['Scadenza più vicina (data · nome)', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
    ['Stato gomme', [['{c}2="OK"', 3]]],
    ['Interventi da realizzare', [[`${colonnaExcel(colRiep.findIndex(c => c[0] === 'Priorità interventi'))}2=3`, 0], [`OR(${colonnaExcel(colRiep.findIndex(c => c[0] === 'Priorità interventi'))}2=2,AND(${colonnaExcel(colRiep.findIndex(c => c[0] === 'Priorità interventi'))}2=0,{c}2>0))`, 2], [`${colonnaExcel(colRiep.findIndex(c => c[0] === 'Priorità interventi'))}2=1`, 4], ['AND(ISNUMBER({c}2),{c}2=0)', 3]]],
    ['Lavaggio', [['{c}2="Da fare"', 4], ['{c}2="OK"', 3]]],
    ['Pneumatici da acquistare', [['LEFT({c}2,4)="ALTA"', 0], ['LEFT({c}2,4)="MEDI"', 1], ['LEFT({c}2,4)="BASS"', 3]]],
    ['Prossimo check trimestrale', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
    ['Km aggiornati il', [['OR({c}2="",{c}2<TODAY()-30)', 1]]],
  ];

  // Foglio Scadenze: solo le date delle scadenze
  const colScad = [
    ['Veicolo', 's', 'mezzo'], ['Targa', 's', 'mezzo'],
    ['Assicurazione', 'd', 'scadenze'], ['Revisione', 'd', 'scadenze'], ['Tagliando', 'd', 'scadenze'],
    ['Appuntamento tagliando', 'd', 'scadenze'], ['Ora tagliando', 's', 'scadenze'], ['Officina tagliando', 's', 'scadenze'],
    ['Kit distribuzione (data)', 'd', 'scadenze'], ['Kit distribuzione (km)', 'i', 'scadenze'], ['Cambio gomme stagionale', 'd', 'scadenze'], ['Scadenze personalizzate', 's', 'scadenze'],
  ];
  const righeScad = lista.map(v => {
    const sd = scadenzaDistribuzione(v);
    const at = trova(v, 'Tagliando');
    return [nomeV(v), v.targa, dX(v.assicurazione), dX(v.revisione),  dX(v.tagliando),
      at ? dX(at.appuntamento) : null, at ? (at.appuntamento_ora || null) : null, at ? (at.officina || null) : null,
      sd && sd.dataScad ? dataSeriale(sd.dataScad) : null, sd && sd.kmScad != null ? sd.kmScad : null, (() => { const cg = mts.find(x => x.targa === v.targa && x.stato === 'Programmato' && (x.descrizione || '').startsWith('Cambio gomme') && !/usurat/i.test(x.descrizione || '')); return cg && cg.appuntamento ? dX(cg.appuntamento) : null; })(),
      (v.gomme?.scadenzeExtra || []).filter(x => x.data).map(x => `${x.nome}: ${fmtDate(x.data)}${x.ripetiMesi ? ' (ogni ' + x.ripetiMesi + ' mesi)' : ''}`).join('; ') || null];
  });
  const giornoRegola = [
    ['Assicurazione', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
    ['Revisione', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
    ['Tagliando', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
    ['Kit distribuzione (data)', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
    ['Appuntamento tagliando', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
    ['Cambio gomme stagionale', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
  ];

  // Foglio Gomme: set montato, treno, scorta e cambio stagionale
  const colGomme = [
    ['Veicolo', 's', 'mezzo'], ['Targa', 's', 'mezzo'], ['Misura pneumatici', 's', 'gomme'],
    ['Tipo montati', 's', 'gomme'], ['Marca montati', 's', 'gomme'], ['Modello montati', 's', 'gomme'],
    ['DOT montati', 's', 'gomme'], ['Età montati (anni)', 'n1', 'gomme'],
    ['Data montaggio treno', 'd', 'gomme'], ['Mesi di utilizzo del treno', 'i', 'gomme'], ['Km montaggio treno', 'i', 'gomme'],
    ['Treno non uniforme', 's', 'gomme'], ['Gomme diverse (marca e modello)', 's', 'gomme'], ['DOT gomme diverse', 's', 'gomme'],
    ['Data montaggio gomme diverse', 'd', 'gomme'], ['Km montaggio gomme diverse', 'i', 'gomme'],
    ['Pneumatici di scorta', 's', 'gomme'], ['Gomme smaltite', 's', 'gomme'],
    ['Appuntamento cambio stagionale', 'd', 'gomme'], ['Ora cambio stagionale', 's', 'gomme'],
  ];
  const righeGomme = lista.map(v => {
    const g = v.gomme || {}; const m = g.montati || {}; const eta = etaPneumatico(m.dot); const bat = livelloBattistrada(m.battistrada, m.tipo);
    const dv = m.misto && m.diverse ? m.diverse : null;
    const cs = trova(v, 'Cambio gomme');
    return [nomeV(v), v.targa, g.misura || null, m.tipo || null, m.marca || null, m.modello || null,
      m.dot || null, (() => { const colDot = colonnaExcel(colGomme.findIndex(c => c[0] === 'DOT montati')); return m.dot ? { formula: (r) => `IF(${colDot}${r}="","",ROUND((TODAY()-DATE(2000+VALUE(RIGHT(${colDot}${r},2)),1,1))/365.25,1))`, stile: 3 } : null; })(),
      dX(m.dataMontaggio), m.dataMontaggio ? Math.max(0, Math.round((new Date() - new Date(m.dataMontaggio + 'T00:00:00')) / (30.44 * 864e5))) : null, numN(m.kmMontaggio),
      m.misto ? 'SÌ' : 'no', dv ? ([dv.marca, dv.modello].filter(Boolean).join(' ') || null) : null, dv ? (dv.dot || null) : null,
      dv ? dX(dv.dataMontaggio) : null, dv ? numN(dv.kmMontaggio) : null,
      (g.scorta || []).map(x => [x.tipo, x.marca, x.modello].filter(Boolean).join(' ')).join('; ') || 'nessuna',
      (g.smaltite || []).map(x => `${x.data ? fmtDate(x.data) : '—'}: ${x.quantita} gomme ${x.tipo || ''} ${[x.marca, x.modello].filter(Boolean).join(' ')} DOT ${x.dot || '—'}`).join('; ') || null,
      cs ? dX(cs.appuntamento) : null, cs ? (cs.appuntamento_ora || null) : null];
  });
  const regoleGomme = [
    ['Età montati (anni)', [['AND(ISNUMBER({c}2),{c}2>=10)', 0], ['AND(ISNUMBER({c}2),{c}2>=6)', 2], ['AND(ISNUMBER({c}2),{c}2>=5)', 1]]],
    ['Treno non uniforme', [['{c}2="SÌ"', 0]]],
    ['Appuntamento cambio stagionale', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0], ['AND(ISNUMBER({c}2),{c}2>=TODAY(),{c}2<=TODAY()+30)', 5], ['AND(ISNUMBER({c}2),{c}2>TODAY()+30,{c}2<=TODAY()+45)', 4]]],
  ];

  // Foglio Tergicristalli
  const colTerg = [
    ['Veicolo', 's', 'mezzo'], ['Targa', 's', 'mezzo'], ['Anteriore: tipo', 's', 'scadenze'], ['Anteriore: marca e modello', 's', 'scadenze'], ['Anteriore: montati il', 'd', 'scadenze'],
    ['Posteriore: tipo', 's', 'scadenze'], ['Posteriore: marca e modello', 's', 'scadenze'], ['Posteriore: montati il', 'd', 'scadenze'],
  ];
  const righeTerg = lista.map(v => {
    const t = v.gomme?.tergicristalli || {}; const an = t.anteriore || {}; const po = t.posteriore || {};
    return [nomeV(v), v.targa, an.tipo || null, [an.marca, an.modello].filter(Boolean).join(' ') || null, dX(an.data),
      po.tipo || null, [po.marca, po.modello].filter(Boolean).join(' ') || null, dX(po.data)];
  });
  const regoleTerg = [
    ['Anteriore: da sostituire dal', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0]]],
    ['Posteriore: da sostituire dal', [['AND(ISNUMBER({c}2),{c}2<TODAY())', 0]]],
  ];

  // Foglio Interventi e lavaggi: cosa è in programma per ogni mezzo
  const colInt = [['Veicolo', 's', 'mezzo'], ['Targa', 's', 'mezzo'], ['Interventi da realizzare', 'i', 'interventi'], ['Interventi in programma', 's', 'interventi'], ['Lavaggi e sanificazione (ultima esecuzione)', 's', 'interventi']];
  const righeInt = lista.map(v => {
    const prog = mts.filter(x => x.targa === v.targa && STATI_PROGRAMMATI.includes(x.stato) && !(x.descrizione || '').startsWith('Tagliando') && !isCambioStagionale(x));
    return [nomeV(v), v.targa, prog.length, prog.map(m => `${m.descrizione || m.tipo}${m.appuntamento ? ' · ' + fmtDate(m.appuntamento) : ''}`).join('; ') || null, lavaggiDi(v)];
  });
  const regoleInt = [['Interventi da realizzare', [['AND(ISNUMBER({c}2),{c}2>0)', 1]]]];

  // Fogli Tagliandi: uno per ricorrenza (Novembre, Febbraio, Maggio, Agosto)
  const trimPer = {};
  RICORRENZE.forEach(n => { trimPer[n] = []; });
  lista.forEach(v => tagliandiDi(v, ric).forEach(t => trimPer[ricorrenzaDi(t.data)].push({ v, t })));
  const fogliTrim = RICORRENZE.map(n => ({
    nome: 'Check ' + n, col: colTrim, regole: [],
    righe: trimPer[n].sort((a, b) => (a.v.targa < b.v.targa ? -1 : a.v.targa > b.v.targa ? 1 : (a.t.data < b.t.data ? -1 : 1))).map(({ v, t }) => [
      nomeV(v), v.targa, dX(t.data), numN(t.km), numN(t.olioMl), numN(t.paraMl), t.problemi || t.guasti || null, [t.note, t.riparazioni ? 'Riparazioni: ' + t.riparazioni : null].filter(Boolean).join(' · ') || null,
    ]),
  }));

  const converti = (col, regole) => regole.map(([nome, t]) => [col.findIndex(c => c[0] === nome), t]);
  const fogli = [
    { nome: 'Riepilogo', col: colRiep, righe: righeRiep, regole: converti(colRiep, regoleRiep) },
    { nome: 'Scadenze', col: colScad, righe: righeScad, regole: converti(colScad, giornoRegola) },
    { nome: 'Gomme', col: colGomme, righe: righeGomme, regole: converti(colGomme, regoleGomme), protetto: true },
    { nome: 'Tergicristalli', col: colTerg, righe: righeTerg, regole: converti(colTerg, [['Anteriore: montati il', [['AND(ISNUMBER({c}2),{c}2<=TODAY()-365)', 0]]], ['Posteriore: montati il', [['AND(ISNUMBER({c}2),{c}2<=TODAY()-365)', 0]]]]) },
    { nome: 'Interventi e lavaggi', col: colInt, righe: righeInt, regole: converti(colInt, regoleInt) },
    ...fogliTrim,
  ];

  const enc = new TextEncoder();
  const stiliHdr = { mezzo: 1, scadenze: 5, gomme: 6, interventi: 7, tagliandi: 8 };
  // Data che mostra anche il nome della scadenza: il valore resta una data (si ordina per data), il formato aggiunge il nome.
  const formatiData = {};
  const styleDi = (etichetta) => {
    if (!etichetta) return 2;
    if (!formatiData[etichetta]) { const n = Object.keys(formatiData).length; formatiData[etichetta] = { xf: 13 + n, fmtId: 166 + n, codice: `dd/mm/yyyy" · ${etichetta}"` }; }
    return formatiData[etichetta].xf;
  };
  const xmlFoglio = (f) => {
    const n = f.col.length;
    const ultimaCol = colonnaExcel(n - 1);
    const ultimaRiga = Math.max(f.righe.length + 1, 1);
    const fine = Math.max(f.righe.length + 1, 2);
    const stile = (t) => (t === 'd' ? 2 : t === 'n1' ? 3 : t === 'i' ? 4 : 0);
    const righeXml = [
      `<row r="1">${f.col.map((c, i) => cellaXlsx(colonnaExcel(i) + '1', c[0], stiliHdr[c[2]] || 1)).join('')}</row>`,
      ...f.righe.map((r, k) => `<row r="${k + 2}">${r.map((val, i) => (val && typeof val === 'object' && 'serial' in val) ? cellaXlsx(colonnaExcel(i) + (k + 2), val.serial, styleDi(val.fmt)) : (val && typeof val === 'object' && 'testo' in val) ? cellaXlsx(colonnaExcel(i) + (k + 2), val.testo, val.stile) : (val && typeof val === 'object' && 'formula' in val) ? `<c r="${colonnaExcel(i) + (k + 2)}" s="${val.stile}"><f>${xmlEsc(val.formula(k + 2))}</f></c>` : cellaXlsx(colonnaExcel(i) + (k + 2), val, i === 0 ? 9 : stile(f.col[i][1]))).join('')}</row>`),
    ].join('');
    const larg = f.col.map((c, i) => {
      const lung = f.righe.map(r => { const val = r[i]; if (val && typeof val === 'object' && 'serial' in val) return 13 + String(val.fmt || '').length; if (val && typeof val === 'object' && 'testo' in val) return String(val.testo).length; if (val === null || val === undefined || val === '') return 0; if (f.col[i][1] === 'd' && typeof val === 'number') return 10; return String(val).length; });
      return Math.max(10, Math.ceil(Math.max(...lung, c[0].length * 1.15)) + 3);
    });
    const cols = `<cols>${larg.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>`;
    let prio = 1;
    const regoleXml = f.regole.map(([ci, lista2]) => {
      const L = colonnaExcel(ci);
      const cf = lista2.map(([tpl, dxf]) => {
        const formula = tpl.replace(/\{c\}/g, L).replace(/\{(\d+)\}/g, (_, k) => colonnaExcel(Number(k)));
        return `<cfRule type="expression" dxfId="${dxf}" priority="${prio++}" stopIfTrue="1"><formula>${xmlEsc(formula)}</formula></cfRule>`;
      }).join('');
      return `<conditionalFormatting sqref="${L}2:${L}${fine}">${cf}</conditionalFormatting>`;
    }).join('');
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>${cols}<sheetData>${righeXml}</sheetData>${f.protetto ? '<sheetProtection sheet="1" objects="1" scenarios="1" autoFilter="0" sort="0"/>' : ''}<autoFilter ref="A1:${ultimaCol}${ultimaRiga}"/>${regoleXml}</worksheet>`;
    return { xml, ultimaCol, ultimaRiga };
  };
  const pezzi = fogli.map(xmlFoglio);

  // Foglio Sintesi: griglia di nove colonne uguali, celle unite per non lasciare spazi vuoti, un solo corpo di testo
  const NCOL = 9;
  const WID = Array(NCOL).fill(20);
  const colR = (nome) => colonnaExcel(colRiep.findIndex(c => c[0] === nome));
  const rR = (nome) => `Riepilogo!${colR(nome)}2:${colR(nome)}500`;
  const rS = (nome) => `Scadenze!${colonnaExcel(colScad.findIndex(c => c[0] === nome))}2:${colonnaExcel(colScad.findIndex(c => c[0] === nome))}500`;
  const NSINT = 14;
  const xfBase = 13 + Object.keys(formatiData).length;
  const SX = { titolo: xfBase, sottotitolo: xfBase + 1, tileLabel: xfBase + 2, tileValue: xfBase + 3, tileDetail: xfBase + 4, sezione: xfBase + 5, testo: xfBase + 6, testoGrassetto: xfBase + 7, valore: xfBase + 8, dataV: xfBase + 9, intestazione: xfBase + 10, sezioneGrande: xfBase + 11, valoreDestra: xfBase + 12, valoreSinistra: xfBase + 13 };
  const al = (h) => `<alignment horizontal="${h}" vertical="center"/>`;
  const xfSintesi = [
    `<xf numFmtId="0" fontId="5" fillId="7" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">${al('center')}</xf>`,
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">${al('left', false)}</xf>`,
    `<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">${al('center')}</xf>`,
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">${al('center')}</xf>`,
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">${al('center')}</xf>`,
    `<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">${al('left', true)}</xf>`,
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">${al('left', true)}</xf>`,
    `<xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">${al('left', true)}</xf>`,
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">${al('center', true)}</xf>`,
    `<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">${al('center')}</xf>`,
    `<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">${al('center')}</xf>`,
    `<xf numFmtId="0" fontId="8" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">${al('center')}</xf>`,
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">${al('right')}</xf>`,
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">${al('left')}</xf>`,
  ].join('');
  const altezzaTesto = (testo, larg) => Math.max(1, Math.ceil(String(testo || '').length * 1.1 / larg));
  const sRighe = [];
  const sCf = [];
  const sMerge = [];
  const lungColonna = Array(NCOL).fill(10);
  const unioniDaMisurare = [];
  let nr = 0;
  // Riga composta da segmenti che coprono tutte le colonne: ogni segmento è una cella o un'unione di celle
  const riga = (segmenti, ht) => {
    nr++;
    const celle = [];
    let altMax = 1;
    segmenti.forEach(sg => {
      const larg = (sg.a - sg.da + 1) * WID[0];
      if (sg.testo) altMax = Math.max(altMax, altezzaTesto(sg.testo, larg));
      for (let c = sg.da; c <= sg.a; c++) {
        const ref = colonnaExcel(c) + nr;
        if (c === sg.da && sg.formula !== undefined) celle[c] = `<c r="${ref}" s="${sg.stile}"><f>${xmlEsc(sg.formula)}</f></c>`;
        else if (c === sg.da && sg.testo !== undefined) celle[c] = cellaXlsx(ref, sg.testo, sg.stile);
        else celle[c] = `<c r="${ref}" s="${sg.stile}"/>`;
      }
      if (sg.a > sg.da && !sg.senzaUnione) sMerge.push(`${colonnaExcel(sg.da)}${nr}:${colonnaExcel(sg.a)}${nr}`);
    });
    segmenti.forEach(sg => {
      const lung = sg.lungh !== undefined ? sg.lungh : (sg.testo !== undefined ? String(sg.testo).length : 12);
      if (sg.a === sg.da) lungColonna[sg.da] = Math.max(lungColonna[sg.da], lung);
      else unioniDaMisurare.push({ da: sg.da, a: sg.a, lung });
    });
    const altezza = ht || 20;
    sRighe.push(`<row r="${nr}" ht="${altezza}" customHeight="1">${celle.join('')}</row>`);
    return nr;
  };
  const tutta = (testo, stile) => [{ da: 0, a: NCOL - 1, testo, stile }];
  const colonne = (testi, stile) => testi.map((t, i) => ({ da: i, a: i, testo: t, stile }));
  const vuota = () => { nr++; sRighe.push(`<row r="${nr}" ht="10" customHeight="1"/>`); };
  const cf = (ref, formula, dxf) => sCf.push([ref, formula, dxf]);

  // Titolo e sottotitolo
  riga(tutta('FLOTTA SINTESI', SX.titolo), 34);
  riga(tutta('Aggiornato al ' + fmtDate(todayISO()) + ' · i valori si ricalcolano da soli quando apri il file', SX.sottotitolo), 20);
  vuota();

  // Riquadri: tre per riga, ciascuno su tre colonne unite; etichetta, valore e dettaglio
  const riquadri = [
    { etic: 'Mezzi in flotta', f: `COUNTA(${rR('Targa')})`, dxf: null },
    { etic: 'Scadenze fuori termine', f: `COUNTIF(${rR('Stato scadenze')},"Fuori termine")`, dxf: 0 },
    { etic: 'Termini in scadenza entro 45 giorni', f: `COUNTIF(${rR('Stato scadenze')},"In scadenza")`, dxf: 1 },
    { etic: 'Interventi aperti', f: `SUM(${rR('Interventi da realizzare')})`, dxf: 1 },
    { etic: 'Lavaggi da fare', f: `COUNTIF(${rR('Lavaggio')},"Da fare")`, dxf: 4 },
    { etic: 'Treni da acquistare', f: `COUNTA(${rR('Pneumatici da acquistare')})`, dxf: 1 },
  ];
  const dettaglioTreni = `"Priorità alta: "&COUNTIF(${rR('Pneumatici da acquistare')},"ALTA*")&" · Estivi: "&COUNTIF(${rR('Pneumatici da acquistare')},"*estivo*")&" · Invernali: "&COUNTIF(${rR('Pneumatici da acquistare')},"*invernale*")`;
  [0, 3].forEach(inizio => {
    const gruppo = riquadri.slice(inizio, inizio + 3);
    const segm = (k) => ({ da: k * 3, a: k * 3 + 2 });
    const formulaTrim = `SUM(${rR('Check eseguito')})&" su "&COUNTA(${rR('Targa')})`;
    const formulaAppuntamenti = `SUM(${rR('Appuntamenti fissati')})`;
    const rEt = riga(gruppo.flatMap((t, k) => k === 2 ? [{ da: 6, a: 7, testo: inizio === 0 ? 'Check trimestrali' : 'Appuntamenti programmati', stile: SX.tileLabel }, { da: 8, a: 8, testo: t.etic, stile: SX.tileLabel, senzaUnione: true }] : [{ ...segm(k), testo: t.etic, stile: SX.tileLabel }]), 26);
    const rVal = riga(gruppo.flatMap((t, k) => k === 2 ? [{ da: 6, a: 6, formula: inizio === 0 ? formulaTrim : formulaAppuntamenti, stile: SX.valoreDestra, senzaUnione: true }, { da: 7, a: 7, testo: inizio === 0 ? 'eseguiti' : 'fissati', stile: SX.valoreSinistra, senzaUnione: true }, { da: 8, a: 8, formula: t.f, stile: SX.tileValue, senzaUnione: true }] : [0, 1, 2].map(j => ({ da: k * 3 + j, a: k * 3 + j, ...(j === 1 ? { formula: t.f } : { testo: '' }), stile: SX.tileValue, senzaUnione: true }))), 26);
    const rDet = riga(gruppo.map((t, k) => ({ ...segm(k), ...(inizio === 3 && k === 2 ? { formula: dettaglioTreni } : { testo: '' }), stile: SX.tileDetail })), 20);
    gruppo.forEach((t, k) => { if (t.dxf !== null) cf(k === 2 ? `I${rVal}` : `${colonnaExcel(k * 3)}${rVal}:${colonnaExcel(k * 3 + 2)}${rVal}`, `$${colonnaExcel(k === 2 ? 8 : k * 3 + 1)}$${rVal}>0`, t.dxf); });
    if (inizio === 1) {
      cf(`G${rVal}:H${rVal}`, `$G$${rVal}=0`, 3);
      cf(`G${rVal}:H${rVal}`, `$G$${rVal}>0`, 4);
    }
    if (inizio === 0) {
      const rA = (nome) => rR(nome).replace(/!([A-Z]+)(\d+):([A-Z]+)(\d+)/, (m, a, b, c, d) => `!$${a}$${b}:$${c}$${d}`);
      const daFare = `(COUNTA(${rA('Targa')})-SUM(${rA('Check eseguito')}))`;
      cf(`G${rVal}:H${rVal}`, `${daFare}>=10`, 0);
      cf(`G${rVal}:H${rVal}`, `AND(${daFare}>=5,${daFare}<=9)`, 2);
      cf(`G${rVal}:H${rVal}`, `AND(${daFare}>=1,${daFare}<=4)`, 4);
      cf(`G${rVal}:H${rVal}`, `${daFare}=0`, 3);
    }
  });
  vuota();

  // Mezzi: una riga per mezzo, dal più urgente
  riga(tutta('Mezzi: situazione delle scadenze', SX.sezioneGrande), 26);
  const intestazioniMezzi = ['Veicolo', 'Targa', 'Stato', 'Prossima scadenza', 'Cosa scade', 'Stato gomme', 'Interventi aperti', 'Lavaggio', 'Pneumatici da acquistare'];
  riga(colonne(intestazioniMezzi, SX.intestazione), 22);
  if (!lista.length) riga(tutta('Nessun mezzo in flotta', SX.testo), 20);
  const ordinati = lista.map((v, i) => ({ v, i, an: analisi(v), acq: prioritaAcquisto(v) }))
    .sort((x, y) => (x.an.dataProssima || '9999') < (y.an.dataProssima || '9999') ? -1 : (x.an.dataProssima || '9999') > (y.an.dataProssima || '9999') ? 1 : 0);
  ordinati.forEach(({ v, i, an, acq }) => {
    const r = i + 2;
    const ref = (nome) => `Riepilogo!${colR(nome)}${r}`;
    const vuotoSe = (nome) => `IF(${ref(nome)}="","",${ref(nome)})`;
    const acqTesto = acq ? `${acq.priorita.toUpperCase()}: set ${acq.set === 'estivi' ? 'estivo' : 'invernale'} · obbligo ${fmtDate(acq.scadenza)} · ${acq.giorni}gg` : '';
    const nRiga = riga([
      { da: 0, a: 0, formula: `IF(Riepilogo!A${r}="","",Riepilogo!A${r})`, stile: SX.testoGrassetto },
      { da: 1, a: 1, formula: `IF(Riepilogo!B${r}="","",Riepilogo!B${r})`, stile: SX.valore },
      { da: 2, a: 2, formula: vuotoSe('Stato scadenze'), stile: SX.valore },
      { da: 3, a: 3, formula: `IF(${ref('Scadenza più vicina (data · nome)')}="","",${ref('Scadenza più vicina (data · nome)')})`, stile: SX.dataV },
      { da: 4, a: 4, testo: an.dataProssima ? (an.prossima.split(' · ')[0] || '—') : '—', stile: SX.valore },
      { da: 5, a: 5, testo: statoGommeMezzo(v).testo, stile: statoGommeMezzo(v).livello === 'giallo' ? 10 : statoGommeMezzo(v).livello === 'rosso' ? 11 : statoGommeMezzo(v).livello === 'arancione' ? 12 : SX.valore },
      { da: 6, a: 6, formula: vuotoSe('Interventi da realizzare'), stile: SX.valore },
      { da: 7, a: 7, formula: vuotoSe('Lavaggio'), stile: SX.valore },
      { da: 8, a: 8, formula: vuotoSe('Pneumatici da acquistare'), stile: SX.valore, lungh: acqTesto.length },
    ], Math.max(22, 14 * Math.max(altezzaTesto(acqTesto, WID[0]), altezzaTesto(an.prossima, WID[0])) + 10));
    cf(`C${nRiga}`, `C${nRiga}="Fuori termine"`, 0);
    cf(`C${nRiga}`, `C${nRiga}="In scadenza"`, 4);
    cf(`C${nRiga}`, `C${nRiga}="OK"`, 3);
    cf(`E${nRiga}`, `C${nRiga}="Fuori termine"`, 0);
    cf(`E${nRiga}`, `C${nRiga}="In scadenza"`, 4);
    cf(`D${nRiga}`, `C${nRiga}="Fuori termine"`, 0);
    cf(`D${nRiga}`, `C${nRiga}="In scadenza"`, 4);
    cf(`F${nRiga}`, `F${nRiga}="OK"`, 3);
    cf(`G${nRiga}`, `Riepilogo!$${colonnaExcel(colRiep.findIndex(c => c[0] === 'Priorità interventi'))}$${r}=3`, 0);
    cf(`G${nRiga}`, `OR(Riepilogo!${colonnaExcel(colRiep.findIndex(c => c[0] === 'Priorità interventi'))}$${r}=2,AND(Riepilogo!${colonnaExcel(colRiep.findIndex(c => c[0] === 'Priorità interventi'))}$${r}=0,ISNUMBER(G${nRiga}),G${nRiga}>0))`, 2);
    cf(`G${nRiga}`, `AND(Riepilogo!${colonnaExcel(colRiep.findIndex(c => c[0] === 'Priorità interventi'))}$${r}=1,ISNUMBER(G${nRiga}),G${nRiga}>0)`, 4);
    cf(`G${nRiga}`, `AND(ISNUMBER(G${nRiga}),G${nRiga}=0)`, 3);
    cf(`H${nRiga}`, `H${nRiga}="Da fare"`, 4);
    cf(`H${nRiga}`, `H${nRiga}="OK"`, 3);
    cf(`I${nRiga}`, `LEFT(I${nRiga},4)="Alta"`, 0);
    cf(`I${nRiga}`, `LEFT(I${nRiga},5)="Media"`, 1);
    cf(`I${nRiga}`, `LEFT(I${nRiga},5)="Bassa"`, 3);
  });
  vuota();

  // Scadenze per tipo: scadute, in arrivo ed esito
  riga(tutta('Scadenze per tipo', SX.sezioneGrande), 26);
  riga([{ da: 0, a: 2, testo: 'Tipo', stile: SX.intestazione }, { da: 3, a: 4, testo: 'Fuori termine', stile: SX.intestazione }, { da: 5, a: 6, testo: 'Entro 45 giorni', stile: SX.intestazione }, { da: 7, a: 8, testo: 'Esito', stile: SX.intestazione }], 22);
  ['Assicurazione', 'Revisione', 'Tagliando', 'Kit distribuzione (data)', 'Cambio gomme stagionale'].forEach(nome => {
    const r = nr + 1;
    riga([
      { da: 0, a: 2, testo: nome, stile: SX.testo },
      { da: 3, a: 4, formula: `COUNTIFS(${rS(nome)},"<"&TODAY())`, stile: SX.valore },
      { da: 5, a: 6, formula: `COUNTIFS(${rS(nome)},">="&TODAY(),${rS(nome)},"<="&TODAY()+45)`, stile: SX.valore },
      { da: 7, a: 8, formula: `IF(D${r}>0,"Intervenire",IF(F${r}>0,"Controllare","In regola"))`, stile: SX.valore },
    ], 20);
    cf(`D${r}`, `D${r}>0`, 0);
    cf(`D${r}`, `D${r}=0`, 3);
    cf(`F${r}`, `F${r}=0`, 3);
    cf(`H${r}`, `H${r}="In regola"`, 3);
    if (nome !== 'Cambio gomme stagionale') cf(`F${r}`, `F${r}>0`, 1);
    if (nome === 'Cambio gomme stagionale') {
      cf(`F${r}`, `AND($F$${r}>0,OR(AND(MONTH(TODAY())=11,DAY(TODAY())>=11),MONTH(TODAY())=12,MONTH(TODAY())<=3))`, 0);
      cf(`F${r}`, `AND($F$${r}>0,MONTH(TODAY())=11,DAY(TODAY())<=10)`, 2);
      cf(`F${r}`, `AND($F$${r}>0,MONTH(TODAY())=10)`, 4);
    }
    cf(`H${r}`, `H${r}="Intervenire"`, 0);
    cf(`H${r}`, `H${r}="Controllare"`, 1);
    cf(`H${r}`, `H${r}="In regola"`, 3);
  });
  vuota();

  // Legenda
  riga(Array.from({ length: NCOL }, (_, c) => ({ da: c, a: c, testo: c === 0 ? 'Legenda' : '', stile: SX.sezioneGrande, senzaUnione: true })), 26);
  [['Rosso: intervenire subito', 0], ['Giallo: controllare entro 45 giorni', 4], ['Verde: in regola', 3]].forEach(([testo, dxf]) => {
    const r = riga([{ da: 0, a: 0, testo, stile: SX.testo, senzaUnione: true }, ...Array.from({ length: NCOL - 1 }, (_, c) => ({ da: c + 1, a: c + 1, testo: '', stile: SX.testo, senzaUnione: true }))], 20);
    cf(`A${r}:I${r}`, 'TRUE', dxf);
  });

  let prioS = 1;
  const cfXml = sCf.map(([ref, formula, dxf]) => `<conditionalFormatting sqref="${ref}"><cfRule type="expression" dxfId="${dxf}" priority="${prioS++}" stopIfTrue="1"><formula>${xmlEsc(formula)}</formula></cfRule></conditionalFormatting>`).join('');
  const WIDF = lungColonna.map(l => Math.max(10, Math.ceil(l * 1.15) + 3));
  unioniDaMisurare.forEach(u => { let somma = 0; for (let c = u.da; c <= u.a; c++) somma += WIDF[c]; const mancano = Math.ceil(u.lung * 1.15) + 3 - somma; if (mancano > 0) for (let c = u.da; c <= u.a; c++) WIDF[c] += mancano / (u.a - u.da + 1); });
  for (let c = 0; c < 6; c++) WIDF[c] = 20;
  const colsXml = `<cols>${WIDF.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(2)}" customWidth="1"/>`).join('')}</cols>`;
  const mergeXml = sMerge.length ? `<mergeCells count="${sMerge.length}">${sMerge.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : '';
  const sintXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews>${colsXml}<sheetData>${sRighe.join('')}</sheetData><sheetProtection sheet="1" objects="1" scenarios="1"/>${mergeXml}${cfXml}</worksheet>`;

  const stili = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="${2 + Object.keys(formatiData).length}"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="0.0"/>${Object.values(formatiData).map(d => `<numFmt numFmtId="${d.fmtId}" formatCode="${xmlEsc(d.codice)}"/>`).join('')}</numFmts><fonts count="9"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FF25454F"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FF212823"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FF212823"/><name val="Arial"/></font><font><b/><sz val="14"/><color rgb="FF000000"/><name val="Arial"/></font><font><sz val="10"/><color rgb="FF9A6B03"/><name val="Arial"/></font><font><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Arial"/></font></fonts><fills count="11"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF25454F"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF8A5A00"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F6B45"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF3B5BA5"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF5B4B8A"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFE699"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF66"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE53935"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFC000"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFD9DEE0"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${13 + NSINT + Object.keys(formatiData).length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="0"/></xf><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="0"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="0"/></xf><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="0"/></xf><xf numFmtId="0" fontId="1" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="1" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="1" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="1" fillId="6" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="0"/></xf><xf numFmtId="0" fontId="0" fillId="8" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="7" fillId="9" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="0" fillId="10" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>${Object.values(formatiData).map(d => `<xf numFmtId="${d.fmtId}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>`).join('')}${xfSintesi}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="8"><dxf><font><color rgb="FFFFFFFF"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFE53935"/></patternFill></fill></dxf><dxf><font><color rgb="FF000000"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFFF66"/></patternFill></fill></dxf><dxf><font><color rgb="FF000000"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFC000"/></patternFill></fill></dxf><dxf><font><color rgb="FF1F6B45"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFE7F3EC"/></patternFill></fill></dxf><dxf><font><color rgb="FF000000"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFFF66"/></patternFill></fill></dxf><dxf><font><color rgb="FF000000"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFC000"/></patternFill></fill></dxf><dxf><font><b/></font></dxf><dxf><font><color rgb="FFFFFFFF"/></font><fill><patternFill patternType="solid"><bgColor rgb="FF1565C0"/></patternFill></fill></dxf></dxfs></styleSheet>`;
  const nomiFogli = ['Sintesi', ...fogli.map(f => f.nome)];
  const sheetsXml = nomiFogli.map((n, i) => `<sheet name="${xmlEsc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('');
  const definiti = fogli.map((f, i) => `<definedName name="_xlnm._FilterDatabase" localSheetId="${i + 1}" hidden="1">'${xmlEsc(f.nome)}'!$A$1:$${pezzi[i].ultimaCol}$${pezzi[i].ultimaRiga}</definedName>`).join('');
  const workbook = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheetsXml}</sheets><definedNames>${definiti}</definedNames></workbook>`;
  const tuttiXml = [sintXml, ...pezzi.map(p2 => p2.xml)];
  const relFogli = tuttiXml.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('');
  const relWorkbook = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relFogli}<Relationship Id="rId${tuttiXml.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`;
  const relRoot = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`;
  const overrideFogli = tuttiXml.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('');
  const contenuti = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${overrideFogli}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`;
  const files = [
    { name: '[Content_Types].xml', data: enc.encode(contenuti) },
    { name: '_rels/.rels', data: enc.encode(relRoot) },
    { name: 'xl/workbook.xml', data: enc.encode(workbook) },
    { name: 'xl/_rels/workbook.xml.rels', data: enc.encode(relWorkbook) },
    { name: 'xl/styles.xml', data: enc.encode(stili) },
    ...tuttiXml.map((x, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: enc.encode(x) })),
  ];
  return creaZip(files);
}

function scaricaXlsx(bytes, nomeFile) {
  const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = nomeFile;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// Esportazione della flotta in Excel: una riga per mezzo, celle colorate secondo gli avvisi (rosso, giallo, arancione, verde).

// Cose da fare per un mezzo: scadenze, cambio gomme stagionale, acquisti, check trimestrale, interventi.
// Il lavaggio non è un problema: se è dovuto, viene segnalato a parte con la goccia.
function problemiMezzo(v, maints, ricorrenti, params, oggi = new Date()) {
  const base = new Date(oggi.getFullYear(), oggi.getMonth(), oggi.getDate());
  const giorniDa = (iso) => Math.round((new Date(iso + 'T00:00:00') - base) / 864e5);
  const out = [];
  [['Assicurazione', v.assicurazione], ['Revisione', v.revisione], ['Tagliando', v.tagliando]].forEach(([l, d]) => {
    if (!d) return;
    const g = giorniDa(d);
    if (g < 0) out.push({ testo: `${l} scaduta`, colore: 'rosso' });
    else if (g <= 45) out.push({ testo: `${l} in scadenza`, colore: 'arancio' });
  });
  const sd = scadenzaDistribuzione(v);
  if (sd && sd.dataScad) {
    const g = giorniDa(sd.dataScad);
    if (g < 0) out.push({ testo: 'Kit distribuzione scaduto', colore: 'rosso' });
    else if (g <= 45) out.push({ testo: 'Kit distribuzione in scadenza', colore: 'arancio' });
  }
  if (sd && sd.kmScad != null) {
    const km = Number(v.km || 0);
    if (km >= sd.kmScad) out.push({ testo: 'Kit distribuzione: km superati', colore: 'rosso' });
    else if (km >= sd.kmScad - 5000) out.push({ testo: 'Kit distribuzione: km in arrivo', colore: 'arancio' });
  }
  ['anteriore', 'posteriore'].forEach(lato => {
    const t = v.gomme?.tergicristalli?.[lato];
    if (t?.data && giorniDa(aggiungiMesi(t.data, 12)) < 0) out.push({ testo: `Tergicristalli ${lato} da sostituire`, colore: 'rosso' });
  });
  const cs = (maints || []).find(x => x.targa === v.targa && x.stato === 'Programmato' && (x.descrizione || '').startsWith('Cambio gomme') && !/usurat/i.test(x.descrizione || ''));
  if (cs) {
    const scaduto = cs.appuntamento && giorniDa(cs.appuntamento) < 0;
    out.push({ testo: 'Cambio gomme stagionale da effettuare' + (cs.appuntamento ? ` · ${fmtDate(cs.appuntamento)}` : ''), colore: scaduto ? 'rosso' : 'arancio' });
  }
  const pr = prioritaAcquisto(v, oggi);
  if (pr) {
    const nome = pr.set === 'estivi' ? 'estivo' : 'invernale';
    out.push({ tipo: 'intervento', testo: `Acquistare set ${nome}`, colore: pr.priorita === 'alta' ? 'rosso' : 'arancio' });
  }
  const ut = tagliandiDi(v, ricorrenti)[0];
  if (!ut) out.push({ tipo: 'intervento', testo: 'Check trimestrale mai registrato', colore: 'arancio' });
  else {
    const prossimo = aggiungiMesi(ut.data, 3);
    const g = giorniDa(prossimo);
    if (g <= 0) out.push({ tipo: 'intervento', testo: `Check trimestrale da fare (dal ${fmtDate(prossimo)})`, colore: g < 0 ? 'rosso' : 'arancio' });
  }
  const prog = (maints || []).filter(x => x.targa === v.targa && STATI_PROGRAMMATI.includes(x.stato) && !(x.descrizione || '').startsWith('Tagliando') && !isCambioStagionale(x));
  prog.forEach(m => out.push({ tipo: 'intervento', testo: `${m.descrizione || m.tipo || 'Intervento'}${m.appuntamento ? ' · ' + fmtDate(m.appuntamento) : ''}`, colore: 'arancio' }));
  const oggiISO = [base.getFullYear(), String(base.getMonth() + 1).padStart(2, '0'), String(base.getDate()).padStart(2, '0')].join('-');
  const lavaggio = (ricorrenti || []).filter(r => r.tipo === 'Lavaggio' && r.modulo === 'Mezzi').some(r => {
    const fatte = (r.esecuzioni || []).filter(e => e.mezzo === v.id && e.completata).map(e => (e.completataIl || '').slice(0, 10)).filter(Boolean).sort().reverse();
    if (!fatte[0]) return true;
    return calcProssima(fatte[0], r.frequenza, undefined, r.modulo) <= oggiISO;
  });
  const adb = adblueAvviso(v);
  if (adb) out.push({ tipo: 'intervento', testo: `Controlla livello AdBlue: ${adb.km.toLocaleString('it-IT')} km dall'ultimo rifornimento`, colore: adb.colore });
  return { problemi: out.map(p => ({ tipo: 'scadenza', ...p })), lavaggio };
}
// Mini cruscotto del mezzo nell'elenco: scadenze (calendario), attività da fare (triangolo), lavaggio (goccia) e stato.
function riepilogoMezzo(v, maints, ricorrenti, params, oggi = new Date()) {
  const pz = problemiMezzo(v, maints, ricorrenti, params, oggi);
  const scadute = pz.problemi.filter(p => p.tipo === 'scadenza' && p.colore === 'rosso').length;
  const inScadenza = pz.problemi.filter(p => p.tipo === 'scadenza' && p.colore === 'arancio').length;
  const interventi = pz.problemi.filter(p => p.tipo === 'intervento').length;
  return { scadute, inScadenza, interventi, lavaggio: pz.lavaggio };
}
function VeicoliScreen({ vehicles, maints, params, onOpen, onAdd, onMenu, onHome, onEsporta, ricorrenti }) {
  const [q, setQ] = useState('');
  const filtered = vehicles.filter(v => `${v.marca} ${v.modello} ${v.targa}`.toLowerCase().includes(q.toLowerCase()));

  const worstUrgency = (v) => {
    const days = [v.assicurazione, v.revisione].map(daysUntil).filter(d => d != null);
    if (!days.length) return null;
    return urgencyOf(Math.min(...days), params);
  };

  return (
    <>
      <TopBar theme={MEZZI_COLORS} title="Veicoli" subtitle={`${vehicles.length} in flotta`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: '10px 14px 0' }}><button type="button" onClick={onEsporta} style={{ width:'100%', padding:10, borderRadius:10, border:'1.5px solid #1F6B45', background:'#fff', color:'#1F6B45', fontWeight:700, fontSize:13 }}>Esporta la flotta in Excel</button></div>
      <div style={{ padding: 14 }}>
        <div style={{ position: 'relative', marginBottom: 12 }}>
          <Search size={16} style={{ position: 'absolute', left: 12, top: 12, color: MEZZI_COLORS.muted }} />
          <input value={q} onChange={e => setQ(e.target.value)} placeholder="Cerca targa, marca, modello…"
            style={{ ...inputStyle, paddingLeft: 34 }} />
        </div>
        {filtered.length === 0 && <Empty theme={MEZZI_COLORS} icon={Car} text="Nessun veicolo trovato." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {filtered.map(v => {
            const u = worstUrgency(v);
            const nInterventi = maints.filter(m => m.targa && m.targa === v.targa).length;
            return (
              <Card theme={MEZZI_COLORS} key={v.id} onClick={() => onOpen(v)}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 15.5, color: MEZZI_COLORS.ink, marginBottom: 6 }}>{v.gomme?.nominativo || `${v.marca} ${v.modello}`}</div>
                    <div style={{ display:'flex', alignItems:'center', gap:6, flexWrap:'nowrap', whiteSpace:'nowrap' }}>
                      <Plate targa={v.targa} size="sm" />
                      {(() => { const rm = riepilogoMezzo(v, maints, ricorrenti, params); return (<>
                        {(rm.scadute > 0 || rm.inScadenza > 0) && <span title="Scadenze: fuori termine (rosso) · entro 45 giorni (arancione)" style={{ display:'inline-flex', alignItems:'center', gap:4, fontWeight:700, fontSize:12 }}><CalendarClock size={16} color="#555" /><span style={{ color: rm.scadute > 0 ? '#E53935' : '#F57C00' }}>{rm.scadute + rm.inScadenza}</span></span>}
                        {rm.interventi > 0 && <span title="Interventi da fare" style={{ display:'inline-flex', alignItems:'center', gap:3, color:'#F57C00', fontWeight:700, fontSize:12 }}><AlertTriangle size={16} />{rm.interventi}</span>}
                        {rm.lavaggio && <span title="Lavaggio da fare" style={{ display:'inline-flex', color:'#1565C0' }}><Droplet size={16} /></span>}
                      </>); })()}
                    </div>
                  </div>
                  <div style={{ textAlign: 'right', flexShrink: 0 }}>
                    {(() => { const rm = riepilogoMezzo(v, maints, ricorrenti, params); const cerchio = (colore, n, pieno) => <span style={{ display:'inline-flex', alignItems:'center', justifyContent:'center', width:22, height:22, borderRadius:'50%', boxSizing:'border-box', background: pieno ? colore : '#FFFFFF', border: `2px solid ${colore}`, color: pieno ? '#FFFFFF' : colore, fontWeight:700, fontSize:11 }}>{n}</span>; return <div style={{ marginBottom: 6 }}>{rm.scadute > 0 ? cerchio('#E53935', rm.scadute, true) : rm.inScadenza > 0 ? cerchio('#F57C00', rm.inScadenza, false) : <span style={{ fontWeight:700, fontSize:12, color:'#1F6B45' }}>OK</span>}</div>; })()}
                  </div>
                  <ChevronRight size={18} color={MEZZI_COLORS.muted} />
                </div>
              </Card>
            );
          })}
        </div>
      </div>
      <FAB onClick={onAdd} label="Veicolo" />
    </>
  );
}

// Officine gia' in memoria: anagrafica tecnici (fornitori/esterni), interventi passati, appuntamenti gomme.
function elencoOfficine(tecnici, manutenzioni, veicoli) {
  const nomi = [
    ...(tecnici || []).filter(t => t.tipo === 'Fornitore' || t.tipo === 'Esterno').map(t => t.nome),
    ...(manutenzioni || []).map(m => m.officina),
    ...(veicoli || []).filter(v => !v.gomme?.officinaUnaTantum).map(v => v.gomme?.officinaCambio),
  ].filter(Boolean).map(x => String(x).trim()).filter(Boolean);
  return [...new Set(nomi)].sort((a, b) => a.localeCompare(b));
}

// Chilometri percorsi da un set: quelli accumulati + quelli dal montaggio ad oggi (se e' montato).
function kmRealiSet(set, kmVeicolo) {
  const base = Number(set?.kmTot || 0);
  if (set?.cerchio !== 'si' || set?.kmMontaggio == null) return base;
  return base + Math.max(0, Number(kmVeicolo || 0) - Number(set.kmMontaggio));
}

// Cambio gomme: il set di scorta diventa il montato, il montato va in scorta con i km accumulati,
// si crea l'intervento nello storico e si chiude l'appuntamento.
function calcolaCambioGomme(vehicle, i, km, app) {
  const g = vehicle.gomme || {};
  const attuale = g.montati || { tipo: 'Estive', cerchio: 'si' };
  const scorta = [...(g.scorta || [])];
  const entrante = scorta[i];
  if (!entrante || !(km > 0)) return null;
  const kmUscente = Number(attuale.kmTot || 0) + Math.max(0, km - Number(attuale.kmMontaggio ?? km));
  const { kmMontaggio: _km, ...attualePulito } = attuale;
  scorta[i] = { ...attualePulito, cerchio: 'no', kmTot: kmUscente };
  const nuovoMontati = { ...entrante, cerchio: 'si', kmTot: Number(entrante.kmTot || 0), kmMontaggio: km };
  const descrizione = `Cambio gomme: montati ${[nuovoMontati.tipo, nuovoMontati.marca, nuovoMontati.modello].filter(Boolean).join(' ')}; usciti ${[attualePulito.tipo, attualePulito.marca, attualePulito.modello].filter(Boolean).join(' ')}`;
  const manutenzione = app
    ? { ...app, data: todayISO(), stato: 'Completato', km, descrizione, appuntamento: null, appuntamento_ora: null }
    : { id: uid(), targa: vehicle.targa, data: todayISO(), tipo: 'Ordinaria', priorita: 'Media', stato: 'Completato', descrizione, officina: '', km, costo: null, note: '' };
  return {
    patch: {
      gomme: { montati: nuovoMontati, scorta, appuntamentoCambio: null, orarioCambio: null, officinaCambio: null, officinaUnaTantum: false },
      km: Math.max(Number(vehicle.km || 0), km),
      km_aggiornato: todayISO(),
    },
    manutenzione,
  };
}

// Scelta dell'officina: menu con quelle gia' in memoria e voce per aggiungerne una nuova.
function OfficinaSelect({ value, onChange, opzioni, onAggiungi }) {
  const [modo, setModo] = useState('select');
  const [bozza, setBozza] = useState('');
  if (modo !== 'select') return (
    <div style={{ display:'flex', gap:6, flex:1, flexDirection:'column' }}>
      <input autoFocus value={bozza} onChange={e => setBozza(e.target.value)} placeholder={modo === 'una' ? 'Nome officina (solo per questo appuntamento)' : 'Nome nuova officina'} style={{ padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
      <div style={{ display:'flex', gap:6 }}>
        <button type="button" onClick={() => { if (bozza.trim()) { if (modo === 'nuova' && onAggiungi) onAggiungi(bozza.trim()); onChange(bozza.trim(), modo === 'una'); } setModo('select'); setBozza(''); }} style={{ flex:1, padding:'7px 10px', borderRadius:8, border:'none', background:MEZZI_COLORS.primary, color:'#fff', fontWeight:700, fontSize:12 }}>OK</button>
        <button type="button" onClick={() => { setModo('select'); setBozza(''); }} style={{ padding:'7px 10px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, background:'#fff', fontSize:12 }}>Annulla</button>
      </div>
    </div>
  );
  return (
    <select value={value || ''} onChange={e => { if (e.target.value === '__nuova__') setModo('nuova'); else if (e.target.value === '__una__') setModo('una'); else onChange(e.target.value, false); }} style={{ flex:1, padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }}>
      <option value="">— officina —</option>
      {(opzioni || []).map(o => <option key={o} value={o}>{o}</option>)}
      {value && !(opzioni || []).includes(value) && <option value={value}>{value}</option>}
      <option value="__nuova__">➕ Aggiungi nuova officina…</option>
      <option value="__una__">✏️ Una volta sola…</option>
    </select>
  );
}

// Eta' del pneumatico dal codice DOT: ultime 4 cifre = settimana (2) e anno (2) di produzione.
const COLORI_VITA = { verde: '#1F6B45', giallo: '#9A6B03', arancione: '#D9782D', rosso: '#B71C1C' };
function etaPneumatico(dot, oggi = new Date()) {
  const m = String(dot || '').match(/(\d{4})$/);
  if (!m) return null;
  const ww = Number(m[1].slice(0, 2));
  const anno = 2000 + Number(m[1].slice(2));
  if (ww < 1 || ww > 53) return null;
  const prod = new Date(anno, 0, 1 + (ww - 1) * 7);
  const anni = (oggi - prod) / (365.25 * 864e5);
  if (!(anni >= 0)) return null;
  const livello = anni >= 10 ? 'rosso' : anni >= 6 ? 'arancione' : anni >= 5 ? 'giallo' : 'verde';
  return { anni, livello, anno, ww };
}
// Barra della vita del pneumatico: 0-10 anni, colorata per livello.
function BarraVita({ dot }) {
  const e = etaPneumatico(dot);
  if (!e) return null;
  const col = COLORI_VITA[e.livello];
  return (
    <div style={{ marginTop:6 }}>
      <div style={{ display:'flex', justifyContent:'space-between', fontSize:11.5, color: MEZZI_COLORS.muted }}>
        <span>Età {e.anni.toFixed(1).replace('.', ',')} anni · prodotto sett. {e.ww}/{e.anno}</span>
        <span style={{ color: col, fontWeight:700 }}>{e.livello === 'rosso' ? 'fine vita' : e.livello}</span>
      </div>
      <div style={{ height:7, borderRadius:999, background:'#EAE7DC', overflow:'hidden', marginTop:3 }}>
        <div style={{ width: `${Math.min(e.anni / 10, 1) * 100}%`, height:'100%', background: col }} />
      </div>
    </div>
  );
}

// Unisce i dati gomme salvati nel database con quelli che arrivano dal salvataggio:
// una copia vecchia della scheda non puo' cancellare un appuntamento o un cambio gia' registrato.
function unisciGomme(attuale, nuova) {
  return { ...(attuale || {}), ...(nuova || {}) };
}

// Cambio stagionale: nasce dalle Scadenze. Un cambio fatto a mano per gomme usurate ha "usurate" nella descrizione.
function isCambioStagionale(m) { return (m.descrizione || '').startsWith('Cambio gomme') && !/usurat/i.test(m.descrizione || ''); }
// Numeri della barra in basso: interventi da realizzare e scadenze da effettuare.
function contaInterventi(maints) {
  return (maints || []).filter(m => STATI_PROGRAMMATI.includes(m.stato) && !(m.descrizione || '').startsWith('Tagliando') && !isCambioStagionale(m)).length;
}
// Kit distribuzione: scadenza per data e per chilometri. Predefinito: 100.000 km o 5 anni, modificabile per mezzo.
function scadenzaDistribuzione(v) {
  const d = v.gomme?.distribuzione;
  if (!d || (!d.data && (d.km == null || d.km === ''))) return null;
  const mesi = Number(d.intervalloMesi) || 60;
  const kmInt = Number(d.intervalloKm) || 100000;
  return {
    dataScad: d.data ? aggiungiMesi(d.data, mesi) : null,
    kmScad: d.km != null && d.km !== '' ? Number(d.km) + kmInt : null,
  };
}
function contaScadenze(vehicles, maints, params) {
  let n = 0;
  (vehicles || []).forEach(v => {
    [v.assicurazione, v.revisione, v.tagliando].forEach(d => { if (d && ['urgent', 'medium'].includes(urgencyOf(daysUntil(d), params))) n++; });
    ['anteriore', 'posteriore'].forEach(l => { const t = (v.gomme?.tergicristalli || {})[l]; if (t?.data && daysUntil(aggiungiMesi(t.data, 12)) <= 0) n++; });
    if (!v.km_aggiornato || (new Date() - new Date(v.km_aggiornato + 'T00:00:00')) / 864e5 > KM_PROMEMORIA_GIORNI) n++;
    const g = v.gomme || {};
    const ignorati = g.avvisiIgnorati || [];
    const insiemi = [];
    if (g.montati) insiemi.push({ key: `montati-${g.montati.dot || 'x'}`, set: g.montati });
    (g.scorta || []).forEach((x, i) => insiemi.push({ key: `scorta${i}-${x.dot || 'x'}`, set: x }));
    insiemi.forEach(st => {
      const e = etaPneumatico(st.set.dot);
      if (e && e.livello === 'rosso' && !ignorati.includes(st.key)) n++;
    });
  });
  n += (maints || []).filter(m => m.stato === 'Programmato' && isCambioStagionale(m) && m.appuntamento).length;
  return n;
}
// Promemoria chilometri: ogni quanti giorni chiedere di aggiornare il chilometraggio di ogni mezzo.
const KM_PROMEMORIA_GIORNI = 30;
// Gruppo di un intervento nello storico: da realizzare, in sospeso (attesa ricambi), realizzato.
function gruppoStato(stato) {
  if (stato === 'Programmato') return 'realizzare';
  if (stato === 'In Attesa Ricambi') return 'sospeso';
  return 'realizzati';
}

// Giri bagni: un giro per nucleo (o piu' nuclei) con giorno previsto; elementi con quantita' e frequenza in mesi.
const BAGNI_T = { primary:'#33594E', muted:'#6E7972', line:'#E2E0D2', surface:'#FFFFFF', ink:'#212823' };
function nuovoUuid() {
  return (typeof crypto !== 'undefined' && crypto.randomUUID) ? crypto.randomUUID() : 'b' + Date.now().toString(36) + Math.random().toString(36).slice(2);
}
// Luoghi di un giro: le camere dei nuclei del giro e i bagni comuni assegnati al giro.
function luoghiDelGiro(giro, luoghi) {
  return (luoghi || []).filter(l => l.tipo === 'Camera'
    ? (l.nuclei || []).some(n => (giro.nuclei || []).includes(n))
    : l.giro_id === giro.id);
}
// Attivita' dell'Agenda: un giro e' dovuto nel suo giorno se ha elementi da controllare.
function attivitaGiriBagni(bagni) {
  const { giri = [], luoghi = [], elementi = [] } = bagni || {};
  return giri.filter(g => g.giorno_previsto).flatMap(g => {
    const ls = luoghiDelGiro(g, luoghi);
    const ids = new Set(ls.map(l => l.id));
    const dovuti = elementi.filter(e => ids.has(e.luogo_id) && (!e.prossima_scadenza || e.prossima_scadenza <= g.giorno_previsto));
    if (!dovuti.length) return [];
    return [{ id: 'giro-' + g.id, titolo: `Giro bagni · ${g.nome}`, cameraZona: `${ls.length} luoghi · ${dovuti.length} elementi da controllare`,
      _source: 'struttura', _kind: 'giro', _date: g.giorno_previsto, priorita: 'Media', link_id: g.id }];
  });
}

// Battistrada in millimetri. Limite di legge 1,6 mm (art. 79 CdS); consigliato 3 mm estive, 4 mm invernali.
function livelloBattistrada(mm, tipo) {
  const n = Number(mm);
  if (mm === '' || mm == null || !Number.isFinite(n)) return null;
  const consigliato = tipo === 'Invernali' ? 4 : 3;
  const livello = n >= consigliato + 1 ? 'verde' : n >= consigliato ? 'giallo' : n >= 2 ? 'arancione' : 'rosso';
  return { livello, color: COLORI_VITA[livello], mm: n, consigliato };
}
// Storico unico del mezzo: interventi, cambi gomme e tagliandi eseguiti, dal piu' recente.
function eventiStorico(vehicle, maints, ricorrenti) {
  const interventi = (maints || []).filter(m => m.targa === vehicle.targa).map(m => ({
    id: m.id, descrizioneOriginale: m.descrizione || '', data: m.data || '', tipo: m.tipo || 'Intervento',
    descrizione: [m.descrizione || '', m.appuntamento ? `appuntamento ${fmtDate(m.appuntamento)}${m.appuntamento_ora ? ' ore ' + m.appuntamento_ora : ''}${m.appuntamento < todayISO() && m.stato === 'Programmato' ? ' · in ritardo' : ''}` : ''].filter(Boolean).join(' · '),
    officina: m.officina || '', km: m.km ?? '', costo: m.costo ?? '', stato: m.stato || '', gruppo: gruppoStato(m.stato),
  }));

  const tagliandi = (ricorrenti || []).filter(r => isTagliando(r) && r.modulo === 'Mezzi').flatMap(r =>
    (r.esecuzioni || []).filter(e => e.completata && e.mezzo === vehicle.id).map(e => ({
      data: (e.completataIl || '').slice(0, 10), tipo: r.tipo || 'Tagliando',
      descrizione: `${r.titolo || 'Tagliando'} · controlli eseguiti da ${e.esecutore || '—'}`,
      officina: '', km: '', costo: '', stato: 'Completato', gruppo: 'realizzati',
    })));
  return [...interventi, ...tagliandi].sort((a, b) => (b.data || '').localeCompare(a.data || ''));
}

// DOT: 4 cifre, settimana (2) e anno (2). Il riferimento del set e' il pneumatico piu' vecchio.
function chiaveDot(dot) {
  const m = String(dot || '').match(/^(\d{2})(\d{2})$/);
  if (!m) return null;
  return (2000 + Number(m[2])) * 100 + Number(m[1]);
}
function datoPiuVecchio(dots) {
  const validi = dots.filter(d => chiaveDot(d) !== null);
  if (!validi.length) return '';
  return validi.reduce((a, b) => (chiaveDot(b) < chiaveDot(a) ? b : a));
}
// Sostituzione usurate: entrano gomme nuove, escono (e vanno smaltite) le vecchie. Set unico con riferimento DOT/battistrada.
function calcolaSostituzione(vehicle, d) {
  const g = vehicle.gomme || {};
  const m = g.montati || { tipo: 'Estive', cerchio: 'si' };
  const quantita = Number(d.quantita) || 0;
  const dotRif = datoPiuVecchio([d.dotRimasti, d.dotNuovi]) || m.dot || '';
  const battVals = [d.battRimasti, d.battNuovi].map(Number).filter(x => Number.isFinite(x) && x > 0);
  const battRif = battVals.length ? Math.min(...battVals) : m.battistrada;
  const marcaDiversa = !!d.marcaNuova && d.marcaNuova !== m.marca;
  const modelloDiverso = !!d.modelloNuovo && d.modelloNuovo !== m.modello;
  const diversi = marcaDiversa || modelloDiverso;
  const misto = diversi || !!m.misto;
  const nota = diversi
    ? `Gomme nuove: ${[d.marcaNuova, d.modelloNuovo].filter(Boolean).join(' ')} · rimaste: ${[m.marca, m.modello].filter(Boolean).join(' ') || 'non indicato'}`
    : (m.notaMisto || '');
  const nuovoMontati = { ...m, dot: dotRif, battistrada: battRif, misto, notaMisto: nota,
    diverse: diversi ? { marca: d.marcaNuova || '', modello: d.modelloNuovo || '', dot: d.dotNuovi || '', misura: '', dataMontaggio: d.data } : m.diverse };
  const smaltite = [...(g.smaltite || []), { data: d.data, quantita, marca: m.marca || '', modello: m.modello || '', dot: m.dot || '', km: Number(d.km) || null }];
  const manutenzione = {
    id: uid(), targa: vehicle.targa, data: d.data, tipo: 'Ordinaria', priorita: 'Media', stato: 'Completato',
    descrizione: `Sostituzione usurate: acquistate ${quantita} gomme${d.marcaNuova ? ' ' + d.marcaNuova : ''}, smaltite ${quantita}`,
    officina: '', km: Number(d.km) || null, costo: null, note: diversi ? 'Treno non uniforme' : '',
  };
  return {
    patch: { gomme: { ...g, montati: nuovoMontati, smaltite }, km: Math.max(Number(vehicle.km || 0), Number(d.km) || 0), km_aggiornato: d.data },
    manutenzione,
  };
}

// Scadenze personalizzate del mezzo: un nome, una data e, se serve, la ripetizione in mesi.
function ScadenzePersonalizzateCard({ vehicle, onSave, puoModificare }) {
  const extra = vehicle.gomme?.scadenzeExtra || [];
  const [nome, setNome] = useState('');
  const [data, setData] = useState('');
  const [ripeti, setRipeti] = useState('');
  const campo = { width:'100%', maxWidth:'100%', minWidth:0, boxSizing:'border-box', padding:'8px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13, background:'#fff' };
  const etichetta = { fontSize:12, color:MEZZI_COLORS.muted, fontWeight:600, marginBottom:3 };
  const aggiungi = () => {
    if (!nome.trim() || !data) return;
    onSave([...extra, { id: nuovoUuid(), nome: nome.trim(), data, ripetiMesi: Number(ripeti) || null }]);
    setNome(''); setData(''); setRipeti('');
  };
  const segnaFatta = (x) => onSave(x.ripetiMesi ? extra.map(y => (y.id === x.id ? { ...y, data: aggiungiMesi(y.data, y.ripetiMesi) } : y)) : extra.filter(y => y.id !== x.id));
  const elimina = (x) => onSave(extra.filter(y => y.id !== x.id));
  return (
    <Card theme={MEZZI_COLORS} style={{ marginBottom: 12 }}>
      <div style={{ fontWeight:800, fontSize:14, marginBottom:6 }}>Scadenze personalizzate</div>
      {extra.length === 0 && <div style={{ fontSize:12.5, color:MEZZI_COLORS.muted }}>Nessuna scadenza personalizzata.</div>}
      {extra.map(x => {
        const g = daysUntil(x.data);
        return (
          <div key={x.id} style={{ borderTop:`1px solid ${MEZZI_COLORS.line}`, padding:'8px 0' }}>
            <div style={{ fontWeight:700, fontSize:13 }}>{x.nome}</div>
            <div style={{ fontSize:12.5, color:MEZZI_COLORS.muted }}>Scade il {fmtDate(x.data)}{x.ripetiMesi ? ` · ripetuta ogni ${x.ripetiMesi} mesi` : ''}{g < 0 ? ' · scaduta' : g <= 45 ? ` · tra ${g} giorni` : ''}</div>
            {puoModificare && (
              <div style={{ display:'flex', gap:8, marginTop:6 }}>
                <button type="button" onClick={() => segnaFatta(x)} style={{ flex:1, padding:8, borderRadius:8, border:'none', background:'#1F6B45', color:'#fff', fontWeight:700, fontSize:12.5 }}>Segna fatta</button>
                <button type="button" onClick={() => elimina(x)} style={{ flex:1, padding:8, borderRadius:8, border:'1.5px solid #B71C1C', background:'#fff', color:'#B71C1C', fontWeight:700, fontSize:12.5 }}>Elimina</button>
              </div>
            )}
          </div>
        );
      })}
      {puoModificare && (
        <div style={{ borderTop:`1px solid ${MEZZI_COLORS.line}`, marginTop:8, paddingTop:10 }}>
          <div style={{ marginBottom:8 }}><div style={etichetta}>Nome della scadenza</div><input value={nome} onChange={e => setNome(e.target.value)} placeholder="es. Controllo pedana alzamento" style={campo} /></div>
          <div style={{ marginBottom:8 }}><div style={etichetta}>Data di scadenza</div><input type="date" value={data} onChange={e => setData(e.target.value)} style={campo} /></div>
          <div style={{ marginBottom:8 }}><div style={etichetta}>Ripeti ogni (mesi, facoltativo)</div><input type="number" min="1" value={ripeti} onChange={e => setRipeti(e.target.value)} placeholder="es. 12" style={campo} /></div>
          <button type="button" disabled={!nome.trim() || !data} onClick={aggiungi} style={{ width:'100%', padding:10, borderRadius:10, border:'none', background: nome.trim() && data ? MEZZI_COLORS.primary : '#B9C4C2', color:'#fff', fontWeight:700 }}>Aggiungi scadenza personalizzata</button>
        </div>
      )}
    </Card>
  );
}

// Checklist mezzi: le 20 voci del controllo periodico. Usate se non c'è una procedura con i passi.
const CHECKLIST_MEZZI_DEFAULT = [
  'CATENE DA NEVE', 'SPRAY ANTIGHIACCIO', 'RASCHIETTO', 'CONTROLLARE PRESENZA LIBRETTO DI CIRCOLAZIONE', 'SCADENZA REVISIONE', 'SCADENZA ASSICURAZIONE',
  'ZTL', 'DISCO ORARIO', 'CARTELLINA "GIORNALE DI BORDO" + BIRO', 'GIUBBOTTO CATARIFRANGENTE', 'TRIANGOLO',
  'PRESENZA EQUIPAGGIAMENTO x SOSTITUZIONE PNEUMATICO DI SCORTA', 'VERIFICA USURA PNEUMATICI', 'PRESENZA PNEUMATICI INVERNALI / 4 STAGIONI',
  'CONTROLLO LUCI (POSIZIONI, ANABBAGLIANTI, ABBAGLIANTI ECC)', 'LUBRIFICARE CARDINI + CILINDRI SERRATURE', 'LIVELLO OLIO MOTORE',
  "Livello PARAFLU'", 'LIVELLO LAVAVETRI', 'VERIFICARE FUNZIONAMENTO RISCALDAMENTO',
];

// Nella checklist del mezzo: olio motore e paraflu hanno il valore; revisione e assicurazione hanno la data (che aggiorna il mezzo); le altre solo la spunta.
function tipoVoceChecklist(testo) {
  const t = testo || '';
  if (/olio.*motore|paraflu/i.test(t)) return 'valore';
  if (/scadenza.*revisione/i.test(t)) return 'revisione';
  if (/scadenza.*assicurazione/i.test(t)) return 'assicurazione';
  return 'spunta';
}
// Campo del valore sotto ogni voce: si salva quando si esce dal campo.
// Suggerimento nel campo valore: per olio motore e paraflu si indicano i ml rabboccati.
function suggerimentoValore(testo) {
  return /olio.*motore|paraflu/i.test(testo || '') ? '(ml rabboccati)' : 'Valore (es. 1,5 L, 2,2 bar)';
}
function ValoreVoce({ valore, onSalva, theme, placeholder, chiave }) {
  const [v, setV] = useBozza(chiave || 'valore-generico', valore || '');
  return (
    <input value={v} onChange={e => setV(e.target.value)} onBlur={() => { if (v.trim() !== (valore || '')) onSalva(v.trim()); }}
      placeholder={placeholder || 'Valore (es. 1,5 L, 2,2 bar)'}
      style={{ width:'calc(100% - 30px)', marginLeft:30, marginTop:6, boxSizing:'border-box', padding:'7px 9px', borderRadius:8, border:`1.5px solid ${theme.line}`, fontSize:13, background:'#fff', minWidth:0 }} />
  );
}

// Bottone Smaltisci: il primo tocco chiede la conferma, il secondo registra lo smaltimento.
function SmaltisciBottone({ onConferma, label }) {
  const [chiedi, setChiedi] = useState(false);
  return chiedi ? (
    <div style={{ display:'flex', gap:8, marginTop:8 }}>
      <button type="button" onClick={() => setChiedi(false)} style={{ flex:1, padding:8, borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, background:'#fff', fontWeight:600 }}>Annulla</button>
      <button type="button" onClick={onConferma} style={{ flex:1, padding:8, borderRadius:8, border:'none', background:'#B71C1C', color:'#fff', fontWeight:700 }}>Conferma smaltimento</button>
    </div>
  ) : (
    <button type="button" onClick={() => setChiedi(true)} style={{ marginTop:8, width:'100%', padding:9, borderRadius:10, border:'1.5px solid #B71C1C', background:'#fff', color:'#B71C1C', fontWeight:700 }}>{label || 'Smaltisci'}</button>
  );
}
// Inizio obbligo per il set da acquistare: invernali dal 15 novembre, estivi dal 15 aprile (modificabili qui).
const OBBLIGO_PNEUMATICI = { invernali: { giorno: 15, mese: 11 }, estivi: { giorno: 15, mese: 4 } };
function prossimoObbligo(set, oggi = new Date()) {
  const { giorno, mese } = OBBLIGO_PNEUMATICI[set];
  const base = new Date(oggi.getFullYear(), oggi.getMonth(), oggi.getDate());
  let d = new Date(base.getFullYear(), mese - 1, giorno);
  if (d < base) d = new Date(base.getFullYear() + 1, mese - 1, giorno);
  return d.toISOString().slice(0, 10);
}
// Priorità dell'avviso "Da acquistare": alta (rosso) entro 45 giorni o oltre la data, media (giallo) entro 90, bassa (verde) oltre.
function prioritaAcquisto(vehicle, oggi = new Date()) {
  const g = vehicle.gomme || {};
  const periodo = periodoGomma(g.montati?.tipo);
  const opposto = periodo === 'estive' ? 'invernali' : periodo === 'invernali' ? 'estive' : null;
  const haOpposto = (g.scorta || []).some(x => periodoGomma(x.tipo) === opposto);
  let set = null;
  if (g.daAcquistare) set = g.daAcquistare === 'estivi' ? 'estivi' : 'invernali';
  else if (opposto && !haOpposto) set = opposto === 'estive' ? 'estivi' : 'invernali';
  if (!set) return null;
  const scadenza = prossimoObbligo(set, oggi);
  const base = new Date(oggi.getFullYear(), oggi.getMonth(), oggi.getDate());
  const giorni = Math.round((new Date(scadenza + 'T00:00:00') - base) / 864e5);
  const priorita = giorni <= 45 ? 'alta' : giorni <= 90 ? 'media' : 'bassa';
  const colori = { alta: ['#FDECEA', '#B71C1C'], media: ['#FBF1DC', '#8A5A00'], bassa: ['#E7F3EC', '#1F6B45'] }[priorita];
  return { set, scadenza, giorni, priorita, colori };
}
// Storico degli pneumatici smaltiti, e il set da acquistare quando manca la scorta per l'altro periodo.
function periodoGomma(t) { return /estiv/i.test(t || '') ? 'estive' : /invern/i.test(t || '') ? 'invernali' : null; }
function GommeExtraCard({ vehicle, onSave, puoModificare }) {
  const g = vehicle.gomme || {};
  const smaltite = g.smaltite || [];
  const pr = prioritaAcquisto(vehicle);
  const campo = { width:'100%', maxWidth:'100%', minWidth:0, boxSizing:'border-box', padding:'8px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13, background:'#fff' };
  return (
    <Card theme={MEZZI_COLORS} style={{ marginBottom: 12 }}>
      <div style={{ fontWeight:800, fontSize:14, marginBottom:8 }}>Da acquistare</div>
      {puoModificare ? (
        <select value={g.daAcquistare || ''} onChange={e => onSave({ daAcquistare: e.target.value || null })} style={campo}>
          <option value="">Nessuno</option>
          <option value="estivi">Set estivo</option>
          <option value="invernali">Set invernale</option>
        </select>
      ) : <div style={{ fontSize:13 }}>{g.daAcquistare ? `Set ${g.daAcquistare === 'estivi' ? 'estivo' : 'invernale'}` : 'Nessuno'}</div>}
      {pr && (
        <div style={{ marginTop:8, padding:'8px 10px', borderRadius:8, background: pr.colori[0], color: pr.colori[1], fontSize:12.5, fontWeight:700 }}>
          Set {pr.set === 'estivi' ? 'estivo' : 'invernale'} da acquistare · obbligo dal {fmtDate(pr.scadenza)} · {pr.giorni < 0 ? 'obbligo in corso' : pr.giorni === 0 ? 'oggi' : `mancano ${pr.giorni} giorni`}
        </div>
      )}
      <div style={{ borderTop:`1px solid ${MEZZI_COLORS.line}`, marginTop:12, paddingTop:10 }}>
        <div style={{ fontWeight:800, fontSize:14, marginBottom:6 }}>Storico pneumatici smaltiti</div>
        {smaltite.length === 0 && <div style={{ fontSize:12.5, color:MEZZI_COLORS.muted }}>Nessuno smaltimento registrato.</div>}
        {[...smaltite].reverse().map((x, i) => (
          <div key={x.id || i} style={{ fontSize:12.5, padding:'5px 0', borderTop: i ? `1px solid ${MEZZI_COLORS.line}` : 'none' }}>
            {x.data ? fmtDate(x.data) : '—'} · {x.quantita} {x.tipo || ''} {[x.marca, x.modello].filter(Boolean).join(' ')}{x.misura ? ' · ' + x.misura : ''} · DOT {x.dot || '—'}{x.km != null ? ' · ' + Number(x.km).toLocaleString('it-IT') + ' km' : ''}{x.motivo ? ' · ' + x.motivo : ''}
          </div>
        ))}
      </div>
    </Card>
  );
}

// Procedura del tagliandino per i mezzi (la stessa usata nelle Scadenze).
function procTagliandoMezzi(ricorrenti) {
  return (ricorrenti || []).find(r => (r.tipo === 'Tagliandino interno' || /checklist/i.test(r.titolo || '')) && r.modulo === 'Mezzi') || null;
}
// Check trimestrale nella scheda: la checklist completa (stessi dati delle Scadenze) e lo storico.
function TagliandinoScheda({ vehicle, proc, tagliandi, onSalva, onSalvaCampoVeicolo, inizialmenteAperto }) {
  const [aperto, setAperto] = useState(!!inizialmenteAperto);
  const [modifica, setModifica] = useState(null);
  const lista = tagliandi || [];
  const bozzaDi = (x) => ({ id: x.id, data: x.data || '', km: x.km ?? '', olio: x.olioMl ?? '', para: x.paraMl ?? '', problemi: x.problemi || '', riparazioni: x.riparazioni || '', note: x.note || '' });
  const confermaModifica = () => {
    if (!proc || !modifica) return;
    const esec = (proc.esecuzioni || []).filter(e => e.mezzo === vehicle.id);
    const voci = (proc.passi || '').split('\n').map(l => l.replace(/^\s*\d+[.)]\s*/, '').trim()).filter(Boolean);
    const iOlio = voci.findIndex(x => /olio.*motore/i.test(x));
    const iPara = voci.findIndex(x => /paraflu/i.test(x));
    const nuova = esec.map(e => {
      if (e.id !== modifica.id) return e;
      const valori = { ...(e.valori || {}) };
      if (iOlio >= 0) valori[iOlio] = modifica.olio === '' ? '' : `${modifica.olio} ml`;
      if (iPara >= 0) valori[iPara] = modifica.para === '' ? '' : `${modifica.para} ml`;
      return { ...e, data: modifica.data || e.data, km: modifica.km === '' ? null : Number(modifica.km), problemi: modifica.problemi || null, riparazioni: modifica.riparazioni || null, note: modifica.note || null, valori };
    });
    onSalva && onSalva(proc, vehicle.id, nuova);
    if (modifica.km !== '' && onSalvaCampoVeicolo) onSalvaCampoVeicolo({ km: Math.max(Number(vehicle.km || 0), Number(modifica.km) || 0), km_aggiornato: todayISO() });
    setModifica(null);
  };
  return (
    <Card theme={MEZZI_COLORS} style={{ marginBottom: 12 }}>
      <button type="button" onClick={() => setAperto(!aperto)} style={{ width:'100%', display:'flex', justifyContent:'space-between', alignItems:'center', background:'none', border:'none', padding:0, cursor:'pointer', fontWeight:800, fontSize:14, color:MEZZI_COLORS.ink, marginBottom: aperto ? 6 : 0 }}>
        <span>Check trimestrale{lista.length ? ` · ${lista.length} registrati` : ''}</span>
        <span style={{ fontSize:12, color:MEZZI_COLORS.muted }}>{aperto ? '▲ chiudi' : '▼ apri'}</span>
      </button>
      {aperto && !proc && <div style={{ fontSize:12.5, color:MEZZI_COLORS.muted }}>Non c'è la procedura "Tagliandino interno" per i mezzi: creala in Procedure.</div>}
      {aperto && proc && (
        <div style={{ marginTop:8 }}>
          <ChecklistPassi steps={proc.passi} esecuzioni={(proc.esecuzioni || []).filter(e => e.mezzo === vehicle.id)} extra={{ mezzo: vehicle.id }} mostraDataKm vehicle={vehicle}
            onSalvaCampoVeicolo={onSalvaCampoVeicolo} onSalva={(nuova) => onSalva && onSalva(proc, vehicle.id, nuova)} />
        </div>
      )}
      {aperto && lista.length > 0 && (
        <div style={{ marginTop:10 }}>
          <div style={{ fontWeight:700, fontSize:12.5, color:MEZZI_COLORS.muted, marginBottom:4 }}>Storico</div>
          {lista.slice(0, 6).map(x => (
            <div key={x.id || x.data} style={{ borderTop:`1px solid ${MEZZI_COLORS.line}`, padding:'6px 0', fontSize:12.5 }}>
              {modifica && modifica.id === x.id ? (
                <>
                  <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:6, marginBottom:6 }}>
                    <label style={{ fontSize:12 }}>Data<input type="date" value={modifica.data} onChange={e => setModifica({ ...modifica, data: e.target.value })} style={{ ...inputStyle, width:'100%' }} /></label>
                    <label style={{ fontSize:12 }}>Km<input type="number" value={modifica.km} onChange={e => setModifica({ ...modifica, km: e.target.value })} style={{ ...inputStyle, width:'100%' }} /></label>
                    <label style={{ fontSize:12 }}>Olio (ml)<input type="number" value={modifica.olio} onChange={e => setModifica({ ...modifica, olio: e.target.value })} style={{ ...inputStyle, width:'100%' }} /></label>
                    <label style={{ fontSize:12 }}>Paraflu (ml)<input type="number" value={modifica.para} onChange={e => setModifica({ ...modifica, para: e.target.value })} style={{ ...inputStyle, width:'100%' }} /></label>
                  </div>
                  <label style={{ fontSize:12, display:'block', marginBottom:4 }}>Problemi rilevati<input type="text" value={modifica.problemi} onChange={e => setModifica({ ...modifica, problemi: e.target.value })} style={{ ...inputStyle, width:'100%' }} /></label>
                  <label style={{ fontSize:12, display:'block', marginBottom:4 }}>Riparazioni effettuate<input type="text" value={modifica.riparazioni} onChange={e => setModifica({ ...modifica, riparazioni: e.target.value })} style={{ ...inputStyle, width:'100%' }} /></label>
                  <label style={{ fontSize:12, display:'block', marginBottom:4 }}>Note<input type="text" value={modifica.note} onChange={e => setModifica({ ...modifica, note: e.target.value })} style={{ ...inputStyle, width:'100%' }} /></label>
                  <div style={{ display:'flex', gap:14, marginTop:6 }}>
                    <button type="button" onClick={confermaModifica} style={{ background:'none', border:'none', color:MEZZI_COLORS.primary, fontWeight:700, fontSize:12.5, padding:0, cursor:'pointer' }}>Conferma modifica</button>
                    <button type="button" onClick={() => setModifica(null)} style={{ background:'none', border:'none', color:MEZZI_COLORS.muted, fontSize:12.5, padding:0, cursor:'pointer' }}>Annulla</button>
                  </div>
                </>
              ) : (
                <>
                  <div style={{ fontWeight:700 }}>{fmtDate(x.data)}{x.km != null ? ` · ${Number(x.km).toLocaleString('it-IT')} km` : ''}{x.fonte === 'manuale' ? ' · manuale' : ''}</div>
                  <div style={{ color:MEZZI_COLORS.muted }}>Olio {x.olioMl ?? 0} ml · paraflu {x.paraMl ?? 0} ml</div>
                  {x.problemi && <div>Problemi: {x.problemi}</div>}
                  {x.riparazioni && <div>Riparazioni: {x.riparazioni}</div>}
                  {x.note && <div>Note: {x.note}</div>}
                  {!x.problemi && x.guasti && <div>Problemi: {x.guasti}</div>}
                  {x.fonte === 'checklist' && proc && <button type="button" onClick={() => setModifica(bozzaDi(x))} style={{ marginTop:4, background:'none', border:'none', color:MEZZI_COLORS.primary, fontWeight:700, fontSize:12.5, padding:0, cursor:'pointer' }}>Modifica</button>}
                </>
              )}
            </div>
          ))}
        </div>
      )}
    </Card>
  );
}

// Tergicristalli: anteriore e posteriore, con tipo, marca, modello e data di montaggio. Sostituzione annuale.
function TergicristalliCard({ vehicle, onSave, puoModificare }) {
  const t = vehicle.gomme?.tergicristalli || {};
  const [modifica, setModifica] = useState(false);
  const [bozza, setBozza] = useState(t);
  const lati = [['anteriore', 'Anteriore'], ['posteriore', 'Posteriore']];
  const campo = { width:'100%', boxSizing:'border-box', padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 };
  return (
    <Card theme={MEZZI_COLORS} style={{ marginBottom: 12 }}>
      <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', marginBottom:6 }}>
        <div style={{ fontWeight:800, fontSize:14 }}>Tergicristalli</div>
        {puoModificare && <button type="button" onClick={() => { setBozza(t); setModifica(!modifica); }} style={{ background:'none', border:'none', color:MEZZI_COLORS.primary, fontWeight:700, fontSize:12.5, cursor:'pointer' }}>{modifica ? 'Chiudi' : 'Modifica'}</button>}
      </div>
      {lati.map(([k, l]) => {
        const x = t[k] || {};
        const scad = x.data ? aggiungiMesi(x.data, 12) : null;
        const giorni = scad ? daysUntil(scad) : null;
        return (
          <div key={k} style={{ borderTop:`1px solid ${MEZZI_COLORS.line}`, padding:'8px 0' }}>
            <div style={{ fontWeight:700, fontSize:13 }}>{l}</div>
            <div style={{ fontSize:13 }}>{[x.tipo, x.marca, x.modello].filter(Boolean).join(' · ') || '—'}</div>
            <div style={{ fontSize:12.5, color:MEZZI_COLORS.muted }}>Montati il {x.data ? fmtDate(x.data) : '—'}{scad ? ` · da sostituire dal ${fmtDate(scad)}` : ''}</div>
            {giorni !== null && giorni <= 0 && <div style={{ marginTop:4, fontSize:12, fontWeight:700, color:'#B71C1C' }}>Da sostituire</div>}
          </div>
        );
      })}
      {modifica && (
        <div style={{ marginTop:8 }}>
          {lati.map(([k, l]) => {
            const x = bozza[k] || {};
            const set = (patch) => setBozza(b => ({ ...b, [k]: { ...(b[k] || {}), ...patch } }));
            return (
              <div key={k} style={{ marginBottom:10 }}>
                <div style={{ fontWeight:700, fontSize:12.5, marginBottom:4 }}>{l}</div>
                <select value={x.tipo || 'Piatto'} onChange={e => set({ tipo: e.target.value })} style={campo}><option>Piatto</option><option>Tradizionale</option><option>Ibrido</option></select>
                <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:8, marginTop:6 }}>
                  <input placeholder="Marca" value={x.marca || ''} onChange={e => set({ marca: e.target.value })} style={campo} />
                  <input placeholder="Modello" value={x.modello || ''} onChange={e => set({ modello: e.target.value })} style={campo} />
                </div>
                <input type="date" value={x.data || ''} onChange={e => set({ data: e.target.value })} style={{ ...campo, marginTop:6 }} />
              </div>
            );
          })}
          <button type="button" onClick={() => { onSave(bozza); setModifica(false); }} style={{ width:'100%', padding:10, borderRadius:10, border:'none', background:MEZZI_COLORS.primary, color:'#fff', fontWeight:700 }}>Salva tergicristalli</button>
        </div>
      )}
    </Card>
  );
}

// Prenotazione del tagliando dalla scheda Scadenze: data, ora, officina; poi si segna come eseguito.
function PannelloTagliando({ vehicle, prenotato, onPrenota, onCancella, onEsegui, officine, onAggiungiOfficina }) {
  const [data, setData] = useState(prenotato?.appuntamento || '');
  const [ora, setOra] = useState(prenotato?.appuntamento_ora || '');
  const [officina, setOfficina] = useState(prenotato?.officina || '');
  const [km, setKm] = useState(String(vehicle.km ?? ''));
  const campo = { width:'100%', maxWidth:'100%', minWidth:0, boxSizing:'border-box', padding:'8px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13, background:'#fff' };
  const etichetta = { fontSize:12, color:MEZZI_COLORS.muted, fontWeight:600, marginBottom:3 };
  return (
    <div onClick={(e) => e.stopPropagation()} style={{ marginTop:10, borderTop:`1px solid ${MEZZI_COLORS.line}`, paddingTop:10 }}>
      <div style={{ fontWeight:700, fontSize:13, marginBottom:8 }}>{prenotato ? 'Tagliando prenotato' : 'Prenota il tagliando'}</div>
      <div style={{ marginBottom:8 }}><div style={etichetta}>Data appuntamento</div><input type="date" value={data} onChange={e => setData(e.target.value)} style={campo} /></div>
      <div style={{ marginBottom:8 }}><div style={etichetta}>Ora</div><input type="time" value={ora} onChange={e => setOra(e.target.value)} style={campo} /></div>
      <div style={{ marginBottom:8 }}><div style={etichetta}>Officina</div><SelettoreConAggiunta valore={officina} opzioni={officine || []} onChange={setOfficina} onAggiungi={onAggiungiOfficina} placeholder="Nuova officina…" /></div>
      <button type="button" disabled={!data} onClick={() => onPrenota(data, ora, officina)} style={{ width:'100%', padding:10, borderRadius:10, border:'none', background: data ? MEZZI_COLORS.primary : '#B9C4C2', color:'#fff', fontWeight:700, marginBottom:8 }}>{prenotato ? 'Salva prenotazione' : 'Prenota'}</button>
      {prenotato && (
        <div style={{ borderTop:`1px dashed ${MEZZI_COLORS.line}`, paddingTop:8 }}>
          <div style={etichetta}>Chilometri alla data del tagliando</div>
          <input type="number" min="0" value={km} onChange={e => setKm(e.target.value)} style={{ ...campo, marginBottom:8 }} />
          <button type="button" onClick={() => onEsegui(km)} style={{ width:'100%', padding:10, borderRadius:10, border:'none', background:'#1F6B45', color:'#fff', fontWeight:700, marginBottom:8 }}>Segna tagliando eseguito</button>
          <button type="button" onClick={onCancella} style={{ width:'100%', padding:9, borderRadius:10, border:'1.5px solid #B71C1C', background:'#fff', color:'#B71C1C', fontWeight:700 }}>Cancella prenotazione</button>
        </div>
      )}
    </div>
  );
}

// Pneumatici: tipo, marca, modello, battistrada (mm) e se sono montati su cerchio.
const TIPI_PNEUMATICI = ['Invernali', 'Estive', 'Quattro stagioni', 'All season'];
function GommeForm({ vehicle, onSave, onCancel }) {
  const g = vehicle.gomme || {};
  const [montati, setMontati] = useState({ tipo: 'Estive', marca: '', modello: '', battistrada: '', cerchio: 'si', ...(g.montati || {}) });
  const [scorta, setScorta] = useState(g.scorta || []);
  const campi = (obj, setObj) => (
    <>
      <PROC_Field label="Tipo"><select style={procInputStyle} value={obj.tipo || ''} onChange={e => setObj({ ...obj, tipo: e.target.value })}>{TIPI_PNEUMATICI.map(t => <option key={t}>{t}</option>)}</select></PROC_Field>
      <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:10 }}>
        <PROC_Field label="Marca"><input style={procInputStyle} value={obj.marca || ''} onChange={e => setObj({ ...obj, marca: e.target.value })} /></PROC_Field>
        <PROC_Field label="Modello"><input style={procInputStyle} value={obj.modello || ''} onChange={e => setObj({ ...obj, modello: e.target.value })} /></PROC_Field>
      </div>
      <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:10 }}>
        <PROC_Field label="Codice DOT (4 cifre) · del pneumatico più vecchio del set"><input maxLength={4} placeholder="es. 2415" style={procInputStyle} value={obj.dot || ''} onChange={e => setObj({ ...obj, dot: e.target.value.replace(/\D/g, '') })} /></PROC_Field>
        <PROC_Field label="Misura (adattata, se diversa dal libretto)"><input style={procInputStyle} value={obj.misura || ''} onChange={e => setObj({ ...obj, misura: e.target.value })} placeholder="Es. 185/60 R15" /></PROC_Field>
        <PROC_Field label="Su cerchio"><select style={procInputStyle} value={obj.cerchio || 'si'} onChange={e => setObj({ ...obj, cerchio: e.target.value })}><option value="si">Sì</option><option value="no">No</option></select></PROC_Field>
      </div>
    </>
  );
  return (
    <div style={{ position:'fixed', inset:0, background:'rgba(0,0,0,.45)', zIndex:60, display:'flex', alignItems:'flex-end', justifyContent:'center' }}>
      <div style={{ background: MEZZI_COLORS.surface, width:'100%', maxWidth:480, maxHeight:'90vh', overflowY:'auto', borderRadius:'18px 18px 0 0', padding:16 }}>
        <div style={{ fontFamily:"'Archivo', sans-serif", fontWeight:800, fontSize:17, marginBottom:12 }}>Pneumatici · {vehicle.targa}</div>
        <SectionLabel theme={MEZZI_COLORS}>Montati</SectionLabel>
        <Card theme={MEZZI_COLORS} style={{ marginBottom:12 }}>
          {campi(montati, setMontati)}
          <div style={{ marginTop:8 }}>
            <div style={{ fontSize:12, color:MEZZI_COLORS.muted, fontWeight:600, marginBottom:3 }}>Data di montaggio del treno</div>
            <input type="date" value={montati.dataMontaggio || ''} onChange={e => setMontati({ ...montati, dataMontaggio: e.target.value })} style={{ width:'100%', boxSizing:'border-box', padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
          </div>
          <div style={{ marginTop:8 }}>
            <div style={{ fontSize:12, color:MEZZI_COLORS.muted, fontWeight:600, marginBottom:3 }}>Chilometri al montaggio del treno</div>
            <input type="number" min="0" value={montati.kmMontaggio ?? ''} onChange={e => setMontati({ ...montati, kmMontaggio: e.target.value === '' ? null : Number(e.target.value) })} placeholder="es. 170000" style={{ width:'100%', boxSizing:'border-box', padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
          </div>
          <label style={{ display:'flex', gap:8, alignItems:'center', fontSize:13, marginTop:6 }}>
            <input type="checkbox" checked={!!montati.misto} onChange={e => setMontati({ ...montati, misto: e.target.checked })} />Treno non uniforme (NB)
          </label>
          {montati.misto && (() => {
            const dv = montati.diverse || {};
            const setDv = (patch) => setMontati({ ...montati, diverse: { ...(montati.diverse || {}), ...patch } });
            const etichetta = { fontSize:12, color:'#6E7972', fontWeight:600, marginBottom:3 };
            const campo = { width:'100%', maxWidth:'100%', minWidth:0, boxSizing:'border-box', padding:'8px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13, background:'#fff' };
            return (
              <div style={{ marginTop:8, padding:10, borderRadius:8, background:'#FDECEA', boxSizing:'border-box', maxWidth:'100%', overflow:'hidden' }}>
                <div style={{ fontWeight:700, fontSize:12.5, color:'#B71C1C', marginBottom:8 }}>Gomme diverse (treno non uniforme)</div>
                <div style={{ marginBottom:8 }}><div style={etichetta}>Marca</div><input value={dv.marca || ''} onChange={e => setDv({ marca: e.target.value })} style={campo} /></div>
                <div style={{ marginBottom:8 }}><div style={etichetta}>Modello</div><input value={dv.modello || ''} onChange={e => setDv({ modello: e.target.value })} style={campo} /></div>
                <div style={{ marginBottom:8 }}><div style={etichetta}>Misura</div><input value={dv.misura || ''} onChange={e => setDv({ misura: e.target.value })} style={campo} /></div>
                <div style={{ marginBottom:8 }}><div style={etichetta}>DOT (4 cifre)</div><input maxLength={4} value={dv.dot || ''} onChange={e => setDv({ dot: e.target.value.replace(/\D/g, '') })} style={campo} /></div>
                <div style={{ marginBottom:8 }}><div style={etichetta}>Chilometri al montaggio</div><input type="number" min="0" value={dv.kmMontaggio ?? ''} onChange={e => setDv({ kmMontaggio: e.target.value === '' ? null : Number(e.target.value) })} style={campo} /></div>
                <div style={{ marginBottom:8 }}><div style={etichetta}>Data di montaggio</div><input type="date" value={dv.dataMontaggio || ''} onChange={e => setDv({ dataMontaggio: e.target.value })} style={campo} /></div>
                <div><div style={etichetta}>Nota (facoltativa)</div><input value={montati.notaMisto || ''} onChange={e => setMontati({ ...montati, notaMisto: e.target.value })} style={campo} /></div>
              </div>
            );
          })()}
        </Card>
        <SectionLabel theme={MEZZI_COLORS}>Scorta</SectionLabel>
        {scorta.map((x, i) => (
          <Card key={i} theme={MEZZI_COLORS} style={{ marginBottom:10 }}>
            {campi(x, (nuovo) => setScorta(p => p.map((y, idx) => idx === i ? nuovo : y)))}
            <button type="button" onClick={() => setScorta(p => p.filter((_, idx) => idx !== i))} style={{ background:'none', border:'none', color:MEZZI_COLORS.danger, fontWeight:700, fontSize:13 }}>Rimuovi dalla scorta</button>
          </Card>
        ))}
        <button type="button" onClick={() => setScorta(p => [...p, { tipo: 'Estive', marca: '', modello: '', battistrada: '', cerchio: 'no' }])} style={{ width:'100%', background:MEZZI_COLORS.bg, border:`1.5px dashed ${MEZZI_COLORS.line}`, borderRadius:10, padding:11, fontWeight:700, fontSize:13, color:MEZZI_COLORS.primary, marginBottom:14 }}>+ Aggiungi pneumatico di scorta</button>
        <div style={{ display:'flex', gap:8 }}>
          <button type="button" onClick={onCancel} style={{ flex:1, padding:12, borderRadius:10, border:`1.5px solid ${MEZZI_COLORS.line}`, background:'#fff', fontWeight:600 }}>Annulla</button>
          <button type="button" onClick={() => onSave({ gomme: { montati, scorta } })} style={{ flex:1, padding:12, borderRadius:10, border:'none', background:MEZZI_COLORS.primary, color:'#fff', fontWeight:700 }}>Salva pneumatici</button>
        </div>
      </div>
    </div>
  );
}

// Form della sostituzione usurate: gomme nuove al posto di quelle consumate, con i DOT e i battistrada di riferimento.
function SostituzioneForm({ vehicle, onSave, onCancel }) {
  const [quantita, setQuantita] = useState('2');
  const [dotRimasti, setDotRimasti] = useState('');
  const [battRimasti, setBattRimasti] = useState('');
  const [dotNuovi, setDotNuovi] = useState('');
  const [battNuovi, setBattNuovi] = useState('');
  const [marcaNuova, setMarcaNuova] = useState('');
  const [modelloNuovo, setModelloNuovo] = useState('');
  const [data, setData] = useState(todayISO());
  const [km, setKm] = useState(String(vehicle.km ?? ''));
  const valido = Number(quantita) > 0 && chiaveDot(dotNuovi) !== null;
  const campo = { width:'100%', boxSizing:'border-box', padding:'8px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 };
  const etichetta = { fontSize:12, color:MEZZI_COLORS.muted, fontWeight:600, marginTop:8, marginBottom:3 };
  return (
    <div style={{ position:'fixed', inset:0, background:'rgba(0,0,0,.45)', zIndex:60, display:'flex', alignItems:'flex-end', justifyContent:'center' }}>
      <div style={{ background: MEZZI_COLORS.surface, width:'100%', maxWidth:480, maxHeight:'90vh', overflowY:'auto', borderRadius:'18px 18px 0 0', padding:16 }}>
        <div style={{ fontFamily:"'Archivo', sans-serif", fontWeight:800, fontSize:17 }}>Sostituzione usurate · {vehicle.targa}</div>
        <div style={etichetta}>Quante gomme sostituite</div>
        <select value={quantita} onChange={e => setQuantita(e.target.value)} style={campo}><option value="1">1</option><option value="2">2</option><option value="3">3</option><option value="4">4</option></select>
        <div style={etichetta}>Gomme rimaste sul mezzo: DOT del più vecchio (4 cifre)</div>
        <input value={dotRimasti} onChange={e => setDotRimasti(e.target.value.replace(/\D/g, '').slice(0, 4))} placeholder="es. 1519" style={campo} />
        <div style={etichetta}>Gomme nuove: DOT (4 cifre)</div>
        <input value={dotNuovi} onChange={e => setDotNuovi(e.target.value.replace(/\D/g, '').slice(0, 4))} placeholder="es. 2624" style={campo} />
        <div style={etichetta}>Gomme nuove: marca</div>
        <input value={marcaNuova} onChange={e => setMarcaNuova(e.target.value)} style={campo} />
        <div style={etichetta}>Gomme nuove: modello</div>
        <input value={modelloNuovo} onChange={e => setModelloNuovo(e.target.value)} style={campo} />
        <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:10 }}>
          <div><div style={etichetta}>Data</div><input type="date" value={data} onChange={e => setData(e.target.value)} style={campo} /></div>
          <div><div style={etichetta}>Chilometri</div><input type="number" value={km} onChange={e => setKm(e.target.value)} style={campo} /></div>
        </div>
        <div style={{ fontSize:12, color:MEZZI_COLORS.muted, marginTop:10 }}>Le gomme vecchie risultano smaltite e restano nel registro. Il DOT di riferimento è il più vecchio tra quelli presenti.</div>
        <div style={{ display:'flex', gap:8, marginTop:14 }}>
          <button type="button" onClick={onCancel} style={{ flex:1, padding:12, borderRadius:10, border:`1.5px solid ${MEZZI_COLORS.line}`, background:'#fff', fontWeight:600 }}>Annulla</button>
          <button type="button" disabled={!valido} onClick={() => onSave(calcolaSostituzione(vehicle, { quantita, dotRimasti, battRimasti, dotNuovi, battNuovi, marcaNuova, modelloNuovo, data, km }))} style={{ flex:1, padding:12, borderRadius:10, border:'none', background: valido ? '#1F6B45' : '#B9C4C2', color:'#fff', fontWeight:700 }}>Registra sostituzione</button>
        </div>
      </div>
    </div>
  );
}

// Scheda del mezzo in PDF: documento impaginato, da salvare o stampare dalla finestra di stampa.
function generaSchedaHtml(vehicle, eventi) {
  const e = (x) => escapeHtml(x == null ? '' : String(x));
  const dataIt = (x) => (x ? fmtDate(x) : '—');
  const riga = (k, v) => `<tr><th>${e(k)}</th><td>${e(v || '—')}</td></tr>`;
  const g = vehicle.gomme || {};
  const m = g.montati || {};
  const etaM = etaPneumatico(m.dot);
  const tergi = g.tergicristalli || {};
  const scadTergi = (lato) => (tergi[lato]?.data ? `${[tergi[lato].tipo, tergi[lato].marca, tergi[lato].modello].filter(Boolean).join(' · ')} · da sostituire dal ${dataIt(aggiungiMesi(tergi[lato].data, 12))}` : '—');
  const scorta = (g.scorta || []).map(x => {
    const eta = etaPneumatico(x.dot);
    return `<tr><td>${e(x.tipo)}</td><td>${e([x.marca, x.modello].filter(Boolean).join(' '))}</td><td>${e(x.misura || g.misura || '—')}</td><td>${e(x.dot || '—')}${eta ? ' · ' + e(eta.anni.toFixed(1)) + ' anni' : ''}</td><td>${x.cerchio === 'si' ? 'sì' : 'no'}</td><td>${e(Math.round(kmRealiSet(x, vehicle.km)).toLocaleString('it-IT'))} km</td></tr>`;
  }).join('') || '<tr><td colspan="7">Nessun pneumatico di scorta</td></tr>';
  const smaltite = (g.smaltite || []).map(x => `<tr><td>${e(dataIt(x.data))}</td><td>${e(x.quantita)}</td><td>${e([x.marca, x.modello].filter(Boolean).join(' '))}</td><td>${e(x.dot || '—')}</td></tr>`).join('') || '<tr><td colspan="4">Nessuna gomma smaltita</td></tr>';
  return `<!DOCTYPE html><html lang="it"><head><meta charset="UTF-8"><title>Scheda ${e(vehicle.targa)}</title><style>
    @page { size: A4; margin: 14mm; }
    body { font-family: Arial, Helvetica, sans-serif; color:#1B2A2E; font-size: 11pt; }
    h1 { font-size: 20pt; margin: 0; } h2 { font-size: 13pt; margin: 18px 0 6px; color:#25454F; border-bottom: 1.5px solid #25454F; padding-bottom: 3px; }
    .sub { color:#6E7972; margin-bottom: 8px; }
    table { width:100%; border-collapse: collapse; font-size: 10pt; }
    th, td { text-align:left; padding: 5px 6px; border-bottom: 1px solid #d8dfe2; vertical-align: top; }
    th.h { background:#25454F; color:#fff; }
    .nb { margin-top:8px; padding:6px 9px; background:#FDECEA; color:#B71C1C; font-weight:bold; border-radius:4px; }
    .piede { margin-top: 18px; font-size: 9pt; color:#6E7972; }
  </style></head><body>
    <h1>${e(vehicle.targa)} · ${e([vehicle.marca, vehicle.modello].filter(Boolean).join(' '))}</h1>
    <div class="sub">Scheda del mezzo · aggiornata al ${e(fmtDate(todayISO()))}</div>
    <h2>Dati generali</h2>
    <table>${riga('Anno', vehicle.anno)}${riga('Chilometri attuali', vehicle.km != null ? Number(vehicle.km).toLocaleString('it-IT') + ' km' : '')}${riga('Carburante', vehicle.carburante)}${riga('Colore', vehicle.colore)}${riga('Misura pneumatici (libretto)', g.misura)}${riga('Olio motore', vehicle.olio_motore)}</table>
    <h2>Scadenze</h2>
    <table>${riga('Assicurazione', dataIt(vehicle.assicurazione))}${riga('Revisione', dataIt(vehicle.revisione))}${riga('Tagliando', dataIt(vehicle.tagliando))}${riga('Tergicristalli anteriore', scadTergi('anteriore'))}${riga('Tergicristalli posteriore', scadTergi('posteriore'))}</table>
    <h2>Pneumatici montati</h2>
    <table>${riga('Tipo', m.tipo)}${riga('Marca e modello', [m.marca, m.modello].filter(Boolean).join(' '))}${riga('Misura', m.misura || g.misura)}${riga('DOT e età', m.dot ? m.dot + (etaM ? ' · ' + etaM.anni.toFixed(1) + ' anni' : '') : '—')}${riga('Su cerchio', m.cerchio === 'si' ? 'sì' : 'no')}${riga('Chilometri percorsi', Math.round(kmRealiSet(m, vehicle.km)).toLocaleString('it-IT') + ' km')}</table>
    ${m.misto ? `<div class="nb">NB: treno non uniforme${m.notaMisto ? ' · ' + e(m.notaMisto) : ''}</div>` : ''}
    <h2>Pneumatici di scorta</h2>
    <table><tr class="h"><th class="h">Tipo</th><th class="h">Marca e modello</th><th class="h">Misura</th><th class="h">DOT</th><th class="h">Su cerchio</th><th class="h">Km</th></tr>${scorta}</table>
    <h2>Gomme smaltite</h2>
    <table><tr><th>Data</th><th>Quantità</th><th>Marca e modello</th><th>DOT</th></tr>${smaltite}</table>
    <div class="piede">Il Melo · scheda generata dall'app per la manutenzione.</div>
  </body></html>`;
}

// Storico del mezzo in PDF separato: interventi divisi in da realizzare, in sospeso e realizzati.
function generaStoricoHtml(vehicle, eventi) {
  const e = (x) => escapeHtml(x == null ? '' : String(x));
  const gruppi = [['realizzare', 'Da realizzare'], ['sospeso', 'In sospeso'], ['realizzati', 'Realizzati']];
  const sezioni = gruppi.map(([k, l]) => {
    const lista = eventi.filter(x => x.gruppo === k);
    const righe = lista.map(x => `<tr><td>${e(x.data ? fmtDate(x.data) : '—')}</td><td>${e(x.tipo)}</td><td>${e(x.descrizione)}</td><td>${e(x.officina || '—')}</td><td>${x.km !== '' && x.km != null ? e(Number(x.km).toLocaleString('it-IT')) : '—'}</td><td>${e(x.stato)}</td></tr>`).join('') || '<tr><td colspan="6">Nessun intervento</td></tr>';
    return `<h2>${e(l)} (${lista.length})</h2><table><tr><th>Data</th><th>Tipo</th><th>Descrizione</th><th>Officina</th><th>Km</th><th>Stato</th></tr>${righe}</table>`;
  }).join('');
  return `<!DOCTYPE html><html lang="it"><head><meta charset="UTF-8"><title>Storico ${e(vehicle.targa)}</title><style>
    @page { size: A4 landscape; margin: 12mm; }
    body { font-family: Arial, Helvetica, sans-serif; color:#1B2A2E; font-size: 10.5pt; }
    h1 { font-size: 18pt; margin: 0; } h2 { font-size: 12.5pt; margin: 16px 0 6px; color:#25454F; border-bottom: 1.5px solid #25454F; padding-bottom: 3px; }
    .sub { color:#6E7972; margin-bottom: 6px; }
    table { width:100%; border-collapse: collapse; font-size: 9.5pt; }
    th, td { text-align:left; padding: 5px 6px; border-bottom: 1px solid #d8dfe2; vertical-align: top; }
    th { background:#25454F; color:#fff; }
  </style></head><body>
    <h1>Storico · ${e(vehicle.targa)} · ${e([vehicle.marca, vehicle.modello].filter(Boolean).join(' '))}</h1>
    <div class="sub">Aggiornato al ${e(fmtDate(todayISO()))}</div>
    ${sezioni}
  </body></html>`;
}

const DOC_BUCKET = 'documenti-mezzi';
const DOC_TIPI = { assicurazione: 'Assicurazione', revisione: 'Revisione', tagliando: 'Tagliando' };
// Nome file chiaro: TARGA_Tipo_AAAA-MM-GG_n.estensione
function nomeFileDocumento(targa, tipo, data, nomeOriginale) {
  const ext = (nomeOriginale.split('.').pop() || 'pdf').toLowerCase().replace(/[^a-z0-9]/g, '') || 'pdf';
  const t = String(targa || 'senza-targa').replace(/[^A-Za-z0-9]/g, '');
  const d = data || 'senza-data';
  return `${t}_${DOC_TIPI[tipo] || tipo}_${d}_${Date.now()}.${ext}`;
}
function SezioneDocumentiMezzo({ vehicle }) {
  const [docs, setDocs] = useState([]);
  const [tipo, setTipo] = useState('revisione');
  const [dataRif, setDataRif] = useState(todayISO());
  const [occupato, setOccupato] = useState(false);
  const [msg, setMsg] = useState('');
  const carica = async () => {
    const { data } = await supabase.from('documenti_mezzi').select('*').eq('targa', vehicle.targa).order('data_riferimento', { ascending: false });
    setDocs(data || []);
  };
  useEffect(() => { if (vehicle && vehicle.targa) carica(); }, [vehicle && vehicle.targa]);
  const caricaFile = async (e) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = '';
    if (!file) return;
    if (!/^(application\/pdf|image\/)/.test(file.type)) { setMsg('Carica un PDF o una foto.'); return; }
    setOccupato(true); setMsg('');
    const nome = nomeFileDocumento(vehicle.targa, tipo, dataRif, file.name);
    const { error: e1 } = await supabase.storage.from(DOC_BUCKET).upload(nome, file, { contentType: file.type });
    if (e1) { setOccupato(false); setMsg('Errore: ' + e1.message); return; }
    const { error: e2 } = await supabase.from('documenti_mezzi').insert({ targa: vehicle.targa, tipo, data_riferimento: dataRif || null, nome_file: nome, percorso: nome });
    setOccupato(false);
    if (e2) { setMsg('Errore: ' + e2.message); return; }
    setMsg('Documento caricato.'); carica();
  };
  const apri = async (d) => {
    const { data, error } = await supabase.storage.from(DOC_BUCKET).createSignedUrl(d.percorso, 3600);
    if (error || !data) { setMsg('Impossibile aprire il documento.'); return; }
    window.open(data.signedUrl, '_blank');
  };
  const elimina = async (d) => {
    if (!window.confirm('Eliminare questo documento?')) return;
    await supabase.storage.from(DOC_BUCKET).remove([d.percorso]);
    await supabase.from('documenti_mezzi').delete().eq('id', d.id);
    carica();
  };
  const scaricaTutti = async () => {
    if (docs.length === 0) return;
    setOccupato(true); setMsg('Preparo lo zip…');
    const files = [];
    for (const d of docs) {
      const { data } = await supabase.storage.from(DOC_BUCKET).download(d.percorso);
      if (data) files.push({ name: d.nome_file, data: new Uint8Array(await data.arrayBuffer()) });
    }
    const zip = creaZip(files);
    const blob = new Blob([zip], { type: 'application/zip' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = `documenti_${String(vehicle.targa || 'mezzo').replace(/[^A-Za-z0-9]/g, '')}.zip`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setOccupato(false); setMsg(`Scaricati ${files.length} documenti.`);
  };
  return (
    <div style={{ marginBottom: 14 }}>
      <SectionLabel theme={MEZZI_COLORS}>Documenti del mezzo</SectionLabel>
      <Card theme={MEZZI_COLORS}>
        {msg && <div style={{ fontSize:12.5, marginBottom:8 }}>{msg}</div>}
        <div style={{ display:'flex', gap:8, flexWrap:'wrap', marginBottom:10 }}>
          <select value={tipo} onChange={e => setTipo(e.target.value)} style={{ flex:1, minWidth:120, padding:'8px 10px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:14 }}>
            {Object.entries(DOC_TIPI).map(([k, l]) => <option key={k} value={k}>{l}</option>)}
          </select>
          <input type="date" value={dataRif} onChange={e => setDataRif(e.target.value)} style={{ flex:1, minWidth:120, padding:'8px 10px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:14 }} />
        </div>
        <div style={{ display:'flex', gap:8, marginBottom:10 }}>
          <label style={{ flex:1, textAlign:'center', padding:9, borderRadius:10, background:'#1F6B45', color:'#fff', fontWeight:700, fontSize:12.5, cursor: occupato ? 'wait' : 'pointer' }}>
            + Carica PDF o foto
            <input type="file" accept="application/pdf,image/*" onChange={caricaFile} disabled={occupato} style={{ display:'none' }} />
          </label>
          <button type="button" onClick={scaricaTutti} disabled={occupato || docs.length === 0} style={{ flex:1, padding:9, borderRadius:10, border:'none', background:'#F3E9D9', color:'#8A5A00', fontWeight:700, fontSize:12.5, opacity: docs.length === 0 ? 0.5 : 1 }}>Scarica tutti (zip)</button>
        </div>
        {docs.length === 0 && <div style={{ fontSize:13, color: MEZZI_COLORS.muted }}>Nessun documento caricato.</div>}
        {docs.map(d => (
          <div key={d.id} style={{ borderTop:`1px solid ${MEZZI_COLORS.line}`, padding:'8px 0', fontSize:13 }}>
            <div style={{ fontWeight:700 }}>{DOC_TIPI[d.tipo] || d.tipo}{d.data_riferimento ? ` · ${fmtDate(d.data_riferimento)}` : ''}</div>
            <div style={{ fontSize:12, color: MEZZI_COLORS.muted, wordBreak:'break-all' }}>{d.nome_file}</div>
            <div style={{ display:'flex', gap:8, marginTop:6 }}>
              <button type="button" onClick={() => apri(d)} style={{ padding:'6px 12px', borderRadius:8, border:'none', background:'#E8EEF5', color:'#1E4D73', fontWeight:700, fontSize:12 }}>Apri</button>
              <button type="button" onClick={() => elimina(d)} style={{ padding:'6px 12px', borderRadius:8, border:'1.5px solid #B71C1C', background:'#fff', color:'#B71C1C', fontWeight:700, fontSize:12 }}>Elimina</button>
            </div>
          </div>
        ))}
      </Card>
    </div>
  );
}

function VeicoloDetail({ vehicle, maints, onModificaIntervento, params, onBack, onEdit, onDelete, onSaveGomme, ricorrenti, apriCambio, vociTrim, onSalvaTagliando }) {
  const [modifica, setModifica] = useState(null);
  const [bozza, setBozza] = useState({});
  const apriModifica = (m) => { setModifica(m); setBozza({ data: m.data || '', km: m.km ?? '', costo: m.costo ?? '', officina: m.officina || '', descrizione: m.descrizioneOriginale || '' }); };
  const salvaModifica = async () => {
    const patch = { data: bozza.data || modifica.data, km: bozza.km === '' || bozza.km == null ? null : Number(bozza.km), costo: bozza.costo === '' || bozza.costo == null ? null : Number(bozza.costo), officina: bozza.officina || '', descrizione: bozza.descrizione || '' };
    const errore = await onModificaIntervento(modifica.id, patch);
    if (errore) { alert(errore); return; }
    setModifica(null);
  };
  const [editGomme, setEditGomme] = useState(false);
  const [sostOpen, setSostOpen] = useState(false);
  // Smaltisce un set (montato o di scorta): data di oggi, 4 gomme, dati copiati dal set; il set esce dalla scheda.
  const smaltisci = (set, indice) => {
    const g = vehicle.gomme || {};
    const voce = { id: nuovoUuid(), data: todayISO(), quantita: 4, tipo: set.tipo || '', marca: set.marca || '', modello: set.modello || '', misura: set.misura || g.misura || '', dot: set.dot || '', km: Number(vehicle.km) || null, motivo: null };
    const scorta = indice == null ? (g.scorta || []) : (g.scorta || []).filter((_, k) => k !== indice);
    const montati = indice == null ? {} : g.montati;
    onSaveGomme && onSaveGomme(vehicle, { gomme: { ...g, montati, scorta, smaltite: [...(g.smaltite || []), voce] } });
  };
  const [tabStorico, setTabStorico] = useState('realizzare');
  const [cambioIdx, setCambioIdx] = useState(null);
  const [kmCambio, setKmCambio] = useState('');
  const [erroreCambio, setErroreCambio] = useState('');
  useEffect(() => { if (apriCambio && (vehicle.gomme?.scorta || []).length) { setCambioIdx(0); setKmCambio(String(vehicle.km ?? '')); setErroreCambio(''); } }, [apriCambio]);
  const puoScrivereGomme = usePermessi().isAdmin;
  // Cambio gomme con i chilometri del momento: calcolo condiviso, poi storico e veicolo si aggiornano insieme.
  const eseguiCambio = (i) => {
    const km = Number(kmCambio);
    const app = (maints || []).find(m => m.targa === vehicle.targa && (m.descrizione || '').startsWith('Cambio gomme') && m.stato === 'Programmato');
    const risultato = calcolaCambioGomme(vehicle, i, km, app);
    if (!risultato) { setErroreCambio('Inserisci i chilometri attuali del mezzo.'); return; }
    setCambioIdx(null);
    setErroreCambio('');
    onSaveGomme && onSaveGomme(vehicle, risultato.patch, risultato.manutenzione);
  };
  const { isAdmin } = usePermessi();
  const puoScrivere = isAdmin;
  const puoEliminare = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const deadlines = [
    ['Assicurazione', vehicle.assicurazione], ['Revisione', vehicle.revisione], ['Tagliando', vehicle.tagliando],
    ...(vehicle.gomme?.scadenzeExtra || []).filter(x => x.data).map(x => [x.nome, x.data]),
  ].filter(([, d]) => d);
  const own = maints.filter(m => m.targa === vehicle.targa).sort((a, b) => (b.data || '').localeCompare(a.data || ''));
  const totale = own.reduce((s, m) => s + (Number(m.costo) || 0) * 1.22, 0);
  const storicoTutto = eventiStorico(vehicle, maints, ricorrenti);
  const storico = storicoTutto.filter(e => e.gruppo === tabStorico);
  const apriPdf = (html) => {
    const w = window.open('', '_blank', 'width=900,height=800');
    if (!w) return;
    w.document.open(); w.document.write(html); w.document.close();
    w.onload = () => { w.focus(); w.print(); };
    setTimeout(() => { try { w.focus(); w.print(); } catch (err) {} }, 500);
  };
  const stampaScheda = () => apriPdf(generaSchedaHtml(vehicle, storicoTutto));
  const stampaStoricoPdf = () => apriPdf(generaStoricoHtml(vehicle, storicoTutto));
  const esportaStorico = () => {
    const righe = storico.map(e => ({ Data: fmtDate(e.data), Tipo: e.tipo, Descrizione: e.descrizione, Officina: e.officina, Km: e.km, Costo: e.costo, Stato: e.stato }));
    if (!righe.length) return;
    const ws = XLSX.utils.json_to_sheet(righe);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Storico');
    XLSX.writeFile(wb, `Storico ${vehicle.targa || 'mezzo'}.xlsx`);
  };
  const stampaStorico = () => {
    if (!storico.length) return;
    const corpo = storico.map(e => `<tr><td>${escapeHtml(fmtDate(e.data))}</td><td>${escapeHtml(e.tipo)}</td><td>${escapeHtml(e.descrizione)}</td><td>${escapeHtml(e.officina)}</td><td>${escapeHtml(e.km)}</td><td>${escapeHtml(e.stato)}</td></tr>`).join('');
    const html = `<!DOCTYPE html><html lang="it"><head><meta charset="UTF-8"><title>Storico ${escapeHtml(vehicle.targa)}</title><style>body{font-family:Arial,Helvetica,sans-serif;color:#1B2A2E;padding:16mm}h1{font-size:18pt;margin:0 0 4mm}table{width:100%;border-collapse:collapse;font-size:10.5pt}th{background:#25454F;color:#fff;text-align:left;padding:6px}td{border-bottom:1px solid #d8dfe2;padding:7px 6px;vertical-align:top}@page{size:A4 landscape;margin:12mm}</style></head><body><h1>Storico ${escapeHtml(vehicle.marca)} ${escapeHtml(vehicle.modello)} · ${escapeHtml(vehicle.targa)}</h1><table><thead><tr><th>Data</th><th>Tipo</th><th>Descrizione</th><th>Officina</th><th>Km</th><th>Stato</th></tr></thead><tbody>${corpo}</tbody></table></body></html>`;
    const w = window.open('', '_blank', 'width=1000,height=800');
    if (!w) return;
    w.document.open(); w.document.write(html); w.document.close();
    w.onload = () => { w.focus(); w.print(); };
    setTimeout(() => { try { w.focus(); w.print(); } catch (e) {} }, 500);
  };
  const alertGomma = alertGomme(vehicle.gomme?.montati?.tipo || '');

  return (
    <>
      <TopBar theme={MEZZI_COLORS} title={`${vehicle.marca} ${vehicle.modello}`} subtitle={vehicle.tipo} onBack={onBack} />
      <div style={{ padding: 14 }}>
        {alertGomma && (
          <div style={{
            display: 'flex', alignItems: 'center', gap: 10, padding: '12px 14px', borderRadius: 12, marginBottom: 12,
            background: alertGomma.livello === 'rosso' ? '#F7DCD9' : alertGomma.livello === 'arancione' ? '#FDE7CC' : '#FDF3D0',
            border: `1.5px solid ${alertGomma.livello === 'rosso' ? '#E8A09A' : alertGomma.livello === 'arancione' ? '#F57C00' : '#F0D060'}`,
          }}>
            <AlertTriangle size={18} color={alertGomma.livello === 'rosso' ? '#A3352A' : alertGomma.livello === 'arancione' ? '#B35400' : '#8A6000'} style={{ flexShrink: 0 }} />
            <div>
              <div style={{ fontWeight: 700, fontSize: 13.5, color: alertGomma.livello === 'rosso' ? '#A3352A' : alertGomma.livello === 'arancione' ? '#B35400' : '#6B4A00' }}>
                {alertGomma.testo.toUpperCase()}
              </div>
              <div style={{ fontSize: 11.5, color: alertGomma.livello === 'rosso' ? '#C0504A' : alertGomma.livello === 'arancione' ? '#B35400' : '#8A6A00', marginTop: 2 }}>
                {alertGomma.livello === 'giallo' ? 'Periodo consigliato' : 'Periodo scaduto — cambio urgente'}
              </div>
            </div>
          </div>
        )}

        {(() => { const pz = problemiMezzo(vehicle, maints, ricorrenti, params); if (!pz.problemi.length && !pz.lavaggio) return null; const rossi = pz.problemi.some(p => p.colore === 'rosso'); return (
        <div style={{ marginBottom:12, padding:'10px 12px', borderRadius:12, border:`1.5px solid ${rossi ? '#E53935' : '#F57C00'}`, background: rossi ? '#FDECEA' : '#FFF3E0' }}>
          {pz.problemi.length > 0 && <div style={{ display:'flex', alignItems:'center', gap:6, fontWeight:800, color: rossi ? '#B71C1C' : '#8A5A00' }}><AlertTriangle size={18} />Attenzione</div>}
          {pz.problemi.map((p, i) => <div key={i} style={{ fontSize:13, marginTop:4, fontWeight: p.colore === 'rosso' ? 700 : 500, color: p.colore === 'rosso' ? '#B71C1C' : '#8A5A00' }}>{p.testo}</div>)}
          {pz.lavaggio && <div style={{ display:'flex', alignItems:'center', gap:6, fontSize:13, marginTop:6, color:'#1565C0', fontWeight:600 }}><Droplet size={16} />Lavaggio da fare</div>}
        </div>
      ); })()}
      <Card theme={MEZZI_COLORS} style={{ marginBottom: 12 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12 }}>
            <Plate targa={vehicle.targa} />
            {puoScrivere && (
              <div style={{ display: 'flex', gap: 8 }}>
                <button onClick={() => onEdit(vehicle)} style={{ border: `1.5px solid ${MEZZI_COLORS.line}`, background: '#fff', borderRadius: 9, padding: '7px 12px', fontSize: 13, fontWeight: 600, color: MEZZI_COLORS.primary }}>Modifica</button>
                {puoEliminare && (
                  <button onClick={() => setConfermaElimina(true)} style={{ border: `1.5px solid ${MEZZI_COLORS.line}`, background: '#fff', borderRadius: 9, padding: '7px 9px' }}><Trash2 size={15} color={MEZZI_COLORS.danger} /></button>
                )}
              </div>
            )}
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, fontSize: 13.5 }}>
            <InfoRow theme={MEZZI_COLORS} icon={Gauge} label="Km attuali" value={fmtKm(vehicle.km)} />
            <InfoRow theme={MEZZI_COLORS} icon={Fuel} label="Carburante" value={vehicle.carburante || '—'} />
            <InfoRow theme={MEZZI_COLORS} icon={Palette} label="Colore" value={vehicle.colore || '—'} />
            <InfoRow theme={MEZZI_COLORS} icon={Car} label="Anno" value={vehicle.anno || '—'} />
            <InfoRow theme={MEZZI_COLORS} icon={Car} label="Misura pneumatici" value={vehicle.gomme?.misura || '—'} />
            <InfoRow theme={MEZZI_COLORS} icon={Car} label="Olio motore" value={vehicle.olio_motore || '—'} />
<InfoRow theme={MEZZI_COLORS} icon={Car} label="Ultimo cambio batteria" value={vehicle.data_cambio_batteria ? fmtDate(vehicle.data_cambio_batteria) : '—'} />
<InfoRow theme={MEZZI_COLORS} icon={Car} label="Dotazione di scorta" value={vehicle.dotazione_scorta || '—'} />
<InfoRow theme={MEZZI_COLORS} icon={Droplet} label="Paraflu" value={vehicle.paraflu ? <span style={{ background: vehicle.paraflu === 'Blu' ? '#1565C0' : '#E53935', color: '#FFFFFF', borderRadius: 6, padding: '1px 8px', fontWeight: 700 }}>{vehicle.paraflu}</span> : '—'} />
          </div>
          {vehicle.note && (
            <div style={{ marginTop: 10, paddingTop: 10, borderTop: `1px solid ${MEZZI_COLORS.line}`, display: 'flex', gap: 7, fontSize: 13, color: MEZZI_COLORS.muted }}>
              <StickyNote size={14} style={{ marginTop: 1, flexShrink: 0 }} /> {vehicle.note}
            </div>
          )}
        </Card>
      <TergicristalliCard vehicle={vehicle} puoModificare={puoScrivereGomme} onSave={(tergi) => onSaveGomme && onSaveGomme(vehicle, { gomme: { ...(vehicle.gomme || {}), tergicristalli: tergi } })} />

        <SectionLabel theme={MEZZI_COLORS}>Pneumatici montati e di scorta</SectionLabel>
        <Card theme={MEZZI_COLORS} style={{ marginBottom: 12 }}>
          {(() => { const m = vehicle.gomme?.montati || {}; return (<>
            <div style={{ padding:'2px 0' }}>
              <div style={{ fontSize:12, color:MEZZI_COLORS.muted, fontWeight:600, letterSpacing:'.04em', textTransform:'uppercase' }}>Montati</div>
              <div style={{ fontWeight:800, fontSize:15, marginTop:2, color:'#212823' }}>{m.tipo || '—'}</div>
              <div style={{ fontSize:13.5, marginTop:1 }}>{[m.marca, m.modello].filter(Boolean).join(' ') || '—'}</div>
              <div style={{ fontSize:13, color:MEZZI_COLORS.muted, marginTop:1 }}>Misura {m.misura || vehicle.gomme?.misura || '—'}</div>
            {m.misto && <div style={{ marginTop:6, padding:'6px 9px', borderRadius:8, background:'#FDECEA', color:'#B71C1C', fontSize:12.5, fontWeight:700 }}>NB: treno non uniforme{m.notaMisto ? ' · ' + m.notaMisto : ''}</div>}
            {m.dataMontaggio && <div style={{ fontSize:12.5, color:MEZZI_COLORS.muted, marginTop:2 }}>Treno montato il {fmtDate(m.dataMontaggio)} · {Math.max(0, Math.round((new Date() - new Date(m.dataMontaggio + 'T00:00:00')) / (30.44 * 864e5)))} mesi di utilizzo</div>}
            {m.kmMontaggio != null && m.kmMontaggio !== '' && <div style={{ fontSize:12.5, color:MEZZI_COLORS.muted, marginTop:2 }}>Montato a {Number(m.kmMontaggio).toLocaleString('it-IT')} km</div>}
            {m.misto && m.diverse && <div style={{ fontSize:12.5, marginTop:4 }}>Gomme diverse: {[m.diverse.marca, m.diverse.modello].filter(Boolean).join(' ') || '—'} · {m.diverse.misura || '—'} · DOT {m.diverse.dot || '—'}{m.diverse.dataMontaggio ? ' · montate il ' + fmtDate(m.diverse.dataMontaggio) : ''}{m.diverse.kmMontaggio != null && m.diverse.kmMontaggio !== '' ? ' · a ' + Number(m.diverse.kmMontaggio).toLocaleString('it-IT') + ' km' : ''}</div>}
            </div>
            <InfoRow theme={MEZZI_COLORS} icon={Car} label="Su cerchio" value={m.cerchio === 'si' ? 'Sì' : m.cerchio === 'no' ? 'No' : '—'} />
            <BarraVita dot={m.dot} />
          </>); })()}
          {puoScrivereGomme && vehicle.gomme?.montati?.tipo && <SmaltisciBottone label="Smaltisci set montato" onConferma={() => smaltisci(vehicle.gomme.montati, null)} />}
          <div style={{ fontSize:12.5, fontWeight:700, marginTop:10 }}>Scorta ({(vehicle.gomme?.scorta || []).length})</div>
          {(vehicle.gomme?.scorta || []).map((x, i) => (
            <div key={i} style={{ fontSize:12.5, color:MEZZI_COLORS.muted, marginTop:4 }}>
              <div style={{ fontWeight:700, fontSize:13.5, color:'#212823' }}>{x.tipo || '—'}</div>
              <div style={{ fontSize:13 }}>{[x.marca, x.modello].filter(Boolean).join(' ') || '—'}</div>
              <div style={{ fontSize:12.5, color:MEZZI_COLORS.muted }}>Misura {x.misura || vehicle.gomme?.misura || '—'}</div>
              <BarraVita dot={x.dot} />
              {puoScrivereGomme && cambioIdx !== i && (
                <button type="button" onClick={() => { setCambioIdx(i); setKmCambio(String(vehicle.km ?? '')); setErroreCambio(''); }} style={{ marginLeft:8, background:'none', border:`1.5px solid ${MEZZI_COLORS.line}`, borderRadius:8, padding:'2px 8px', fontWeight:700, fontSize:11.5, color:MEZZI_COLORS.primary }}>Cambio stagionale</button>
              )}
              {cambioIdx === i && (
                <div style={{ marginTop:6, padding:8, borderRadius:10, background:MEZZI_COLORS.bg }}>
                  <div style={{ fontWeight:700, color:MEZZI_COLORS.ink, marginBottom:6 }}>Confermi il cambio? Il montato andrà in scorta senza cerchio.</div>
                  <div style={{ display:'flex', gap:8, alignItems:'center', marginBottom:6 }}>
                    <span style={{ fontSize:12.5, fontWeight:600, color:MEZZI_COLORS.muted }}>Chilometri attuali</span>
                    <input type="number" min="0" value={kmCambio} onChange={e => setKmCambio(e.target.value)} style={{ flex:1, padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
                  </div>
                  {erroreCambio && <div style={{ fontSize:12, color:MEZZI_COLORS.danger, marginBottom:6 }}>{erroreCambio}</div>}
                  <div style={{ display:'flex', gap:8 }}>
                    <button type="button" onClick={() => setCambioIdx(null)} style={{ flex:1, padding:8, borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, background:'#fff', fontWeight:600 }}>Annulla</button>
                    <button type="button" onClick={() => eseguiCambio(i)} style={{ flex:1, padding:8, borderRadius:8, border:'none', background:MEZZI_COLORS.primary, color:'#fff', fontWeight:700 }}>Sì, cambia</button>
                  </div>
                </div>
              )}
              {puoScrivereGomme && <SmaltisciBottone onConferma={() => smaltisci(x, i)} />}
            </div>
          ))}
          <button type="button" onClick={() => setEditGomme(true)} style={{ width:'100%', marginTop:12, background:MEZZI_COLORS.primary, color:'#fff', border:'none', borderRadius:10, padding:11, fontWeight:700, fontSize:13 }}>Modifica pneumatici</button>
          <button type="button" onClick={() => setSostOpen(true)} style={{ width:'100%', marginTop:8, background:'#fff', color:MEZZI_COLORS.primary, border:`1.5px solid ${MEZZI_COLORS.primary}`, borderRadius:10, padding:11, fontWeight:700, fontSize:13 }}>Sostituzione usurate</button>
        </Card>
        {sostOpen && <SostituzioneForm vehicle={vehicle} onCancel={() => setSostOpen(false)} onSave={(r) => { setSostOpen(false); onSaveGomme && onSaveGomme(vehicle, r.patch, r.manutenzione); }} />}
        <GommeExtraCard vehicle={vehicle} puoModificare={puoScrivereGomme} onSave={(patch) => onSaveGomme && onSaveGomme(vehicle, { gomme: { ...(vehicle.gomme || {}), ...patch } })} />
<AdBlueCard vehicle={vehicle} puoModificare={puoScrivereGomme} onSave={(nuovo) => onSaveGomme && onSaveGomme(vehicle, { gomme: { ...(vehicle.gomme || {}), adblue: nuovo } })} />
        {editGomme && <GommeForm vehicle={vehicle} onCancel={() => setEditGomme(false)} onSave={(patch) => { setEditGomme(false); onSaveGomme && onSaveGomme(vehicle, patch); }} />}

        {deadlines.length > 0 && (
          <>
            <SectionLabel theme={MEZZI_COLORS}>Scadenze</SectionLabel>
            <Card theme={MEZZI_COLORS} style={{ marginBottom: 12 }}>
              {deadlines.map(([label, d], i) => {
                const days = daysUntil(d);
                const u = urgencyOf(days, params);
                return (
                  <div key={label} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '9px 0', borderTop: i ? `1px solid ${MEZZI_COLORS.line}` : 'none' }}>
                    <span style={{ fontSize: 13.5, fontWeight: 600 }}>{label}</span>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                      <span style={{ fontSize: 13, color: MEZZI_COLORS.muted }}>{fmtDate(d)}</span>
                      <Pill style={URGENCY_STYLE[u]}>{days < 0 ? `scaduta` : `${days}gg`}</Pill>
                    </div>
                  </div>
                );
              })}
            </Card>
          </>
        )}

        <div style={{ marginBottom: 14 }}>
        <TagliandinoScheda vehicle={vehicle} proc={procTagliandoMezzi(ricorrenti)} tagliandi={tagliandiDi(vehicle, ricorrenti)} onSalva={onSalvaTagliando} onSalvaCampoVeicolo={(patch) => onSaveGomme && onSaveGomme(vehicle, patch)} />
      </div>
      <SezioneDocumentiMezzo vehicle={vehicle} />
      <SectionLabel theme={MEZZI_COLORS}>Interventi del mezzo · {fmtEuro(totale)}</SectionLabel>
        <div style={{ display:'flex', background:'#F2EEF8', borderRadius:999, padding:3, marginBottom:10 }}>
          {[['realizzare', 'Da realizzare'], ['sospeso', 'In sospeso'], ['realizzati', 'Realizzati']].map(([k, l]) => (
            <button key={k} type="button" onClick={() => setTabStorico(k)} style={{ flex:1, border:'none', borderRadius:999, padding:'6px 4px', fontSize:12, fontWeight:700, cursor:'pointer', background: tabStorico === k ? MEZZI_COLORS.primary : 'transparent', color: tabStorico === k ? '#fff' : MEZZI_COLORS.primary }}>{l} ({storicoTutto.filter(e => e.gruppo === k).length})</button>
          ))}
        </div>
        <div style={{ display:'flex', gap:8, marginBottom:8 }}>
          <button type="button" onClick={stampaScheda} style={{ flex:1, padding:9, borderRadius:10, border:'none', background:'#F3E9D9', color:'#8A5A00', fontWeight:700, fontSize:12.5 }}>Scheda mezzo PDF</button>
          <button type="button" onClick={stampaStoricoPdf} style={{ flex:1, padding:9, borderRadius:10, border:'none', background:'#F3E9D9', color:'#8A5A00', fontWeight:700, fontSize:12.5 }}>Storico PDF</button>
          <button type="button" onClick={esportaStorico} style={{ flex:1, padding:9, borderRadius:10, border:'none', background:'#E7F4EC', color:'#1F6B45', fontWeight:700, fontSize:12.5 }}>Esporta Excel</button>
          <button type="button" onClick={stampaStorico} style={{ flex:1, padding:9, borderRadius:10, border:'none', background:'#E8EEF5', color:'#1E4D73', fontWeight:700, fontSize:12.5 }}>Stampa</button>
        </div>
        {modifica && (
          <Card theme={MEZZI_COLORS}>
            <div style={{ fontWeight:700, marginBottom:8 }}>Modifica intervento</div>
            {[['data','Data','date'],['km','Chilometri','number'],['costo','Costo (€, IVA esclusa)','number'],['officina','Officina','text'],['descrizione','Descrizione','text']].map(([k,l,t]) => (
              <label key={k} style={{ display:'block', fontSize:12, color: MEZZI_COLORS.muted, marginBottom:8 }}>{l}
                <input type={t} value={bozza[k] ?? ''} onChange={e => setBozza({ ...bozza, [k]: e.target.value })} style={{ width:'100%', marginTop:4, padding:'8px 10px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:14, boxSizing:'border-box' }} />
              </label>
            ))}
            <div style={{ display:'flex', gap:8 }}>
              <button type="button" onClick={salvaModifica} style={{ flex:1, padding:9, borderRadius:10, border:'none', background:'#1F6B45', color:'#fff', fontWeight:700 }}>Salva modifiche</button>
              <button type="button" onClick={() => setModifica(null)} style={{ flex:1, padding:9, borderRadius:10, border:`1.5px solid ${MEZZI_COLORS.line}`, background:'#fff', fontWeight:600 }}>Annulla</button>
            </div>
          </Card>
        )}
        {storico.length === 0 && <Empty theme={MEZZI_COLORS} icon={Wrench} text="Nessun intervento in questa scheda." />}
        <div style={{ display:'flex', flexDirection:'column', gap:8 }}>
          {storico.map((m, i) => (
            <Card theme={MEZZI_COLORS} key={i} onClick={m.id && onModificaIntervento ? () => apriModifica(m) : undefined}>
              <div style={{ display:'flex', justifyContent:'space-between', marginBottom:3 }}>
                <span style={{ fontWeight:700, fontSize:14 }}>{m.tipo}</span>
                <span style={{ fontSize:13, color: MEZZI_COLORS.muted }}>{fmtDate(m.data)}</span>
              </div>
              {m.descrizione && <div style={{ fontSize:12.5, color: MEZZI_COLORS.muted, marginBottom:4 }}>{m.descrizione}</div>}
              <div style={{ fontSize:12, color: MEZZI_COLORS.muted }}>{m.officina || '—'}{m.km !== '' ? ` · ${Number(m.km).toLocaleString('it-IT')} km` : ''} · {m.costo ? fmtEuro(m.costo * 1.22) : 'costo n.d.'}</div>
            </Card>
          ))}
        </div>
      </div>
      {confermaElimina && (
        <ConfirmDelete
          theme={MEZZI_COLORS}
          message={`Eliminare ${vehicle.marca} ${vehicle.modello} (${vehicle.targa || 'senza targa'})?`}
          onConfirm={() => { setConfermaElimina(false); onDelete(vehicle); }}
          onCancel={() => setConfermaElimina(false)}
        />
      )}
    </>
  );
}

/* ---------- Vehicle form ---------- */
const ADBLUE_ARANCIO_KM = 5000;
const ADBLUE_ROSSO_KM = 8000;
function adblueDi(v) {
  const a = (v.gomme && v.gomme.adblue) || {};
  const rifornimenti = (a.rifornimenti || []).slice().sort((x, y) => (y.data || '').localeCompare(x.data || '') || Number(y.km || 0) - Number(x.km || 0));
  return { attivo: !!a.attivo, rifornimenti };
}
function adblueAvviso(v) {
  const { attivo, rifornimenti } = adblueDi(v);
  if (!attivo || !rifornimenti.length) return null;
  const dist = Number(v.km || 0) - Number(rifornimenti[0].km || 0);
  if (dist >= ADBLUE_ROSSO_KM) return { colore: 'rosso', km: dist };
  if (dist >= ADBLUE_ARANCIO_KM) return { colore: 'arancio', km: dist };
  return null;
}
function AdBlueCard({ vehicle, puoModificare, onSave }) {
  const { attivo, rifornimenti } = adblueDi(vehicle);
  const [aperto, setAperto] = useState(false);
  const [data, setData] = useBozza('adblue-data', todayISO());
  const [km, setKm] = useBozza('adblue-km', '');
  const [litri, setLitri] = useBozza('adblue-litri', '');
  const bottone = { background: '#E8E3D8', border: 'none', borderRadius: 10, padding: '9px 14px', fontWeight: 700, fontSize: 13, color: '#1F2A2E', cursor: 'pointer' };
  if (!attivo) {
    return puoModificare ? (
      <div style={{ marginTop: 12 }}>
        <button type="button" onClick={() => onSave({ attivo: true, rifornimenti: [] })} style={bottone}>Aggiungi AdBlue a questo mezzo</button>
      </div>
    ) : null;
  }
  const ultimo = rifornimenti[0];
  const avviso = adblueAvviso(vehicle);
  const registra = () => {
    if (!km) return;
    const nuovo = { id: uid(), data, km: Number(km), litri: litri === '' ? null : Number(litri) };
    onSave({ attivo: true, rifornimenti: [nuovo, ...rifornimenti] });
    setKm(''); setLitri(''); setAperto(false);
  };
  const elimina = (id) => {
    if (!window.confirm('Eliminare il rifornimento?')) return;
    onSave({ attivo: true, rifornimenti: rifornimenti.filter(x => x.id !== id) });
  };
  return (
    <div style={{ marginTop: 14, background: '#FFFFFF', border: '1px solid #E3DED2', borderRadius: 14, padding: 14 }}>
      <div style={{ fontWeight: 800, marginBottom: 8 }}>AdBlue</div>
      {ultimo
        ? <div style={{ fontSize: 13, marginBottom: 6 }}>Ultimo rifornimento: {dataIt(ultimo.data)} · {Number(ultimo.km).toLocaleString('it-IT')} km{ultimo.litri != null ? ` · ${ultimo.litri} litri` : ''}</div>
        : <div style={{ fontSize: 13, color: '#6B6B66', marginBottom: 6 }}>Nessun rifornimento registrato.</div>}
      {avviso && <div style={{ fontSize: 13, fontWeight: 700, color: avviso.colore === 'rosso' ? '#A3352A' : '#B35400', marginBottom: 8 }}>Controlla livello AdBlue: {avviso.km.toLocaleString('it-IT')} km dall'ultimo rifornimento</div>}
      {puoModificare && !aperto && <button type="button" onClick={() => setAperto(true)} style={bottone}>Registra rifornimento</button>}
      {puoModificare && aperto && (
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 8, marginTop: 6 }}>
          <label style={{ fontSize: 12 }}>Data<input type="date" value={data} onChange={e => setData(e.target.value)} style={{ ...inputStyle, width: '100%' }} /></label>
          <label style={{ fontSize: 12 }}>Km<input type="number" value={km} onChange={e => setKm(e.target.value)} style={{ ...inputStyle, width: '100%' }} /></label>
          <label style={{ fontSize: 12 }}>Litri<input type="number" step="0.1" value={litri} onChange={e => setLitri(e.target.value)} style={{ ...inputStyle, width: '100%' }} /></label>
          <div style={{ gridColumn: '1 / -1', display: 'flex', gap: 12 }}>
            <button type="button" onClick={registra} style={{ ...bottone, background: '#1F2A2E', color: '#FFFFFF' }}>Conferma rifornimento</button>
            <button type="button" onClick={() => setAperto(false)} style={{ ...bottone, background: 'none' }}>Annulla</button>
          </div>
        </div>
      )}
      {rifornimenti.length > 0 && (
        <div style={{ marginTop: 10, fontSize: 12.5 }}>
          {rifornimenti.map(x => (
            <div key={x.id} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTop: '1px solid #EEE9DD', padding: '6px 0' }}>
              <span>{dataIt(x.data)} · {Number(x.km).toLocaleString('it-IT')} km{x.litri != null ? ` · ${x.litri} l` : ''}</span>
              {puoModificare && <button type="button" onClick={() => elimina(x.id)} style={{ background: 'none', border: 'none', color: '#A3352A', fontSize: 12, cursor: 'pointer' }}>Elimina</button>}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// Bozze: il testo in corso resta nel browser se la pagina viene ricaricata; si cancella quando il modulo si chiude.
function useBozza(chiave, valoreIniziale) {
  const [valore, setValore] = useState(() => {
    try { const salvato = localStorage.getItem('bozza:' + chiave); return salvato !== null ? JSON.parse(salvato) : valoreIniziale; } catch (e) { return valoreIniziale; }
  });
  useEffect(() => {
    try { localStorage.setItem('bozza:' + chiave, JSON.stringify(valore)); } catch (e) { /* memoria piena o modalità privata: nessuna bozza */ }
  }, [chiave, valore]);
  useEffect(() => () => { try { localStorage.removeItem('bozza:' + chiave); } catch (e) { /* nulla da cancellare */ } }, [chiave]);
  return [valore, setValore];
}

function VehicleForm({ initial, onSave, onCancel }) {
  const { isAdmin } = usePermessi();
  const puoScrivere = isAdmin;
  const [misura, setMisura] = useState(initial?.gomme?.misura || initial?.modelloGomme || '');
  const [scad, setScad] = useState(initial?.gomme?.scadenzeExtra || []);
  const [nominativo, setNominativo] = useState(initial?.gomme?.nominativo || '');
  const [dist, setDist] = useState(initial?.gomme?.distribuzione || {});
  const [f, setF] = useBozza(`veicolo-${initial?.id || 'nuovo'}`, initial || { targa: '', marca: '', modello: '', tipo: 'Auto', anno: '', km: '', carburante: '', colore: '', assicurazione: '', revisione: '', modelloGomme: '', tipologiaGomme: '', note: '' });
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
  const valid = f.marca.trim() && f.modello.trim();

  return (
    <>
      <TopBar theme={MEZZI_COLORS} title={initial ? 'Modifica veicolo' : 'Nuovo veicolo'} onBack={onCancel} />
      <div style={{ padding: 16, pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <Field label="Marca *"><input style={inputStyle} value={f.marca} onChange={set('marca')} placeholder="Fiat" /></Field>
          <Field label="Modello *"><input style={inputStyle} value={f.modello} onChange={set('modello')} placeholder="Panda" /></Field>
        </div>
        <Field label="Targa"><input style={{ ...inputStyle, fontFamily: "'IBM Plex Mono', monospace" }} value={f.targa} onChange={set('targa')} placeholder="AA-000-AA" /></Field>
        <Field label="Nominativo (come la chiami)"><input style={inputStyle} value={nominativo} onChange={(e) => setNominativo(e.target.value)} placeholder="es. Panda Van" /></Field>
        <Field label="Kit distribuzione: data ultima sostituzione"><input type="date" style={inputStyle} value={dist.data || ''} onChange={(e) => setDist({ ...dist, data: e.target.value })} /></Field>
        <Field label="Kit distribuzione: chilometri alla sostituzione"><input type="number" style={inputStyle} value={dist.km ?? ''} onChange={(e) => setDist({ ...dist, km: e.target.value === '' ? null : Number(e.target.value) })} placeholder="es. 150000" /></Field>
        <Field label="Kit distribuzione: ogni quanti km (predefinito 100.000)"><input type="number" style={inputStyle} value={dist.intervalloKm ?? ''} onChange={(e) => setDist({ ...dist, intervalloKm: e.target.value === '' ? null : Number(e.target.value) })} placeholder="100000" /></Field>
        <Field label="Kit distribuzione: ogni quanti anni (predefinito 5)"><input type="number" style={inputStyle} value={dist.intervalloMesi ? dist.intervalloMesi / 12 : ''} onChange={(e) => setDist({ ...dist, intervalloMesi: e.target.value === '' ? null : Math.round(Number(e.target.value) * 12) })} placeholder="5" /></Field>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <Field label="Tipo"><select style={inputStyle} value={f.tipo} onChange={set('tipo')}>{TIPI_VEICOLO.map(t => <option key={t}>{t}</option>)}</select></Field>
          <Field label="Anno"><input type="number" style={inputStyle} value={f.anno} onChange={set('anno')} /></Field>
        </div>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <Field label="Km attuali"><input type="number" style={inputStyle} value={f.km} onChange={set('km')} /></Field>
          <Field label="Carburante"><select style={inputStyle} value={f.carburante} onChange={set('carburante')}><option value="">—</option>{CARBURANTI.map(t => <option key={t}>{t}</option>)}</select></Field>
        </div>
        <Field label="Colore"><input style={inputStyle} value={f.colore} onChange={set('colore')} /></Field>
        <SectionLabel theme={MEZZI_COLORS}>Pneumatici</SectionLabel>
        <Field label="Misura pneumatici (dal libretto)"><input style={inputStyle} value={misura} onChange={e => setMisura(e.target.value)} placeholder="Es. 185/60 R15 84T" /></Field>
        <Field label="Olio motore (tipo)"><input style={inputStyle} value={f.olio_motore || ''} onChange={set('olio_motore')} placeholder="Es. 5W-30 C3" /></Field>
<Field label="Data ultimo cambio batteria"><input type="date" style={inputStyle} value={f.data_cambio_batteria || ''} onChange={set('data_cambio_batteria')} /></Field>
<Field label="Dotazione di scorta"><select style={inputStyle} value={f.dotazione_scorta || ''} onChange={set('dotazione_scorta')}><option value="">—</option><option value="Solo kit">Solo kit</option><option value="Gomma di scorta">Gomma di scorta</option><option value="Gomma di scorta e kit">Gomma di scorta e kit</option></select></Field>
<Field label="Tipo paraflu"><select style={inputStyle} value={f.paraflu || ''} onChange={set('paraflu')}><option value="">—</option><option value="Rosso">Rosso</option><option value="Blu">Blu</option></select></Field>
        <ScadenzePersonalizzateCard vehicle={{ gomme: { scadenzeExtra: scad } }} puoModificare={true} onSave={setScad} />
        <div style={{ fontSize:12.5, color: MEZZI_COLORS.muted, marginBottom:6 }}>Marca, modello e tipo (invernali, estive, quattro stagioni) si indicano nella sezione «Pneumatici montati e di scorta».</div>
        <SectionLabel theme={MEZZI_COLORS}>Scadenze</SectionLabel>
        <Field label="Assicurazione"><input type="date" style={inputStyle} value={f.assicurazione} onChange={set('assicurazione')} /></Field>
        <Field label="Revisione"><input type="date" style={inputStyle} value={f.revisione} onChange={set('revisione')} /></Field>
        
        <Field label="Tagliando (scadenza)"><input type="date" style={inputStyle} value={f.tagliando || ''} onChange={set('tagliando')} /></Field>
        <Field label="Note"><textarea style={{ ...inputStyle, minHeight: 60, resize: 'vertical' }} value={f.note} onChange={set('note')} /></Field>
      </div>
      {puoScrivere && (
        <div style={{ padding: '0 16px' }}>
          <button
            disabled={!valid}
            onClick={() => onSave({ ...f, gomme: { misura: misura.trim(), scadenzeExtra: scad, nominativo: nominativo.trim(), distribuzione: dist }, id: f.id || uid(), anno: f.anno ? Number(f.anno) : null, km: f.km ? Number(f.km) : null, km_aggiornato: (Number(f.km) !== Number(initial?.km)) ? todayISO() : (initial?.km_aggiornato ?? null) })}
            style={{ width: '100%', background: valid ? MEZZI_COLORS.primary : '#B7C0C2', color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 6 }}
          >
            Salva veicolo
          </button>
        </div>
      )}
    </>
  );
}

/* ---------- Maintenance ---------- */
function ManutenzioniScreen({ maints, vehicles, onOpen, onAdd, onMenu, onHome, onComplete, onAppuntamento, onEseguiCambio }) {
  const [tabM, setTabM] = useState('programmati');
  const [confermaId, setConfermaId] = useState(null);
  const [appDraft, setAppDraft] = useState({});
  const [appOraDraft, setAppOraDraft] = useState({});
  const vOf = (targa) => vehicles.find(v => v.targa === targa);

  const programmati = [...maints]
    .filter(m => STATI_PROGRAMMATI.includes(m.stato))
    .filter(m => !(m.descrizione || '').startsWith('Tagliando'))
    .filter(m => !isCambioStagionale(m))
    .sort((a, b) => {
      const po = { 'Alta': 0, 'Media': 1, 'Bassa': 2 };
      const pa = po[a.priorita] ?? 1, pb = po[b.priorita] ?? 1;
      if (pa !== pb) return pa - pb;
      return (a.data || '').localeCompare(b.data || '');
    });

  const effettuati = [...maints]
    .filter(m => STATI_EFFETTUATI.includes(m.stato))
    .sort((a, b) => (b.data || '').localeCompare(a.data || ''));

  const lista = tabM === 'programmati' ? programmati : effettuati;

  return (
    <>
      <TopBar theme={MEZZI_COLORS} title="Interventi" subtitle={`${programmati.length} programmati · ${effettuati.length} effettuati`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />

      {/* Tab switcher */}
      <div style={{ display: 'flex', borderBottom: `1px solid ${MEZZI_COLORS.line}`, background: '#fff' }}>
        {[['programmati', `Programmati (${programmati.length})`], ['effettuati', `Effettuati (${effettuati.length})`]].map(([key, label]) => (
          <button key={key} onClick={() => setTabM(key)}
            style={{ flex: 1, padding: '11px 4px', border: 'none', background: 'none', fontWeight: tabM === key ? 700 : 500, fontSize: 13,
              color: tabM === key ? MEZZI_COLORS.primary : MEZZI_COLORS.muted,
              borderBottom: tabM === key ? `2.5px solid ${MEZZI_COLORS.primary}` : '2.5px solid transparent' }}>
            {label}
          </button>
        ))}
      </div>

      <div style={{ padding: 14 }}>
        {lista.length === 0 && <Empty theme={MEZZI_COLORS} icon={Wrench} text={tabM === 'programmati' ? 'Nessun intervento programmato.' : 'Nessun intervento effettuato ancora.'} />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {lista.map(m => (
            <Card theme={MEZZI_COLORS} key={m.id} onClick={() => onOpen(m)}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                <div style={{ minWidth: 0, flex: 1 }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 7, marginBottom: 4 }}>
                    <span style={{ fontWeight: 700, fontSize: 14.5 }}>{m.tipo}</span>
                    {m.priorita && tabM === 'programmati' && <Pill style={PRIORITA_STYLE[m.priorita] || {}}>{m.priorita}</Pill>}
                  </div>
                  <div style={{ marginBottom: 6 }}><Plate targa={m.targa} size="sm" /></div>
                  <div style={{ fontSize: 12, color: MEZZI_COLORS.muted }}>{vOf(m.targa) ? `${vOf(m.targa).marca} ${vOf(m.targa).modello} · ` : ''}{fmtDate(m.data)}</div>
                  {m.descrizione ? <div style={{ fontSize: 13, marginTop: 4, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{m.descrizione}</div> : null}
                  <div style={{ fontSize: 11.5, color: MEZZI_COLORS.muted, marginTop: 4, wordBreak: 'break-word' }}>{m.stato}{m.appuntamento ? ` · 📅 appuntamento ${fmtDate(m.appuntamento)}${m.appuntamento_ora ? ' ore ' + m.appuntamento_ora : ''}` : ''}</div>
                </div>
                <div style={{ textAlign: 'right', flexShrink: 0, marginLeft: 8 }}>
                  <div style={{ fontWeight: 700, fontSize: 14 }}>{m.costo ? fmtEuro(m.costo * 1.22) : '—'}</div>
                </div>
              </div>
              {onAppuntamento && tabM === 'programmati' && (
                <div onClick={(e) => e.stopPropagation()} style={{ marginTop: 10, display:'flex', gap:8, alignItems:'center', flexWrap:'wrap' }}>
                  <span style={{ fontSize:12.5, fontWeight:600, color: MEZZI_COLORS.muted }}>📅 Appuntamento</span>
                  <input type="date" value={appDraft[m.id] ?? m.appuntamento ?? ''} onChange={(e) => setAppDraft(p => ({ ...p, [m.id]: e.target.value }))} style={{ padding:'6px 8px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
                  <input type="time" value={appOraDraft[m.id] ?? m.appuntamento_ora ?? ''} onChange={(e) => setAppOraDraft(p => ({ ...p, [m.id]: e.target.value }))} style={{ padding:'6px 8px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
                  <button type="button" onClick={() => { const d = appDraft[m.id] ?? m.appuntamento ?? ''; const o = appOraDraft[m.id] ?? m.appuntamento_ora ?? ''; setAppDraft(p => { const n = { ...p }; delete n[m.id]; return n; }); setAppOraDraft(p => { const n = { ...p }; delete n[m.id]; return n; }); onAppuntamento(m, d, o); }} style={{ padding:'6px 12px', borderRadius:8, border:'none', background:MEZZI_COLORS.primary, color:'#fff', fontWeight:700, fontSize:12.5 }}>Salva appuntamento</button>
                  {m.appuntamento && <button type="button" onClick={() => onAppuntamento(m, '', '')} style={{ padding: '6px 12px', borderRadius: 8, border: '1.5px solid #B71C1C', background: '#fff', color: '#B71C1C', fontWeight: 700, fontSize: 12.5 }}>Cancella appuntamento</button>}
                </div>
              )}
              {onComplete && tabM === 'programmati' && (
                <div onClick={(e) => e.stopPropagation()} style={{ marginTop: 10, borderTop: `1px solid ${MEZZI_COLORS.line}`, paddingTop: 10 }}>
                  {(m.descrizione || '').startsWith('Cambio gomme') && onEseguiCambio ? (
                    <button type="button" onClick={() => onEseguiCambio(m)} style={{ width: '100%', padding: 9, borderRadius: 10, border: 'none', background: '#1F6B45', color: '#fff', fontWeight: 700, fontSize: 12.5 }}>Esegui cambio stagionale</button>
                  ) : confermaId !== m.id ? (
                    <button type="button" onClick={() => setConfermaId(m.id)} style={{ width: '100%', padding: 9, borderRadius: 10, border: 'none', background: '#E7F4EC', color: '#1F6B45', fontWeight: 700, fontSize: 12.5 }}>✓ Segna come completato</button>
                  ) : (
                    <>
                      <div style={{ fontSize: 12.5, fontWeight: 600, marginBottom: 8 }}>Confermi: intervento completato?</div>
                      <div style={{ display: 'flex', gap: 8 }}>
                        <button type="button" onClick={() => setConfermaId(null)} style={{ flex: 1, padding: 9, borderRadius: 10, border: `1.5px solid ${MEZZI_COLORS.line}`, background: '#fff', fontWeight: 600 }}>Annulla</button>
                        <button type="button" onClick={() => { setConfermaId(null); onComplete(m); }} style={{ flex: 1, padding: 9, borderRadius: 10, border: 'none', background: '#1F6B45', color: '#fff', fontWeight: 700 }}>Sì, completato</button>
                      </div>
                    </>
                  )}
                </div>
              )}
            </Card>
          ))}
        </div>
      </div>
      <FAB onClick={onAdd} label="Intervento" visible />
    </>
  );
}

// Selettore da elenco fisso, con la possibilita' di aggiungere una voce nuova.
function SelettoreConAggiunta({ valore, opzioni, onChange, onAggiungi, placeholder }) {
  const [nuovo, setNuovo] = useState(false);
  const [testo, setTesto] = useState('');
  const voci = [...new Set([...(opzioni || []), valore].filter(Boolean))].sort();
  if (nuovo) return (
    <div style={{ display: 'flex', gap: 8 }}>
      <input autoFocus style={{ ...inputStyle, flex: 1 }} value={testo} onChange={e => setTesto(e.target.value)} placeholder={placeholder || 'Nuovo nome…'} />
      <button type="button" onClick={async () => { const n = testo.trim(); if (!n) return; await onAggiungi(n); onChange(n); setTesto(''); setNuovo(false); }} style={{ background: '#25454F', color: '#FFFFFF', border: 'none', borderRadius: 8, padding: '10px 12px', fontWeight: 700 }}>Aggiungi</button>
      <button type="button" onClick={() => setNuovo(false)} style={{ background: 'none', border: 'none', color: '#6B7C80' }}>Annulla</button>
    </div>
  );
  return (
    <select style={inputStyle} value={valore || ''} onChange={e => { if (e.target.value === '__nuovo__') setNuovo(true); else onChange(e.target.value); }}>
      <option value="">—</option>
      {voci.map(o => <option key={o} value={o}>{o}</option>)}
      <option value="__nuovo__">➕ Aggiungi nuovo…</option>
    </select>
  );
}

function MaintForm({ initial, vehicles, maints, params, onSave, onCancel, onDelete }) {
  const officineT = useSupaTable('officine', 'id', [], []);
  const tecniciMezziT = useSupaTable('tecnici', 'id', [], []);
  const { isAdmin, puoEliminare } = usePermessi();
  const puoScrivere = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(initial || { targa: vehicles[0]?.targa || '', data: todayISO(), km: '', tipo: TIPI_MANUTENZIONE[0], descrizione: '', officina: '', costo: '', stato: 'Programmato', priorita: 'Media' });
  const [nuovaTipologia, setNuovaTipologia] = useState(false);
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
  const costo = Number(f.costo) || 0;
  const iva = costo * (params.ivaRate / 100);
  const totale = costo + iva;

  // Tipologie disponibili = default + quelle già usate nei record esistenti (escluse segnalazioni)
  const tipiDisponibili = useMemo(() => {
    const esistenti = (maints || [])
      .map(m => m.tipo)
      .filter(t => t && t !== 'Segnalazione anomalia' && !TIPI_MANUTENZIONE.includes(t));
    return [...TIPI_MANUTENZIONE, ...new Set(esistenti)];
  }, [maints]);

  return (
    <>
      <TopBar theme={MEZZI_COLORS} title={initial ? 'Modifica intervento' : 'Nuovo intervento'} onBack={onCancel} />
      <div style={{ padding: 16, pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>
        <Field label="Veicolo *">
          <select style={inputStyle} value={f.targa} onChange={set('targa')}>
            {vehicles.map(v => <option key={v.id} value={v.targa}>{nomeMezzo(v)}{v.targa ? ' · ' + v.targa : ' · senza targa'}</option>)}
          </select>
        </Field>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <Field label="Data"><input type="date" style={inputStyle} value={f.data} onChange={set('data')} /></Field>
          <Field label="Appuntamento (se già fissato)"><input type="date" style={inputStyle} value={f.appuntamento || ''} onChange={set('appuntamento')} /></Field>
          <Field label="Ora appuntamento"><input type="time" style={inputStyle} value={f.appuntamento_ora || ''} onChange={set('appuntamento_ora')} /></Field>
          <Field label="Km al momento"><input type="number" style={inputStyle} value={f.km} onChange={set('km')} /></Field>
        </div>

        <Field label="Tipo manutenzione">
          {!nuovaTipologia ? (
            <select
              style={inputStyle}
              value={tipiDisponibili.includes(f.tipo) ? f.tipo : ''}
              onChange={e => {
                if (e.target.value === '__nuova__') {
                  setNuovaTipologia(true);
                  setF({ ...f, tipo: '' });
                } else {
                  set('tipo')(e);
                }
              }}
            >
              {tipiDisponibili.map(t => <option key={t} value={t}>{t}</option>)}
              {isAdmin && <option value="__nuova__">➕ Aggiungi nuova tipologia…</option>}
            </select>
          ) : (
            <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
              <input
                autoFocus
                style={{ ...inputStyle, flex: 1 }}
                value={f.tipo}
                onChange={set('tipo')}
                placeholder="Nuova tipologia…"
              />
              <button type="button" onClick={() => {
                if (!f.tipo.trim()) setF({ ...f, tipo: TIPI_MANUTENZIONE[0] });
                setNuovaTipologia(false);
              }} style={{ background: MEZZI_COLORS.bg, border: `1.5px solid ${MEZZI_COLORS.line}`, borderRadius: 8, padding: '10px 10px', fontSize: 12, color: MEZZI_COLORS.muted, whiteSpace: 'nowrap' }}>
                Annulla
              </button>
            </div>
          )}
        </Field>

        <Field label="Descrizione"><input style={inputStyle} value={f.descrizione} onChange={set('descrizione')} placeholder="Dettagli dell'intervento" /></Field>
        <Field label="Officina / Fornitore"><SelettoreConAggiunta valore={f.officina} opzioni={(officineT.rows || []).map(o => o.nome)} onChange={v => setF({ ...f, officina: v })} onAggiungi={async (nome) => { await officineT.save({ id: 'of-' + Date.now(), nome }); }} placeholder="Nuova officina / fornitore…" /></Field>
        <Field label="Tecnico"><SelettoreConAggiunta valore={f.tecnico} opzioni={(tecniciMezziT.rows || []).map(t => t.nome)} onChange={v => setF({ ...f, tecnico: v })} onAggiungi={async (nome) => { await tecniciMezziT.save({ id: 'te-' + Date.now(), nome, tipo: 'Esterno', specializzazione: '' }); }} placeholder="Nuovo tecnico…" /></Field>
        <Field label="Costo netto (€)"><input type="number" step="0.01" style={inputStyle} value={f.costo} onChange={set('costo')} placeholder="0.00" /></Field>
        {costo > 0 && (
          <div style={{ background: '#EFF3EE', borderRadius: 10, padding: 12, marginBottom: 14, fontSize: 13 }}>
            <Row label={`IVA (${params.ivaRate}%)`} value={fmtEuro(iva)} />
            <Row label="Totale" value={fmtEuro(totale)} bold />
          </div>
        )}
        <Field label="Stato"><select style={inputStyle} value={f.stato} onChange={set('stato')}>{STATI_MANUTENZIONE.map(t => <option key={t}>{t}</option>)}</select></Field>
        {STATI_PROGRAMMATI.includes(f.stato) && (
          <Field label="Priorità">
            <select style={inputStyle} value={f.priorita || 'Media'} onChange={set('priorita')}>
              {PRIORITA_MAINT.map(p => <option key={p}>{p}</option>)}
            </select>
          </Field>
        )}
      </div>
      {puoScrivere && (
        <div style={{ padding: '0 16px' }}>
          <button
            onClick={() => onSave({ ...f, id: f.id || uid(), km: f.km ? Number(f.km) : null, costo: f.costo ? Number(f.costo) : null })}
            style={{ width: '100%', background: MEZZI_COLORS.primary, color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 4 }}
          >
            Salva intervento
          </button>
          {initial && puoEliminare && (
            <button onClick={() => setConfermaElimina(true)} style={{ width: '100%', background: 'none', border: 'none', color: MEZZI_COLORS.danger, fontWeight: 600, fontSize: 13.5, padding: '14px 0 4px' }}>
              Elimina intervento
            </button>
          )}
        </div>
      )}
      {confermaElimina && (
        <ConfirmDelete
          theme={MEZZI_COLORS}
          onConfirm={() => { setConfermaElimina(false); onDelete(initial); }}
          onCancel={() => setConfermaElimina(false)}
        />
      )}
    </>
  );
}

function Row({ label, value, bold }) {
  return (
    <div style={{ display: 'flex', justifyContent: 'space-between', padding: '3px 0', fontWeight: bold ? 700 : 500, fontSize: bold ? 14 : 13 }}>
      <span style={{ color: bold ? MEZZI_COLORS.ink : MEZZI_COLORS.muted }}>{label}</span><span>{value}</span>
    </div>
  );
}

/* ---------- Scadenze ---------- */
function ScadenzeScreen({ vehicles, params, onMenu, onHome, onSaveGomme, officine, onAggiornaGomme, onPatchVeicolo, ricorrenti, onEseguiCambio, maints, onPrenotaTagliando, onCancellaTagliando, onEseguiTagliando }) {
  const officineT = useSupaTable('officine', 'id', [], []);
  const elencoOfficine = [...new Set([...(officine || []), ...(officineT.rows || []).map(o => o.nome)])].filter(Boolean).sort();
  const aggiungiOfficina = async (nome) => { await officineT.save({ id: 'of-' + Date.now(), nome }); };
  const rows = useMemo(() => {
    const out = [];
    vehicles.forEach(v => {
      // Scadenze classiche
      const ttUlt = tagliandiDi(v, ricorrenti)[0];
      if (ttUlt && ttUlt.data) {
        const prossimoTrim = aggiungiMesi(ttUlt.data, 3);
        const gTrim = daysUntil(prossimoTrim);
        if (gTrim <= 45) out.push({ key: v.id + 'trim', v, label: 'Check trimestrale', d: prossimoTrim, days: gTrim, u: urgencyOf(gTrim, params), isGomme: false });
      }
      const sd = scadenzaDistribuzione(v);
      if (sd) {
        const kmVicino = sd.kmScad != null && Number(v.km || 0) >= sd.kmScad - 5000;
        const giorniD = sd.dataScad ? daysUntil(sd.dataScad) : null;
        if (kmVicino) out.push({ key: v.id + 'dist', v, label: 'Kit distribuzione (chilometri)', d: sd.dataScad || todayISO(), days: 0, u: urgencyOf(0, params), isGomme: false });
        else if (giorniD !== null && giorniD <= 45) out.push({ key: v.id + 'dist', v, label: 'Kit distribuzione', d: sd.dataScad, days: giorniD, u: urgencyOf(giorniD, params), isGomme: false });
      }
      (v.gomme?.scadenzeExtra || []).filter(x => x.data).forEach(x => {
        const giorni = daysUntil(x.data);
        out.push({ key: v.id + 'extra' + x.id, v, label: x.nome, d: x.data, days: giorni, u: urgencyOf(giorni, params), isGomme: false });
      });
      ['anteriore', 'posteriore'].forEach(lato => {
        const tg = (v.gomme?.tergicristalli || {})[lato];
        if (!tg?.data) return;
        const scad = aggiungiMesi(tg.data, 12);
        const giorni = daysUntil(scad);
        if (giorni > 0) return;
        out.push({ key: v.id + 'terg' + lato, v, label: 'Tergicristalli ' + lato, d: scad, days: giorni, u: urgencyOf(giorni, params), isGomme: false });
      });
      [['Assicurazione', v.assicurazione], ['Revisione', v.revisione], ['Tagliando', v.tagliando]].forEach(([label, d]) => {
        if (!d) return;
        const days = daysUntil(d);
        out.push({ key: v.id + label, v, label, d, days, u: urgencyOf(days, params), isGomme: false });
      });
      // Allarme gomme stagionali
      const alert = alertGomme(v.gomme?.montati?.tipo || '');
      if (alert) {
        out.push({
          key: v.id + '_gomme',
          v,
          label: alert.testo,
          d: null,
          days: alert.livello === 'rosso' ? -1 : 0, // rosso = già scaduto, giallo = imminente
          u: alert.livello === 'rosso' ? 'urgent' : 'soon',
          isGomme: true,
          livello: alert.livello,
        });
      }
    });
    // Mostro solo le scadenze da seguire: rosse (urgenti) e gialle (attenzione). Le verdi, a lungo termine, non servono qui.
    return out.filter(r => r.u === 'urgent' || r.u === 'medium' || r.u === 'soon').sort((a, b) => a.days - b.days);
  }, [vehicles, params]);

  // Avvisi sui pneumatici: fine vita per data (10 anni) e battistrada sotto la soglia di sicurezza (2 mm). Non vanno in Agenda.
  const avvisiGomme = [];
  vehicles.forEach(v => {
    const g = v.gomme || {};
    const ignorati = g.avvisiIgnorati || [];
    const insiemi = [];
    if (g.montati) insiemi.push({ key: `montati-${g.montati.dot || 'x'}`, set: g.montati, etichetta: 'montati' });
    (g.scorta || []).forEach((x, i) => insiemi.push({ key: `scorta${i}-${x.dot || 'x'}`, set: x, etichetta: 'di scorta' }));
    insiemi.forEach(st => {
      const e = etaPneumatico(st.set.dot);
      if (e && e.livello === 'rosso' && !ignorati.includes(st.key)) avvisiGomme.push({ v, st, motivo: 'vita', e, b: null, ignorati, chiave: st.key });
    });
  });
  // Chilometri da aggiornare: non aggiornati da oltre 30 giorni (o mai).
  const kmDaAggiornare = vehicles.filter(v => !v.km_aggiornato || (new Date() - new Date(v.km_aggiornato + 'T00:00:00')) / 864e5 > KM_PROMEMORIA_GIORNI);
  const [kmDraft, setKmDraft] = useState({});
  const [kmAperto, setKmAperto] = useState(false);
  const [gommaAperta, setGommaAperta] = useState(null);
  const [tagliandoAperto, setTagliandoAperto] = useState(null);
  // Controllo duplicati: interventi programmati che coincidono con una scadenza gia' in elenco.
  const duplicati = (maints || []).filter(x => x.stato === 'Programmato' && /revisione|bollo|assicurazione/i.test(x.descrizione || ''));
  const [dataGomma, setDataGomma] = useState('');
  const [oraGomma, setOraGomma] = useState('');
  const [officinaGomma, setOfficinaGomma] = useState('');
  const [unaTantumGomma, setUnaTantumGomma] = useState(false);
  return (
    <>
      <TopBar theme={MEZZI_COLORS} title="Scadenze" subtitle={`${rows.length} da seguire`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: 14 }}>
        {rows.length === 0 && <Empty theme={MEZZI_COLORS} icon={CalendarClock} text="Nessuna scadenza in arrivo." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {duplicati.length > 0 && (
            <Card theme={MEZZI_COLORS} style={{ marginBottom: 9, borderLeft: '4px solid #B15C00' }}>
              <div style={{ fontWeight:700, fontSize:13.5, color:'#8A5A00', marginBottom:6 }}>Possibili duplicati ({duplicati.length})</div>
              {duplicati.map(x => (
                <div key={x.id} style={{ fontSize:12.5, marginTop:4 }}>{x.targa} · {x.descrizione}: compare anche tra le scadenze, va tenuto in una sola scheda</div>
              ))}
            </Card>
          )}
          {kmDaAggiornare.length > 0 && (
            <Card theme={MEZZI_COLORS} style={{ marginBottom: 9, borderLeft: `4px solid ${MEZZI_COLORS.primary}` }}>
              <button type="button" onClick={() => setKmAperto(!kmAperto)} style={{ width:'100%', background:'none', border:'none', padding:0, display:'flex', justifyContent:'space-between', alignItems:'center', textAlign:'left' }}>
                <span style={{ fontWeight:700, fontSize:13.5 }}>Aggiornare i chilometri ({kmDaAggiornare.length})</span>
                <span style={{ color: MEZZI_COLORS.muted }}>{kmAperto ? '▲' : '▼'}</span>
              </button>
              <div style={{ fontSize:12, color: MEZZI_COLORS.muted, marginTop:2 }}>Promemoria ogni {KM_PROMEMORIA_GIORNI} giorni</div>
              {kmAperto && kmDaAggiornare.map(v => (
                <div key={v.id} style={{ borderTop:`1px solid ${MEZZI_COLORS.line}`, marginTop:8, paddingTop:8 }}>
                  <div style={{ fontWeight:700, fontSize:13 }}>{v.targa} · {nomeMezzo(v)}</div>
                  <div style={{ fontSize:12, color: MEZZI_COLORS.muted, marginTop:2 }}>{v.km_aggiornato ? `Ultimo aggiornamento il ${fmtDate(v.km_aggiornato)}` : 'Mai aggiornati dalla scheda'}</div>
                  <div style={{ display:'flex', gap:8, marginTop:6, alignItems:'center' }}>
                    <input type="number" min="0" value={kmDraft[v.id] ?? v.km ?? ''} onChange={e => setKmDraft(p => ({ ...p, [v.id]: e.target.value }))} style={{ flex:1, padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
                    <button type="button" onClick={() => { const n = Number(kmDraft[v.id] ?? v.km); if (!(n >= 0)) return; setKmDraft(p => { const c = { ...p }; delete c[v.id]; return c; }); onPatchVeicolo && onPatchVeicolo(v, { km: n, km_aggiornato: todayISO() }); }} style={{ padding:'7px 12px', borderRadius:8, border:'none', background:MEZZI_COLORS.primary, color:'#fff', fontWeight:700, fontSize:12.5 }}>Salva km</button>
                  </div>
                </div>
              ))}
            </Card>
          )}
          {avvisiGomme.map(({ v, st, motivo, e, b, ignorati, chiave }) => (
            <Card key={chiave + v.id} theme={MEZZI_COLORS} style={{ marginBottom: 9, borderLeft: `4px solid ${COLORI_VITA.rosso}` }}>
              <div style={{ fontWeight:700, fontSize:13.5, color: COLORI_VITA.rosso }}>{motivo === 'vita' ? 'Pneumatico a fine vita' : 'Battistrada sotto la soglia di sicurezza'} · {v.targa}</div>
              <div style={{ fontSize:12, color: MEZZI_COLORS.muted, marginTop:2 }}>
                {st.etichetta} · {motivo === 'vita' ? `DOT ${st.set.dot} · ${e.anni.toFixed(1).replace('.', ',')} anni dalla produzione` : `${b.mm.toFixed(1).replace('.', ',')} mm${b.mm <= 1.6 ? ' · sotto il limite di legge di 1,6 mm' : ` (consigliato ${b.consigliato} mm)`}`}
              </div>
              <div style={{ fontSize:12, color: MEZZI_COLORS.muted, marginTop:2 }}>{motivo === 'vita' ? 'Sostituzione consigliata anche se il battistrada è ancora buono.' : "Sostituzione consigliata: l'aderenza è già ridotta."}</div>
              <button type="button" onClick={() => onAggiornaGomme && onAggiornaGomme(v, { avvisiIgnorati: [...ignorati, chiave] })} style={{ marginTop:8, background:'none', border:`1.5px solid ${MEZZI_COLORS.line}`, borderRadius:8, padding:'5px 10px', fontWeight:700, fontSize:12 }}>Ignora avviso (lo tengo, so che è {motivo === 'vita' ? 'vecchio' : 'consumato'})</button>
            </Card>
          ))}
          {rows.map(r => (
            <Card theme={MEZZI_COLORS} key={r.key} onClick={r.isGomme ? () => { setGommaAperta(gommaAperta === r.v.id ? null : r.v.id); setDataGomma(r.v.gomme?.appuntamentoCambio || ''); setOraGomma(r.v.gomme?.orarioCambio || ''); setOfficinaGomma(r.v.gomme?.officinaCambio || ''); setUnaTantumGomma(!!r.v.gomme?.officinaUnaTantum); } : r.label === 'Tagliando' ? () => setTagliandoAperto(tagliandoAperto === r.key ? null : r.key) : undefined}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 3 }}>{r.label}</div>
                  <div style={{ fontSize: 12.5, color: MEZZI_COLORS.muted, marginBottom: 6 }}>{r.v.marca} {r.v.modello}</div>
                  <Plate targa={r.v.targa} size="sm" />
                </div>
                <div style={{ textAlign: 'right', flexShrink: 0 }}>
                  {r.isGomme ? (
                    <Pill style={r.livello === 'rosso' ? URGENCY_STYLE.urgent : URGENCY_STYLE.soon}>
                      {r.livello === 'rosso' ? 'Urgente' : 'Consigliato'}
                    </Pill>
                  ) : (
                    <>
                      <Pill style={URGENCY_STYLE[r.u]}>{r.days < 0 ? 'Scaduta' : `${r.days} giorni`}</Pill>
                      <div style={{ fontSize: 12, color: MEZZI_COLORS.muted, marginTop: 6 }}>{fmtDate(r.d)}</div>
                    </>
                  )}
                </div>
              </div>
              {r.isGomme && gommaAperta === r.v.id && (
                <div onClick={(e) => e.stopPropagation()} style={{ marginTop: 10, borderTop: `1px solid ${MEZZI_COLORS.line}`, paddingTop: 10 }}>
                  <div style={{ fontSize: 12.5, fontWeight: 600, marginBottom: 6 }}>Appuntamento per il cambio gomme</div>
                  <div style={{ display:'flex', gap:8, alignItems:'center', flexWrap:'wrap' }}>
                    <input type="date" value={dataGomma} onChange={(e) => setDataGomma(e.target.value)} style={{ padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
                    <input type="time" value={oraGomma} onChange={(e) => setOraGomma(e.target.value)} style={{ padding:'7px 9px', borderRadius:8, border:`1.5px solid ${MEZZI_COLORS.line}`, fontSize:13 }} />
                  </div>
                  <div style={{ display:'flex', gap:8, alignItems:'center', marginTop:8 }}>
                    <OfficinaSelect value={officinaGomma} onChange={(val, una) => { setOfficinaGomma(val); setUnaTantumGomma(!!una); }} opzioni={elencoOfficine} onAggiungi={aggiungiOfficina} />
                    <button type="button" onClick={() => { onSaveGomme && onSaveGomme(r.v, dataGomma || null, oraGomma || null, officinaGomma || null, unaTantumGomma); setGommaAperta(null); }} style={{ padding:'7px 12px', borderRadius:8, border:'none', background:MEZZI_COLORS.primary, color:'#fff', fontWeight:700, fontSize:12.5 }}>Salva</button>
                  </div>
                </div>
              )}
              {r.isGomme && r.v.gomme?.appuntamentoCambio && gommaAperta !== r.v.id && (
                <div style={{ fontSize:12, fontWeight:700, color: MEZZI_COLORS.primary, marginTop:8 }}>📅 cambio fissato il {fmtDate(r.v.gomme.appuntamentoCambio)}{r.v.gomme.orarioCambio ? ` alle ${r.v.gomme.orarioCambio}` : ''}{r.v.gomme.officinaCambio ? ` · ${r.v.gomme.officinaCambio}` : ''} · tocca per modificare</div>
              )}
              {r.isGomme && r.v.gomme?.appuntamentoCambio && onEseguiCambio && (
                <button type="button" onClick={(e) => { e.stopPropagation(); onEseguiCambio(r.v); }} style={{ marginTop:8, width:'100%', padding:10, borderRadius:10, border:'none', background:'#1F6B45', color:'#fff', fontWeight:700, fontSize:13 }}>Esegui cambio stagionale</button>
              )}
              {r.isGomme && r.v.gomme?.appuntamentoCambio && (
                <button type="button" onClick={(e) => { e.stopPropagation(); onSaveGomme && onSaveGomme(r.v, null, null, null, false); }} style={{ marginTop:6, width:'100%', padding:9, borderRadius:10, border:'1.5px solid #B71C1C', background:'#fff', color:'#B71C1C', fontWeight:700, fontSize:12.5 }}>Cancella appuntamento</button>
              )}
              {r.label === 'Tagliando' && (() => {
            const pren = (maints || []).find(x => x.targa === r.v.targa && (x.descrizione || '').startsWith('Tagliando') && x.stato === 'Programmato');
            return pren && pren.appuntamento ? (
              <div onClick={(e) => e.stopPropagation()} style={{ marginTop:8, padding:'8px 10px', borderRadius:8, background:'#F4F7F6' }}>
                <div style={{ fontSize:13, fontWeight:700 }}>Appuntamento: {fmtDate(pren.appuntamento)}{pren.appuntamento_ora ? ' alle ' + pren.appuntamento_ora : ''}{pren.officina ? ' · ' + pren.officina : ''}</div>
                <button type="button" onClick={() => onEseguiTagliando(r.v, r.v.km)} style={{ marginTop:6, width:'100%', padding:9, borderRadius:10, border:'none', background:'#1F6B45', color:'#fff', fontWeight:700 }}>Eseguito</button>
              </div>
            ) : null;
          })()}
          {r.label === 'Tagliando' && tagliandoAperto === r.key && (
                <PannelloTagliando officine={elencoOfficine} onAggiungiOfficina={aggiungiOfficina} vehicle={r.v} prenotato={(maints || []).find(x => x.targa === r.v.targa && (x.descrizione || '').startsWith('Tagliando') && x.stato === 'Programmato')}
                  onPrenota={(d, o, off) => onPrenotaTagliando(r.v, d, o, off)} onCancella={() => onCancellaTagliando(r.v)} onEsegui={(km) => onEseguiTagliando(r.v, km)} />
              )}
            </Card>
          ))}
        </div>
      </div>
    </>
  );
}

/* ---------- Dashboard ---------- */
function DashboardScreen({ vehicles, maints, params, onMenu, onHome, onVai, onOfficine }) {
  const withCost = maints.filter(m => m.costo);
  const totale = withCost.reduce((s, m) => s + m.costo * (1 + params.ivaRate / 100), 0);
  const perVeicolo = useMemo(() => {
    const map = {};
    maints.forEach(m => {
      if (!m.targa) return;
      map[m.targa] = map[m.targa] || { n: 0, costo: 0 };
      map[m.targa].n += 1;
      map[m.targa].costo += (m.costo || 0) * (1 + params.ivaRate / 100);
    });
    return Object.entries(map).map(([targa, v]) => ({ targa, ...v, veh: vehicles.find(x => x.targa === targa) }))
      .sort((a, b) => b.costo - a.costo);
  }, [maints, vehicles, params]);
  const perTipo = useMemo(() => {
    const map = {};
    maints.forEach(m => { map[m.tipo] = (map[m.tipo] || 0) + 1; });
    return Object.entries(map).sort((a, b) => b[1] - a[1]);
  }, [maints]);
  const maxTipo = perTipo.length ? perTipo[0][1] : 1;
  const urgenti = vehicles.filter(v => [v.assicurazione, v.revisione].some(d => urgencyOf(daysUntil(d), params) === 'urgent')).length;

  return (
    <>
      <TopBar theme={MEZZI_COLORS} title="Dashboard" subtitle="Riepilogo costi e flotta" onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: 14 }}>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 6 }}>
          <StatCard theme={MEZZI_COLORS} label="Spesa totale" value={fmtEuro(totale)} accent={MEZZI_COLORS.primary} onClick={() => onVai && onVai('manutenzioni')} />
          <StatCard theme={MEZZI_COLORS} label="Interventi" value={maints.length} accent={MEZZI_COLORS.primary} onClick={() => onVai && onVai('manutenzioni')} />
          <StatCard theme={MEZZI_COLORS} label="Veicoli in flotta" value={vehicles.length} accent={MEZZI_COLORS.primary} onClick={() => onVai && onVai('veicoli')} />
          <StatCard theme={MEZZI_COLORS} label="Scadenze urgenti" value={urgenti} accent={urgenti ? MEZZI_COLORS.danger : MEZZI_COLORS.ok} onClick={() => onVai && onVai('scadenze')} />
        </div>

        <Card theme={MEZZI_COLORS} onClick={() => onOfficine && onOfficine()} style={{ marginBottom: 8 }}>
          <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center' }}>
            <span style={{ fontWeight:700, fontSize:14 }}>Officine e tecnici</span>
            <ChevronRight size={18} color={MEZZI_COLORS.muted} />
          </div>
          <div style={{ fontSize:12, color:MEZZI_COLORS.muted, marginTop:2 }}>Contatti per telefono ed email</div>
        </Card>
        <SectionLabel theme={MEZZI_COLORS}>Costi per veicolo</SectionLabel>
        {perVeicolo.length === 0 && <Empty theme={MEZZI_COLORS} icon={BarChart3} text="Nessun costo registrato ancora." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 8, marginBottom: 4 }}>
          {perVeicolo.map(p => (
            <Card theme={MEZZI_COLORS} key={p.targa}>
              <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 4 }}>
                <span style={{ fontWeight: 600, fontSize: 13.5 }}>{p.veh ? `${p.veh.marca} ${p.veh.modello}` : p.targa}</span>
                <span style={{ fontWeight: 700, fontSize: 13.5 }}>{fmtEuro(p.costo)}</span>
              </div>
              <div style={{ fontSize: 11.5, color: MEZZI_COLORS.muted }}>{p.n} interventi</div>
            </Card>
          ))}
        </div>

        <SectionLabel theme={MEZZI_COLORS}>Interventi per tipo</SectionLabel>
        <Card theme={MEZZI_COLORS}>
          {perTipo.map(([tipo, n], i) => (
            <div key={tipo} style={{ marginTop: i ? 10 : 0 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12.5, marginBottom: 4 }}>
                <span>{tipo}</span><span style={{ color: MEZZI_COLORS.muted }}>{n}</span>
              </div>
              <div style={{ height: 7, background: '#EEEAE0', borderRadius: 999 }}>
                <div style={{ height: '100%', width: `${(n / maxTipo) * 100}%`, background: MEZZI_COLORS.amber, borderRadius: 999 }} />
              </div>
            </div>
          ))}
        </Card>
      </div>
    </>
  );
}


function SegnalazioneAnomaliaForm({ vehicles, onSave, onCancel }) {
  const { nomeVisualizzato } = usePermessi();
  const [f, setF] = useState({
    targa: vehicles[0]?.targa || '',
    data: todayISO(),
    tipo: 'Segnalazione anomalia',
    descrizione: '',
    priorita: 'Media',
    stato: 'Programmato',
    officina: '', km: '', costo: '',
    segnalatoDa: nomeVisualizzato,
    foto: [],
  });
  const [fotoNuove, setFotoNuove] = useState([]);
  const [salvataggio, setSalvataggio] = useState(false);
  const [errore, setErrore] = useState('');
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
  const valid = f.targa && f.descrizione.trim();

  async function handleSave() {
    if (!valid || salvataggio) return;
    setSalvataggio(true); setErrore('');
    const id = uid();
    try {
      const nuovePaths = [];
      for (const file of fotoNuove) nuovePaths.push(await caricaFotoMezzi(id, file));
      onSave({ ...f, id, foto: nuovePaths, km: f.km ? Number(f.km) : null, costo: f.costo ? Number(f.costo) : null });
    } catch (e) {
      setErrore('Errore caricamento foto: ' + (e.message || 'riprova.'));
      setSalvataggio(false);
    }
  }

  return (
    <>
      <TopBar theme={MEZZI_COLORS} title="Segnala anomalia" subtitle="Descrivi il problema riscontrato" onBack={onCancel} backIcon={Home} />
      <div style={{ padding: 16 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 7, marginBottom: 14, fontSize: 12.5, color: MEZZI_COLORS.muted, background: MEZZI_COLORS.bg, borderRadius: 10, padding: '8px 12px' }}>
          <User size={13} /> Segnalato da <b style={{ color: MEZZI_COLORS.ink }}>{f.segnalatoDa}</b>
        </div>
        <Field label="Veicolo *">
          <select style={inputStyle} value={f.targa} onChange={set('targa')}>
            {vehicles.map(v => <option key={v.id} value={v.targa}>{nomeMezzo(v)}{v.targa ? ' · ' + v.targa : ''}</option>)}
          </select>
        </Field>
        <Field label="Data rilevamento"><input type="date" style={inputStyle} value={f.data} onChange={set('data')} /></Field>
        <Field label="Descrizione anomalia *">
          <textarea style={{ ...inputStyle, minHeight: 80, resize: 'vertical' }}
            value={f.descrizione} onChange={set('descrizione')}
            placeholder="Descrivi il problema nel modo più preciso possibile…" />
        </Field>
        <MezziFotoPicker
          fotoEsistenti={[]}
          onRemoveEsistente={() => {}}
          fotoNuove={fotoNuove}
          onAddNuove={(files) => setFotoNuove(prev => [...prev, ...files])}
          onRemoveNuova={(i) => setFotoNuove(prev => prev.filter((_, idx) => idx !== i))}
        />
        <Field label="Priorità">
          <select style={inputStyle} value={f.priorita} onChange={set('priorita')}>
            {PRIORITA_MAINT.map(p => <option key={p}>{p}</option>)}
          </select>
        </Field>
        {errore && <div style={{ background: '#F7DCD9', color: '#A3352A', padding: '10px 12px', borderRadius: 10, fontSize: 12.5, marginBottom: 12 }}>{errore}</div>}
        <button disabled={!valid || salvataggio} onClick={handleSave}
          style={{ width: '100%', background: valid ? MEZZI_COLORS.primary : '#B7C0C2', color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 8, opacity: salvataggio ? 0.6 : 1 }}>
          {salvataggio ? 'Salvataggio…' : 'Invia segnalazione'}
        </button>
      </div>
    </>
  );
}

/* ---------- Root ---------- */
// Tipi di tagliando: ordinario (officina) e interno (controllo della manutenzione interna).
function isTagliando(r) {
  return !!r && ['Tagliando', 'Tagliando ordinario', 'Tagliandino interno'].includes(r.tipo);
}

// Stato di un'auto nel tagliando: fatto, in corso, da fare, in scadenza o in ritardo.
function statoTagliandoAuto(r, esecuzioni, mezzoId) {
  const lista = (esecuzioni || []).filter(e => e.mezzo === mezzoId);
  const aperta = lista.find(e => !e.completata);
  const fatte = lista.filter(e => e.completata).sort((x, y) => (y.completataIl || '').localeCompare(x.completataIl || ''));
  const ultimaISO = fatte[0] ? (fatte[0].completataIl || '').slice(0, 10) : null;
  const prossima = ultimaISO ? calcProssima(ultimaISO, r.frequenza, undefined, r.modulo) : (r.prossimaScadenza || '');
  const g = daysUntil(prossima);
  if (aperta && aperta.passi.length > 0) return { label: 'In corso', bg: '#DCE8F0', fg: '#1E4D73', ultimaISO, prossima };
  if (ultimaISO) {
    if (g != null && g > 0) return { label: 'Fatto', bg: '#DCEEE3', fg: '#1F6B45', ultimaISO, prossima };
    return { label: g === 0 ? 'Oggi' : 'In ritardo', bg: '#FDECEA', fg: '#B71C1C', ultimaISO, prossima };
  }
  if (g == null) return { label: 'Da fare', bg: '#EAE7DC', fg: '#6E7972', ultimaISO, prossima };
  if (g < 0) return { label: 'In ritardo', bg: '#FDECEA', fg: '#B71C1C', ultimaISO, prossima };
  if (g <= 45) return { label: 'In scadenza', bg: '#FBF1DC', fg: '#9A6B03', ultimaISO, prossima };
  return { label: 'Da fare', bg: '#EAE7DC', fg: '#6E7972', ultimaISO, prossima };
}

// Date del tagliando: ultima = ultimo completamento di qualunque auto;
// prossima = la scadenza piu' vicina tra le auto gia' fatte.
function datiTagliando(r, esecuzioni) {
  const fatte = (esecuzioni || []).filter(e => e.completata && e.mezzo);
  if (fatte.length === 0) return {};
  const perAuto = {};
  fatte.forEach(e => {
    const d = (e.completataIl || '').slice(0, 10);
    if (!perAuto[e.mezzo] || d > perAuto[e.mezzo]) perAuto[e.mezzo] = d;
  });
  const ultima = Object.values(perAuto).sort().pop();
  const scadenze = Object.values(perAuto).map(d => calcProssima(d, r.frequenza, undefined, r.modulo)).filter(Boolean).sort();
  return { ultimaEsecuzione: ultima, prossimaScadenza: scadenze[0] || r.prossimaScadenza || '' };
}

// Il tagliando: un'unica procedura con l'elenco delle auto, ognuna con la propria checklist.
function TagliandoSection({ tagliandi, veicoli, onSalvaAuto, onModifica, onPatchVeicolo, theme, soloMezzi, onApriMezzo }) {
  const { nomeVisualizzato } = usePermessi();
  const [aperto, setAperto] = useState(null);
  const [espansi, setEspansi] = useState({});
  const surface = theme.surface || '#FFFFFF';
  const line = theme.line || '#E2E0D2';
  const ink = theme.ink || '#212823';
  const muted = theme.muted || '#6E7972';
  const ordine = { 'In ritardo': 0, 'Oggi': 0, 'In corso': 1, 'In scadenza': 2, 'Da fare': 3, 'Fatto': 4 };
  if (!tagliandi || tagliandi.length === 0) return null;

  // Spunta (o togli) in un colpo solo tutti i controlli di un'auto.
  const flaggaAuto = (t, mezzoId, spuntata) => {
    const lista = (t.esecuzioni || []).filter(e => e.mezzo === mezzoId);
    const passi = (t.passi || '').split('\n').map(l => l.replace(/^\s*\d+[.)]\s*/, '').trim()).filter(Boolean).map((_, i) => i);
    const adesso = new Date();
    if (spuntata) {
      const aperta = lista.find(e => !e.completata);
      const nuova = aperta
        ? { ...aperta, passi, completata: true, completataIl: adesso.toISOString() }
        : { id: uid(), mezzo: mezzoId, data: todayISO(), ora: String(adesso.getHours()).padStart(2, '0') + ':' + String(adesso.getMinutes()).padStart(2, '0'), esecutore: nomeVisualizzato, passi, completata: true, completataIl: adesso.toISOString() };
      const altri = lista.filter(e => (aperta ? e.id !== aperta.id : true));
      onSalvaAuto(t, mezzoId, [...altri, nuova]);
    } else {
      // Togliere la spunta annulla l'ultimo completamento di quell'auto (per correggere un errore).
      const ultima = lista.filter(e => e.completata).sort((x, y) => (y.completataIl || '').localeCompare(x.completataIl || ''))[0];
      if (!ultima) return;
      onSalvaAuto(t, mezzoId, lista.filter(e => e.id !== ultima.id));
    }
  };

  return (
    <>
      {tagliandi.map(t => {
        const righe = (veicoli || []).map(v => ({ v, s: statoTagliandoAuto(t, t.esecuzioni || [], v.id) }))
          .sort((a, b) => (ordine[a.s.label] ?? 9) - (ordine[b.s.label] ?? 9));
        const daFare = righe.filter(x => x.s.label === 'In ritardo' || x.s.label === 'Oggi').length;
        const fatti = righe.filter(x => x.s.label === 'Fatto').length;
        const passiN = (t.passi || '').split('\n').filter(l => l.trim()).length;
        return (
          <div key={t.id} style={{ background: surface, border: `2px solid ${theme.primary || '#33594E'}`, borderRadius: 14, padding: 12, marginBottom: 12 }}>
            <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', gap:8 }}>
              <button type="button" onClick={() => setEspansi({ ...espansi, [t.id]: !espansi[t.id] })} style={{ background:'none', border:'none', padding:0, textAlign:'left', flex:1, minWidth:0, fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: 15, color: ink, cursor:'pointer' }}>{t.titolo || 'Tagliando'} <span style={{ fontWeight:800, fontSize:13, marginLeft:6, color: righe.length > 0 && fatti === righe.length ? '#1F6B45' : '#E53935' }}>{fatti}/{righe.length}</span> <span style={{ fontSize:12, color: muted, fontWeight:600, marginLeft:4 }}>{espansi[t.id] ? '▲' : '▼'}</span></button>
              {onModifica && <button type="button" onClick={() => onModifica(t)} style={{ background:'none', border:`1.5px solid ${line}`, borderRadius:8, padding:'4px 10px', fontWeight:700, fontSize:12, color: theme.primary || ink }}>Modifica</button>}
            </div>
            <div style={{ fontSize: 12, color: muted, marginBottom: 6 }}>{t.tipo || 'Tagliando'} · {t.frequenza} · {righe.length} auto{daFare ? ` · ${daFare} in ritardo` : ''}</div>
            {espansi[t.id] && righe.map(({ v, s }) => {
              const k = t.id + ':' + v.id;
              const open = aperto === k;
              return (
                <div key={v.id} style={{ borderTop: `1px solid ${line}`, padding: '8px 0' }}>
                  <div style={{ display:'flex', alignItems:'center', gap:8 }}>
                    <button type="button" onClick={() => (soloMezzi ? onApriMezzo && onApriMezzo(v) : setAperto(open ? null : k))} style={{ flex:1, minWidth:0, background:'none', border:'none', padding:0, display:'flex', justifyContent:'space-between', alignItems:'center', gap:8, textAlign:'left' }}>
                      <span style={{ minWidth:0 }}>
                        <span style={{ display:'block', fontWeight:700, fontSize:13.5, color: ink }}>{v.targa}</span>
                        <span style={{ display:'block', fontSize:11.5, color: muted }}>{nomeMezzo(v)}{s.ultimaISO ? ` · ultimo ${fmtDate(s.ultimaISO)}` : ''}</span>
                      </span>
                      <span style={{ color: muted }}>{open ? '▲' : '▼'}</span>
                    </button>
                    <span style={{ fontSize:10.5, fontWeight:700, background:s.bg, color:s.fg, padding:'2px 8px', borderRadius:999, flexShrink:0 }}>{s.label}</span>
                    <label title="Segna come fatto per quest'auto" style={{ display:'flex', alignItems:'center', flexShrink:0, cursor: 'pointer' }}>
                      <input type="checkbox" checked={s.label === 'Fatto'} onChange={(e) => flaggaAuto(t, v.id, e.target.checked)} style={{ width:20, height:20, accentColor: theme.primary || '#33594E' }} />
                    </label>
                  </div>
                  {open && !soloMezzi && (
                    <div style={{ marginTop:8 }}>
                      <ChecklistPassi steps={t.passi} esecuzioni={(t.esecuzioni || []).filter(e => e.mezzo === v.id)} extra={{ mezzo: v.id }} mostraDataKm vehicle={v} onSalvaCampoVeicolo={(patch) => onPatchVeicolo && onPatchVeicolo(v, patch)} onSalva={(nuova) => onSalvaAuto(t, v.id, nuova)} />
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        );
      })}
    </>
  );
}

/* ---- Procedure ricorrenti per modulo (scheda Scadenze / Controlli) ---- */
function filtraRicorrenti(rows, modulo) {
  return (rows || [])
    .filter(r => (r.modulo || 'Struttura') === modulo && !isTagliando(r) && r.tipo !== 'Lavaggio')
    .filter(r => { const g = daysUntil(r.prossimaScadenza); return g == null || g <= 45; })
    .sort((a, b) => (a.prossimaScadenza || '9999').localeCompare(b.prossimaScadenza || '9999'));
}
function ControlliRicorrenti({ modulo, theme, veicoli }) {
  const ricT = useSupaTable('manutenzioni_ricorrenti', 'id', [], ['ultimaEsecuzione', 'prossimaScadenza']);
  return <ListaRicorrenti rows={filtraRicorrenti(ricT.rows, modulo)} ready={ricT.ready} modulo={modulo} theme={theme} veicoli={veicoli} />;
}
function ListaRicorrenti({ rows, ready, modulo, theme, veicoli, onModifica }) {
  const surface = theme.surface || '#FFFFFF';
  const line = theme.line || '#E2E0D2';
  const ink = theme.ink || '#212823';
  const muted = theme.muted || '#6E7972';
  const stato = (r) => {
    const g = daysUntil(r.prossimaScadenza);
    if (g == null) return { label: 'Nessuna scadenza', bg: '#EAE7DC', fg: '#6E7972' };
    if (g <= 30) return { label: g < 0 ? 'Scaduta' : 'Urgente', bg: '#FDECEA', fg: '#B71C1C' };
    return { label: 'Attenzione', bg: '#FBF1DC', fg: '#9A6B03' };
  };
  return (
    <div style={{ marginTop: 16 }}>
      <div style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: 11.5, textTransform: 'uppercase', letterSpacing: '0.06em', color: ink, marginBottom: 8 }}>
        Procedure ricorrenti ({rows.length})
      </div>
      {ready && rows.length === 0 && <div style={{ fontSize: 12.5, color: muted }}>Nessuna procedura ricorrente per questo modulo.</div>}
      {rows.map(r => {
        const s = stato(r);
        const ambito = modulo === 'Ausili'
          ? descrizioneAmbitoAusili(r.ambito)
          : modulo === 'Struttura'
            ? (r.ambito && r.ambito.startsWith('piano:') ? `Piano ${r.ambito.slice(6)}` : (r.ambito && r.ambito.startsWith('nucleo:') ? `Nucleo ${r.ambito.slice(7)}` : 'Tutta la struttura'))
            : modulo === 'Mezzi'
              ? (r.ambito && r.ambito.startsWith('mezzo:') ? ((veicoli || []).find(v => v.id === r.ambito.slice(6))?.targa || 'Mezzo') : 'Tutti i mezzi')
              : null;
        return (
          <div key={r.id} onClick={() => onModifica && onModifica(r)} style={{ background: surface, border: `1px solid ${line}`, borderRadius: 12, padding: '10px 12px', marginBottom: 8, cursor: onModifica ? 'pointer' : 'default' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', gap: 8, alignItems: 'flex-start' }}>
              <div style={{ minWidth: 0, flex: 1 }}>
                <div style={{ fontWeight: 700, fontSize: 13.5, color: ink }}>{r.titolo || 'Senza titolo'}</div>
                <div style={{ fontSize: 11.5, color: muted, marginTop: 2 }}>{r.frequenza || '—'}{ambito ? ` · ${ambito}` : ''}</div>
                <div style={{ fontSize: 11.5, color: muted, marginTop: 2 }}>Ultima: {fmtDate(r.ultimaEsecuzione)} · Prossima: {fmtDate(r.prossimaScadenza)}</div>
              </div>
              <span style={{ fontSize: 10, fontWeight: 700, background: s.bg, color: s.fg, padding: '2px 7px', borderRadius: 999, flexShrink: 0 }}>{s.label}</span>
            </div>
          </div>
        );
      })}
    </div>
  );
}

// Quantità da un valore scritto a mano: "1,5 L" → 1500 ml, "100 ml" → 100. Senza unità: sotto 10 sono litri, altrimenti ml.
function parseMl(valore) {
  if (valore == null || valore === '') return null;
  const m = String(valore).toLowerCase().replace(',', '.').match(/(\d+(?:\.\d+)?)\s*(ml|l|lt|litri|litro)?/);
  if (!m) return null;
  const n = Number(m[1]);
  if (m[2] === 'ml') return Math.round(n);
  if (m[2] && m[2].startsWith('l')) return Math.round(n * 1000);
  return n < 10 ? Math.round(n * 1000) : Math.round(n);
}
// Tagliandi di un mezzo: ricavati dalle checklist completate in Scadenze; restano anche i manuali già inseriti.
function tagliandiDi(v, ricorrenti) {
  const num = (x) => (x == null || x === '' ? null : Number(x));
  const procs = (ricorrenti || []).filter(r => (r.tipo === 'Tagliandino interno' || /checklist/i.test(r.titolo || '')) && r.modulo === 'Mezzi');
  const daChecklist = [];
  procs.forEach(p => {
    const voci = (p.passi || '').split('\n').map(x => x.replace(/^\s*\d+[.)]\s*/, '').trim()).filter(Boolean);
    const iOlio = voci.findIndex(x => /olio.*motore/i.test(x));
    const iPara = voci.findIndex(x => /paraflu/i.test(x));
    (p.esecuzioni || []).filter(e => e.mezzo === v.id && e.completata).forEach(e => {
      daChecklist.push({
        id: e.id, fonte: 'checklist',
        data: e.data || (e.completataIl || '').slice(0, 10) || null,
        km: num(e.km),
        olioMl: iOlio >= 0 ? parseMl((e.valori || {})[iOlio]) : null,
        paraMl: iPara >= 0 ? parseMl((e.valori || {})[iPara]) : null,
        problemi: e.problemi || null, riparazioni: e.riparazioni || null, note: e.note || null,
        voci: voci.map((testo, i) => ({ testo, ok: (e.passi || []).includes(i), valore: (e.valori || {})[i] || null })),
      });
    });
  });
  const manuali = (v.gomme?.tagliandiTrim || []).map(t => ({ ...t, fonte: 'manuale' }));
  return [...daChecklist, ...manuali].filter(t => t.data).sort((a, b) => (a.data < b.data ? 1 : -1));
}
// Dalla checklist di un mezzo: aggiorna i km totali e crea il check trimestrale per ogni checklist completata.
function aggiornamentoDaChecklist(raw, t, nuovaLista) {
  if (!raw) return null;
  const kmNuovi = Math.max(0, ...nuovaLista.map(e => Number(e.km) || 0));
  const kmAttuali = Number(raw.km || 0);
  if (kmNuovi <= kmAttuali) return null;
  return { ...raw, km: kmNuovi, km_aggiornato: todayISO() };
}

function MezziModule({ onHome, initialNotification }) {
  const vehiclesT = useSupaTable('vehicles', 'id', SEED_VEHICLES, ['assicurazione', 'revisione', 'bollo', 'tagliando']);
  const maintsT = useSupaTable('maints', 'id', SEED_MAINTS, ['data']);
  const modificaIntervento = async (id, patch) => { const orig = (maintsT.rows || []).find(x => x.id === id); if (!orig) return 'Intervento non trovato.'; const { error } = await maintsT.save({ ...orig, ...patch }); return error ? ('Errore: ' + error.message) : null; };
  const ricT = useSupaTable('manutenzioni_ricorrenti', 'id', [], ['ultimaEsecuzione', 'prossimaScadenza']);
  const tecniciT = useSupaTable('tecnici', 'id', [], []);
  // Appuntamento del cambio gomme di ogni mezzo: e' un intervento programmato.
  const vehiclesConAppuntamento = (vehiclesT.rows || []).map(v => {
    const app = maintsT.rows.find(m => m.targa === v.targa && (m.descrizione || '').startsWith('Cambio gomme') && m.stato === 'Programmato');
    const off = app ? (app.officina || ((app.descrizione || '').match(/presso (.+)$/) || [])[1] || '') : '';
    return { ...v, gomme: { ...(v.gomme || {}), appuntamentoCambio: app?.appuntamento || null, orarioCambio: app?.appuntamento_ora || null, officinaCambio: off || null, officinaUnaTantum: app ? !app.officina : false } };
  });
  async function salvaAppuntamentoGomme(v, data, ora, off, una) {
    const esistente = maintsT.rows.find(m => m.targa === v.targa && (m.descrizione || '').startsWith('Cambio gomme') && m.stato === 'Programmato');
    if (!data) {
      if (esistente) { const { error } = await maintsT.remove(esistente); flash(error ? 'Errore: ' + error.message : 'Appuntamento tolto'); }
      return;
    }
    const base = esistente || { id: nuovoUuid(), targa: v.targa, tipo: 'Ordinaria', priorita: 'Media', stato: 'Programmato', costo: null, note: '', km: null };
    const record = { ...base, data, appuntamento: data, appuntamento_ora: ora || null, officina: una ? '' : (off || ''), descrizione: una && off ? `Cambio gomme · presso ${off}` : 'Cambio gomme' };
    const { error } = await maintsT.save(record);
    flash(error ? 'Errore: ' + error.message : 'Appuntamento salvato');
  }
  // Apre la scheda del mezzo (sezione Veicoli) con il cambio gia' pronto, anche partendo da un'altra scheda.
  const apriSchedaMezzo = (v, conCambio) => {
    if (tab !== 'veicoli') saltaResetRef.current = true;
    setTab('veicoli');
    setView({ name: 'detail', id: v.id, apriCambio: !!conCambio });
  };
  const apriCambioDaScadenza = (v) => apriSchedaMezzo(v, true);
  // Tagliando: prenotazione dalla scheda Scadenze; eseguito = prossima scadenza tra un anno.
  // Voci della checklist del tagliandino: quelle della procedura "Tagliandino interno", altrimenti un elenco base.
  const vociTrim = (() => {
    const proc = (ricT.rows || []).find(r => (r.tipo === 'Tagliandino interno' || /checklist/i.test(r.titolo || '')) && r.modulo === 'Mezzi');
    const voci = (proc?.passi || '').split('\n').map(x => x.replace(/^\s*\d+[.)]\s*/, '').trim()).filter(Boolean);
    return voci.length ? voci : CHECKLIST_MEZZI_DEFAULT;
  })();
  const tagliandoPrenotato = (v) => maintsT.rows.find(m => m.targa === v.targa && (m.descrizione || '').startsWith('Tagliando') && m.stato === 'Programmato');
  async function prenotaTagliando(v, data, ora, off) {
    const esistente = tagliandoPrenotato(v);
    const base = esistente || { id: nuovoUuid(), targa: v.targa, tipo: 'Ordinaria', priorita: 'Media', stato: 'Programmato', costo: null, note: '', km: null };
    const { error } = await maintsT.save({ ...base, data, appuntamento: data, appuntamento_ora: ora || null, officina: off || '', descrizione: 'Tagliando' });
    flash(error ? 'Errore: ' + error.message : 'Tagliando prenotato');
  }
  async function cancellaTagliandoPrenotato(v) {
    const esistente = tagliandoPrenotato(v);
    if (!esistente) return;
    const { error } = await maintsT.remove(esistente);
    flash(error ? 'Errore: ' + error.message : 'Prenotazione cancellata');
  }
  async function eseguiTagliando(v, km) {
    const oggi = todayISO();
    const esistente = tagliandoPrenotato(v);
    if (esistente) await maintsT.save({ ...esistente, stato: 'Completato', data: oggi, km: Number(km) || null, appuntamento: null, appuntamento_ora: null });
    const raw = vehiclesT.rows.find(x => x.id === v.id) || v;
    const { error } = await vehiclesT.save({ ...raw, tagliando: aggiungiMesi(oggi, 12), km: Math.max(Number(raw.km || 0), Number(km) || 0), km_aggiornato: oggi });
    flash(error ? 'Errore: ' + error.message : 'Tagliando eseguito, prossimo tra un anno');
  }
  // Modifica ed eliminazione di un tagliando (stesse regole del form delle procedure).
  async function salvaModificaTagliando(r) {
    const corrente = ricT.rows.find(x => x.id === r.id);
    const { error } = await ricT.save({ ...r, esecuzioni: corrente?.esecuzioni ?? r.esecuzioni ?? [] });
    if (error) setToast('Errore: ' + error.message); else { setToast('Tagliando aggiornato'); goBack(); }
  }
  async function salvaNuovaProcedura(r) {
    const { error } = await ricT.save({ ...r, esecuzioni: [] });
    if (error) setToast('Errore: ' + error.message); else { setToast('Procedura creata'); goBack(); }
  }
  async function eliminaTagliando(r) {
    const { error } = await ricT.remove(r);
    if (error) setToast('Errore: ' + error.message); else { setToast('Tagliando eliminato'); goBack(); }
  }
  // Salva le spunte di un'auto nel tagliando e ricalcola le date della procedura.
async function salvaTagliandoAuto(t, mezzoId, nuovaLista) {
    const tutte = [...(t.esecuzioni || []).filter(e => e.mezzo !== mezzoId), ...nuovaLista];
    const { _source, _date, _kind, ...base } = t;
    const { error } = await ricT.save({ ...base, esecuzioni: tutte, ...datiTagliando(t, tutte) });
    if (error) setToast('Errore: ' + error.message);
    const patch = aggiornamentoDaChecklist(vehiclesT.rows.find(x => x.id === mezzoId), t, nuovaLista);
    if (patch) {
      const { error: e2 } = await vehiclesT.save(patch);
      if (e2) setToast('Errore: ' + e2.message);
    }
  }
  const vehicles = vehiclesT.rows, maints = maintsT.rows;
  const ready = vehiclesT.ready && maintsT.ready;
  const dataError = vehiclesT.error || maintsT.error;
  const { nomeVisualizzato, hasPermission, isAdmin } = usePermessi();
  const tabConsentito = (key) => hasPermission(MEZZI_TAB_PERMESSI[key]);
  const navItemsConsentiti = MEZZI_NAV_ITEMS.filter(([key]) => tabConsentito(key));
  const moduloConsentito = isAdmin || hasPermission(MEZZI_MODULO_PERMESSO);
  const [params] = useState(DEFAULT_PARAMS);
  const [tab, setTab] = useState(() => (navItemsConsentiti[0] ? navItemsConsentiti[0][0] : 'veicoli'));
  const [view, setView] = useState(LIST_VIEW);
  const [toast, setToast] = useState('');
  const [showMenu, setShowMenu] = useState(false);
  useBackable(showMenu, setShowMenu);

  useBackable(tab, setTab);
  useBackable(view, setView);

  const saltaResetRef = useRef(false);
  useEffect(() => { if (saltaResetRef.current) { saltaResetRef.current = false; return; } setView(LIST_VIEW); }, [tab]);

  // Se la scheda corrente non e' (piu') autorizzata, riporta l'utente
  // sulla prima scheda consentita. Controllo di navigazione, non solo di UI.
  useEffect(() => {
    if (tabConsentito(tab)) return;
    if (navItemsConsentiti[0]) setTab(navItemsConsentiti[0][0]);
  }, [tab, isAdmin]);

  // Apertura diretta da una notifica.
  const notificationHandledRef = useRef(null);
  useEffect(() => {
    if (!initialNotification || !ready) return;
    const notificationKey = `${initialNotification.tipo}:${initialNotification.link_id}`;
    if (notificationHandledRef.current === notificationKey) return;
    if (initialNotification.tipo === 'anomalia_mezzi' && tabConsentito('manutenzioni')) {
      const m = maints.find(x => x.id === initialNotification.link_id);
      if (m) {
        notificationHandledRef.current = notificationKey;
        setTab('manutenzioni'); setView({ name: 'edit', m });
      }
    }
  }, [initialNotification, ready, maints]);

  const flash = (msg) => { setToast(msg); setTimeout(() => setToast(''), 2400); };

  async function salvaOTorna(azione, msgOk) {
    const { error } = await azione();
    if (error) { flash(error.message); return; }
    flash(msgOk);
    goBack();
  }
  const saveVehicle = (v) => {
    const corrente = vehiclesT.rows.find(x => x.id === v.id);
    const record = corrente && v.gomme ? { ...v, gomme: unisciGomme(corrente.gomme, v.gomme) } : v;
    return salvaOTorna(() => vehiclesT.save(record), 'Veicolo salvato');
  };
  // Salvataggi fatti dentro una scheda (appuntamento, km, cambio gomme): restano sulla schermata.
  async function salvaVeicoloNoUscita(v) {
    const corrente = vehiclesT.rows.find(x => x.id === v.id);
    const record = corrente && v.gomme ? { ...v, gomme: unisciGomme(corrente.gomme, v.gomme) } : v;
    const { error } = await vehiclesT.save(record);
    flash(error ? 'Errore: ' + error.message : 'Salvato');
  }
  const deleteVehicle = (v) => salvaOTorna(() => vehiclesT.remove(v), 'Veicolo eliminato');
  const saveMaint = async (m) => {
    const { error } = await maintsT.save(m);
    if (error) { flash(error.message); return; }
    flash(m.tipo === 'Segnalazione anomalia' ? 'Segnalazione inviata' : 'Intervento salvato');
    if (m.tipo === 'Segnalazione anomalia') {
      const v = vehicles.find(x => x.targa === m.targa);
      inviaNotifica({
        tipo: 'anomalia_mezzi',
        titolo: `🚗 Mezzi: anomalia ${v ? v.marca + ' ' + v.modello : m.targa}`,
        corpo: m.descrizione || 'Anomalia segnalata',
        linkId: m.id,
        inviata_da: m.segnalatoDa || nomeVisualizzato,
      });
    }
    goBack();
  };
  const deleteMaint = (m) => salvaOTorna(() => maintsT.remove(m), 'Intervento eliminato');

  // Gate d'ingresso al modulo: separato dal controllo sulle singole schede.
  if (!moduloConsentito) {
    return (
      <div style={{ minHeight: '100vh', background: MEZZI_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: MEZZI_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per accedere al modulo Mezzi.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: MEZZI_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  }

  if (!ready) {
    return (
      <div style={{ minHeight: '100vh', background: MEZZI_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', color: MEZZI_COLORS.muted, flexDirection: 'column', gap: 10, padding: 24, textAlign: 'center' }}>
        <span>Caricamento…</span>
        {dataError && <span style={{ color: MEZZI_COLORS.danger, fontSize: 13, maxWidth: 280 }}>{dataError}</span>}
      </div>
    );
  }
  const exportToExcel = () => {
    const dt = (iso) => (iso ? new Date(iso + 'T00:00:00') : '');

    // Foglio "Anagrafica Veicoli" - stesse intestazioni e ordine colonne del file originale
    const anagraficaRows = vehicles.map(v => ({
      'Targa': v.targa || '', 'Marca': v.marca, 'Modello': v.modello, 'Tipo': v.tipo,
      'Anno Immatricolazione': v.anno || '', 'Data Acquisto': '', 'Km Attuali': v.km || '',
      'Carburante': v.carburante || '', 'Colore': v.colore || '', 'Telaio': '',
      'Assicurazione Scad.': dt(v.assicurazione), 'Revisione Scad.': dt(v.revisione), 'Note': v.note || '',
    }));
    const wsAna = XLSX.utils.json_to_sheet(anagraficaRows, { cellDates: true });
    wsAna['!cols'] = [11, 9, 12, 9, 10, 12, 10, 11, 9, 18, 13, 13, 11, 26].map(w => ({ wch: w }));

    // Foglio "Registro Manutenzione" - IVA e Totale ricalcolati con l'aliquota corrente
    const registroRows = maints.map(m => {
      const v = vehicles.find(x => x.targa === m.targa);
      const costo = m.costo != null ? Number(m.costo) : '';
      const iva = costo !== '' ? Math.round(costo * (params.ivaRate / 100) * 100) / 100 : '';
      const totale = costo !== '' ? Math.round((costo + iva) * 100) / 100 : '';
      return {
        'ID': m.id, 'Targa Veicolo': m.targa || '', 'Marca / Modello': v ? `${v.marca} ${v.modello}` : '',
        'Tipo Veicolo': v ? v.tipo : '', 'Data Intervento': dt(m.data), 'Km al Momento': m.km || '',
        'Tipo Manutenzione': m.tipo, 'Descrizione Intervento': m.descrizione || '', 'Officina / Fornitore': m.officina || '',
        'Costo (€)': costo, 'IVA (€)': iva, 'Totale (€)': totale, 'Stato': m.stato,
      };
    });
    const wsReg = XLSX.utils.json_to_sheet(registroRows, { cellDates: true });
    wsReg['!cols'] = [10, 13, 18, 11, 13, 12, 16, 28, 16, 10, 9, 10, 16].map(w => ({ wch: w }));

    // Foglio "Parametri" - le stesse soglie/aliquote usate nell'app
    const parametriRows = [
      { 'Parametro': 'Giorni preavviso scadenza URGENTE', 'Valore': params.urgentDays, 'Unità': 'giorni' },
      { 'Parametro': 'Giorni preavviso scadenza MEDIA', 'Valore': params.mediumDays, 'Unità': 'giorni' },
      { 'Parametro': 'Aliquota IVA applicata', 'Valore': params.ivaRate, 'Unità': '%' },
    ];
    const wsPar = XLSX.utils.json_to_sheet(parametriRows);
    wsPar['!cols'] = [30, 10, 10].map(w => ({ wch: w }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, wsAna, 'Anagrafica Veicoli');
    XLSX.utils.book_append_sheet(wb, wsReg, 'Registro Manutenzione');
    XLSX.utils.book_append_sheet(wb, wsPar, 'Parametri');

    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `registro_manutenzione_veicoli_${stamp}.xlsx`);
    goBack();
    flash('File Excel scaricato');
  };

  let content;
  if (!tabConsentito(tab)) {
    content = (
      <div style={{ minHeight: '100vh', background: MEZZI_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: MEZZI_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per vedere questa sezione.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: MEZZI_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  } else if (tab === 'veicoli') {
    if (view.name === 'detail') content = <VeicoloDetail vehicle={vehicles.find(v => v.id === view.id)} maints={maints} onModificaIntervento={modificaIntervento} params={params} onBack={() => goBack()} onEdit={(v) => setView({ name: 'edit', v })} onDelete={deleteVehicle} onSaveGomme={(v, patch, manutenzione) => { if (manutenzione) saveMaint(manutenzione); salvaVeicoloNoUscita({ ...v, ...patch }); }} ricorrenti={ricT.rows} vociTrim={vociTrim} onSalvaTagliando={salvaTagliandoAuto} apriCambio={!!view.apriCambio} />;
    else if (view.name === 'add') content = <VehicleForm onSave={saveVehicle} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <VehicleForm initial={view.v} onSave={saveVehicle} onCancel={() => goBack()} />;
    else content = <VeicoliScreen vehicles={vehicles} ricorrenti={ricT.rows} onEsporta={() => scaricaXlsx(generaFlottaXlsx(vehicles, maintsT.rows, ricT.rows), 'Flotta mezzi.xlsx')} maints={maints} params={params} onOpen={(v) => setView({ name: 'detail', id: v.id })} onAdd={() => setView({ name: 'add' })} onMenu={() => setShowMenu(true)} onHome={onHome} />;
  } else if (tab === 'manutenzioni') {
    if (view.name === 'add') content = <MaintForm vehicles={vehicles} maints={maints} params={params} onSave={saveMaint} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <MaintForm initial={view.m} vehicles={vehicles} maints={maints} params={params} onSave={saveMaint} onCancel={() => goBack()} onDelete={deleteMaint} />;
    else content = <ManutenzioniScreen maints={maints} vehicles={vehicles} onOpen={(m) => setView({ name: 'edit', m })} onAdd={() => setView({ name: 'add' })} onMenu={() => setShowMenu(true)} onHome={onHome} onComplete={(m) => saveMaint({ ...m, stato: 'Completato' })} onAppuntamento={(m, data, ora) => (!data && (m.descrizione || '').startsWith('Cambio gomme') ? maintsT.remove(m) : saveMaint({ ...m, appuntamento: data || null, appuntamento_ora: ora || null }))} onEseguiCambio={(m) => { const v = vehicles.find(x => x.targa === m.targa); if (v) apriSchedaMezzo(v, true); }} />;
  } else if (tab === 'segnalazioni') {
    if (view.name === 'add') {
      content = <SegnalazioneAnomaliaForm vehicles={vehicles} onSave={(seg) => saveMaint(seg)} onCancel={() => goBack()} />;
    } else {
      const segnalazioni = [...maints]
        .filter(m => m.tipo === 'Segnalazione anomalia' && m.stato !== 'Completato')
        .sort((a, b) => ({ Alta: 0, Media: 1, Bassa: 2 }[a.priorita] ?? 1) - ({ Alta: 0, Media: 1, Bassa: 2 }[b.priorita] ?? 1));
      content = (
        <div style={{ minHeight: '100vh', background: MEZZI_COLORS.bg }}>
          <TopBar theme={MEZZI_COLORS} title="Segnalazioni" subtitle={`${segnalazioni.length} anomalie segnalate`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={() => setShowMenu(true)} />} />
          <div style={{ padding: 14 }}>
            {segnalazioni.length === 0 && <Empty theme={MEZZI_COLORS} icon={AlertTriangle} text="Nessuna segnalazione ancora." />}
            <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
              {segnalazioni.map(m => {
                const v = vehicles.find(x => x.targa === m.targa);
                return (
                  <Card theme={MEZZI_COLORS} key={m.id}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 8 }}>
                      <div style={{ minWidth: 0, flex: 1 }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: 7, marginBottom: 5 }}>
                          <Pill style={PRIORITA_STYLE[m.priorita] || PRIORITA_STYLE.Media}>{m.priorita || 'Media'}</Pill>
                          <span style={{ fontSize: 11.5, color: MEZZI_COLORS.muted }}>{fmtDate(m.data)}</span>
                        </div>
                        <div style={{ fontWeight: 600, fontSize: 13.5, marginBottom: 4 }}>{m.descrizione || '—'}</div>
                        <Plate targa={m.targa} size="sm" />
                        {v && <div style={{ fontSize: 11.5, color: MEZZI_COLORS.muted, marginTop: 3 }}>{nomeMezzo(v)}</div>}
                        {m.segnalatoDa && <div style={{ fontSize: 11, color: MEZZI_COLORS.muted, marginTop: 3 }}>Da: {m.segnalatoDa}</div>}
                      </div>
                      <Pill style={{ bg: '#FBEDD2', fg: '#8A5A00' }}>{m.stato}</Pill>
                    </div>
                  </Card>
                );
              })}
            </div>
          </div>
          <FAB onClick={() => setView({ name: 'add' })} label="Segnala" visible />
        </div>
      );
    }
  } else if (tab === 'scadenze') {
    if (view.name === 'nuovaProcedura') content = <RicorrenteForm initial={null} tipoIniziale="Lavaggio" categorieDisponibili={[...new Set((ricT.rows || []).map(r => r.categoria).filter(Boolean))].sort()} onSave={salvaNuovaProcedura} onCancel={() => goBack()} />;
    else if (view.name === 'editTagliando') content = <RicorrenteForm initial={view.t} categorieDisponibili={[...new Set((ricT.rows || []).map(r => r.categoria).filter(Boolean))].sort()} onSave={salvaModificaTagliando} onCancel={() => goBack()} onDelete={eliminaTagliando} />;
    else content = (<>
      <ScadenzeScreen vehicles={vehiclesConAppuntamento} params={params} onMenu={() => setShowMenu(true)} onHome={onHome} onSaveGomme={(v, data, ora, off, una) => salvaAppuntamentoGomme(v, data, ora, off, una)} maints={maintsT.rows} ricorrenti={ricT.rows} onPrenotaTagliando={prenotaTagliando} onCancellaTagliando={cancellaTagliandoPrenotato} onEseguiTagliando={eseguiTagliando} onEseguiCambio={apriCambioDaScadenza} officine={elencoOfficine(tecniciT.rows, maints, vehicles)} onAggiornaGomme={(v, patch) => salvaVeicoloNoUscita({ ...v, gomme: { ...(v.gomme || {}), ...patch } })} onPatchVeicolo={(v, patch) => salvaVeicoloNoUscita({ ...v, ...patch })} />
      <div style={{ padding: '0 14px 14px' }}>
        <div style={{ display:'flex', justifyContent:'flex-end', marginBottom:6 }}>
          <button type="button" onClick={() => setView({ name: 'nuovaProcedura' })} style={{ padding:'7px 12px', borderRadius:10, border:'none', background:MEZZI_COLORS.primary, color:'#fff', fontWeight:700, fontSize:12.5 }}>+ Procedura</button>
        </div>
        <SectionLabel theme={MEZZI_COLORS}>Lavaggi e sanificazione</SectionLabel>
        <TagliandoSection tagliandi={ricT.rows.filter(r => r.tipo === 'Lavaggio' && r.modulo === 'Mezzi')} veicoli={vehicles} onSalvaAuto={salvaTagliandoAuto} onPatchVeicolo={(v, patch) => salvaVeicoloNoUscita({ ...v, ...patch })} onModifica={(t) => setView({ name: 'editTagliando', t })} theme={MEZZI_COLORS} />
        <TagliandoSection tagliandi={ricT.rows.filter(r => r.tipo === 'Tagliandino interno' && r.modulo === 'Mezzi')} veicoli={vehicles} soloMezzi onApriMezzo={(v) => apriSchedaMezzo(v, false)} onSalvaAuto={salvaTagliandoAuto} onPatchVeicolo={(v, patch) => salvaVeicoloNoUscita({ ...v, ...patch })} onModifica={(t) => setView({ name: 'editTagliando', t })} theme={MEZZI_COLORS} />
        <ListaRicorrenti rows={filtraRicorrenti(ricT.rows, 'Mezzi')} ready={ricT.ready} modulo="Mezzi" theme={MEZZI_COLORS} veicoli={vehicles} onModifica={(r) => setView({ name: 'editTagliando', t: r })} />
      </div>
    </>);
  } else {
    if (view.name === 'officine') content = <OfficineMezzi tecnici={tecniciT.rows} onBack={() => goBack()} />;
    else content = <DashboardScreen vehicles={vehicles} maints={maints} params={params} onMenu={() => setShowMenu(true)} onHome={onHome} onVai={(t) => setTab(t)} onOfficine={() => setView({ name: 'officine' })} />;
  }

  return (
    <div style={{ minHeight: '100vh', background: MEZZI_COLORS.bg, fontFamily: 'Inter, sans-serif', color: MEZZI_COLORS.ink, maxWidth: 480, margin: '0 auto', position: 'relative' }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Archivo:wght@700;800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');
        * { box-sizing: border-box; }
        input:focus, select:focus, textarea:focus { border-color: ${MEZZI_COLORS.primary} !important; }
      `}</style>
      <div style={{ paddingBottom: 78 }}>{content}</div>
      {view.name === 'list' && <BottomNav theme={MEZZI_COLORS} tab={tab} setTab={setTab} items={navItemsConsentiti} badges={{ manutenzioni: contaInterventi(maintsT.rows), scadenze: contaScadenze(vehicles, maintsT.rows, params) }} />}
      {showMenu && <MenuSheet theme={MEZZI_COLORS} onClose={() => goBack()} onExport={exportToExcel} exportSub="Scarica anagrafica e registro in .xlsx" />}
      {toast && (
        <div style={{ position: 'fixed', bottom: view.name === 'list' ? 92 : 20, left: '50%', transform: 'translateX(-50%)', background: MEZZI_COLORS.primaryDeep, color: '#fff', padding: '10px 18px', borderRadius: 999, fontSize: 13, fontWeight: 600, display: 'flex', alignItems: 'center', gap: 7, zIndex: 30, maxWidth: 400 }}>
          <Check size={15} /> {toast}
        </div>
      )}
    </div>
  );
}

/* ---------- design tokens ---------- */
const CARROZZINE_COLORS = {
  bg: '#F4F1E9',
  surface: '#FFFFFF',
  ink: '#212823',
  muted: '#6E7972',
  line: '#E2E0D2',
  primary: '#33594E',
  primaryDeep: '#1E3830',
  amber: '#C6790C',
  danger: '#B23A2E',
  ok: '#3C7A5C',
  info: '#2C5C82',
};

const NUCLEO_COLORS = {
  'Rosso': { bg: '#F9D9D6', fg: '#8A2A20', dot: '#D8392C' },
  'Grigio': { bg: '#DEDEDE', fg: '#3A3A3A', dot: '#6B6B6B' },
  'Giallo': { bg: '#FBEBBE', fg: '#7A5A00', dot: '#EFB81C' },
  'Verde': { bg: '#CFE9D1', fg: '#215A2A', dot: '#3EA24C' },
  'Bianco': { bg: '#F1F0EC', fg: '#4A4A46', dot: '#C7C4B8' },
  'Blu': { bg: '#D2DEEF', fg: '#1E3D66', dot: '#3363A8' },
  'IKEA': { bg: '#E3DCF1', fg: '#4C3B75', dot: '#8E7CC3' },
  'Terra': { bg: '#F7D6E8', fg: '#8A2159', dot: '#D93B8C' },
  'Palestra FKT': { bg: '#D9F0E1', fg: '#1F6B45', dot: '#4FAE79' },
  'Primo Piano': { bg: '#E4DEF0', fg: '#4C3B75', dot: '#9A87C9' },
};
const NUCLEI = Object.keys(NUCLEO_COLORS);

const STATO_STYLE = {
  'Disponibile': { bg: '#DCEEE3', fg: '#1F6B45' },
  'In uso': { bg: '#DCE8F0', fg: '#1E4D73' },
  'Manutenzione': { bg: '#FBEDD2', fg: '#8A5A00' },
  'Fuori uso': { bg: '#F7DCD9', fg: '#A3352A' },
  'Scorta': { bg: '#E7E3F5', fg: '#4B3B87' },
};
const STATI_CARROZZINA = Object.keys(STATO_STYLE);

const COND_STYLE = {
  'OK': { bg: '#DCEEE3', fg: '#1F6B45' },
  'Sostituito': { bg: '#DCE8F0', fg: '#1E4D73' },
  'Da sistemare': { bg: '#FBEDD2', fg: '#8A5A00' },
  'Mancante': { bg: '#F7DCD9', fg: '#A3352A' },
};
const CONDIZIONI = ['OK', 'Da sistemare', 'Sostituito', 'Mancante'];
const TIPOLOGIE = ['Standard', 'Reclinabile', 'Bascula', 'Transito'];
const FORNITORI = ['Melo', 'Ats', 'Ospite'];

const COMPONENTI = [
  ['gomme', 'Gomme'], ['mozzi', 'Mozzi'], ['freni', 'Freni'], ['pedalini', 'Pedalini'],
  ['braccioli', 'Braccioli'], ['portaborraccia', 'Portaborraccia'], ['tavolino', 'Tavolino'],
  ['manopole', 'Manopole'], ['seduta', 'Seduta'], ['poggiatesta', 'Poggiatesta'], ['pulizia', 'Pulizia'],
];
const CARROZZINE_NAV_ITEMS = [
  ['carrozzine', Armchair, 'Tipologia'],
  ['controlli', ClipboardList, 'Controlli'],
  ['nuclei', Layers, 'Nuclei'],
  ['riepilogo', BarChart3, 'Riepilogo'],
  ['segnalazioni', AlertTriangle, 'Segnala'],
];
// Permesso di accesso al modulo Carrozzine nel suo complesso (gate d'ingresso).
const CARROZZINE_MODULO_PERMESSO = 'carrozzine.visualizza';
// Permesso granulare per ogni scheda. Chiavi allineate esattamente a quelle
// gia' presenti in "permessi" su Supabase (confermate manualmente).
const CARROZZINE_TAB_PERMESSI = {
  carrozzine: 'carrozzine.carrozzine',
  deambulatori: 'carrozzine.carrozzine',
  mobilizzatori: 'carrozzine.carrozzine',
  controlli: 'carrozzine.controlli',
  nuclei: 'carrozzine.nuclei',
  riepilogo: 'carrozzine.riepilogo',
  segnalazioni: 'carrozzine.segnala',
  mie_segnalazioni: 'carrozzine.mie_segnalazioni',
};

/* ---------- helpers ---------- */
const needsAttention = (w) => Object.values(w.c || {}).some(v => v === 'Da sistemare' || v === 'Mancante');
const attentionCount = (w) => Object.values(w.c || {}).filter(v => v === 'Da sistemare' || v === 'Mancante').length;
const labelOf = (w) => [w.marca, w.modello].filter(Boolean).join(' ') || 'Ausilio senza marca';
const fmtCarrozzinaId = (id) => String(id).padStart(4, '0');
const fmtAusilioId = (w) => (w.codice ? w.codice : (w.categoria === 'Deambulatore' ? 'D' + String(w.id).padStart(2, '0') : fmtCarrozzinaId(w.id)));

/* ---------- Controlli periodici ---------- */
const ESITI_CONTROLLO = ['OK', 'OK con osservazioni', 'Problema rilevato', 'Non effettuato'];
const ESITO_STYLE = {
  'OK': { bg: '#DCEEE3', fg: '#1F6B45' },
  'OK con osservazioni': { bg: '#FBEDD2', fg: '#8A5A00' },
  'Problema rilevato': { bg: '#F7DCD9', fg: '#A3352A' },
  'Non effettuato': { bg: '#EAE7DC', fg: '#6E7972' },
};
const PERIODICITA_OPZIONI = [3, 6, 12];
const CONTROLLO_FINESTRA_SCADENZA_GIORNI = 30;

const CONTROLLO_STATO_STYLE = {
  scaduto: { bg: '#F7DCD9', fg: '#A3352A', label: 'Scaduto' },        // rosso
  in_scadenza: { bg: '#FBE3C7', fg: '#B15C00', label: 'In scadenza' }, // arancio
  programmato: { bg: '#FDF3D0', fg: '#8A6000', label: 'Programmato' }, // ambra/giallo caldo
  effettuato: { bg: '#DCEEE3', fg: '#1F6B45', label: 'Effettuato' },   // verde
  annullato: { bg: '#EAE7DC', fg: '#6E7972', label: 'Annullato' },
};

// Colori "accento" (saturi) usati SOLO per i pallini dei titoli sezione nell'agenda
// e per i badge evidenziati nella scheda carrozzina. Non tocca CONTROLLO_STATO_STYLE,
// che resta invariato per i pill di stato nelle righe/dettaglio controllo.
const CONTROLLO_ACCENT = {
  scaduto: '#8B0000',
  in_scadenza: '#FF8C00',
  programmato: '#FFD700',
  effettuato: '#228B22',
};

// Classifica un controllo in una delle categorie della UI, a partire dallo stato e dalla data.
function classificaControllo(c) {
  if (c.stato === 'Effettuato') return 'effettuato';
  if (c.stato === 'Annullato') return 'annullato';
  const giorni = daysUntil(c.data_programmata);
  if (giorni != null && giorni < 0) return 'scaduto';
  if (giorni != null && giorni <= CONTROLLO_FINESTRA_SCADENZA_GIORNI) return 'in_scadenza';
  return 'programmato';
}

// Aggiunge N mesi a una data ISO, riportando il giorno all'ultimo del mese se necessario
// (es. 31/01 + 1 mese non deve "scavalcare" a marzo).
function aggiungiMesi(iso, mesi) {
  const [y, m, d] = iso.split('-').map(Number);
  const totMesi = (m - 1) + Number(mesi || 6);
  const annoTarget = y + Math.floor(totMesi / 12);
  const meseTarget = ((totMesi % 12) + 12) % 12; // 0-based
  const ultimoGiorno = new Date(annoTarget, meseTarget + 1, 0).getDate();
  const giorno = Math.min(d, ultimoGiorno);
  return `${annoTarget}-${String(meseTarget + 1).padStart(2, '0')}-${String(giorno).padStart(2, '0')}`;
}

/* ---------- small UI atoms ---------- */
function NucleoTag({ nucleo }) {
  if (!nucleo) return <span style={{ fontSize: 12, color: CARROZZINE_COLORS.muted }}>Nucleo n.d.</span>;
  const s = NUCLEO_COLORS[nucleo] || { bg: '#EEE', fg: CARROZZINE_COLORS.muted, dot: '#999' };
  return (
    <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5, background: s.bg, color: s.fg, fontSize: 11, fontWeight: 700, padding: '3px 9px 3px 7px', borderRadius: 999 }}>
      <span style={{ width: 7, height: 7, borderRadius: 999, background: s.dot, flexShrink: 0 }} />
      {nucleo}
    </span>
  );
}

const selectStyle = (s) => ({
  width: '100%', boxSizing: 'border-box', padding: '8px 10px', borderRadius: 9, border: 'none',
  fontSize: 12.5, fontWeight: 700, fontFamily: 'Inter, sans-serif', background: s.bg, color: s.fg,
  outline: 'none', appearance: 'none', WebkitAppearance: 'none',
});

/* ---------- Carrozzine ---------- */
// Selettore delle tipologie di ausili, mostrato in cima alla scheda Tipologia.
const TIPOLOGIE_AUSILI = [['carrozzine', 'Carrozzine'], ['deambulatori', 'Deambulatori'], ['mobilizzatori', 'Mobilizzatori']];
function SelettoreTipologia({ valore, onChange }) {
  return (
    <div style={{ display:'flex', background:'#F2EEF8', borderRadius:999, padding:3, margin:'10px 14px 0' }}>
      {TIPOLOGIE_AUSILI.map(([k, l]) => (
        <button key={k} type="button" onClick={() => onChange(k)} style={{ flex:1, border:'none', borderRadius:999, padding:'7px 4px', fontSize:12.5, fontWeight:700, cursor:'pointer', background: valore === k ? CARROZZINE_COLORS.primary : 'transparent', color: valore === k ? '#fff' : CARROZZINE_COLORS.primary }}>{l}</button>
      ))}
    </div>
  );
}

function CarrozzineScreen({ items, onOpen, onMenu, filtro, setFiltro, onHome, selettore, titolo, onAdd }) {
  const [q, setQ] = useState('');
  const filtered = items.filter(w => {
    if (filtro?.tipo === 'nucleo' && w.nucleo !== filtro.valore) return false;
    if (filtro?.tipo === 'stato' && (filtro.valore === '__nessuno__' ? !!w.stato : w.stato !== filtro.valore)) return false;
    if (filtro?.tipo === 'attenzione' && !needsAttention(w)) return false;
    if (filtro?.tipo === 'marca' && w.marca !== filtro.valore) return false;
    const hay = `${w.marca} ${w.modello} ${w.seriale} ${w.ospite} ${w.nucleo} ${w.id} ${fmtAusilioId(w)}`.toLowerCase();
    return hay.includes(q.toLowerCase());
  });

  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title={titolo || "Carrozzine"} subtitle={`${items.length} in archivio`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      {selettore}
      {onAdd && <div style={{ margin: '10px 14px 0' }}><button type="button" onClick={onAdd} style={{ width:'100%', padding:'11px', borderRadius:12, border:`1.5px dashed ${CARROZZINE_COLORS.primary}`, background:'#fff', color:CARROZZINE_COLORS.primary, fontWeight:700, fontSize:14, cursor:'pointer' }}>+ Aggiungi {titolo === 'Deambulatori' ? 'deambulatore' : titolo === 'Mobilizzatori' ? 'mobilizzatore' : 'carrozzina'}</button></div>}
      {items.filter(w => categoriaConBatteria(w) && scadenzaBatteria(w)).map(w => ({ w, d: scadenzaBatteria(w), days: daysUntil(scadenzaBatteria(w)) })).filter(x => x.days <= 45).map(({ w, d, days }) => (
        <div key={'bat' + w.id} style={{ margin: '10px 14px 0' }}>
          <Card theme={CARROZZINE_COLORS} style={{ borderLeft: `4px solid ${days < 0 ? '#B71C1C' : '#B15C00'}` }}>
            <div style={{ fontWeight: 700, fontSize: 13.5, color: days < 0 ? '#B71C1C' : '#8A5A00' }}>Batteria {days < 0 ? 'scaduta' : 'da sostituire'} · {labelOf(w)}</div>
            <div style={{ fontSize: 12, color: '#6E7972', marginTop: 2 }}>Entro il {fmtDate(d)}{days >= 0 ? ` (tra ${days} giorni)` : ''}</div>
          </Card>
        </div>
      ))}
      <div style={{ padding: 14 }}>
        <div style={{ position: 'relative', marginBottom: 10 }}>
          <Search size={16} style={{ position: 'absolute', left: 12, top: 12, color: CARROZZINE_COLORS.muted }} />
          <input value={q} onChange={e => setQ(e.target.value)} placeholder="Cerca numero, marca, modello, ospite…"
            style={{ width: '100%', boxSizing: 'border-box', padding: '11px 12px 11px 34px', borderRadius: 10, border: `1.5px solid ${CARROZZINE_COLORS.line}`, fontSize: 15, background: '#FCFBF7', outline: 'none' }} />
        </div>
        {filtro && (
          <div style={{ marginBottom: 10, display: 'flex', alignItems: 'center', gap: 8 }}>
            <span style={{ fontSize: 12, color: CARROZZINE_COLORS.muted }}>Filtro:</span>
            {filtro.tipo === 'nucleo' && <NucleoTag nucleo={filtro.valore} />}
            {filtro.tipo === 'stato' && filtro.valore === '__nessuno__' && <Pill style={{ bg: '#EAE7DC', fg: '#6E7972' }}>Senza stato assegnato</Pill>}
            {filtro.tipo === 'stato' && filtro.valore !== '__nessuno__' && <Pill style={STATO_STYLE[filtro.valore] || {}}>{filtro.valore}</Pill>}
            {filtro.tipo === 'attenzione' && <Pill style={{ bg: '#F7DCD9', fg: '#A3352A' }}>Da controllare</Pill>}
            {filtro.tipo === 'marca' && <Pill style={{ bg: '#E8EEF5', fg: '#1E4D73' }}>{filtro.valore}</Pill>}
            <button onClick={() => setFiltro(null)} style={{ background: 'none', border: 'none', color: CARROZZINE_COLORS.muted, fontSize: 12, textDecoration: 'underline' }}>rimuovi</button>
          </div>
        )}
        {filtered.length === 0 && <Empty theme={CARROZZINE_COLORS} icon={Armchair} text="Nessuna carrozzina trovata." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {filtered.map(w => {
            const att = attentionCount(w);
            return (
              <Card theme={CARROZZINE_COLORS} key={w.id} onClick={() => onOpen(w)}>
                <div style={{ display: 'flex', alignItems: 'flex-start', gap: 10 }}>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ marginBottom: 6 }}>
                      <div style={{ fontWeight: 800, fontSize: 18, fontFamily: "'IBM Plex Mono', monospace", letterSpacing: '.02em' }}>{fmtAusilioId(w)}</div>
                      <div style={{ fontSize: 13, color: CARROZZINE_COLORS.muted, marginTop: 2 }}>{[w.nominativo, labelOf(w)].filter(Boolean).join(' · ')}</div>
                    </div>
                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, marginBottom: w.ospite ? 6 : 0 }}>
                      <NucleoTag nucleo={w.nucleo} />
                      {w.stato && <Pill style={STATO_STYLE[w.stato]}>{w.stato}</Pill>}
                      {att > 0 && <Pill style={COND_STYLE['Mancante']}><AlertTriangle size={10} style={{ display: 'inline', marginRight: 3, marginBottom: -1 }} />{att}</Pill>}
                    </div>
                    {w.ospite && <div style={{ fontSize: 12, color: CARROZZINE_COLORS.muted, display: 'flex', alignItems: 'center', gap: 4 }}><User size={11} />{w.ospite}</div>}
                  </div>
                  <ChevronRight size={18} color={CARROZZINE_COLORS.muted} style={{ marginTop: 4, flexShrink: 0 }} />
                </div>
              </Card>
            );
          })}
        </div>
      </div>
    </>
  );
}

// Categorie degli ausili e logica della batteria e del controllo periodico (ISO 10535) per verticalizzatori e sollevatori.
const CATEGORIE_AUSILI = ['Carrozzina', 'Deambulatore', 'Verticalizzatore', 'Sollevatore'];
// Gruppi degli ausili: ogni gruppo ha la sua checklist, modificabile dalla scheda.
const CHECKLIST_DEFAULT_AUSILI = {
  Deambulatore: ['Freni', 'Ruote', 'Cestino', 'Portaborraccia', 'Manopole', 'Telaio'],
  Mobilizzatore: ['Batteria: carica e spia di stato', 'Imbracature e punti di aggancio: usura e danni', 'Ruote e freni', 'Pulsantiera e pannello di controllo', 'Cavi, bracci e colonna: usura e danni', 'Abbassamento di emergenza funzionante', 'Etichetta del prodotto leggibile'],
};
function gruppoAusilio(w) {
  if (w.categoria === 'Deambulatore') return 'Deambulatore';
  if (w.categoria === 'Verticalizzatore' || w.categoria === 'Sollevatore') return 'Mobilizzatore';
  return 'Carrozzina';
}
function useChecklistAusili() {
  const istanzaId = useRef(Math.random().toString(36).slice(2)).current;
  const [righe, setRighe] = useState({});
  const carica = async () => {
    const { data } = await supabase.from('checklist_ausili').select('categoria, voci');
    const m = {};
    (data || []).forEach(r => { m[r.categoria] = r.voci || []; });
    setRighe(m);
  };
  useEffect(() => {
    carica();
    const ch = supabase.channel('checklist-ausili-' + istanzaId)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'checklist_ausili' }, () => carica())
      .subscribe();
    return () => { supabase.removeChannel(ch); };
  }, []);
  const voci = (gruppo) => righe[gruppo] || CHECKLIST_DEFAULT_AUSILI[gruppo] || [];
  const salvaVoci = async (gruppo, lista) => {
    await supabase.from('checklist_ausili').upsert({ categoria: gruppo, voci: lista });
    carica();
  };
  return { voci, salvaVoci };
}

// Editor degli elementi di una categoria: aggiungi, togli o rinomina, una voce per riga.
function VociEditor({ gruppo, voci, salvaVoci, puoModificare }) {
  const [modifica, setModifica] = useState(false);
  const [testo, setTesto] = useState('');
  if (!puoModificare) return null;
  return (
    <div style={{ marginBottom: 8 }}>
      <button type="button" onClick={() => { setTesto(voci.join('\n')); setModifica(!modifica); }} style={{ background:'none', border:'none', color: CARROZZINE_COLORS.primary, fontWeight:700, fontSize:12.5, cursor:'pointer', padding:0 }}>{modifica ? 'Chiudi' : 'Modifica elementi'}</button>
      {modifica && (
        <Card theme={CARROZZINE_COLORS} style={{ marginTop: 8 }}>
          <div style={{ fontSize:12, color:'#6E7972', marginBottom:6 }}>Un elemento per riga</div>
          <textarea value={testo} onChange={e => setTesto(e.target.value)} rows={7} style={{ width:'100%', boxSizing:'border-box', padding:8, borderRadius:8, border:`1.5px solid ${CARROZZINE_COLORS.line}`, fontSize:13, fontFamily:'inherit' }} />
          <button type="button" onClick={async () => { await salvaVoci(gruppo, testo.split('\n').map(x => x.trim()).filter(Boolean)); setModifica(false); }} style={{ marginTop:8, width:'100%', padding:10, borderRadius:10, border:'none', background: CARROZZINE_COLORS.primary, color:'#fff', fontWeight:700 }}>Salva elementi</button>
        </Card>
      )}
    </div>
  );
}

// Checklist modificabile per gruppo: si spuntano i passi e si modificano le voci.
function ChecklistAusilioEditabile({ gruppo, voci, salvaVoci, esecuzioni, onSalva, puoModificare }) {
  const [modifica, setModifica] = useState(false);
  const [testo, setTesto] = useState('');
  return (
    <>
      <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center' }}>
        <SectionLabel theme={CARROZZINE_COLORS}>Checklist {gruppo.toLowerCase()}</SectionLabel>
        {puoModificare && <button type="button" onClick={() => { setTesto(voci.join('\n')); setModifica(!modifica); }} style={{ background:'none', border:'none', color: CARROZZINE_COLORS.primary, fontWeight:700, fontSize:12.5, cursor:'pointer' }}>{modifica ? 'Chiudi' : 'Modifica voci'}</button>}
      </div>
      {modifica && (
        <Card theme={CARROZZINE_COLORS} style={{ marginBottom: 10 }}>
          <div style={{ fontSize:12, color:'#6E7972', marginBottom:6 }}>Una voce per riga</div>
          <textarea value={testo} onChange={e => setTesto(e.target.value)} rows={8} style={{ width:'100%', boxSizing:'border-box', padding:8, borderRadius:8, border:`1.5px solid ${CARROZZINE_COLORS.line}`, fontSize:13, fontFamily:'inherit' }} />
          <button type="button" onClick={async () => { await salvaVoci(gruppo, testo.split('\n').map(x => x.trim()).filter(Boolean)); setModifica(false); }} style={{ marginTop:8, width:'100%', padding:10, borderRadius:10, border:'none', background: CARROZZINE_COLORS.primary, color:'#fff', fontWeight:700 }}>Salva voci</button>
        </Card>
      )}
      <ChecklistPassi steps={voci.join('\n')} esecuzioni={esecuzioni} onSalva={onSalva} />
    </>
  );
}


const CHECKLIST_SOLLEVATORI = ['Batteria: carica e spia di stato', 'Imbracature e punti di aggancio: usura e danni', 'Ruote e freni', 'Pulsantiera e pannello di controllo', 'Cavi, bracci e colonna: usura e danni', 'Abbassamento di emergenza funzionante', 'Etichetta del prodotto leggibile'];
function categoriaConBatteria(w) { return w.categoria === 'Verticalizzatore' || w.categoria === 'Sollevatore'; }
function scadenzaBatteria(w) {
  if (!w.data_batteria) return null;
  const d = new Date(w.data_batteria + 'T00:00:00');
  d.setMonth(d.getMonth() + (Number(w.durata_batteria_mesi) || 24));
  return d.toISOString().slice(0, 10);
}

function CarrozzinaDetail({ w: wProp, controlli, onBack, onUpdate, onElimina }) {
  const [eliminaAperta, setEliminaAperta] = useState(false);
  const [bozza, setBozza] = useState(wProp);
  const [uscitaAperta, setUscitaAperta] = useState(false);
  useEffect(() => { setBozza(wProp); }, [wProp.id]);
  const w = bozza;
  const sansEsecuzioni = (x) => { const { esecuzioni_controllo, ...resto } = x || {}; return resto; };
  const cambiato = JSON.stringify(sansEsecuzioni(bozza)) !== JSON.stringify(sansEsecuzioni(wProp));
  const tentaUscita = () => { if (cambiato) setUscitaAperta(true); else onBack(); };
  const { isAdmin } = usePermessi();
  const puoScrivere = isAdmin;
  const set = (patch) => setBozza(b => ({ ...b, ...patch }));
  const checklistAusili = useChecklistAusili();
  const gruppo = gruppoAusilio(w);
  const elementiDettaglio = gruppo === 'Deambulatore' ? checklistAusili.voci('Deambulatore').map(v => [v, v]) : COMPONENTI;
  const setC = (key, val) => setBozza(b => ({ ...b, c: { ...b.c, [key]: val } }));

  const controlliCarrozzina = (controlli || []).filter(c => c.carrozzina_id === w.id);
  const ultimoControllo = controlliCarrozzina
    .filter(c => c.stato === 'Effettuato')
    .sort((a, b) => (b.data_effettuata || '').localeCompare(a.data_effettuata || ''))[0] || null;
  const prossimoControllo = controlliCarrozzina
    .filter(c => c.stato === 'Programmato')
    .sort((a, b) => (a.data_programmata || '').localeCompare(b.data_programmata || ''))[0] || null;

  const inputInlineStyle = {
    width: '100%', boxSizing: 'border-box', padding: '5px 8px', borderRadius: 7,
    border: `1.5px solid ${CARROZZINE_COLORS.line}`, fontSize: 13, background: '#FCFBF7',
    fontFamily: 'Inter, sans-serif', outline: 'none', color: CARROZZINE_COLORS.ink,
  };

  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title={fmtAusilioId(w)} subtitle={[w.nominativo, labelOf(w), w.seriale ? 'seriale ' + w.seriale : ''].filter(Boolean).join(' · ')} onBack={tentaUscita} />
      <div style={{ padding: 14, pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>
        {uscitaAperta && (
          <Card theme={CARROZZINE_COLORS} style={{ marginBottom: 12, borderLeft: '4px solid #B15C00' }}>
            <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 6 }}>Uscire senza salvare?</div>
            <div style={{ fontSize: 12.5, color: '#6E7972', marginBottom: 10 }}>Ci sono modifiche non salvate.</div>
            <div style={{ display: 'flex', gap: 8 }}>
              <button type="button" onClick={() => setUscitaAperta(false)} style={{ flex: 1, padding: 10, borderRadius: 10, border: `1.5px solid ${CARROZZINE_COLORS.line}`, background: '#fff', fontWeight: 600 }}>Resta</button>
              <button type="button" onClick={() => { setUscitaAperta(false); onBack(); }} style={{ flex: 1, padding: 10, borderRadius: 10, border: 'none', background: '#B71C1C', color: '#fff', fontWeight: 700 }}>Esci senza salvare</button>
            </div>
          </Card>
        )}
        <Card theme={CARROZZINE_COLORS} style={{ marginBottom: 12 }}>
          <div style={{ fontSize: 12, fontWeight: 700, color: '#6E7972', marginBottom: 6 }}>Categoria</div>
          <select value={w.categoria || 'Carrozzina'} onChange={e => set({ categoria: e.target.value })} style={inputInlineStyle}>
            {CATEGORIE_AUSILI.map(c => <option key={c} value={c}>{c}</option>)}
          </select>
          <div style={{ marginTop:10 }}>
            <div style={{ fontSize: 12, fontWeight: 700, color: '#6E7972', marginBottom: 4 }}>Nominativo</div>
            <input value={w.nominativo || ''} onChange={e => set({ nominativo: e.target.value })} style={inputInlineStyle} placeholder="Es. Anna Rossi" />
          </div>
          <div style={{ marginTop:10 }}>
            <div style={{ fontSize: 12, fontWeight: 700, color: '#6E7972', marginBottom: 4 }}>Identificativo</div>
            <input value={w.codice || ''} onChange={e => set({ codice: e.target.value })} style={inputInlineStyle} placeholder={w.categoria === 'Deambulatore' ? 'Es. D01' : (w.categoria === 'Verticalizzatore' || w.categoria === 'Sollevatore') ? 'Es. A, B, C' : 'Es. 0001'} />
          </div>
          {categoriaConBatteria(w) && (
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginTop: 10 }}>
              <div>
                <div style={{ fontSize: 12, fontWeight: 700, color: '#6E7972', marginBottom: 4 }}>Installazione batteria</div>
                <input type="date" value={w.data_batteria || ''} onChange={e => set({ data_batteria: e.target.value || null })} style={inputInlineStyle} />
              </div>
              <div>
                <div style={{ fontSize: 12, fontWeight: 700, color: '#6E7972', marginBottom: 4 }}>Durata batteria (mesi)</div>
                <input type="number" min="1" value={w.durata_batteria_mesi ?? 24} onChange={e => set({ durata_batteria_mesi: Number(e.target.value) || 24 })} style={inputInlineStyle} />
              </div>
            </div>
          )}
          {categoriaConBatteria(w) && w.data_batteria && (
            <div style={{ marginTop: 8, fontSize: 12.5, fontWeight: 700 }}>Batteria da sostituire entro il {fmtDate(scadenzaBatteria(w))}</div>
          )}
        </Card>
        {gruppo !== 'Carrozzina' && (
          <ChecklistAusilioEditabile gruppo={gruppo} voci={checklistAusili.voci(gruppo)} salvaVoci={checklistAusili.salvaVoci} esecuzioni={w.esecuzioni_controllo || []} onSalva={(nuova) => { setBozza(b => ({ ...b, esecuzioni_controllo: nuova })); onUpdate({ ...wProp, esecuzioni_controllo: nuova }); }} puoModificare={puoScrivere} />
        )}
        <Card theme={CARROZZINE_COLORS} style={{ marginBottom: 12 }}>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginBottom: 12 }}>
            <InfoRow theme={CARROZZINE_COLORS} icon={Calendar} label="Data" value={fmtDate(w.data)} />
            <InfoRow theme={CARROZZINE_COLORS} icon={Hash} label="Tipologia" value={w.tipologia} />
            <div>
              <div style={{ fontSize: 10, color: CARROZZINE_COLORS.muted, textTransform: 'uppercase', marginBottom: 4, display: 'flex', alignItems: 'center', gap: 4 }}>
                <MapPin size={11} /> Stanza
              </div>
              <input value={w.stanza || ''} onChange={e => set({ stanza: e.target.value })} placeholder="—" style={inputInlineStyle} />
            </div>
            <div>
              <div style={{ fontSize: 10, color: CARROZZINE_COLORS.muted, textTransform: 'uppercase', marginBottom: 4, display: 'flex', alignItems: 'center', gap: 4 }}>
                <User size={11} /> Ospite
              </div>
              <input value={w.ospite || ''} onChange={e => set({ ospite: e.target.value })} placeholder="—" style={inputInlineStyle} />
            </div>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8, paddingTop: 10, borderTop: `1px solid ${CARROZZINE_COLORS.line}` }}>
            <div>
              <div style={{ fontSize: 10, color: CARROZZINE_COLORS.muted, textTransform: 'uppercase', marginBottom: 4 }}>Nucleo</div>
              <select value={w.nucleo || ''} onChange={e => set({ nucleo: e.target.value })} style={selectStyle(NUCLEO_COLORS[w.nucleo] || { bg: '#EEE', fg: CARROZZINE_COLORS.ink })}>
                <option value="">—</option>
                {NUCLEI.map(n => <option key={n} value={n}>{n}</option>)}
              </select>
            </div>
            <div>
              <div style={{ fontSize: 10, color: CARROZZINE_COLORS.muted, textTransform: 'uppercase', marginBottom: 4 }}>Stato</div>
              <select value={w.stato || ''} onChange={e => set({ stato: e.target.value })} style={selectStyle(STATO_STYLE[w.stato] || { bg: '#EEE', fg: CARROZZINE_COLORS.ink })}>
                <option value="">—</option>
                {STATI_CARROZZINA.map(s => <option key={s} value={s}>{s}</option>)}
              </select>
            </div>
            <div style={{ gridColumn: '1 / -1' }}>
              <div style={{ fontSize: 10, color: CARROZZINE_COLORS.muted, textTransform: 'uppercase', marginBottom: 4 }}>Tipo di gomma</div>
              <select value={w.tipoGomma || ''} onChange={e => set({ tipoGomma: e.target.value })} style={selectStyle({ bg: '#EEE', fg: CARROZZINE_COLORS.ink })}>
                <option value="">—</option>
                <option value="Camera d'aria">Camera d'aria</option>
                <option value="Piena">Piena</option>
              </select>
            </div>
          </div>
        </Card>

        <Card theme={CARROZZINE_COLORS} style={{ marginBottom: 12 }}>
          <div style={{ fontSize: 10, color: CARROZZINE_COLORS.muted, textTransform: 'uppercase', marginBottom: 10 }}>Controlli periodici</div>

          <div style={{ display: 'inline-block', padding: '5px 11px', borderRadius: 8, background: CONTROLLO_ACCENT.effettuato }}>
            <span style={{ fontSize: 12.5, fontWeight: 700, color: '#000' }}>Ultimo controllo effettuato</span>
          </div>
          <div style={{ fontSize: 13, color: CARROZZINE_COLORS.muted, marginTop: 5, marginBottom: 14 }}>
            {ultimoControllo ? `${fmtDate(ultimoControllo.data_effettuata)}${ultimoControllo.esito ? ' · ' + ultimoControllo.esito : ''}` : 'Mai controllata'}
          </div>

          <div style={{
  display: 'inline-block',
  padding: '5px 11px',
  borderRadius: 8,
  background: prossimoControllo
    ? classificaControllo(prossimoControllo) === 'scaduto'
      ? '#F7DCD9'
      : CONTROLLO_ACCENT[classificaControllo(prossimoControllo)]
    : CARROZZINE_COLORS.line
}}>
  <span style={{
    fontSize: 12.5,
    fontWeight: 700,
    color: prossimoControllo && classificaControllo(prossimoControllo) === 'scaduto'
      ? '#A3352A'
      : '#000'
  }}>
    Controllo programmato
  </span>
</div>
          <div style={{ fontSize: 13, color: CARROZZINE_COLORS.muted, marginTop: 5 }}>
            {prossimoControllo ? fmtDate(prossimoControllo.data_programmata) : 'Nessun controllo programmato'}
          </div>
        </Card>

        {gruppo !== 'Mobilizzatore' && (<>
        <SectionLabel theme={CARROZZINE_COLORS}>{gruppo === 'Deambulatore' ? 'Elementi del deambulatore' : 'Checklist componenti'}</SectionLabel>
        {gruppo === 'Deambulatore' && <VociEditor gruppo="Deambulatore" voci={checklistAusili.voci('Deambulatore')} salvaVoci={checklistAusili.salvaVoci} puoModificare={puoScrivere} />}
        <Card theme={CARROZZINE_COLORS} style={{ marginBottom: 12 }}>
          {elementiDettaglio.map(([key, label], i) => {
            const val = w.c?.[key];
            const isFreeText = val && !CONDIZIONI.includes(val);
            const dataSost = w.dataSostituzioni?.[key] || '';
            return (
              <div key={key} style={{ padding: '9px 0', borderTop: i ? `1px solid ${CARROZZINE_COLORS.line}` : 'none' }}>
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10 }}>
                  <span style={{ fontSize: 13.5, fontWeight: 600, flexShrink: 0 }}>{label}</span>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6, minWidth: 0 }}>
                    {isFreeText && <span style={{ fontSize: 11, color: CARROZZINE_COLORS.muted, fontStyle: 'italic', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: 110 }}>{val}</span>}
                    <select
                      value={CONDIZIONI.includes(val) ? val : ''}
                      onChange={e => {
                        const nuovoValore = e.target.value;
                        const nuovoDsSost = { ...(w.dataSostituzioni || {}) };
                        if (nuovoValore !== 'Sostituito') delete nuovoDsSost[key];
                        setBozza({ ...w, c: { ...w.c, [key]: nuovoValore }, dataSostituzioni: nuovoDsSost });
                      }}
                      style={{ ...selectStyle(COND_STYLE[val] || { bg: '#F1EFE6', fg: CARROZZINE_COLORS.muted }), width: 118 }}
                    >
                      <option value="">{isFreeText ? 'nota storica' : '—'}</option>
                      {CONDIZIONI.map(c => <option key={c} value={c}>{c}</option>)}
                    </select>
                  </div>
                </div>
                {val === 'Sostituito' && (
                  <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginTop: 6, paddingLeft: 4 }}>
                    <Calendar size={12} color={CARROZZINE_COLORS.muted} />
                    <span style={{ fontSize: 11.5, color: CARROZZINE_COLORS.muted, flexShrink: 0 }}>Data sostituzione:</span>
                    <input
                      type="date"
                      value={dataSost}
                      onChange={e => setBozza({ ...w, dataSostituzioni: { ...(w.dataSostituzioni || {}), [key]: e.target.value } })}
                      style={{ fontSize: 12, border: `1px solid ${CARROZZINE_COLORS.line}`, borderRadius: 7, padding: '3px 7px', background: '#FCFBF7', color: CARROZZINE_COLORS.ink, outline: 'none' }}
                    />
                  </div>
                )}
              </div>
            );
          })}
        </Card>

        </>)}

        <SectionLabel theme={CARROZZINE_COLORS}>Note</SectionLabel>
        <Card theme={CARROZZINE_COLORS}>
          <textarea value={w.note || ''} onChange={e => set({ note: e.target.value })} placeholder="Aggiungi una nota…"
            style={{ width: '100%', boxSizing: 'border-box', border: 'none', outline: 'none', resize: 'vertical', minHeight: 70, fontSize: 13.5, fontFamily: 'Inter, sans-serif', background: 'transparent' }} />
        </Card>
        {puoScrivere && onElimina && (
          <div style={{ marginBottom: 12 }}>
            {!eliminaAperta ? (
              <button type="button" onClick={() => setEliminaAperta(true)} style={{ width: '100%', padding: 12, borderRadius: 12, border: '1.5px solid #B71C1C', background: '#fff', color: '#B71C1C', fontWeight: 700, fontSize: 14 }}>Elimina ausilio</button>
            ) : (
              <Card theme={CARROZZINE_COLORS} style={{ borderLeft: '4px solid #B71C1C' }}>
                <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 6 }}>Eliminare definitivamente {fmtAusilioId(w)}?</div>
                <div style={{ fontSize: 12.5, color: '#6E7972', marginBottom: 10 }}>L'ausilio e i suoi dati verranno rimossi e non si possono recuperare.</div>
                <div style={{ display: 'flex', gap: 8 }}>
                  <button type="button" onClick={() => setEliminaAperta(false)} style={{ flex: 1, padding: 10, borderRadius: 10, border: `1.5px solid ${CARROZZINE_COLORS.line}`, background: '#fff', fontWeight: 600 }}>Annulla</button>
                  <button type="button" onClick={() => onElimina(wProp)} style={{ flex: 1, padding: 10, borderRadius: 10, border: 'none', background: '#B71C1C', color: '#fff', fontWeight: 700 }}>Sì, elimina</button>
                </div>
              </Card>
            )}
          </div>
        )}
        <div style={{ position: 'sticky', bottom: 0, background: '#F3F1EA', padding: '10px 0 4px' }}>
          <button type="button" disabled={!cambiato} onClick={() => onUpdate(bozza)} style={{ width: '100%', padding: 13, borderRadius: 12, border: 'none', background: cambiato ? CARROZZINE_COLORS.primary : '#B9C4C2', color: '#fff', fontWeight: 700, fontSize: 15 }}>{cambiato ? 'Salva modifiche' : 'Nessuna modifica da salvare'}</button>
        </div>
      </div>
    </>
  );
}

/* ---------- Controlli ---------- */
function ControlliScreen({ items, controlli, controlliReady, onOpen, onOpenControllo, onNuovoControllo, onMenu, onHome }) {
  const [subTab, setSubTab] = useState('componenti');
  const [storicoAperto, setStoricoAperto] = useState(false);
  const attenzione = items.filter(needsAttention);
  const carrozzinaOf = (c) => items.find(w => w.id === c.carrozzina_id);

  const attivi = controlli.filter(c => c.stato === 'Programmato');
  const scaduti = attivi.filter(c => classificaControllo(c) === 'scaduto').sort((a, b) => (a.data_programmata || '').localeCompare(b.data_programmata || ''));
  const inScadenza = attivi.filter(c => classificaControllo(c) === 'in_scadenza').sort((a, b) => (a.data_programmata || '').localeCompare(b.data_programmata || ''));
  const programmati = attivi.filter(c => classificaControllo(c) === 'programmato').sort((a, b) => (a.data_programmata || '').localeCompare(b.data_programmata || ''));
  const storicoEffettuati = controlli.filter(c => c.stato === 'Effettuato').sort((a, b) => (b.data_effettuata || '').localeCompare(a.data_effettuata || ''));
  const nessunControllo = controlliReady && scaduti.length === 0 && inScadenza.length === 0 && programmati.length === 0 && storicoEffettuati.length === 0;
  const controlliTotali = scaduti.length + inScadenza.length + programmati.length;

  const RigaControllo = ({ c }) => {
    const w = carrozzinaOf(c);
    const cat = classificaControllo(c);
    const style = CONTROLLO_STATO_STYLE[cat];
    const giorni = daysUntil(c.data_programmata);
    return (
      <Card theme={CARROZZINE_COLORS} onClick={() => onOpenControllo(c)}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 8 }}>
          <div style={{ minWidth: 0, flex: 1 }}>
            <div style={{ fontWeight: 700, fontSize: 14 }}>
              {w ? labelOf(w) : 'Carrozzina eliminata'} {w && <span style={{ fontWeight: 500, color: CARROZZINE_COLORS.muted }}>({fmtAusilioId(w)})</span>}
            </div>
            {w?.ospite && <div style={{ fontSize: 12, color: CARROZZINE_COLORS.muted, marginTop: 2 }}>Ospite: {w.ospite}</div>}
            <div style={{ fontSize: 12, color: CARROZZINE_COLORS.muted, marginTop: 4 }}>
              {c.stato === 'Effettuato' ? `Effettuato: ${fmtDate(c.data_effettuata)}` : `Previsto: ${fmtDate(c.data_programmata)}`}
              {cat === 'scaduto' && giorni != null && ` · ${Math.abs(giorni)} giorni di ritardo`}
            </div>
            {c.esito && <div style={{ marginTop: 6 }}><Pill style={ESITO_STYLE[c.esito] || ESITO_STYLE.OK}>{c.esito}</Pill></div>}
            {c.note && <div style={{ fontSize: 11.5, color: CARROZZINE_COLORS.muted, marginTop: 5, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>Note: {c.note}</div>}
          </div>
          <Pill style={style}>{style.label}</Pill>
        </div>
      </Card>
    );
  };

  const Gruppo = ({ titolo, colore, rows }) => rows.length === 0 ? null : (
    <>
      <div style={{ display: 'flex', alignItems: 'center', gap: 9, margin: '16px 2px 9px' }}>
        <span style={{ width: 16, height: 16, borderRadius: 999, background: colore, flexShrink: 0, boxShadow: '0 0 0 1px rgba(0,0,0,0.08)' }} />
        <span style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 700, fontSize: 12.5, textTransform: 'uppercase', letterSpacing: '0.05em', color: CARROZZINE_COLORS.ink }}>{titolo}</span>
        <span style={{ fontSize: 11.5, color: CARROZZINE_COLORS.muted }}>({rows.length})</span>
      </div>
      <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
        {rows.map(c => <RigaControllo key={c.id} c={c} />)}
      </div>
    </>
  );

  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title="Controlli" subtitle={`${attenzione.length} componenti da sistemare · ${scaduti.length + inScadenza.length} controlli in scadenza`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />

      {/* Tab switcher */}
      <div style={{ display: 'flex', borderBottom: `1px solid ${CARROZZINE_COLORS.line}`, background: '#fff' }}>
        {[['componenti', `Componenti (${attenzione.length})`], ['periodici', `Controlli periodici (${controlliTotali})`]].map(([key, label]) => (
          <button key={key} onClick={() => setSubTab(key)}
            style={{ flex: 1, padding: '11px 4px', border: 'none', background: 'none', fontWeight: subTab === key ? 700 : 500, fontSize: 13,
              color: subTab === key ? CARROZZINE_COLORS.primary : CARROZZINE_COLORS.muted,
              borderBottom: subTab === key ? `2.5px solid ${CARROZZINE_COLORS.primary}` : '2.5px solid transparent' }}>
            {label}
          </button>
        ))}
      </div>

      <div style={{ padding: 14 }}>
        {subTab === 'componenti' ? (
          attenzione.length === 0 ? (
            <Empty theme={CARROZZINE_COLORS} icon={Check} text="Nessuna carrozzina segnalata. Tutto a posto." />
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
              {attenzione.map(w => (
                <Card theme={CARROZZINE_COLORS} key={w.id} onClick={() => onOpen(w)}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: 8 }}>
                    <div>
                      <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 4 }}>{labelOf(w)}</div>
                      <NucleoTag nucleo={w.nucleo} />
                    </div>
                    <ChevronRight size={18} color={CARROZZINE_COLORS.muted} />
                  </div>
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
                    {COMPONENTI.filter(([k]) => w.c?.[k] === 'Da sistemare' || w.c?.[k] === 'Mancante').map(([k, label]) => (
                      <Pill key={k} style={COND_STYLE[w.c?.[k]]}>{label}: {w.c?.[k]}</Pill>
                    ))}
                  </div>
                </Card>
              ))}
            </div>
          )
        ) : (
          <>
            <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: 6 }}>
              <button onClick={onNuovoControllo} style={{ background: 'none', border: 'none', color: CARROZZINE_COLORS.primary, fontWeight: 700, fontSize: 12.5, display: 'flex', alignItems: 'center', gap: 4, padding: '4px 2px' }}>
                <Plus size={14} /> Programma controllo
              </button>
            </div>

            {!controlliReady && <div style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted, padding: '6px 2px 20px' }}>Caricamento controlli…</div>}
            {nessunControllo && <Empty theme={CARROZZINE_COLORS} icon={ClipboardList} text="Nessun controllo periodico programmato." />}

            <ControlliRicorrenti modulo="Ausili" theme={CARROZZINE_COLORS} />
            <Gruppo titolo="Scaduti" colore={CONTROLLO_ACCENT.scaduto} rows={scaduti} />
            <Gruppo titolo="In scadenza" colore={CONTROLLO_ACCENT.in_scadenza} rows={inScadenza} />

            {storicoEffettuati.length > 0 && (
              <>
                <button onClick={() => setStoricoAperto(v => !v)} style={{
                  display: 'flex', alignItems: 'center', gap: 7, width: '100%', margin: '14px 0 8px',
                  padding: 0, background: 'none', border: 'none', cursor: 'pointer',
                }}>
                  <span style={{ width: 16, height: 16, borderRadius: 999, background: CONTROLLO_ACCENT.effettuato, flexShrink: 0 }} />
                  <span style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 700, fontSize: 12, textTransform: 'uppercase', letterSpacing: '0.05em', color: CARROZZINE_COLORS.ink }}>Storico controlli effettuati</span>
                  <span style={{ fontSize: 11.5, color: CARROZZINE_COLORS.muted }}>({storicoEffettuati.length})</span>
                  <span style={{ marginLeft: 'auto', display: 'flex', alignItems: 'center' }}>
                    {storicoAperto ? <ChevronDown size={16} color={CARROZZINE_COLORS.muted} /> : <ChevronRight size={16} color={CARROZZINE_COLORS.muted} />}
                  </span>
                </button>
                {storicoAperto && (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
                    {storicoEffettuati.map(c => <RigaControllo key={c.id} c={c} />)}
                  </div>
                )}
              </>
            )}
          </>
        )}
      </div>
    </>
  );
}

/* ---------- Nuclei ---------- */
function NucleiScreen({ items, onFilter, onMenu, onHome, onRinominaEnd }) {
  const { isAdmin } = usePermessi();
  const [rinomina, setRinomina] = useState(null); // nome da rinominare
  const [busy, setBusy] = useState(false);

  const groups = useMemo(() => {
    const map = {};
    items.forEach(w => {
      const key = w.nucleo || '—';
      map[key] = map[key] || { tot: 0, disp: 0, uso: 0, man: 0, fuori: 0, att: 0 };
      map[key].tot++;
      if (w.stato === 'Disponibile') map[key].disp++;
      if (w.stato === 'In uso') map[key].uso++;
      if (w.stato === 'Manutenzione') map[key].man++;
      if (w.stato === 'Fuori uso') map[key].fuori++;
      if (needsAttention(w)) map[key].att++;
    });
    return Object.entries(map).sort((a, b) => b[1].tot - a[1].tot);
  }, [items]);

  async function handleRinomina(vecchioNome, nuovoNome) {
    setBusy(true);
    await supabase.from('carrozzine').update({ nucleo: nuovoNome }).eq('nucleo', vecchioNome);
    setRinomina(null); setBusy(false);
    if (onRinominaEnd) onRinominaEnd();
  }

  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title="Nuclei" subtitle={`${groups.length} nuclei attivi`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: 14 }}>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {groups.map(([nucleo, g]) => (
            <Card theme={CARROZZINE_COLORS} key={nucleo} onClick={() => onFilter(nucleo)}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8 }}>
                <NucleoTag nucleo={nucleo === '—' ? null : nucleo} />
                <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                  {isAdmin && nucleo !== '—' && (
                    <button
                      onClick={e => { e.stopPropagation(); setRinomina(nucleo); }}
                      style={{ background: 'none', border: 'none', padding: 4, color: CARROZZINE_COLORS.muted }}
                      title="Rinomina nucleo"
                    >
                      ✎
                    </button>
                  )}
                  <span style={{ fontWeight: 800, fontFamily: "'Archivo', sans-serif", fontSize: 16 }}>{g.tot}</span>
                </div>
              </div>
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                {g.disp > 0 && <Pill style={STATO_STYLE['Disponibile']}>{g.disp} disponibili</Pill>}
                {g.uso > 0 && <Pill style={STATO_STYLE['In uso']}>{g.uso} in uso</Pill>}
                {g.man > 0 && <Pill style={STATO_STYLE['Manutenzione']}>{g.man} manutenzione</Pill>}
                {g.fuori > 0 && <Pill style={STATO_STYLE['Fuori uso']}>{g.fuori} fuori uso</Pill>}
                {g.att > 0 && <Pill style={COND_STYLE['Mancante']}>{g.att} da controllare</Pill>}
              </div>
            </Card>
          ))}
        </div>
      </div>
      {rinomina && (
        <RenameDialog
          theme={CARROZZINE_COLORS}
          label="nucleo"
          currentName={rinomina}
          onSave={nuovoNome => handleRinomina(rinomina, nuovoNome)}
          onCancel={() => setRinomina(null)}
        />
      )}
      {busy && <div style={{ position:'fixed', inset:0, background:'rgba(0,0,0,0.3)', zIndex:100, display:'flex', alignItems:'center', justifyContent:'center', color:'#fff', fontSize:14 }}>Aggiornamento…</div>}
    </>
  );
}

/* ---------- Riepilogo ---------- */
function RiepilogoScreen({ items, onMenu, onHome, onFilterStato, onFilterAttenzione, onFilterMarca }) {
  const tot = items.length;
  const attCount = items.filter(needsAttention).length;
  const perStato = STATI_CARROZZINA.map(s => [s, items.filter(w => w.stato === s).length]);
  const senzaStato = items.filter(w => !w.stato).length;
  const perMarca = useMemo(() => {
    const map = {};
    items.forEach(w => { if (w.marca) map[w.marca] = (map[w.marca] || 0) + 1; });
    return Object.entries(map).sort((a, b) => b[1] - a[1]).slice(0, 8);
  }, [items]);
  const maxMarca = perMarca.length ? perMarca[0][1] : 1;

  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title="Riepilogo" subtitle="Vista d'insieme della flotta" onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: 14 }}>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 6 }}>
          <StatCard theme={CARROZZINE_COLORS} label="Carrozzine totali" value={tot} accent={CARROZZINE_COLORS.primary} />
          <div onClick={() => attCount > 0 && onFilterAttenzione()} style={{ cursor: attCount > 0 ? 'pointer' : 'default' }}>
            <StatCard theme={CARROZZINE_COLORS} label={attCount > 0 ? 'Da controllare →' : 'Da controllare'} value={attCount} accent={attCount ? CARROZZINE_COLORS.danger : CARROZZINE_COLORS.ok} />
          </div>
        </div>

        <SectionLabel theme={CARROZZINE_COLORS}>Per stato</SectionLabel>
        <Card theme={CARROZZINE_COLORS} style={{ marginBottom: 4 }}>
          {perStato.map(([s, n], i) => (
            <div
              key={s}
              onClick={() => n > 0 && onFilterStato(s)}
              style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '8px 0', borderTop: i ? `1px solid ${CARROZZINE_COLORS.line}` : 'none', cursor: n > 0 ? 'pointer' : 'default' }}
            >
              <Pill style={STATO_STYLE[s]}>{s}</Pill>
              <span style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                <span style={{ fontWeight: 700, fontSize: 14 }}>{n}</span>
                {n > 0 && <ChevronRight size={14} color={CARROZZINE_COLORS.muted} />}
              </span>
            </div>
          ))}
          {senzaStato > 0 && (
            <div
              onClick={() => onFilterStato('__nessuno__')}
              style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '8px 0', borderTop: `1px solid ${CARROZZINE_COLORS.line}`, cursor: 'pointer' }}
            >
              <span style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted }}>Senza stato assegnato</span>
              <span style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                <span style={{ fontWeight: 700, fontSize: 14, color: CARROZZINE_COLORS.muted }}>{senzaStato}</span>
                <ChevronRight size={14} color={CARROZZINE_COLORS.muted} />
              </span>
            </div>
          )}
        </Card>

        <SectionLabel theme={CARROZZINE_COLORS}>Marche più diffuse</SectionLabel>
        <Card theme={CARROZZINE_COLORS}>
          {perMarca.map(([m, n], i) => (
            <div key={m} onClick={() => onFilterMarca(m)} style={{ marginTop: i ? 10 : 0, cursor: 'pointer' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 12.5, marginBottom: 4 }}>
                <span style={{ fontWeight: 600 }}>{m}</span>
                <span style={{ display: 'flex', alignItems: 'center', gap: 3, color: CARROZZINE_COLORS.muted }}>
                  {n} <ChevronRight size={13} />
                </span>
              </div>
              <div style={{ height: 7, background: '#EEEAE0', borderRadius: 999 }}>
                <div style={{ height: '100%', width: `${(n / maxMarca) * 100}%`, background: CARROZZINE_COLORS.amber, borderRadius: 999 }} />
              </div>
            </div>
          ))}
        </Card>
      </div>
    </>
  );
}

/* ---------- Menu / Nav ---------- */
const SEED = [
{id:1,data:"2026-03-31",marca:"Nuova Blandino",modello:"GR101",seriale:"SN 4309",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"-",manopole:"",seduta:"",poggiatesta:"-",pulizia:""},note:""},
{id:2,data:"",marca:"Mediland SRL",modello:"Kometa",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Palestra FKT",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:3,data:"",marca:"OSD",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Terreni Costantina",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:4,data:"",marca:"",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Bertagnon Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:5,data:"",marca:"Nuova Blandino",modello:"",seriale:"SN 0860",tipologia:"Standard",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Comazzi Pietro",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:6,data:"",marca:"Vassilli",modello:"17.60XL50",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Rivanina Nunzia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:7,data:"",marca:"OSD",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Giordana Nilde",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:8,data:"",marca:"Vermeiren",modello:"R708TII",seriale:"N0010783",tipologia:"Standard",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Aliverti Giancarlo",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:9,data:"",marca:"Vermeiren",modello:"Inovys II",seriale:"5117450",tipologia:"",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Locarno Giovanni",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:10,data:"",marca:"Emineo",modello:"",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Lamoglie Luigi",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:11,data:"",marca:"",modello:"",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Perin Bruno",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:12,data:"",marca:"Surace",modello:"200 Classic",seriale:"",tipologia:"Transito",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Sinico Elda",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:13,data:"",marca:"Nuova Blandino",modello:"GR104F",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Pozzi Paola",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:14,data:"",marca:"Emineo",modello:"",seriale:"",tipologia:"Bascula",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Castano Luigia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:15,data:"",marca:"",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Ziggiotto Eleonora",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"si",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:16,data:"",marca:"Sunrise Medical",modello:"Breezy 90",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Cirigliano Angela",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:17,data:"",marca:"Surace",modello:"Euro 600",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Bertani Teresa",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:18,data:"",marca:"Mediland SRL",modello:"Kometa",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Galeazzi Bruna",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:19,data:"",marca:"Vermeiren",modello:"V500",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Napoli Michele",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:20,data:"",marca:"Vermeiren",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Guzzetti Bruno",stato:"In uso",c:{gomme:"ok",mozzi:"",freni:"",pedalini:"ok",braccioli:"",portaborraccia:"-",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:21,data:"",marca:"Sunrise Medical",modello:"Breezy 90",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Mariuz Evelina",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:22,data:"",marca:"Wimed",modello:"Light Plus",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Botterio Lanfranco",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:23,data:"",marca:"Wimed",modello:"Light Plus",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Botterio Rosanna",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:24,data:"",marca:"Wimed",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Grigio",stanza:"",ospite:"Postizzi Luciano",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:25,data:"",marca:"Nuova Blandino",modello:"GR 104F",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Blu",stanza:"",ospite:"Creazzo Piera",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:26,data:"",marca:"",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Blu",stanza:"",ospite:"Pinciroli Vincenzina",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:27,data:"",marca:"Vermeiren",modello:"R708 TII",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Blu",stanza:"",ospite:"Croce Enrica",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:28,data:"",marca:"Wimed",modello:"Reclining",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Blu",stanza:"",ospite:"Monguzzi Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:29,data:"",marca:"Moretti",modello:"Ardea One",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Blu",stanza:"",ospite:"Schiesaro Simonetta",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:30,data:"",marca:"Sunrise Medical",modello:"Breezy 90",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Blu",stanza:"",ospite:"Longhi Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:31,data:"",marca:"Thuasne",modello:"Classic EI+",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Blu",stanza:"",ospite:"Sartori Anna",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:32,data:"",marca:"Wimed",modello:"Reclining",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Bianco",stanza:"",ospite:"Costa Annamaria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:33,data:"",marca:"Suspa",modello:"Varilock",seriale:"",tipologia:"Bascula",fornitore:"Melo",nucleo:"Bianco",stanza:"",ospite:"Samperisi Luigia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:34,data:"",marca:"Nuova Blandino",modello:"GR 104F",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Bianco",stanza:"",ospite:"Baruch Miriam",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:35,data:"",marca:"Vermeiren",modello:"R750",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Bianco",stanza:"",ospite:"Riganti Carla",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:36,data:"",marca:"Thuasne",modello:"Classic EI+",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Bianco",stanza:"",ospite:"Baglioni Irma",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:37,data:"",marca:"",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Primo Piano",stanza:"",ospite:"Scorta 4",stato:"In uso",c:{gomme:"sostituita camera d'aria dx",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:38,data:"",marca:"Vermeiren",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Primo Piano",stanza:"",ospite:"Scorta",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:39,data:"",marca:"Nuova Blandino",modello:"GR101",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"14 bis",ospite:"Beretta Adele",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:40,data:"",marca:"Wimed",modello:"Light Plus",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Morello Livia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:41,data:"",marca:"Wimed",modello:"Winner TWO",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Cerello Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:42,data:"",marca:"Rusch SRL",modello:"854006",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Mainini Antonia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:43,data:"",marca:"Wimed",modello:"Winner One",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Dal Cin Laura",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:44,data:"",marca:"Nuova Blandino",modello:"GR 104F",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Antognoli Luigi Felice",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:45,data:"",marca:"Thuasne",modello:"Classic EI+",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Sesona Giovanni",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:46,data:"",marca:"Mediland SRL",modello:"Kometa",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Galuppi Mario",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:47,data:"",marca:"Sunrise Medical",modello:"Breezy Rubix 2",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Ruggeri Armando",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:48,data:"",marca:"Vermeiren",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Bertini Roberto Eugenio",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:49,data:"",marca:"Termigea",modello:"M3",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"15",ospite:"Carnaghi Lidia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:50,data:"",marca:"Wimed",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Battaglia Elena",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:51,data:"",marca:"Nuova Blandino",modello:"GR101",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Riganti Carla",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:52,data:"",marca:"Wimed",modello:"Light Plus",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"3",ospite:"Calderara Ausilia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:53,data:"",marca:"Surace",modello:"500",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"3 bis",ospite:"Manusardi Maria Pia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:54,data:"",marca:"Anonimo 1",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"3 bis",ospite:"Negri Emma",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:55,data:"",marca:"Sunrise Medical",modello:"Breezy Rubix 2",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"3",ospite:"Belloli Laura",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:56,data:"",marca:"Anonimo 1",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"Salone",ospite:"Battaglia Elena",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"sx manca molla",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:57,data:"",marca:"Wimed",modello:"Millennium III",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Peri Maurizio",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:58,data:"",marca:"Wimed",modello:"Light Plus",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"CD",ospite:"Salemme Ida",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:59,data:"",marca:"Wimed",modello:"Winner TWO",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"Scorta",ospite:"Scorta GV",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:60,data:"",marca:"Vermeiren",modello:"708 Delight",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"Scorta",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:61,data:"",marca:"Wimed",modello:"Winner TWO",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"Scorta",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:62,data:"",marca:"Sunrise Medical",modello:"Breezy Unix 2",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"74",ospite:"Galli Marisa",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:63,data:"",marca:"Vermeiren",modello:"R708 TII",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"5 bis",ospite:"Montani Francesca",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:64,data:"",marca:"",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Milani Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:65,data:"",marca:"OSD",modello:"Millennium II",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Checchi Daniele",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:66,data:"",marca:"Vermeiren",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Giallo",stanza:"11",ospite:"Bonini Franca",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:67,data:"",marca:"Mediland SRL",modello:"Kometa",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Giallo",stanza:"11",ospite:"Pivaro Alice",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:68,data:"",marca:"Wimed",modello:"Winner TWO",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Giallo",stanza:"12",ospite:"Rovarotto Lidia",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:69,data:"",marca:"Surace",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Giallo",stanza:"12",ospite:"Scoto Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:70,data:"",marca:"Nuova Blandino",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Giallo",stanza:"13",ospite:"Albini Anna",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:71,data:"",marca:"Mediland SRL",modello:"Kometa",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Giallo",stanza:"10",ospite:"Allemagna Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:72,data:"",marca:"Nuova Blandino",modello:"GR104F",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Giallo",stanza:"9",ospite:"Benetti Marcello",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:73,data:"",marca:"Surace",modello:"",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Giallo",stanza:"9",ospite:"Poto Michelangelo",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:74,data:"",marca:"Anonimo",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Giallo",stanza:"14",ospite:"Donatelli Carmela",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:75,data:"",marca:"Wimed",modello:"Light Plus",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Giallo",stanza:"14",ospite:"Bollini Maria Angela",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:76,data:"",marca:"Ardea",modello:"One",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Giallo",stanza:"11",ospite:"Calloni Onorina",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:77,data:"",marca:"Nuova Blandino",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"4",ospite:"Tasca Romana",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:78,data:"",marca:"Wimed",modello:"Winner Excel TWO",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"2",ospite:"Canali Anna Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:79,data:"",marca:"Mediland SRL",modello:"854726",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"1",ospite:"Pozzi Maria Rosa",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:80,data:"",marca:"Wimed",modello:"Easy Light",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"1",ospite:"Mettifogo Laura",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:81,data:"",marca:"Mediland SRL",modello:"Kometa",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"Verde",stanza:"5",ospite:"Bergantino Francesca",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:82,data:"",marca:"Media Reha",modello:"",seriale:"",tipologia:"Bascula",fornitore:"Melo",nucleo:"Verde",stanza:"3",ospite:"Milani Giuseppina",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"2026-05-06 00:00:00",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:83,data:"",marca:"",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"",ospite:"Scorta 01 G/V",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:84,data:"",marca:"Nuova Blandino",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"",ospite:"Scorta 02 G/V",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:85,data:"",marca:"Vermeiren",modello:"R708TII",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"",ospite:"Basoni Maria - Scorta 03 G/V",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:86,data:"",marca:"Wimed",modello:"Winner TWO Transit",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"",ospite:"Scorta 04 G/V",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:87,data:"",marca:"Vermeiren",modello:"R708TII",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"",ospite:"Scorta 05 G/V",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:88,data:"",marca:"Vermeiren",modello:"R708TII",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Grigio",stanza:"16",ospite:"De Bernardi Anna Maria",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:89,data:"",marca:"Termigea",modello:"M3",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Verde",stanza:"",ospite:"Scorta CDP",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:"3-Bis",data:"",marca:"Surace",modello:"200 Classic",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Rosso",stanza:"",ospite:"Terreni  Costantina",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:90,data:"",marca:"Wimed",modello:"Winner Excel Transit Plus",seriale:"",tipologia:"Transito",fornitore:"Melo",nucleo:"Palestra FKT",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:91,data:"",marca:"Netti",modello:"4 U CE Plus",seriale:"",tipologia:"Bascula",fornitore:"Melo",nucleo:"Palestra FKT",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:92,data:"",marca:"Practica",modello:"Easy",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"Terra",stanza:"",ospite:"Scorta",stato:"In uso",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:93,data:"",marca:"Sunrise Medical",modello:"Breezy Rubix 2",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:94,data:"",marca:"Nuova Blandino",modello:"",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:95,data:"",marca:"Nuova Blandino",modello:"",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:96,data:"",marca:"Surace",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:97,data:"",marca:"Nuova Blandino",modello:"GR105",seriale:"",tipologia:"Transito",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:98,data:"",marca:"Wimed",modello:"Reclining",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:99,data:"",marca:"Wimed",modello:"Reclining",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:100,data:"",marca:"Vassilli",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:101,data:"",marca:"Surace",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:102,data:"",marca:"Mediland SRL",modello:"Kometa",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:103,data:"",marca:"Wimed",modello:"Millennium III",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:104,data:"",marca:"Mediland SRL",modello:"Kometa",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:105,data:"",marca:"Nuova Blandino",modello:"104",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:106,data:"",marca:"",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:107,data:"",marca:"SunTec",modello:"4021T40",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:108,data:"",marca:"",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:109,data:"",marca:"Wimed",modello:"",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"mancano",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:110,data:"",marca:"Surace",modello:"Euro 600",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:111,data:"",marca:"Wimed",modello:"Reclining",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:112,data:"",marca:"Wimed",modello:"Reclining",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:113,data:"",marca:"Wimed",modello:"Reclining",seriale:"",tipologia:"Reclinabile",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""},
{id:114,data:"",marca:"OSD",modello:"Millennium II",seriale:"",tipologia:"Standard",fornitore:"Melo",nucleo:"IKEA",stanza:"",ospite:"",stato:"",c:{gomme:"",mozzi:"",freni:"",pedalini:"",braccioli:"",portaborraccia:"",tavolino:"",manopole:"",seduta:"",poggiatesta:"",pulizia:""},note:""}
];/* ---------- Root ---------- */

function SegnalazioneCarrozzinaForm({ items, onSave, onCancel }) {
  const { nomeVisualizzato } = usePermessi();
  const [f, setF] = useState({ carrozzinaId: items[0]?.id || '', descrizione: '', priorita: 'Media' });
  const [q, setQ] = useState('');
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });

  const filtrate = useMemo(() => {
    if (!q.trim()) return items;
    const qLow = q.trim().toLowerCase();
    return items.filter(w => {
      const cerca = [
        w.marca, w.modello,
        fmtAusilioId(w),
        w.ospite,
        w.nucleo,
      ].filter(Boolean).join(' ').toLowerCase();
      return cerca.includes(qLow);
    });
  }, [items, q]);

  // Se la carrozzina selezionata esce dai risultati filtrati, seleziona la prima disponibile
  const idEffettivo = filtrate.find(w => w.id === f.carrozzinaId) ? f.carrozzinaId : (filtrate[0]?.id || '');

  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title="Segnala problema" onBack={onCancel} backIcon={Home} />
      <div style={{ padding: 14 }}>
        <Field label="Cerca carrozzina">
          <input
            value={q}
            onChange={e => setQ(e.target.value)}
            placeholder="Cerca per modello, numero, ospite…"
            style={{ ...inputStyle, marginBottom: 8 }}
          />
        </Field>
        <Field label="Carrozzina">
          <select value={idEffettivo} onChange={e => setF({ ...f, carrozzinaId: e.target.value })} style={{ ...inputStyle, background: '#FCFBF7' }}>
            {filtrate.length === 0
              ? <option value="">— nessun risultato —</option>
              : filtrate.map(w => (
                  <option key={w.id} value={w.id}>
                    {fmtAusilioId(w)} — {labelOf(w)}{w.ospite ? ` · ${w.ospite}` : ''}
                  </option>
                ))
            }
          </select>
        </Field>
        <Field label="Descrizione problema">
          <textarea value={f.descrizione} onChange={set('descrizione')} rows={4} placeholder="Descrivi il problema..."
            style={{ ...inputStyle, resize: 'vertical', minHeight: 80 }} />
        </Field>
        <Field label="Priorita">
          <select value={f.priorita} onChange={set('priorita')} style={{ ...inputStyle, background: '#FCFBF7' }}>
            {['Alta', 'Media', 'Bassa'].map(p => <option key={p} value={p}>{p}</option>)}
          </select>
        </Field>
        <div style={{ display: 'flex', gap: 10, marginTop: 18 }}>
          <button onClick={onCancel} style={{ flex: 1, padding: 12, borderRadius: 10, border: `1.5px solid ${CARROZZINE_COLORS.line}`, background: '#fff', fontWeight: 600 }}>Annulla</button>
          <button onClick={() => { if (!f.descrizione.trim()) return; onSave({ carrozzinaId: f.carrozzinaId, descrizione: f.descrizione, priorita: f.priorita, segnalatoDa: nomeVisualizzato }); }} style={{ flex: 1, padding: 12, borderRadius: 10, border: 'none', background: CARROZZINE_COLORS.primary, color: '#fff', fontWeight: 700 }}>Invia segnalazione</button>
        </div>
      </div>
    </>
  );
}

function NuovoControlloForm({ items, onSave, onCancel, presetCarrozzinaId }) {
  const [f, setF] = useState({
    carrozzinaId: presetCarrozzinaId || items[0]?.id || '',
    dataProgrammata: todayISO(),
    periodicita: 6,
  });
  const [salvando, setSalvando] = useState(false);
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });

  const salva = async () => {
    if (!f.carrozzinaId || !f.dataProgrammata || salvando) return;
    setSalvando(true);
    await onSave({ carrozzinaId: f.carrozzinaId, dataProgrammata: f.dataProgrammata, periodicita: Number(f.periodicita) });
    setSalvando(false);
  };

  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title="Programma controllo" onBack={onCancel} backIcon={Home} />
      <div style={{ padding: 14 }}>
        <Field label="Carrozzina">
          <select value={f.carrozzinaId} onChange={set('carrozzinaId')} style={{ ...inputStyle, background: '#FCFBF7' }}>
            {items.map(w => <option key={w.id} value={w.id}>{labelOf(w)} ({fmtAusilioId(w)})</option>)}
          </select>
        </Field>
        <Field label="Data controllo">
          <input type="date" value={f.dataProgrammata} onChange={set('dataProgrammata')} style={inputStyle} />
        </Field>
        <Field label="Periodicita">
          <select value={f.periodicita} onChange={(e) => setF({ ...f, periodicita: Number(e.target.value) })} style={{ ...inputStyle, background: '#FCFBF7' }}>
            {PERIODICITA_OPZIONI.map(m => <option key={m} value={m}>{m} mesi</option>)}
          </select>
        </Field>
        <div style={{ display: 'flex', gap: 10, marginTop: 18 }}>
          <button onClick={onCancel} style={{ flex: 1, padding: 12, borderRadius: 10, border: `1.5px solid ${CARROZZINE_COLORS.line}`, background: '#fff', fontWeight: 600 }}>Annulla</button>
          <button onClick={salva} disabled={salvando} style={{ flex: 1, padding: 12, borderRadius: 10, border: 'none', background: CARROZZINE_COLORS.primary, color: '#fff', fontWeight: 700, opacity: salvando ? 0.6 : 1 }}>
            {salvando ? 'Salvo…' : 'Programma'}
          </button>
        </div>
      </div>
    </>
  );
}

function ConcludiControlloForm({ controllo, carrozzina, onSave, onCancel }) {
  const [f, setF] = useState({ dataEffettuata: todayISO(), esito: 'OK', note: '' });
  const [salvando, setSalvando] = useState(false);
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });

  const salva = async () => {
    if (salvando) return;
    setSalvando(true);
    await onSave({ dataEffettuata: f.dataEffettuata, esito: f.esito, note: f.note });
    setSalvando(false);
  };

  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title="Controllo carrozzina" onBack={onCancel} backIcon={Home} />
      <div style={{ padding: 14 }}>
        <Card theme={CARROZZINE_COLORS} style={{ marginBottom: 14 }}>
          <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 4 }}>
            {carrozzina ? labelOf(carrozzina) : 'Carrozzina eliminata'} {carrozzina && `(${fmtCarrozzinaId(carrozzina.id)})`}
          </div>
          {carrozzina?.ospite && <div style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted, marginBottom: 4 }}>Ospite: {carrozzina.ospite}</div>}
          <div style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted }}>Data prevista: {fmtDate(controllo.data_programmata)}</div>
        </Card>
        <Field label="Data effettuazione">
          <input type="date" value={f.dataEffettuata} onChange={set('dataEffettuata')} style={inputStyle} />
        </Field>
        <Field label="Esito">
          <select value={f.esito} onChange={set('esito')} style={{ ...inputStyle, background: '#FCFBF7' }}>
            {ESITI_CONTROLLO.map(e => <option key={e} value={e}>{e}</option>)}
          </select>
        </Field>
        <Field label="Note">
          <textarea value={f.note} onChange={set('note')} rows={4} placeholder="Annotazioni..."
            style={{ ...inputStyle, resize: 'vertical', minHeight: 80 }} />
        </Field>
        <div style={{ display: 'flex', gap: 10, marginTop: 18 }}>
          <button onClick={onCancel} style={{ flex: 1, padding: 12, borderRadius: 10, border: `1.5px solid ${CARROZZINE_COLORS.line}`, background: '#fff', fontWeight: 600 }}>Annulla</button>
          <button onClick={salva} disabled={salvando} style={{ flex: 1, padding: 12, borderRadius: 10, border: 'none', background: CARROZZINE_COLORS.primary, color: '#fff', fontWeight: 700, opacity: salvando ? 0.6 : 1 }}>
            {salvando ? 'Salvo…' : 'Concludi controllo'}
          </button>
        </div>
      </div>
    </>
  );
}

function ControlloDettaglio({ controllo, carrozzina, onBack, onDelete }) {
  return (
    <>
      <TopBar theme={CARROZZINE_COLORS} title="Controllo carrozzina" onBack={onBack} backIcon={Home} />
      <div style={{ padding: 14 }}>
        <Card theme={CARROZZINE_COLORS}>
          <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 4 }}>
            {carrozzina ? labelOf(carrozzina) : 'Carrozzina eliminata'} {carrozzina && `(${fmtCarrozzinaId(carrozzina.id)})`}
          </div>
          {carrozzina?.ospite && <div style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted, marginBottom: 8 }}>Ospite: {carrozzina.ospite}</div>}
          <div style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted, marginBottom: 4 }}>Data prevista: {fmtDate(controllo.data_programmata)}</div>
          {controllo.stato === 'Effettuato' && (
            <>
              <div style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted, marginBottom: 8 }}>Effettuato: {fmtDate(controllo.data_effettuata)}</div>
              {controllo.esito && <Pill style={ESITO_STYLE[controllo.esito] || ESITO_STYLE.OK}>{controllo.esito}</Pill>}
              {controllo.note && <div style={{ fontSize: 13, marginTop: 10, whiteSpace: 'pre-wrap' }}>{controllo.note}</div>}
            </>
          )}
          {controllo.stato === 'Annullato' && <Pill style={CONTROLLO_STATO_STYLE.annullato}>Annullato</Pill>}
          {onDelete && (
            <button onClick={onDelete} style={{ width: '100%', padding: 12, borderRadius: 10, border: 'none', background: CARROZZINE_COLORS.danger, color: '#fff', fontWeight: 700, marginTop: 14 }}>
              Elimina controllo
            </button>
          )}
        </Card>
      </div>
    </>
  );
}

function CarrozzineModule({ onHome, initialNotification }) {
  const { isAdmin, hasPermission } = usePermessi();
  const tabConsentito = (key) => hasPermission(CARROZZINE_TAB_PERMESSI[key]);
  const navItemsConsentiti = CARROZZINE_NAV_ITEMS.filter(([key]) => tabConsentito(key));
  const moduloConsentito = isAdmin || hasPermission(CARROZZINE_MODULO_PERMESSO);
  const itemsT = useSupaTable('carrozzine', 'id', SEED, ['data']);
  const [tipologiaAusili, setTipologiaAusili] = useState('carrozzine');
  const items = itemsT.rows;
  const ready = itemsT.ready;
  const [tab, setTab] = useState(() => (navItemsConsentiti[0] ? navItemsConsentiti[0][0] : 'carrozzine'));
  const [openId, setOpenId] = useState(null);
  const [filtro, setFiltro] = useState(null); // { tipo: 'nucleo'|'stato', valore }
  const [showMenu, setShowMenu] = useState(false);
  const [view, setView] = useState(LIST_VIEW);
  const interventiT = useSupaTable('interventi', 'id', [], ['dataSegnalazione', 'dataChiusura']);
  const segnalazioniCarrozzine = interventiT.rows.filter(i => i.tipologia === 'carrozzina');
  const segnalazioniAperte = segnalazioniCarrozzine.filter(i => i.stato !== 'Chiuso');
  const controlliT = useSupaTable('controlli_carrozzine', 'id', [], ['data_programmata', 'data_effettuata']);
  const controlli = controlliT.rows;
  const controlliUrgenti = controlli.filter(c => c.stato === 'Programmato' && ['scaduto', 'in_scadenza'].includes(classificaControllo(c))).length;
  const dataError = itemsT.error || interventiT.error || controlliT.error;
  useBackable(showMenu, setShowMenu);
  useBackable(view, setView);
  const [toast, setToast] = useState('');

  useBackable(tab, setTab);
  useBackable(openId, setOpenId);

  useEffect(() => { setOpenId(null); }, [tab]);
  useEffect(() => { setView(LIST_VIEW); }, [tab]);

  // Se la scheda corrente non e' (piu') autorizzata, riporta l'utente
  // sulla prima scheda consentita. Controllo di navigazione, non solo di UI.
  useEffect(() => {
    if (tabConsentito(tab)) return;
    if (navItemsConsentiti[0]) setTab(navItemsConsentiti[0][0]);
  }, [tab, isAdmin]);

  // Apertura diretta da una notifica.
const notificationHandledRef = useRef(null);
  useEffect(() => {
    if (!initialNotification || initialNotification.tipo !== 'ausilio' || !itemsT.ready) return;
    const w = items.find(x => String(x.id) === String(initialNotification.link_id));
    if (w) { setTab('carrozzine'); setOpenId(w.id); }
  }, [initialNotification, itemsT.ready, items]);
useEffect(() => {
  if (!initialNotification || !ready || !interventiT.ready) return;

  const notificationKey = `${initialNotification.tipo}:${initialNotification.link_id}`;
  if (notificationHandledRef.current === notificationKey) return;

  if (initialNotification.tipo === 'segnalazione_carrozzine' && tabConsentito('segnalazioni')) {
    const s = segnalazioniCarrozzine.find(
      x => x.id === initialNotification.link_id
    );

    if (s) {
      notificationHandledRef.current = notificationKey;
      setTab('segnalazioni');
      setView({ name: 'detail', segnalazione: s });
    }
  }
}, [initialNotification, ready, interventiT.ready, segnalazioniCarrozzine]);

  const flash = (msg) => { setToast(msg); setTimeout(() => setToast(''), 2400); };

  const updateItem = async (w) => {
    const { error } = await itemsT.save(w);
    if (error) flash(error.message);
  };
  const eliminaAusilio = async (w) => {
    const { error } = await itemsT.remove(w);
    if (error) { flash(error.message); return; }
    setOpenId(null);
    flash('Ausilio eliminato');
  };
  const aggiungiAusilio = async (categoria) => {
    const prossimo = items.reduce((m, w) => Math.max(m, Number(w.id) || 0), 0) + 1;
    const numeriDeamb = items.filter(w => w.categoria === 'Deambulatore' && w.codice).map(w => parseInt(String(w.codice).replace(/\D/g, ''), 10)).filter(n => !isNaN(n));
    const codice = categoria === 'Deambulatore' ? 'D' + String((numeriDeamb.length ? Math.max(...numeriDeamb) : 0) + 1).padStart(2, '0') : '';
    const nuovo = {
      id: prossimo, data: todayISO(), marca: '', modello: '', seriale: '', tipologia: '', fornitore: '',
      nucleo: '', stanza: '', ospite: '', stato: '', categoria, codice,
      c: Object.fromEntries(COMPONENTI.map(([k]) => [k, ''])), dataSostituzioni: {},
      esecuzioni_controllo: [], durata_batteria_mesi: 24,
    };
    const { error } = await itemsT.save(nuovo);
    if (error) { flash(error.message); return; }
    setOpenId(prossimo);
  };

  const creaControllo = async ({ carrozzinaId, dataProgrammata, periodicita }) => {
    const duplicato = controlliT.rows.some(c =>
      c.carrozzina_id === carrozzinaId &&
      c.stato === 'Programmato' &&
      c.data_programmata === dataProgrammata
    );
    if (duplicato) {
      flash('Esiste gia\' un controllo programmato per questa carrozzina in questa data.');
      return;
    }
    const { error } = await controlliT.save({
      carrozzina_id: carrozzinaId,
      data_programmata: dataProgrammata,
      data_effettuata: null,
      periodicita_mesi: periodicita,
      stato: 'Programmato',
      esito: null,
      note: '',
    });
    if (error) { flash('Errore: ' + error.message); return; }
    flash('Controllo programmato');
    goBack();
  };

  const concludiControllo = async (controllo, { dataEffettuata, esito, note }) => {
    const { error } = await controlliT.save({
      ...controllo,
      stato: 'Effettuato',
      data_effettuata: dataEffettuata,
      esito,
      note,
    });
    if (error) { flash('Errore: ' + error.message); return; }

    // Calcola il prossimo controllo e lo crea, a meno che non esista gia'
    // un controllo Programmato identico per la stessa carrozzina (evita duplicati).
    const periodicita = controllo.periodicita_mesi || 6;
    const prossimaData = aggiungiMesi(dataEffettuata, periodicita);
    const esisteGia = controlliT.rows.some(c =>
      c.id !== controllo.id &&
      c.carrozzina_id === controllo.carrozzina_id &&
      c.stato === 'Programmato' &&
      c.data_programmata === prossimaData
    );
    if (!esisteGia) {
      await controlliT.save({
        carrozzina_id: controllo.carrozzina_id,
        data_programmata: prossimaData,
        data_effettuata: null,
        periodicita_mesi: periodicita,
        stato: 'Programmato',
        esito: null,
        note: '',
      });
    }
    flash('Controllo registrato');
    goBack();
  };

  const eliminaControllo = async (c) => {
    if (!window.confirm('Eliminare definitivamente questo controllo?')) return;
    const { error } = await controlliT.remove(c);
    if (error) { flash('Errore: ' + error.message); return; }
    flash('Controllo eliminato');
    goBack();
  };

  const exportToExcel = () => {
    const rows = items.map(w => ({
      'ID': w.id, 'Data': w.data ? new Date(w.data + 'T00:00:00') : '', 'Marca': w.marca, 'Modello': w.modello,
      'Seriale': w.seriale, 'Tipologia': w.tipologia, 'Fornitore': w.fornitore, 'Nucleo': w.nucleo,
      'Stanza': w.stanza, 'Ospite': w.ospite, 'Stato': w.stato,
      'Gomme': w.c?.gomme, 'Mozzi': w.c?.mozzi, 'Freni': w.c?.freni, 'Pedalini': w.c?.pedalini,
      'Braccioli': w.c?.braccioli, 'Portaborraccia': w.c?.portaborraccia, 'Tavolino': w.c?.tavolino,
      'Manopole': w.c?.manopole, 'Seduta': w.c?.seduta, 'Poggiatesta': w.c?.poggiatesta, 'Pulizia': w.c?.pulizia,
      'Note': w.note,
    }));
    const ws = XLSX.utils.json_to_sheet(rows, { cellDates: true });
    ws['!cols'] = [6, 12, 17, 14, 12, 13, 11, 13, 10, 20, 13, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 24].map(w => ({ wch: w }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Totale');
    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `Carrozzine-Melo2_Totale_${stamp}.xlsx`);
    goBack();
    flash('File Excel scaricato');
  };

  // Gate d'ingresso al modulo: separato dal controllo sulle singole schede.
  if (!moduloConsentito) {
    return (
      <div style={{ minHeight: '100vh', background: CARROZZINE_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: CARROZZINE_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per accedere al modulo Carrozzine.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: CARROZZINE_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  }

  if (!ready) {
    return (
      <div style={{ minHeight: '100vh', background: CARROZZINE_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', color: CARROZZINE_COLORS.muted, flexDirection: 'column', gap: 10, padding: 24, textAlign: 'center' }}>
        <span>Caricamento…</span>
        {dataError && <span style={{ color: CARROZZINE_COLORS.danger, fontSize: 13, maxWidth: 280 }}>{dataError}</span>}
      </div>
    );
  }

  const openItem = openId != null ? items.find(w => w.id === openId) : null;
  // CarrozzinaDetail e' contenuto della scheda "carrozzine": e' raggiungibile
  // anche da dentro "controlli", ma resta comunque governato dallo stesso permesso.
  const openItemConsentito = openItem && tabConsentito('carrozzine');
  const onMenu = () => setShowMenu(true);

  let content;
  if (openItemConsentito) {
    content = <CarrozzinaDetail w={openItem} controlli={controlli} onBack={() => goBack()} onUpdate={updateItem} onElimina={eliminaAusilio} />;
  } else if (!tabConsentito(tab)) {
    content = (
      <div style={{ minHeight: '100vh', background: CARROZZINE_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: CARROZZINE_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per vedere questa sezione.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: CARROZZINE_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  } else if (tab === 'carrozzine') {
    const itemsTab = tipologiaAusili === 'deambulatori' ? items.filter(w => w.categoria === 'Deambulatore')
      : tipologiaAusili === 'mobilizzatori' ? items.filter(w => w.categoria === 'Verticalizzatore' || w.categoria === 'Sollevatore')
      : items.filter(w => !w.categoria || w.categoria === 'Carrozzina');
    content = <CarrozzineScreen items={itemsTab} onAdd={isAdmin ? () => aggiungiAusilio(tipologiaAusili === 'deambulatori' ? 'Deambulatore' : tipologiaAusili === 'mobilizzatori' ? 'Verticalizzatore' : 'Carrozzina') : null} titolo={(TIPOLOGIE_AUSILI.find(([k]) => k === tipologiaAusili) || [])[1]} selettore={<SelettoreTipologia valore={tipologiaAusili} onChange={setTipologiaAusili} />} onOpen={(w) => setOpenId(w.id)} onMenu={onMenu} filtro={filtro} setFiltro={setFiltro} onHome={onHome} />;
  } else if (tab === 'controlli') {
    if (view.name === 'nuovoControllo') {
      content = <NuovoControlloForm items={items} onSave={creaControllo} onCancel={() => goBack()} />;
    } else if (view.name === 'controllo' && view.controllo) {
      const carr = items.find(w => w.id === view.controllo.carrozzina_id);
      if (view.controllo.stato === 'Programmato') {
        content = <ConcludiControlloForm controllo={view.controllo} carrozzina={carr} onSave={(vals) => concludiControllo(view.controllo, vals)} onCancel={() => goBack()} />;
      } else {
        content = <ControlloDettaglio controllo={view.controllo} carrozzina={carr} onBack={() => goBack()} onDelete={isAdmin ? () => eliminaControllo(view.controllo) : null} />;
      }
    } else {
      content = <ControlliScreen items={items} controlli={controlli} controlliReady={controlliT.ready}
        onOpen={(w) => setOpenId(w.id)}
        onOpenControllo={(c) => setView({ name: 'controllo', controllo: c })}
        onNuovoControllo={() => setView({ name: 'nuovoControllo' })}
        onMenu={onMenu} onHome={onHome} />;
    }
  } else if (tab === 'nuclei') {
    content = <NucleiScreen items={items} onMenu={onMenu} onFilter={(n) => { setFiltro(n === '—' ? null : { tipo: 'nucleo', valore: n }); setTab('carrozzine'); }} onHome={onHome} onRinominaEnd={() => itemsT.reload ? itemsT.reload() : window.location.reload()} />;
  } else if (tab === 'segnalazioni') {
    if (view.name === 'add') {
      content = <SegnalazioneCarrozzinaForm
        items={items}
        onSave={async (seg) => {
          const id = uid();
          const { error } = await interventiT.save({
            id,
            dataSegnalazione: todayISO(),
            cameraZona: '',
            descrizione: seg.descrizione,
            priorita: seg.priorita,
            tecnico: '',
            stato: 'Programmato',
            dataChiusura: null,
            costo: null,
            note: '',
            segnalatoDa: seg.segnalatoDa,
            foto: seg.foto || [],
            tipologia: 'carrozzina',
            carrozzinaId: seg.carrozzinaId,
          });
          if (error) {
            setToast('Errore: ' + error.message);
            return;
          }
          inviaNotifica({
            tipo: 'segnalazione_carrozzine',
            titolo: 'Problema carrozzina ' + labelOf(items.find(w => w.id === seg.carrozzinaId) || {}),
            corpo: seg.descrizione,
            linkId: id,
            inviata_da: seg.segnalatoDa,
          });
          setToast('Segnalazione inviata');
          goBack();
        }}
        onCancel={() => goBack()}
      />;
    } else if (view.name === 'detail' && view.segnalazione) {
      const s = view.segnalazione;
      const w = items.find(x => x.id === s.carrozzinaId);
      content = (
        <>
          <TopBar theme={CARROZZINE_COLORS} title="Segnalazione" onBack={() => goBack()} backIcon={Home} />
          <div style={{ padding: 14 }}>
            <Card theme={CARROZZINE_COLORS}>
              <div style={{ fontWeight: 700, fontSize: 15, marginBottom: 8 }}>{s.descrizione || '—'}</div>
              <div style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted, marginBottom: 6 }}>
                {fmtDate(s.dataSegnalazione)} · Stato: <b>{s.stato}</b>
              </div>
              {w && <div style={{ fontSize: 12.5, color: CARROZZINE_COLORS.muted, marginBottom: 10 }}>Carrozzina: {labelOf(w)} ({fmtAusilioId(w)})</div>}
              {s.segnalatoDa && <div style={{ fontSize: 11.5, color: CARROZZINE_COLORS.muted, marginBottom: 10 }}>Da: {s.segnalatoDa}</div>}
              {s.foto?.length > 0 && (
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, marginBottom: 12 }}>
                  {s.foto.map((p, i) => (
                    <div key={i} style={{ width: 64, height: 64, borderRadius: 8, overflow: 'hidden', background: CARROZZINE_COLORS.bg, border: `1px solid ${CARROZZINE_COLORS.line}` }}>
                      <img src={p} alt="" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
                    </div>
                  ))}
                </div>
              )}
              {s.stato !== 'Chiuso' && (
                <button onClick={async () => {
                  const { error } = await interventiT.save({ ...s, stato: 'Chiuso', dataChiusura: todayISO() });
                  if (error) { setToast('Errore: ' + error.message); return; }
                  setToast('Segnalazione chiusa');
                  goBack();
                }} style={{ width: '100%', padding: 12, borderRadius: 10, border: 'none', background: CARROZZINE_COLORS.ok, color: '#fff', fontWeight: 700 }}>
                  Chiudi segnalazione
                </button>
              )}
              {isAdmin && (
                <button onClick={async () => {
                  if (!window.confirm('Eliminare definitivamente questa segnalazione?')) return;
                  const { data, error } = await supabase
                    .from('interventi')
                    .delete()
                    .eq('id', s.id)
                    .select();
                  if (process.env.NODE_ENV === 'development') console.log('DELETE SEGNALAZIONE:', { data, error, id: s.id });
                  if (error) {
                    setToast('Errore eliminazione: ' + error.message);
                    return;
                  }
                  if (!data || data.length === 0) {
                    setToast('Eliminazione non autorizzata o segnalazione non trovata');
                    return;
                  }
                  setToast('Segnalazione eliminata');
                  goBack();
                }} style={{ width: '100%', padding: 12, borderRadius: 10, border: 'none', background: CARROZZINE_COLORS.danger, color: '#fff', fontWeight: 700, marginTop: 10 }}>
                  Elimina segnalazione
                </button>
              )}
            </Card>
          </div>
        </>
      );
    } else {
      content = (
        <>
          <TopBar theme={CARROZZINE_COLORS} title='Segnalazioni' subtitle={`${segnalazioniCarrozzine.length} segnalazioni · ${segnalazioniAperte.length} aperte`} onMenu={onMenu} onBack={onHome} backIcon={Home} />
          <div style={{ padding: 14 }}>
            {segnalazioniCarrozzine.length === 0 && <Empty theme={CARROZZINE_COLORS} icon={AlertTriangle} text="Nessuna segnalazione ancora." />}
            <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
              {segnalazioniCarrozzine.map(i => {
                const w = items.find(x => x.id === i.carrozzinaId);
                const isAperta = i.stato !== 'Chiuso';
                return (
                  <Card theme={CARROZZINE_COLORS} key={i.id} onClick={() => setView({ name: 'detail', segnalazione: i })}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 8 }}>
                      <div style={{ minWidth: 0, flex: 1 }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: 7, marginBottom: 5 }}>
                          <Pill style={PRIORITA_STYLE[i.priorita] || PRIORITA_STYLE.Media}>{i.priorita || 'Media'}</Pill>
                          <span style={{ fontSize: 11.5, color: CARROZZINE_COLORS.muted }}>{fmtDate(i.dataSegnalazione)}</span>
                          {!isAperta && <Pill style={{ bg: '#E7F3EC', fg: '#3C7A5C' }}>Chiuso</Pill>}
                        </div>
                        <div style={{ fontWeight: 600, fontSize: 13.5, marginBottom: 4 }}>{i.descrizione || '—'}</div>
                        {w && <div style={{ fontSize: 11.5, color: CARROZZINE_COLORS.muted, marginTop: 3 }}>{labelOf(w)} ({fmtAusilioId(w)})</div>}
                        {i.segnalatoDa && <div style={{ fontSize: 11, color: CARROZZINE_COLORS.muted, marginTop: 3 }}>Da: {i.segnalatoDa}</div>}
                        {i.foto?.length > 0 && (
                          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 3, fontSize: 11, color: CARROZZINE_COLORS.muted, marginTop: 4 }}>
                            <ImageIcon size={12} /> {i.foto.length} foto
                          </span>
                        )}
                      </div>
                      {isAperta && <div style={{ width: 8, height: 8, borderRadius: 999, background: CARROZZINE_COLORS.danger, flexShrink: 0 }} />}
                    </div>
                  </Card>
                );
              })}
            </div>
          </div>
          <FAB onClick={() => setView({ name: 'add' })} label="Segnala" visible />
        </>
      );
    }

  } else if (tab === 'riepilogo') {
    content = <RiepilogoScreen items={items} onMenu={onMenu} onHome={onHome}
      onFilterStato={(s) => { setFiltro({ tipo: 'stato', valore: s }); setTab('carrozzine'); }}
      onFilterAttenzione={() => { setFiltro({ tipo: 'attenzione' }); setTab('carrozzine'); }}
      onFilterMarca={(m) => { setFiltro({ tipo: 'marca', valore: m }); setTab('carrozzine'); }}
    />;
  }

  return (
    <div style={{ minHeight: '100vh', background: CARROZZINE_COLORS.bg, fontFamily: 'Inter, sans-serif', color: CARROZZINE_COLORS.ink, maxWidth: 480, margin: '0 auto', position: 'relative' }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Archivo:wght@700;800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');
        * { box-sizing: border-box; }
        select { cursor: pointer; }
      `}</style>
      <div style={{ paddingBottom: 78 }}>{content}</div>
      {!openItem && <BottomNav theme={CARROZZINE_COLORS} tab={tab} setTab={setTab} items={navItemsConsentiti} badges={{ segnalazioni: segnalazioniAperte.length, controlli: controlliUrgenti }} />}
      {showMenu && <MenuSheet theme={CARROZZINE_COLORS} onClose={() => goBack()} onExport={exportToExcel} exportSub="Scarica il foglio Totale in .xlsx" />}
      {toast && (
        <div style={{ position: 'fixed', bottom: !openItem ? 92 : 20, left: '50%', transform: 'translateX(-50%)', background: CARROZZINE_COLORS.primaryDeep, color: '#fff', padding: '10px 18px', borderRadius: 999, fontSize: 13, fontWeight: 600, display: 'flex', alignItems: 'center', gap: 7, zIndex: 30, maxWidth: 400 }}>
          <Check size={15} /> {toast}
        </div>
      )}
    </div>
  );
}
/* =========================================================================
   STRUTTURA — camere, reparti, tecnici, interventi, manutenzioni, costi
   ========================================================================= */
const STR_COLORS = {
  bg: '#F3EEE4',
  surface: '#FFFFFF',
  ink: '#2A241E',
  muted: '#79715F',
  line: '#E4DCC9',
  primary: '#6E4A2E',
  primaryDeep: '#432C1A',
  amber: '#BE8A2E',
  danger: '#B23A2E',
  ok: '#3C7A5C',
  info: '#2C5C82',
};

const STR_NUCLEO_COLORS = {
  'Ala Nord': { bg: '#E4DEF0', fg: '#4C3B75', dot: '#9A87C9' },
  'Ala Sud': { bg: '#F6E7C4', fg: '#7A5A18', dot: '#C99B3E' },
  'Bianco': { bg: '#F1F0EC', fg: '#4A4A46', dot: '#C7C4B8' },
  'Blu': { bg: '#D2DEEF', fg: '#1E3D66', dot: '#3363A8' },
  'Grigio': { bg: '#DEDEDE', fg: '#3A3A3A', dot: '#6B6B6B' },
  'Rosso': { bg: '#F9D9D6', fg: '#8A2A20', dot: '#D8392C' },
  'Giallo': { bg: '#FBEBBE', fg: '#7A5A00', dot: '#EFB81C' },
  'Verde': { bg: '#CFE9D1', fg: '#215A2A', dot: '#3EA24C' },
};

const STR_STATO_CAMERA_STYLE = {
  'Attiva': { bg: '#DCEEE3', fg: '#1F6B45' },
  'In Manutenzione': { bg: '#FBEDD2', fg: '#8A5A00' },
  'Fuori Servizio': { bg: '#F7DCD9', fg: '#A3352A' },
};
const STR_STATI_CAMERA = Object.keys(STR_STATO_CAMERA_STYLE);
const STR_TIPI_CAMERA = ['Singola', 'Doppia'];

const STR_CATEGORIE_REPARTO = ['Assistenziale', 'Amministrativo', 'Servizi'];
const STR_PIANI_REPARTO = ['Piano Terra', 'Primo Piano', 'Secondo Piano', 'Piano Interrato', 'Esterno'];
const STR_TIPI_TECNICO = ['Interno', 'Esterno', 'Fornitore'];

const STR_PRIORITA_STYLE = {
  'Bassa': { bg: '#DCEEE3', fg: '#1F6B45' },
  'Media': { bg: '#FBEDD2', fg: '#8A5A00' },
  'Alta': { bg: '#F7DCD9', fg: '#A3352A' },
  'Urgente': { bg: '#F7DCD9', fg: '#A3352A' },
};
const STR_PRIORITA_LIST = Object.keys(STR_PRIORITA_STYLE);

const STR_TIPOLOGIE_INTERVENTO = [
  'Elettrico', 'Idraulico', 'Muratura', 'Falegnameria', 'Serramenti',
  'Climatizzazione', 'Verde/Giardino', 'Pulizie', 'Informatica', 'Altro',
];

const STR_STATO_INTERVENTO_STYLE = {
  'Aperto': { bg: '#F7DCD9', fg: '#A3352A' },
  'In corso': { bg: '#FBEDD2', fg: '#8A5A00' },
  'Chiuso': { bg: '#DCEEE3', fg: '#1F6B45' },
  'Annullato': { bg: '#E8E5DC', fg: '#79715F' },
};
const STR_STATI_INTERVENTO = Object.keys(STR_STATO_INTERVENTO_STYLE);

const STR_TIPI_MANUTENZIONE = ['Ordinaria', 'Straordinaria', 'Preventiva', 'Correttiva', 'Verifica Normativa'];
const STR_FREQUENZE = ['Settimanale', 'Mensile', 'Trimestrale', 'Semestrale', 'Annuale', 'Una Tantum'];

const STR_ALERT_STYLE = {
  'SCADUTO': { bg: '#F7DCD9', fg: '#A3352A' },
  'IN SCADENZA': { bg: '#FBEDD2', fg: '#8A5A00' },
  'OK': { bg: '#DCEEE3', fg: '#1F6B45' },
};

const STR_TIPI_COSTO = ['Preventivo', 'Fattura', 'Costo Effettivo'];
const STR_STATO_PAGAMENTO_STYLE = {
  'Da pagare': { bg: '#FBEDD2', fg: '#8A5A00' },
  'Pagato': { bg: '#DCEEE3', fg: '#1F6B45' },
  'Parzialmente pagato': { bg: '#FBEDD2', fg: '#8A5A00' },
  'In contestazione': { bg: '#F7DCD9', fg: '#A3352A' },
};
const STR_STATI_PAGAMENTO = Object.keys(STR_STATO_PAGAMENTO_STYLE);

const STR_NAV_ITEMS = [
  ['camere', BedDouble, 'Camere'],
  ['interventi', ClipboardList, 'Interventi'],
  ['scadenze', CalendarClock, 'Scadenze'],
  ['reparti', Building2, 'Reparti'],
  ['riepilogo', BarChart3, 'Riepilogo'],
];
// Permesso di accesso al modulo Struttura nel suo complesso (gate d'ingresso).
const STRUTTURA_MODULO_PERMESSO = 'struttura.visualizza';
// Permesso granulare per ogni scheda. Chiavi allineate esattamente a quelle
// gia' presenti in "permessi" su Supabase (confermate manualmente).
const STRUTTURA_TAB_PERMESSI = {
  camere: 'struttura.camere',
  interventi: 'struttura.interventi',
  scadenze: 'struttura.scadenze',
  reparti: 'struttura.reparti',
  riepilogo: 'struttura.riepilogo',
  segnala: 'struttura.segnala',
  mie_segnalazioni: 'struttura.mie_segnalazioni',
};

/* ---------- helpers ---------- */
const strAlertStatus = (days) => { if (days == null) return 'OK'; if (days < 0) return 'SCADUTO'; if (days <= 7) return 'IN SCADENZA'; return 'OK'; };

/* ---------- small UI atoms (tema Struttura) ---------- */
function STR_Field({ label, children }) {
  return (
    <label style={{ display: 'block', marginBottom: 14 }}>
      <span style={{ display: 'block', fontSize: 12, fontWeight: 600, color: STR_COLORS.muted, marginBottom: 5, textTransform: 'uppercase', letterSpacing: '0.04em' }}>{label}</span>
      {children}
    </label>
  );
}
const strInputStyle = {
  width: '100%', boxSizing: 'border-box', padding: '11px 12px', borderRadius: 10,
  border: `1.5px solid ${STR_COLORS.line}`, fontSize: 15, fontFamily: 'Inter, sans-serif',
  background: '#FCFBF7', color: STR_COLORS.ink, outline: 'none',
};
function STR_FAB({ onClick, label, visible }) {
  const { isAdmin } = usePermessi();
  if (!isAdmin && !visible) return null;
  return (
    <button
      onClick={onClick}
      style={{
        position: 'fixed', right: 18, bottom: 84, background: STR_COLORS.amber, color: '#2A1B00',
        border: 'none', borderRadius: 999, height: 52, padding: '0 20px 0 16px',
        display: 'flex', alignItems: 'center', gap: 7, fontWeight: 700, fontSize: 14.5,
        boxShadow: '0 6px 16px rgba(190,138,46,0.4)', zIndex: 20,
      }}
    >
      <Plus size={20} strokeWidth={2.6} /> {label}
    </button>
  );
}
function STR_NucleoTag({ nucleo }) {
  if (!nucleo) return null;
  const s = STR_NUCLEO_COLORS[nucleo] || { bg: '#EEE', fg: STR_COLORS.muted, dot: '#999' };
  return (
    <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5, background: s.bg, color: s.fg, fontSize: 11, fontWeight: 700, padding: '3px 9px 3px 7px', borderRadius: 999 }}>
      <span style={{ width: 7, height: 7, borderRadius: 999, background: s.dot, flexShrink: 0 }} />
      {nucleo}
    </span>
  );
}

/* ---------- dati di esempio (dal registro reale della struttura) ---------- */
const S_CAMERE = [{"codice": "001", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "002", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "003", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "004", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "005", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "006", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "007", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "008", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "009", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "010", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "011", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "012", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "013", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "In Manutenzione", "note": ""}, {"codice": "014", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "015", "piano": "Piano Terra", "nucleo": "Ala Nord", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "016", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "017", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "018", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "019", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "020", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "021", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "022", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "023", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "024", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "025", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "026", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "In Manutenzione", "note": ""}, {"codice": "027", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Doppia", "stato": "Fuori Servizio", "note": ""}, {"codice": "028", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "029", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "030", "piano": "Piano Terra", "nucleo": "Ala Sud", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "101", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "102", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "103", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "104", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "105", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "106", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "107", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "108", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "109", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "110", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "111", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "112", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "113", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "In Manutenzione", "note": ""}, {"codice": "114", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "115", "piano": "Primo Piano", "nucleo": "Bianco", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "116", "piano": "Primo Piano", "nucleo": "Blu", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "117", "piano": "Primo Piano", "nucleo": "Blu", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "118", "piano": "Primo Piano", "nucleo": "Blu", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "119", "piano": "Primo Piano", "nucleo": "Grigio", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "120", "piano": "Primo Piano", "nucleo": "Grigio", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "121", "piano": "Primo Piano", "nucleo": "Grigio", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "122", "piano": "Primo Piano", "nucleo": "Grigio", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "123", "piano": "Primo Piano", "nucleo": "Grigio", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "124", "piano": "Primo Piano", "nucleo": "Grigio", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "125", "piano": "Primo Piano", "nucleo": "Grigio", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "126", "piano": "Primo Piano", "nucleo": "Rosso", "tipo": "Singola", "stato": "In Manutenzione", "note": ""}, {"codice": "127", "piano": "Primo Piano", "nucleo": "Rosso", "tipo": "Doppia", "stato": "Fuori Servizio", "note": ""}, {"codice": "128", "piano": "Primo Piano", "nucleo": "Rosso", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "129", "piano": "Primo Piano", "nucleo": "Rosso", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "130", "piano": "Primo Piano", "nucleo": "Rosso", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "201", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "202", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "203", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "204", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "205", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "206", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "207", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "208", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "209", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "210", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "211", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "212", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "213", "piano": "Secondo Piano", "nucleo": "Giallo", "tipo": "Singola", "stato": "In Manutenzione", "note": ""}, {"codice": "214", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "215", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "216", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "217", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "218", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "219", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "220", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "221", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "222", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "223", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "224", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Doppia", "stato": "Attiva", "note": ""}, {"codice": "225", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "226", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "In Manutenzione", "note": ""}, {"codice": "227", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Doppia", "stato": "Fuori Servizio", "note": ""}, {"codice": "228", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "229", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Singola", "stato": "Attiva", "note": ""}, {"codice": "230", "piano": "Secondo Piano", "nucleo": "Verde", "tipo": "Doppia", "stato": "Attiva", "note": ""}];
const S_CAMERE_DIGICOM = S_CAMERE.map(c => ({ ...c, codice_digicom: c.codice_digicom || c.codice }));
const S_REPARTI = [{"codice": "Z01", "nome": "Cucina", "categoria": "Servizi", "responsabile": "Responsabile Cucina", "note": ""}, {"codice": "Z02", "nome": "Sala da Pranzo", "categoria": "Servizi", "responsabile": "Responsabile Cucina", "note": ""}, {"codice": "Z03", "nome": "Uffici Amministrativi", "categoria": "Amministrativo", "responsabile": "Responsabile Amministrativo", "note": ""}, {"codice": "Z04", "nome": "Ufficio Direzione", "categoria": "Amministrativo", "responsabile": "Direttore di Struttura", "note": ""}, {"codice": "Z05", "nome": "Ufficio Coord. Infermieristico", "categoria": "Amministrativo", "responsabile": "Coordinatore Infermieristico", "note": ""}, {"codice": "Z06", "nome": "Lavanderia", "categoria": "Servizi", "responsabile": "Responsabile Lavanderia", "note": ""}, {"codice": "Z07", "nome": "Guardaroba", "categoria": "Servizi", "responsabile": "Responsabile Lavanderia", "note": ""}, {"codice": "Z08", "nome": "Bagno Comune Piano Terra", "categoria": "Assistenziale", "responsabile": "Coordinatore Assistenziale", "note": ""}, {"codice": "Z09", "nome": "Bagno Comune Primo Piano", "categoria": "Assistenziale", "responsabile": "Coordinatore Assistenziale", "note": ""}, {"codice": "Z10", "nome": "Bagno Comune Secondo Piano", "categoria": "Assistenziale", "responsabile": "Coordinatore Assistenziale", "note": ""}, {"codice": "Z11", "nome": "Parco Giochi", "categoria": "Servizi", "responsabile": "Responsabile Manutenzione", "note": ""}, {"codice": "Z12", "nome": "Giardino animali", "categoria": "Servizi", "responsabile": "Responsabile Manutenzione", "note": ""}, {"codice": "Z13", "nome": "Giardino d'Inverno", "categoria": "Assistenziale", "responsabile": "Animatore/Educatore", "note": ""}, {"codice": "Z14", "nome": "Palestra / Fisioterapia", "categoria": "Assistenziale", "responsabile": "Responsabile Fisioterapia", "note": ""}, {"codice": "Z15", "nome": "Cappella", "categoria": "Servizi", "responsabile": "Responsabile Struttura", "note": ""}, {"codice": "Z16", "nome": "Ingresso / Reception", "categoria": "Amministrativo", "responsabile": "Responsabile Reception", "note": ""}, {"codice": "Z17", "nome": "Ascensore Nord", "categoria": "Servizi", "responsabile": "Responsabile Manutenzione", "note": ""}, {"codice": "Z18", "nome": "Ascensore Sud", "categoria": "Servizi", "responsabile": "Responsabile Manutenzione", "note": ""}, {"codice": "Z19", "nome": "Ascensore Secondario", "categoria": "Servizi", "responsabile": "Responsabile Manutenzione", "note": ""}, {"codice": "Z20", "nome": "Scala di Sicurezza Nord", "categoria": "Servizi", "responsabile": "Responsabile Sicurezza", "note": ""}, {"codice": "Z21", "nome": "Scala di Sicurezza Sud", "categoria": "Servizi", "responsabile": "Responsabile Sicurezza", "note": ""}, {"codice": "Z22", "nome": "Magazzino Generale", "categoria": "Servizi", "responsabile": "Simone Cabrelle", "note": ""}, {"codice": "Z23", "nome": "Centrale Termica", "categoria": "Servizi", "responsabile": "Responsabile Manutenzione", "note": ""}, {"codice": "Z24", "nome": "Locale Tecnico Impianti Elettrici", "categoria": "Servizi", "responsabile": "Responsabile Manutenzione", "note": ""}, {"codice": "Z25", "nome": "Parcheggio", "categoria": "Servizi", "responsabile": "Responsabile Sicurezza", "note": ""}];
const S_TECNICI = [{"id": "T01", "nome": "Biagio", "tipo": "Interno", "specializzazione": "Manutentore Generico", "telefono": "329 000 0001", "email": "m.rossi@struttura-esempio.it", "note": ""}, {"id": "T02", "nome": "Simone Napolitano", "tipo": "Interno", "specializzazione": "Idraulico", "telefono": "329 000 0002", "email": "g.verdi@struttura-esempio.it", "note": ""}, {"id": "T03", "nome": "Raffaele", "tipo": "Interno", "specializzazione": "Manutentore Generico", "telefono": "329 000 0003", "email": "l.bianchi@struttura-esempio.it", "note": ""}, {"id": "T04", "nome": "ElettroService Snc", "tipo": "Esterno", "specializzazione": "Impianti Elettrici", "telefono": "0332 000 100", "email": "info@elettroservice-esempio.it", "note": ""}, {"id": "T05", "nome": "Idro Pronto Srl", "tipo": "Esterno", "specializzazione": "Impianti Idraulici", "telefono": "0332 000 101", "email": "info@idropronto-esempio.it", "note": ""}, {"id": "T06", "nome": "ClimaTech Impianti", "tipo": "Esterno", "specializzazione": "Climatizzazione / HVAC", "telefono": "0332 000 102", "email": "info@climatech-esempio.it", "note": ""}, {"id": "T07", "nome": "Ascensori Sicuri Srl", "tipo": "Esterno", "specializzazione": "Manutenzione Ascensori", "telefono": "0332 000 103", "email": "info@ascensorisicuri-esempio.it", "note": ""}, {"id": "T08", "nome": "AntincendioPiu Srl", "tipo": "Esterno", "specializzazione": "Sistemi Antincendio", "telefono": "0332 000 104", "email": "info@antincendiopiu-esempio.it", "note": ""}, {"id": "T09", "nome": "Falegnameria Colombo", "tipo": "Esterno", "specializzazione": "Falegnameria", "telefono": "0332 000 105", "email": "info@falegnameriacolombo-esempio.it", "note": ""}, {"id": "T10", "nome": "Verde Giardini Sas", "tipo": "Esterno", "specializzazione": "Manutenzione Giardino", "telefono": "0332 000 106", "email": "info@verdegiardini-esempio.it", "note": ""}, {"id": "T11", "nome": "Pulizie Splendor Srl", "tipo": "Esterno", "specializzazione": "Pulizie e Sanificazione", "telefono": "0332 000 107", "email": "info@puliziesplendor-esempio.it", "note": ""}, {"id": "T12", "nome": "DisinfestaService", "tipo": "Esterno", "specializzazione": "Disinfestazione / Derattizzazione", "telefono": "0332 000 108", "email": "info@disinfestaservice-esempio.it", "note": ""}, {"id": "T13", "nome": "InfoTech Solutions", "tipo": "Esterno", "specializzazione": "Assistenza Informatica", "telefono": "0332 000 109", "email": "info@infotech-esempio.it", "note": ""}, {"id": "T14", "nome": "Sicurtech Impianti", "tipo": "Esterno", "specializzazione": "Sicurezza / Videosorveglianza", "telefono": "0332 000 110", "email": "info@sicurtech-esempio.it", "note": ""}, {"id": "T15", "nome": "Edil Ripristino Srl", "tipo": "Esterno", "specializzazione": "Opere Edili / Muratura", "telefono": "0332 000 111", "email": "info@edilripristino-esempio.it", "note": ""}];
const S_INTERVENTI = [{"id": "SI001", "dataSegnalazione": "2026-04-03", "cameraZona": "003", "descrizione": "Perdita rubinetto bagno camera", "priorita": "Media", "tecnico": "Biagio", "stato": "Chiuso", "dataChiusura": "2026-04-04", "costo": 45.0, "note": ""}, {"id": "SI002", "dataSegnalazione": "2026-04-10", "cameraZona": "Cucina", "descrizione": "Guasto abbattitore di temperatura", "priorita": "Alta", "tecnico": "ClimaTech Impianti", "stato": "Chiuso", "dataChiusura": "2026-04-12", "costo": 320.0, "note": ""}, {"id": "SI003", "dataSegnalazione": "2026-04-15", "cameraZona": "112", "descrizione": "Presa elettrica non funzionante", "priorita": "Media", "tecnico": "Simone Napolitano", "stato": "Chiuso", "dataChiusura": "2026-04-15", "costo": 0.0, "note": ""}, {"id": "SI004", "dataSegnalazione": "2026-04-22", "cameraZona": "Giardino", "descrizione": "Irrigazione automatica bloccata", "priorita": "Bassa", "tecnico": "Verde Giardini Sas", "stato": "Chiuso", "dataChiusura": "2026-04-28", "costo": 150.0, "note": ""}];
const S_MANUTENZIONI = [{"id": "MP001", "cameraZona": "Ascensore Principale", "tipoManutenzione": "Verifica Normativa", "frequenza": "Mensile", "ultimaEsecuzione": "2026-06-19", "prossimaScadenza": "2026-07-10", "tecnico": "Ascensori Sicuri Srl", "note": ""}, {"id": "MP002", "cameraZona": "Struttura (tutti i piani)", "tipoManutenzione": "Verifica Normativa", "frequenza": "Trimestrale", "ultimaEsecuzione": "2026-04-20", "prossimaScadenza": "2026-07-20", "tecnico": "AntincendioPiu Srl", "note": ""}, {"id": "MP003", "cameraZona": "Cucina", "tipoManutenzione": "Verifica Normativa", "frequenza": "Semestrale", "ultimaEsecuzione": "2026-02-05", "prossimaScadenza": "2026-08-05", "tecnico": "AntincendioPiu Srl", "note": ""}];
const S_COSTI = [{"id": "C001", "idIntervento": "SI001", "tipo": "Fattura", "descrizione": "Rifacimento Bagno", "fornitore": "Giuseppe Verdi", "numeroDocumento": "FT-2026-041", "data": "2026-04-04", "importo": 45.0, "statoPagamento": "Pagato", "note": ""}, {"id": "C002", "idIntervento": "SI002", "tipo": "Fattura", "descrizione": "Riparazione abbattitore cucina", "fornitore": "ClimaTech Impianti", "numeroDocumento": "FT-2026-088", "data": "2026-04-12", "importo": 320.0, "statoPagamento": "Pagato", "note": ""}];

/* ---------- Camere ---------- */
// Ordine delle camere: per codice, con i numeri in ordine naturale (101, 102, 201...).
const confrontoCamere = (x, y) => String(x.codice || '').localeCompare(String(y.codice || ''), 'it', { numeric: true, sensitivity: 'base' });

function CamereScreen({ camere, onOpen, onAdd, onMenu, onHome, filtroStatoIniziale }) {
  const [q, setQ] = useState('');
  const [filtroPiano, setFiltroPiano] = useState('');
  const [filtroNucleo, setFiltroNucleo] = useState('');
  const [filtroStato, setFiltroStato] = useState(filtroStatoIniziale || '');

  // Tutti i piani disponibili
  const piani = useMemo(() => [...new Set(camere.map(c => c.piano).filter(Boolean))].sort(), [camere]);

  // I nuclei disponibili cambiano in base al piano selezionato
  const nucleiDisponibili = useMemo(() => {
    const base = filtroPiano ? camere.filter(c => c.piano === filtroPiano) : camere;
    return [...new Set(base.map(c => c.nucleo).filter(Boolean))].sort();
  }, [camere, filtroPiano]);

  // Mappa nucleo -> piano (ogni nucleo sta su un solo piano)
  const nucleoPiano = useMemo(() => {
    const map = {};
    camere.forEach(c => { if (c.nucleo && c.piano) map[c.nucleo] = c.piano; });
    return map;
  }, [camere]);

  function selezionaPiano(piano) {
    if (filtroPiano === piano) {
      // Deseleziona piano: rimuovi anche il nucleo se non è compatibile
      setFiltroPiano('');
    } else {
      setFiltroPiano(piano);
      // Se il nucleo corrente non appartiene al nuovo piano, deselezionalo
      if (filtroNucleo && nucleoPiano[filtroNucleo] !== piano) {
        setFiltroNucleo('');
      }
    }
  }

  function selezionaNucleo(nucleo) {
    if (filtroNucleo === nucleo) {
      setFiltroNucleo('');
    } else {
      setFiltroNucleo(nucleo);
      // Auto-seleziona il piano corrispondente
      const piano = nucleoPiano[nucleo];
      if (piano) setFiltroPiano(piano);
    }
  }

  const filtered = camere.filter(c => {
    if (filtroPiano && c.piano !== filtroPiano) return false;
    if (filtroNucleo && c.nucleo !== filtroNucleo) return false;
    if (filtroStato && c.stato !== filtroStato) return false;
    return `${c.codice} ${c.piano} ${c.nucleo}`.toLowerCase().includes(q.toLowerCase());
  }).sort(confrontoCamere);

  const pillBtn = (label, active, onPress) => (
    <button
      key={label}
      onClick={onPress}
      style={{ border: 'none', borderRadius: 999, padding: '5px 12px', fontSize: 12, fontWeight: 700, cursor: 'pointer', whiteSpace: 'nowrap', flexShrink: 0,
        background: active ? STR_COLORS.primary : STR_COLORS.bg,
        color: active ? '#fff' : STR_COLORS.muted,
        boxShadow: active ? `0 2px 8px ${STR_COLORS.primary}44` : 'none',
      }}
    >{label}</button>
  );

  return (
    <>
      <TopBar theme={STR_COLORS} title="Camere" subtitle={`${filtered.length} di ${camere.length}`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />

      {/* Filtro Piano */}
      <div style={{ padding: '8px 14px 0', borderBottom: `1px solid ${STR_COLORS.line}` }}>
        <div style={{ fontSize: 10, fontWeight: 700, color: STR_COLORS.muted, textTransform: 'uppercase', letterSpacing: '0.06em', marginBottom: 6 }}>Piano</div>
        <div style={{ display: 'flex', gap: 6, overflowX: 'auto', paddingBottom: 10 }}>
          {piani.map(p => pillBtn(p, filtroPiano === p, () => selezionaPiano(p)))}
        </div>
      </div>

      {/* Filtro Nucleo — aggiornato dinamicamente in base al piano */}
      <div style={{ padding: '8px 14px 0', borderBottom: `1px solid ${STR_COLORS.line}` }}>
        <div style={{ fontSize: 10, fontWeight: 700, color: STR_COLORS.muted, textTransform: 'uppercase', letterSpacing: '0.06em', marginBottom: 6 }}>Nucleo</div>
        <div style={{ display: 'flex', gap: 6, overflowX: 'auto', paddingBottom: 10 }}>
          {nucleiDisponibili.map(n => pillBtn(n, filtroNucleo === n, () => selezionaNucleo(n)))}
        </div>
      </div>

      <div style={{ padding: 14 }}>
        <input placeholder="Cerca camera, piano, nucleo…" style={{ ...strInputStyle, marginBottom: 10 }} value={q} onChange={(e) => setQ(e.target.value)} />

        {/* Filtro Stato */}
        <div style={{ display: 'flex', gap: 7, marginBottom: 12, flexWrap: 'wrap' }}>
          {STR_STATI_CAMERA.map(s => (
            <button key={s} onClick={() => setFiltroStato(filtroStato === s ? '' : s)}
              style={{ border: 'none', borderRadius: 999, padding: '6px 12px', fontSize: 12, fontWeight: 700, cursor: 'pointer',
                background: filtroStato === s ? STR_COLORS.primary : STR_STATO_CAMERA_STYLE[s].bg,
                color: filtroStato === s ? '#fff' : STR_STATO_CAMERA_STYLE[s].fg }}>
              {s}
            </button>
          ))}
        </div>

        {filtered.length === 0 && <Empty theme={STR_COLORS} icon={BedDouble} text="Nessuna camera trovata." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {filtered.map(c => (
            <Card theme={STR_COLORS} key={c.codice_digicom} onClick={() => onOpen(c)}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 700, fontSize: 15, marginBottom: 4 }}>Camera {c.codice}</div>
                  <div style={{ fontSize: 12, color: STR_COLORS.muted, marginBottom: 6 }}>{c.piano} · {c.tipo}</div>
                  <STR_NucleoTag nucleo={c.nucleo} />
                </div>
                <Pill style={STR_STATO_CAMERA_STYLE[c.stato] || {}}>{c.stato}</Pill>
              </div>
            </Card>
          ))}
        </div>
      </div>
      <STR_FAB onClick={onAdd} label="Camera" />
    </>
  );
}

function CameraDetail({ camera, interventi, onBack, onEdit, onOpenIntervento }) {
  const { isAdmin } = usePermessi();
  const puoScrivere = isAdmin;
  const own = interventi.filter(i => i.cameraZona === camera.codice_digicom).sort((a, b) => (b.dataSegnalazione || '').localeCompare(a.dataSegnalazione || ''));
  return (
    <>
      <TopBar theme={STR_COLORS} title={`Camera ${camera.codice}`} subtitle={camera.piano} onBack={onBack} />
      <div style={{ padding: 14 }}>
        <Card theme={STR_COLORS} style={{ marginBottom: 12 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10 }}>
            <STR_NucleoTag nucleo={camera.nucleo} />
            <Pill style={STR_STATO_CAMERA_STYLE[camera.stato] || {}}>{camera.stato}</Pill>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
            <InfoRow theme={STR_COLORS} icon={Building2} label="Piano" value={camera.piano} />
<InfoRow theme={STR_COLORS} icon={Building2} label="Codice Digicom" value={camera.codice_digicom || '—'} />
            <InfoRow theme={STR_COLORS} icon={BedDouble} label="Tipo" value={camera.tipo} />
          </div>
          {camera.note && <div style={{ marginTop: 10, fontSize: 13, color: STR_COLORS.muted }}>{camera.note}</div>}
          {puoScrivere && (
            <button onClick={() => onEdit(camera)} style={{ width: '100%', background: STR_COLORS.bg, border: `1px solid ${STR_COLORS.line}`, color: STR_COLORS.ink, borderRadius: 10, padding: '10px', fontWeight: 700, fontSize: 13.5, marginTop: 12 }}>
              Modifica camera
            </button>
          )}
        </Card>

        <SectionLabel theme={STR_COLORS}>Interventi in questa camera · {own.length}</SectionLabel>
        {own.length === 0 && <Empty theme={STR_COLORS} icon={ClipboardList} text="Nessun intervento registrato per questa camera." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {own.map(i => (
            <Card theme={STR_COLORS} key={i.id} onClick={() => onOpenIntervento(i)}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                <div style={{ minWidth: 0, flex: 1 }}>
                  <div style={{ fontWeight: 700, fontSize: 13.5, marginBottom: 4 }}>{i.descrizione || '—'}</div>
                  <div style={{ fontSize: 11.5, color: STR_COLORS.muted }}>{fmtDate(i.dataSegnalazione)}{i.tecnico ? ' · ' + i.tecnico : ''}</div>
                </div>
                <Pill style={STR_STATO_INTERVENTO_STYLE[i.stato] || {}}>{i.stato}</Pill>
              </div>
            </Card>
          ))}
        </div>
      </div>
    </>
  );
}

function CameraForm({ initial, piani, nuclei, onSave, onCancel, onDelete }) {
  const { isAdmin, puoEliminare } = usePermessi();
  const puoScrivere = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(initial || { codice: '', piano: piani[0] || 'Piano Terra', nucleo: nuclei[0] || '', tipo: 'Singola', stato: 'Attiva', note: '' });
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
  return (
    <>
      <TopBar theme={STR_COLORS} title={initial ? 'Modifica camera' : 'Nuova camera'} onBack={onCancel} />
      <div style={{ padding: 16, pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>
        <STR_Field label="Numero camera *">
          <input style={strInputStyle} value={f.codice} onChange={set('codice')} />
        </STR_Field>
        {initial && (
          <div style={{ fontSize: 11.5, color: STR_COLORS.muted, marginTop: -8, marginBottom: 14 }}>
            Cambiando il codice, gli interventi e le scadenze gia' collegati a questa camera verranno aggiornati automaticamente.
          </div>
        )}
        <STR_Field label="Codice Digicom"><input style={strInputStyle} value={f.codice_digicom || ''} onChange={set('codice_digicom')} placeholder="Codice interno, puo' essere diverso dal numero" /></STR_Field>
<STR_Field label="Piano"><input list="str-piani" style={strInputStyle} value={f.piano} onChange={set('piano')} />
          <datalist id="str-piani">{piani.map(p => <option key={p} value={p} />)}</datalist>
        </STR_Field>
        <STR_Field label="Nucleo"><input list="str-nuclei" style={strInputStyle} value={f.nucleo} onChange={set('nucleo')} />
          <datalist id="str-nuclei">{nuclei.map(n => <option key={n} value={n} />)}</datalist>
        </STR_Field>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <STR_Field label="Tipo"><select style={strInputStyle} value={f.tipo} onChange={set('tipo')}>{STR_TIPI_CAMERA.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
          <STR_Field label="Stato"><select style={selectStyle(STR_STATO_CAMERA_STYLE[f.stato] || {})} value={f.stato} onChange={set('stato')}>{STR_STATI_CAMERA.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
        </div>
        <STR_Field label="Note"><input style={strInputStyle} value={f.note} onChange={set('note')} /></STR_Field>
      </div>
      {puoScrivere && (
        <div style={{ padding: '0 16px' }}>
          <button onClick={() => onSave(f)} style={{ width: '100%', background: STR_COLORS.primary, color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 4 }}>
            Salva camera
          </button>
          {initial && puoEliminare && (
            <button onClick={() => setConfermaElimina(true)} style={{ width: '100%', background: 'none', border: 'none', color: STR_COLORS.danger, fontWeight: 600, fontSize: 13.5, padding: '14px 0 4px' }}>
              Elimina camera
            </button>
          )}
        </div>
      )}
      {confermaElimina && (
        <ConfirmDelete
          theme={STR_COLORS}
          message={`Eliminare la camera ${initial?.codice}? Verranno eliminati anche gli interventi e le scadenze collegati.`}
          onConfirm={() => { setConfermaElimina(false); onDelete(initial); }}
          onCancel={() => setConfermaElimina(false)}
        />
      )}
    </>
  );
}

/* ---------- Interventi ---------- */
const etichettaCameraZona = (zona, camere) => { const c = (camere || []).find(x => x.codice_digicom === zona); return c ? `Camera ${c.codice}` : (zona || '—'); };
function InterventiScreen({ interventi, camere, onOpen, onAdd, onMenu, onHome, filtroStatoIniziale }) {
  const [filtro, setFiltro] = useState(filtroStatoIniziale || null);
  const [filtroTipologia, setFiltroTipologia] = useState('');
  const sorted = [...interventi]
    .filter(i => i.tipologia !== 'carrozzina')
    .filter(i => !filtro || i.stato === filtro)
    .filter(i => !filtroTipologia || i.tipologia === filtroTipologia)
    .sort((a, b) => (b.dataSegnalazione || '').localeCompare(a.dataSegnalazione || ''));
  return (
    <>
      <TopBar theme={STR_COLORS} title="Interventi" subtitle={`${interventi.length} segnalazioni`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: 14 }}>
        <div style={{ display: 'flex', gap: 7, marginBottom: 10, flexWrap: 'wrap' }}>
          {STR_STATI_INTERVENTO.map(s => (
            <button key={s} onClick={() => setFiltro(filtro === s ? null : s)}
              style={{ border: 'none', borderRadius: 999, padding: '6px 12px', fontSize: 12, fontWeight: 700, cursor: 'pointer',
                background: filtro === s ? STR_COLORS.primary : STR_STATO_INTERVENTO_STYLE[s].bg,
                color: filtro === s ? '#fff' : STR_STATO_INTERVENTO_STYLE[s].fg }}>
              {s}
            </button>
          ))}
        </div>
        <select
          value={filtroTipologia}
          onChange={(e) => setFiltroTipologia(e.target.value)}
          style={{ ...strInputStyle, marginBottom: 12, width: 'auto', minWidth: 180, fontSize: 13, padding: '7px 10px' }}
        >
          <option value="">Tutte le tipologie</option>
          {STR_TIPOLOGIE_INTERVENTO.map(t => <option key={t} value={t}>{t}</option>)}
        </select>
        {sorted.length === 0 && <Empty theme={STR_COLORS} icon={ClipboardList} text="Nessun intervento ancora. Aggiungine uno." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {sorted.map(i => (
            <Card theme={STR_COLORS} key={i.id} onClick={() => onOpen(i)}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                <div style={{ minWidth: 0, flex: 1 }}>
                  <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 4 }}>{i.descrizione || '—'}</div>
                  <div style={{ fontSize: 12, color: STR_COLORS.ink, marginBottom: 6 }}>{etichettaCameraZona(i.cameraZona, camere)} · {fmtDate(i.dataSegnalazione)}{i.tipologia ? ' · ' + i.tipologia : ''}</div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                    <Pill style={STR_PRIORITA_STYLE[i.priorita] || {}}>{i.priorita}</Pill>
                    {i.foto?.length > 0 && (
                      <span style={{ display: 'inline-flex', alignItems: 'center', gap: 3, fontSize: 11, color: STR_COLORS.muted }}>
                        <ImageIcon size={12} /> {i.foto.length}
                      </span>
                    )}
                  </div>
                </div>
                <div style={{ textAlign: 'right', flexShrink: 0, marginLeft: 8 }}>
                  <Pill style={STR_STATO_INTERVENTO_STYLE[i.stato] || {}}>{i.stato}</Pill>
                  {i.costo > 0 && <div style={{ fontSize: 12, fontWeight: 700, marginTop: 6 }}>{fmtEuro(i.costo)}</div>}
                </div>
              </div>
            </Card>
          ))}
        </div>
      </div>
      <STR_FAB onClick={onAdd} label="Intervento" visible />
    </>
  );
}

const FOTO_BUCKET = 'segnalazioni';

async function caricaFoto(interventoId, file) {
  const estensione = (file.name.split('.').pop() || 'jpg').toLowerCase().replace(/[^a-z0-9]/g, '') || 'jpg';
  const path = `${interventoId}/${Date.now()}-${Math.random().toString(36).slice(2, 8)}.${estensione}`;
  const { error } = await supabase.storage.from(FOTO_BUCKET).upload(path, file, { upsert: false });
  if (error) throw error;
  return path;
}
async function eliminaFoto(paths) {
  if (!paths || paths.length === 0) return;
  try { await supabase.storage.from(FOTO_BUCKET).remove(paths); } catch (e) { /* non bloccante */ }
}
async function urlFirmateFoto(paths) {
  if (!paths || paths.length === 0) return {};
  const { data, error } = await supabase.storage.from(FOTO_BUCKET).createSignedUrls(paths, 3600);
  if (error || !data) return {};
  const map = {};
  data.forEach((d) => { if (d.signedUrl && d.path) map[d.path] = d.signedUrl; });
  return map;
}

function FotoPicker({ fotoEsistenti, onRemoveEsistente, fotoNuove, onAddNuove, onRemoveNuova, disabled }) {
  const [urls, setUrls] = useState({});
  const [zoom, setZoom] = useState(null);
  const fileInputRef = useRef(null);
  const chiave = fotoEsistenti.join(',');

  useEffect(() => {
    let mounted = true;
    urlFirmateFoto(fotoEsistenti).then((m) => { if (mounted) setUrls(m); });
    return () => { mounted = false; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [chiave]);

  const anteprimeNuove = useMemo(() => fotoNuove.map((f) => URL.createObjectURL(f)), [fotoNuove]);
  useEffect(() => {
    return () => { anteprimeNuove.forEach(url => URL.revokeObjectURL(url)); };
  }, [anteprimeNuove]);

  const thumbStyle = { position: 'relative', width: 72, height: 72, borderRadius: 10, overflow: 'hidden', background: STR_COLORS.bg, border: `1px solid ${STR_COLORS.line}`, flexShrink: 0, cursor: 'pointer' };
  const xStyle = { position: 'absolute', top: 2, right: 2, background: 'rgba(0,0,0,0.55)', border: 'none', borderRadius: 999, width: 20, height: 20, color: '#fff', display: 'flex', alignItems: 'center', justifyContent: 'center' };

  return (
    <div style={{ marginBottom: 14 }}>
      <span style={{ display: 'block', fontSize: 12, fontWeight: 600, color: STR_COLORS.muted, marginBottom: 8, textTransform: 'uppercase', letterSpacing: '0.04em' }}>Fotografie</span>
      <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
        {fotoEsistenti.map((p) => (
          <div key={p} style={thumbStyle} onClick={() => urls[p] && setZoom(urls[p])}>
            {urls[p] && <img src={urls[p]} alt="" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />}
            {!disabled && <button type="button" onClick={(e) => { e.stopPropagation(); onRemoveEsistente(p); }} style={xStyle}><XIcon size={12} /></button>}
          </div>
        ))}
        {fotoNuove.map((file, i) => (
          <div key={i} style={thumbStyle} onClick={() => setZoom(anteprimeNuove[i])}>
            <img src={anteprimeNuove[i]} alt="" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
            {!disabled && <button type="button" onClick={(e) => { e.stopPropagation(); onRemoveNuova(i); }} style={xStyle}><XIcon size={12} /></button>}
          </div>
        ))}
        {!disabled && (
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            style={{ width: 72, height: 72, borderRadius: 10, border: `1.5px dashed ${STR_COLORS.line}`, background: 'none', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', color: STR_COLORS.muted, gap: 3, flexShrink: 0 }}
          >
            <Plus size={18} />
            <span style={{ fontSize: 10 }}>Aggiungi</span>
          </button>
        )}
        <input
          ref={fileInputRef} type="file" accept="image/*" multiple
          style={{ display: 'none' }}
          onChange={(e) => { onAddNuove(Array.from(e.target.files || [])); e.target.value = ''; }}
        />
      </div>
      {zoom && (
        <div
          onClick={() => setZoom(null)}
          style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.9)', zIndex: 100, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 20 }}
        >
          <button
            onClick={() => setZoom(null)}
            style={{ position: 'absolute', top: 16, right: 16, background: 'rgba(255,255,255,0.15)', border: 'none', borderRadius: 999, width: 38, height: 38, color: '#fff', display: 'flex', alignItems: 'center', justifyContent: 'center' }}
          >
            <XIcon size={18} />
          </button>
          <img src={zoom} alt="" style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain', borderRadius: 6 }} onClick={(e) => e.stopPropagation()} />
        </div>
      )}
    </div>
  );
}

function InterventoForm({ initial, luoghi, camere, reparti, tecnici, onSave, onCancel, onDelete }) {
  const { isAdmin, puoEliminare, nomeVisualizzato } = usePermessi();
  const puoScrivere = !initial || isAdmin || initial.tecnico === nomeVisualizzato;

  // Inizializza i selettori a cascata dal valore esistente
  const [f, setF] = useState(initial || {
    dataSegnalazione: todayISO(), cameraZona: '', descrizione: '', priorita: 'Media',
    tecnico: tecnici[0] || '', stato: 'Aperto', dataChiusura: '', costo: '', note: '',
    segnalatoDa: nomeVisualizzato,
  });

  // Stato cascata
  const [pianoSel, setPianoSel] = useState(initial?.pianoSel || '');
  const [tipoSel, setTipoSel] = useState(initial?.tipoSel || '');   // 'Camere' | categoria reparto
  const [nucleoSel, setNucleoSel] = useState(initial?.nucleoSel || '');
  const [subSel, setSubSel] = useState(initial?.cameraZona || '');

  const [fotoEsistenti, setFotoEsistenti] = useState(initial?.foto || []);
  const [fotoDaRimuovere, setFotoDaRimuovere] = useState([]);
  const [fotoNuove, setFotoNuove] = useState([]);
  const [salvataggio, setSalvataggio] = useState(false);
  const [erroreFoto, setErroreFoto] = useState('');
  const [confermaElimina, setConfermaElimina] = useState(false);
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });

  // ---- Dati per la cascata ----
  const pianiDisponibili = useMemo(() => {
    const fromCamere = camere.map(c => c.piano).filter(Boolean);
    const fromReparti = reparti.map(r => r.piano).filter(Boolean);
    return [...new Set([...fromCamere, ...fromReparti])].sort();
  }, [camere, reparti]);

  const tipiPerPiano = useMemo(() => {
    if (!pianoSel) return [];
    const tipi = [];
    const haCamere = camere.some(c => c.piano === pianoSel);
    if (haCamere) tipi.push('Camere');
    const categorie = [...new Set(reparti.filter(r => r.piano === pianoSel && r.categoria).map(r => r.categoria))].sort();
    return [...tipi, ...categorie];
  }, [camere, reparti, pianoSel]);

  const nucleiPerPiano = useMemo(() => {
    if (!pianoSel || tipoSel !== 'Camere') return [];
    return [...new Set(camere.filter(c => c.piano === pianoSel && c.nucleo).map(c => c.nucleo))].sort();
  }, [camere, pianoSel, tipoSel]);

  const camerePerNucleo = useMemo(() => {
    if (!pianoSel || tipoSel !== 'Camere' || !nucleoSel) return [];
    return camere.filter(c => c.piano === pianoSel && c.nucleo === nucleoSel).sort((a, b) => a.codice.localeCompare(b.codice));
  }, [camere, pianoSel, tipoSel, nucleoSel]);

  const repartiPerTipo = useMemo(() => {
    if (!pianoSel || tipoSel === 'Camere' || !tipoSel) return [];
    return reparti.filter(r => r.piano === pianoSel && r.categoria === tipoSel).sort((a, b) => a.nome.localeCompare(b.nome));
  }, [reparti, pianoSel, tipoSel]);

  // Aggiorna cameraZona (il campo salvato) quando la selezione finale cambia
  useEffect(() => {
    if (!subSel) return;
    setF(prev => ({ ...prev, cameraZona: subSel }));
  }, [subSel]);

  function handlePiano(piano) {
    setPianoSel(piano); setTipoSel(''); setNucleoSel(''); setSubSel('');
    setF(prev => ({ ...prev, cameraZona: '' }));
  }
  function handleTipo(tipo) {
    setTipoSel(tipo); setNucleoSel(''); setSubSel('');
    setF(prev => ({ ...prev, cameraZona: '' }));
  }
  function handleNucleo(nucleo) {
    setNucleoSel(nucleo); setSubSel('');
    setF(prev => ({ ...prev, cameraZona: '' }));
  }

  const selectPill = (label, value, options, onChange, placeholder = '— seleziona —') => (
    <STR_Field label={label}>
      <select
        style={strInputStyle}
        value={value}
        onChange={e => onChange(e.target.value)}
        disabled={options.length === 0}
      >
        <option value="">{options.length === 0 ? '—' : placeholder}</option>
        {options.map(o => (
          typeof o === 'string'
            ? <option key={o} value={o}>{o}</option>
            : <option key={o.codice || o.id} value={o.label || o.nome}>{o.label || o.nome}</option>
        ))}
      </select>
    </STR_Field>
  );

  async function handleSave() {
    if (salvataggio) return;
    setErroreFoto('');
    setSalvataggio(true);
    const id = f.id || uid();
    try {
      if (fotoDaRimuovere.length) await eliminaFoto(fotoDaRimuovere);
      const nuovePaths = [];
      for (const file of fotoNuove) nuovePaths.push(await caricaFoto(id, file));
      const fotoFinali = [...fotoEsistenti, ...nuovePaths];
      const recordPulito = { ...f, id, costo: f.costo ? Number(f.costo) : 0, foto: fotoFinali };
      delete recordPulito.pianoSel;
      delete recordPulito.tipoSel;
      delete recordPulito.nucleoSel;
      onSave(recordPulito);
    } catch (e) {
      setErroreFoto('Caricamento foto non riuscito: ' + (e.message || 'riprova.'));
      setSalvataggio(false);
    }
  }

  return (
    <>
      <TopBar theme={STR_COLORS} title={initial ? 'Modifica intervento' : 'Nuovo intervento'} onBack={onCancel} />
      <div style={{ padding: 16 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 7, marginBottom: 14, fontSize: 12.5, color: STR_COLORS.muted }}>
          <User size={13} /> Segnalato da <b style={{ color: STR_COLORS.ink }}>{f.segnalatoDa || nomeVisualizzato}</b>
        </div>
        <div style={{ pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>

          {/* ---- Selettore a cascata ---- */}
          <div style={{ background: STR_COLORS.bg, borderRadius: 12, padding: '12px 14px', marginBottom: 14, border: `1px solid ${STR_COLORS.line}` }}>
            <div style={{ fontSize: 12, fontWeight: 700, color: STR_COLORS.muted, textTransform: 'uppercase', letterSpacing: '0.04em', marginBottom: 10 }}>Posizione intervento *</div>

            {/* 1. Piano */}
            {selectPill('Piano', pianoSel, pianiDisponibili, handlePiano, '— seleziona piano —')}

            {/* 2. Tipo area */}
            {pianoSel && selectPill('Tipo area', tipoSel, tipiPerPiano, handleTipo, '— seleziona tipo —')}

            {/* 3a. Se Camere: Nucleo → Camera */}
            {tipoSel === 'Camere' && (
              <>
                {selectPill('Nucleo', nucleoSel, nucleiPerPiano, handleNucleo, '— seleziona nucleo —')}
                {nucleoSel && selectPill(
                  'Camera',
                  subSel,
                  camerePerNucleo.map(c => ({ codice: c.codice_digicom, label: `Camera ${c.codice}` })),
                  setSubSel,
                  '— seleziona camera —'
                )}
              </>
            )}

            {/* 3b. Se reparto/zona: scelta diretta */}
            {tipoSel && tipoSel !== 'Camere' && (
              selectPill(
                tipoSel,
                subSel,
                repartiPerTipo.map(r => ({ codice: r.codice, label: r.nome })),
                setSubSel,
                `— seleziona ${tipoSel.toLowerCase()} —`
              )
            )}

            {/* Riepilogo selezione */}
            {f.cameraZona && (
              <div style={{ marginTop: 6, fontSize: 12.5, color: STR_COLORS.primary, fontWeight: 600 }}>
                ✓ {f.cameraZona}{pianoSel ? ` · ${pianoSel}` : ''}{tipoSel && tipoSel !== 'Camere' ? ` · ${tipoSel}` : ''}{nucleoSel ? ` · ${nucleoSel}` : ''}
              </div>
            )}

            {/* Fallback per interventi già esistenti con cameraZona libera */}
            {!pianoSel && initial?.cameraZona && (
              <div style={{ fontSize: 12.5, color: STR_COLORS.muted, marginTop: 4 }}>
                Posizione attuale: <b>{initial.cameraZona}</b>
              </div>
            )}
          </div>

          <STR_Field label="Data segnalazione"><input type="date" style={strInputStyle} value={f.dataSegnalazione} onChange={set('dataSegnalazione')} /></STR_Field>
          <STR_Field label="Descrizione problema"><input style={strInputStyle} value={f.descrizione} onChange={set('descrizione')} placeholder="Cosa è successo" /></STR_Field>
          <FotoPicker
            fotoEsistenti={fotoEsistenti}
            onRemoveEsistente={(p) => { setFotoEsistenti(prev => prev.filter(x => x !== p)); setFotoDaRimuovere(prev => [...prev, p]); }}
            fotoNuove={fotoNuove}
            onAddNuove={(files) => setFotoNuove(prev => [...prev, ...files])}
            onRemoveNuova={(i) => setFotoNuove(prev => prev.filter((_, idx) => idx !== i))}
            disabled={!puoScrivere}
          />
          <STR_Field label="Tipologia"><select style={strInputStyle} value={f.tipologia || ''} onChange={set('tipologia')}><option value="">—</option>{STR_TIPOLOGIE_INTERVENTO.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
            <STR_Field label="Priorità"><select style={selectStyle(STR_PRIORITA_STYLE[f.priorita] || {})} value={f.priorita} onChange={set('priorita')}>{STR_PRIORITA_LIST.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
            <STR_Field label="Stato"><select style={selectStyle(STR_STATO_INTERVENTO_STYLE[f.stato] || {})} value={f.stato} onChange={set('stato')}>{STR_STATI_INTERVENTO.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
          </div>
          <STR_Field label="Tecnico / Ditta assegnato">
            <input list="str-tecnici" style={strInputStyle} value={f.tecnico} onChange={set('tecnico')} />
            <datalist id="str-tecnici">{tecnici.map(t => <option key={t} value={t} />)}</datalist>
          </STR_Field>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
            <STR_Field label="Data chiusura"><input type="date" style={strInputStyle} value={f.dataChiusura || ''} onChange={set('dataChiusura')} /></STR_Field>
            <STR_Field label="Costo (€)"><input type="number" step="0.01" style={strInputStyle} value={f.costo} onChange={set('costo')} placeholder="0.00" /></STR_Field>
          </div>
          <STR_Field label="Note"><input style={strInputStyle} value={f.note} onChange={set('note')} /></STR_Field>
        </div>
      </div>
      {puoScrivere && (
        <div style={{ padding: '0 16px' }}>
          {erroreFoto && <div style={{ background: STR_COLORS.redBg, color: STR_COLORS.red, padding: '10px 12px', borderRadius: 10, fontSize: 12.5, marginBottom: 12 }}>{erroreFoto}</div>}
          <button
            onClick={handleSave}
            disabled={salvataggio}
            style={{ width: '100%', background: STR_COLORS.primary, color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 4, opacity: salvataggio ? 0.6 : 1 }}
          >
            {salvataggio ? 'Salvataggio…' : 'Salva intervento'}
          </button>
          {initial && puoEliminare && (
            <button onClick={() => setConfermaElimina(true)} style={{ width: '100%', background: 'none', border: 'none', color: STR_COLORS.danger, fontWeight: 600, fontSize: 13.5, padding: '14px 0 4px' }}>
              Elimina intervento
            </button>
          )}
        </div>
      )}
      {confermaElimina && (
        <ConfirmDelete
          theme={STR_COLORS}
          onConfirm={() => { setConfermaElimina(false); onDelete(initial); }}
          onCancel={() => setConfermaElimina(false)}
        />
      )}
    </>
  );
}

/* ---------- Scadenze (manutenzioni programmate) ---------- */
function ScadenzeStrScreen({ manutenzioni, onOpen, onAdd, onMenu, onHome }) {
  const rows = useMemo(() => {
    return manutenzioni.map(m => ({ ...m, days: daysUntil(m.prossimaScadenza) })).sort((a, b) => (a.days ?? 9999) - (b.days ?? 9999));
  }, [manutenzioni]);
  return (
    <>
      <TopBar theme={STR_COLORS} title="Scadenze" subtitle={`${manutenzioni.length} manutenzioni programmate`} onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: 14 }}>
        {rows.length === 0 && <Empty theme={STR_COLORS} icon={CalendarClock} text="Nessuna manutenzione programmata." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {rows.map(m => {
            const stato = strAlertStatus(m.days);
            return (
              <Card theme={STR_COLORS} key={m.id} onClick={() => onOpen(m)}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <div style={{ minWidth: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 3 }}>{m.cameraZona}</div>
                    <div style={{ fontSize: 12.5, color: STR_COLORS.muted, marginBottom: 6 }}>{m.tipoManutenzione} · {m.frequenza}</div>
                    <div style={{ fontSize: 11.5, color: STR_COLORS.muted }}>{m.tecnico}</div>
                  </div>
                  <div style={{ textAlign: 'right', flexShrink: 0 }}>
                    <Pill style={STR_ALERT_STYLE[stato]}>{m.days < 0 ? `${Math.abs(m.days)} gg fa` : stato === 'OK' ? `tra ${m.days} gg` : `tra ${m.days} gg`}</Pill>
                    <div style={{ fontSize: 12, color: STR_COLORS.muted, marginTop: 6 }}>{fmtDate(m.prossimaScadenza)}</div>
                  </div>
                </div>
              </Card>
            );
          })}
        </div>
      </div>
      <STR_FAB onClick={onAdd} label="Scadenza" />
    </>
  );
}

function ManutenzioneForm({ initial, luoghi, tecnici, onSave, onCancel, onDelete }) {
  const { isAdmin, puoEliminare } = usePermessi();
  const puoScrivere = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(initial || {
    cameraZona: luoghi[0] || '', tipoManutenzione: STR_TIPI_MANUTENZIONE[0], frequenza: STR_FREQUENZE[1],
    ultimaEsecuzione: todayISO(), prossimaScadenza: todayISO(), tecnico: tecnici[0] || '', note: '',
  });
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
  return (
    <>
      <TopBar theme={STR_COLORS} title={initial ? 'Modifica scadenza' : 'Nuova scadenza'} onBack={onCancel} />
      <div style={{ padding: 16, pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>
        <STR_Field label="Camera / Zona *">
          <input list="str-luoghi2" style={strInputStyle} value={f.cameraZona} onChange={set('cameraZona')} />
          <datalist id="str-luoghi2">{luoghi.map(l => <option key={l} value={l} />)}</datalist>
        </STR_Field>
        <STR_Field label="Tipo manutenzione"><select style={strInputStyle} value={f.tipoManutenzione} onChange={set('tipoManutenzione')}>{STR_TIPI_MANUTENZIONE.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
        <STR_Field label="Frequenza"><select style={strInputStyle} value={f.frequenza} onChange={set('frequenza')}>{STR_FREQUENZE.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <STR_Field label="Ultima esecuzione"><input type="date" style={strInputStyle} value={f.ultimaEsecuzione} onChange={set('ultimaEsecuzione')} /></STR_Field>
          <STR_Field label="Prossima scadenza"><input type="date" style={strInputStyle} value={f.prossimaScadenza} onChange={set('prossimaScadenza')} /></STR_Field>
        </div>
        <STR_Field label="Tecnico assegnato">
          <input list="str-tecnici2" style={strInputStyle} value={f.tecnico} onChange={set('tecnico')} />
          <datalist id="str-tecnici2">{tecnici.map(t => <option key={t} value={t} />)}</datalist>
        </STR_Field>
        <STR_Field label="Note"><input style={strInputStyle} value={f.note} onChange={set('note')} /></STR_Field>
      </div>
      {puoScrivere && (
        <div style={{ padding: '0 16px' }}>
          <button onClick={() => onSave({ ...f, id: f.id || uid() })} style={{ width: '100%', background: STR_COLORS.primary, color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 4 }}>
            Salva scadenza
          </button>
          {initial && puoEliminare && (
            <button onClick={() => setConfermaElimina(true)} style={{ width: '100%', background: 'none', border: 'none', color: STR_COLORS.danger, fontWeight: 600, fontSize: 13.5, padding: '14px 0 4px' }}>
              Elimina scadenza
            </button>
          )}
        </div>
      )}
      {confermaElimina && (
        <ConfirmDelete
          theme={STR_COLORS}
          onConfirm={() => { setConfermaElimina(false); onDelete(initial); }}
          onCancel={() => setConfermaElimina(false)}
        />
      )}
    </>
  );
}

/* ---------- Costi ---------- */
function CostiStrScreen({ costi, onOpen, onAdd, onMenu, onHome, onBack }) {
  const [filtro, setFiltro] = useState(null);
  const sorted = [...costi].filter(c => !filtro || c.statoPagamento === filtro).sort((a, b) => (b.data || '').localeCompare(a.data || ''));
  const totale = costi.reduce((s, c) => s + (Number(c.importo) || 0), 0);
  return (
    <>
      <TopBar theme={STR_COLORS} title="Costi" subtitle={`${costi.length} voci · ${fmtEuro(totale)}`} onBack={onBack || onHome} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: 14 }}>
        <div style={{ display: 'flex', gap: 7, marginBottom: 12, flexWrap: 'wrap' }}>
          {STR_STATI_PAGAMENTO.map(s => (
            <button key={s} onClick={() => setFiltro(filtro === s ? null : s)}
              style={{ border: 'none', borderRadius: 999, padding: '6px 12px', fontSize: 12, fontWeight: 700, cursor: 'pointer',
                background: filtro === s ? STR_COLORS.primary : STR_STATO_PAGAMENTO_STYLE[s].bg,
                color: filtro === s ? '#fff' : STR_STATO_PAGAMENTO_STYLE[s].fg }}>
              {s}
            </button>
          ))}
        </div>
        {sorted.length === 0 && <Empty theme={STR_COLORS} icon={Wallet} text="Nessun costo registrato." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {sorted.map(c => (
            <Card theme={STR_COLORS} key={c.id} onClick={() => onOpen(c)}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                <div style={{ minWidth: 0, flex: 1 }}>
                  <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 4 }}>{c.descrizione || c.tipo}</div>
                  <div style={{ fontSize: 12, color: STR_COLORS.muted }}>{c.fornitore}{c.fornitore ? ' · ' : ''}{fmtDate(c.data)}</div>
                </div>
                <div style={{ textAlign: 'right', flexShrink: 0, marginLeft: 8 }}>
                  <div style={{ fontWeight: 700, fontSize: 14 }}>{fmtEuro(c.importo)}</div>
                  <div style={{ marginTop: 6 }}><Pill style={STR_STATO_PAGAMENTO_STYLE[c.statoPagamento] || {}}>{c.statoPagamento}</Pill></div>
                </div>
              </div>
            </Card>
          ))}
        </div>
      </div>
      <STR_FAB onClick={onAdd} label="Costo" />
    </>
  );
}

function CostoForm({ initial, interventiIds, tecnici, onSave, onCancel, onDelete }) {
  const { isAdmin, puoEliminare } = usePermessi();
  const puoScrivere = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(initial || {
    idIntervento: '', tipo: 'Preventivo', descrizione: '', fornitore: tecnici[0] || '',
    numeroDocumento: '', data: todayISO(), importo: '', statoPagamento: 'Da pagare', note: '',
  });
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
  return (
    <>
      <TopBar theme={STR_COLORS} title={initial ? 'Modifica costo' : 'Nuovo costo'} onBack={onCancel} />
      <div style={{ padding: 16, pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>
        <STR_Field label="Descrizione"><input style={strInputStyle} value={f.descrizione} onChange={set('descrizione')} /></STR_Field>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <STR_Field label="Tipo"><select style={strInputStyle} value={f.tipo} onChange={set('tipo')}>{STR_TIPI_COSTO.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
          <STR_Field label="Importo (€)"><input type="number" step="0.01" style={strInputStyle} value={f.importo} onChange={set('importo')} placeholder="0.00" /></STR_Field>
        </div>
        <STR_Field label="Fornitore / Ditta">
          <input list="str-fornitori" style={strInputStyle} value={f.fornitore} onChange={set('fornitore')} />
          <datalist id="str-fornitori">{tecnici.map(t => <option key={t} value={t} />)}</datalist>
        </STR_Field>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <STR_Field label="Numero documento"><input style={strInputStyle} value={f.numeroDocumento} onChange={set('numeroDocumento')} /></STR_Field>
          <STR_Field label="Data"><input type="date" style={strInputStyle} value={f.data} onChange={set('data')} /></STR_Field>
        </div>
        <STR_Field label="ID intervento collegato">
          <input list="str-interventi-ids" style={strInputStyle} value={f.idIntervento} onChange={set('idIntervento')} placeholder="facoltativo" />
          <datalist id="str-interventi-ids">{interventiIds.map(t => <option key={t} value={t} />)}</datalist>
        </STR_Field>
        <STR_Field label="Stato pagamento"><select style={selectStyle(STR_STATO_PAGAMENTO_STYLE[f.statoPagamento] || {})} value={f.statoPagamento} onChange={set('statoPagamento')}>{STR_STATI_PAGAMENTO.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
        <STR_Field label="Note"><input style={strInputStyle} value={f.note} onChange={set('note')} /></STR_Field>
      </div>
      {puoScrivere && (
        <div style={{ padding: '0 16px' }}>
          <button onClick={() => onSave({ ...f, id: f.id || uid(), importo: f.importo ? Number(f.importo) : 0 })} style={{ width: '100%', background: STR_COLORS.primary, color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 4 }}>
            Salva costo
          </button>
          {initial && puoEliminare && (
            <button onClick={() => setConfermaElimina(true)} style={{ width: '100%', background: 'none', border: 'none', color: STR_COLORS.danger, fontWeight: 600, fontSize: 13.5, padding: '14px 0 4px' }}>
              Elimina costo
            </button>
          )}
        </div>
      )}
      {confermaElimina && (
        <ConfirmDelete
          theme={STR_COLORS}
          onConfirm={() => { setConfermaElimina(false); onDelete(initial); }}
          onCancel={() => setConfermaElimina(false)}
        />
      )}
    </>
  );
}

/* ---------- Reparti (anagrafica, raggiungibile dal Riepilogo) ---------- */
// Ordine dei reparti: prima per piano, poi per nome, con i numeri in ordine naturale.
const confrontoReparti = (x, y) => String(x.piano || '').localeCompare(String(y.piano || ''), 'it', { numeric: true, sensitivity: 'base' })
  || String(x.nome || x.codice || '').localeCompare(String(y.nome || y.codice || ''), 'it', { numeric: true, sensitivity: 'base' });

function RepartiStrScreen({ reparti, onOpen, onAdd, onBack, onRinominaEnd }) {
  const { isAdmin } = usePermessi();
  const [filtroPiano, setFiltroPiano] = useState('');
  const [filtroCategoria, setFiltroCategoria] = useState('');
  const [rinominaCategoria, setRinominaCategoria] = useState(null);
  const [busy, setBusy] = useState(false);

  const piani = useMemo(() => [...new Set(reparti.map(r => r.piano).filter(Boolean))].sort(), [reparti]);
  const categorie = useMemo(() => [...new Set([...STR_CATEGORIE_REPARTO, ...reparti.map(r => r.categoria).filter(Boolean)])].sort(), [reparti]);

  const filtered = reparti.filter(r => {
    if (filtroPiano && r.piano !== filtroPiano) return false;
    if (filtroCategoria && r.categoria !== filtroCategoria) return false;
    return true;
  }).sort(confrontoReparti);

  async function handleRinominaCategoria(vecchia, nuova) {
    setBusy(true);
    await supabase.from('reparti').update({ categoria: nuova }).eq('categoria', vecchia);
    if (filtroCategoria === vecchia) setFiltroCategoria(nuova);
    setRinominaCategoria(null); setBusy(false);
    if (onRinominaEnd) onRinominaEnd();
  }

  const pillBtn = (label, active, onClick) => (
    <button
      key={label}
      onClick={() => onClick(active ? '' : label)}
      style={{ border: 'none', borderRadius: 999, padding: '5px 12px', fontSize: 12, fontWeight: 700, cursor: 'pointer', whiteSpace: 'nowrap', flexShrink: 0,
        background: active ? STR_COLORS.primary : STR_COLORS.bg,
        color: active ? '#fff' : STR_COLORS.muted,
        boxShadow: active ? `0 2px 8px ${STR_COLORS.primary}44` : 'none',
      }}
    >{label}</button>
  );

  return (
    <>
      <TopBar theme={STR_COLORS} title="Reparti e Zone" subtitle={`${filtered.length} di ${reparti.length}`} onBack={onBack} />

      {/* Filtro Piano */}
      {piani.length > 0 && (
        <div style={{ padding: '8px 14px 0', borderBottom: `1px solid ${STR_COLORS.line}` }}>
          <div style={{ fontSize: 10, fontWeight: 700, color: STR_COLORS.muted, textTransform: 'uppercase', letterSpacing: '0.06em', marginBottom: 6 }}>Piano</div>
          <div style={{ display: 'flex', gap: 6, overflowX: 'auto', paddingBottom: 10 }}>
            {piani.map(p => pillBtn(p, filtroPiano === p, setFiltroPiano))}
          </div>
        </div>
      )}

      {/* Filtro Tipologia con rename per admin */}
      <div style={{ padding: '8px 14px 0', borderBottom: `1px solid ${STR_COLORS.line}` }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 6 }}>
          <div style={{ fontSize: 10, fontWeight: 700, color: STR_COLORS.muted, textTransform: 'uppercase', letterSpacing: '0.06em' }}>Tipologia</div>
          {isAdmin && <span style={{ fontSize: 10.5, color: STR_COLORS.muted }}>✎ tocca per rinominare</span>}
        </div>
        <div style={{ display: 'flex', gap: 6, overflowX: 'auto', paddingBottom: 10, flexWrap: 'nowrap' }}>
          {categorie.map(c => (
            <div key={c} style={{ display: 'flex', alignItems: 'center', gap: 3, flexShrink: 0 }}>
              {pillBtn(c, filtroCategoria === c, setFiltroCategoria)}
              {isAdmin && (
                <button
                  onClick={e => { e.stopPropagation(); setRinominaCategoria(c); }}
                  style={{ background: 'none', border: 'none', padding: '2px 4px', color: STR_COLORS.muted, fontSize: 13, cursor: 'pointer' }}
                  title={`Rinomina "${c}"`}
                >✎</button>
              )}
            </div>
          ))}
        </div>
      </div>

      <div style={{ padding: 14 }}>
        {filtered.length === 0 && <Empty theme={STR_COLORS} icon={Building2} text="Nessun reparto per questo filtro." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {filtered.map(r => (
            <Card theme={STR_COLORS} key={r.codice} onClick={() => onOpen(r)}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 8 }}>
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 3 }}>{r.nome}</div>
                  <div style={{ fontSize: 12, color: STR_COLORS.muted }}>{r.responsabile}</div>
                  {r.piano && <div style={{ fontSize: 11, color: STR_COLORS.muted, marginTop: 2 }}>{r.piano}</div>}
                </div>
                <Pill style={{ bg: STR_COLORS.bg, fg: STR_COLORS.primary }}>{r.categoria}</Pill>
              </div>
            </Card>
          ))}
        </div>
      </div>
      <STR_FAB onClick={onAdd} label="Reparto" />

      {rinominaCategoria && (
        <RenameDialog
          theme={STR_COLORS}
          label="tipologia"
          currentName={rinominaCategoria}
          onSave={nuova => handleRinominaCategoria(rinominaCategoria, nuova)}
          onCancel={() => setRinominaCategoria(null)}
        />
      )}
      {busy && <div style={{ position:'fixed', inset:0, background:'rgba(0,0,0,0.3)', zIndex:100, display:'flex', alignItems:'center', justifyContent:'center', color:'#fff', fontSize:14 }}>Aggiornamento…</div>}
    </>
  );
}

function RepartoForm({ initial, reparti, onSave, onCancel, onDelete }) {
  const { isAdmin, puoEliminare } = usePermessi();
  const puoScrivere = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(initial || { codice: uid(), nome: '', categoria: 'Servizi', piano: '', responsabile: '', note: '' });
  const [nuovaCategoria, setNuovaCategoria] = useState(false);
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });

  // Tutte le categorie: fisse + quelle già usate nei reparti esistenti
  const categorieUsate = useMemo(() => {
    const tutte = new Set([...STR_CATEGORIE_REPARTO, ...(reparti || []).map(r => r.categoria).filter(Boolean)]);
    return [...tutte].sort();
  }, [reparti]);

  return (
    <>
      <TopBar theme={STR_COLORS} title={initial ? 'Modifica reparto' : 'Nuovo reparto'} onBack={onCancel} />
      <div style={{ padding: 16, pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>
        <STR_Field label="Nome reparto / zona *"><input style={strInputStyle} value={f.nome} onChange={set('nome')} /></STR_Field>

        <STR_Field label="Categoria">
          {!nuovaCategoria ? (
            <>
              <select
                style={strInputStyle}
                value={f.categoria}
                onChange={e => {
                  if (e.target.value === '__nuova__') {
                    setNuovaCategoria(true);
                    setF({ ...f, categoria: '' });
                  } else {
                    setF({ ...f, categoria: e.target.value });
                  }
                }}
              >
                {categorieUsate.map(c => <option key={c} value={c}>{c}</option>)}
                {isAdmin && <option value="__nuova__">➕ Aggiungi nuova tipologia…</option>}
              </select>
            </>
          ) : (
            <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
              <input
                style={{ ...strInputStyle, flex: 1 }}
                value={f.categoria}
                onChange={set('categoria')}
                placeholder="Scrivi la nuova tipologia…"
                autoFocus
              />
              <button
                type="button"
                onClick={() => {
                  if (!f.categoria.trim()) setF({ ...f, categoria: categorieUsate[0] || 'Servizi' });
                  setNuovaCategoria(false);
                }}
                style={{ background: STR_COLORS.bg, border: `1.5px solid ${STR_COLORS.line}`, borderRadius: 8, padding: '10px 12px', fontSize: 12.5, color: STR_COLORS.muted, whiteSpace: 'nowrap' }}
              >
                Annulla
              </button>
            </div>
          )}
          {nuovaCategoria && (
            <div style={{ fontSize: 11.5, color: STR_COLORS.muted, marginTop: 4 }}>
              Questa nuova tipologia sarà disponibile per tutti i reparti da ora in poi.
            </div>
          )}
        </STR_Field>

        <STR_Field label="Piano">
          <select style={strInputStyle} value={f.piano || ''} onChange={set('piano')}>
            <option value="">— non specificato</option>
            {STR_PIANI_REPARTO.map(p => <option key={p}>{p}</option>)}
          </select>
        </STR_Field>
        <STR_Field label="Responsabile"><input style={strInputStyle} value={f.responsabile} onChange={set('responsabile')} /></STR_Field>
        <STR_Field label="Note"><input style={strInputStyle} value={f.note} onChange={set('note')} /></STR_Field>
      </div>
      {puoScrivere && (
        <div style={{ padding: '0 16px' }}>
          <button onClick={() => onSave(f)} style={{ width: '100%', background: STR_COLORS.primary, color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 4 }}>
            Salva reparto
          </button>
          {initial && puoEliminare && (
            <button onClick={() => setConfermaElimina(true)} style={{ width: '100%', background: 'none', border: 'none', color: STR_COLORS.danger, fontWeight: 600, fontSize: 13.5, padding: '14px 0 4px' }}>
              Elimina reparto
            </button>
          )}
        </div>
      )}
      {confermaElimina && (
        <ConfirmDelete
          theme={STR_COLORS}
          onConfirm={() => { setConfermaElimina(false); onDelete(initial); }}
          onCancel={() => setConfermaElimina(false)}
        />
      )}
    </>
  );
}

/* ---------- Tecnici e ditte (anagrafica, raggiungibile dal Riepilogo) ---------- */
function TecniciStrScreen({ tecnici, onOpen, onAdd, onBack, titolo }) {
  const cat = useCategorieTecnici();
  const [filtroCat, setFiltroCat] = useState('');
  const tecniciFiltrati = (tecnici || []).filter(t => !filtroCat || (t.specializzazione || '').trim() === filtroCat);
  const titoloMostrato = titolo || 'Tecnici e Ditte';
  return (
    <>
      <TopBar theme={STR_COLORS} title={titoloMostrato} subtitle={`${tecnici.length} in anagrafica`} onBack={onBack} />
      <div style={{ padding: 14 }}>
        <FiltroCategoria opzioni={unioneCategorie(cat.categorie, tecnici)} valore={filtroCat} onChange={setFiltroCat} colore={STR_COLORS.primary} gestione={cat} />
        {tecniciFiltrati.length === 0 && <Empty theme={STR_COLORS} icon={Users} text="Nessun tecnico registrato." />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {tecniciFiltrati.map(t => (
            <Card theme={STR_COLORS} key={t.id} onClick={() => onOpen(t)}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 3 }}>{t.nome}</div>
                  <div style={{ fontSize: 12, color: STR_COLORS.muted }}>{t.specializzazione}{t.telefono ? ' · ' + t.telefono : ''}</div>
                </div>
                <Pill style={t.tipo === 'Interno' ? { bg: '#DCEEE3', fg: '#1F6B45' } : t.tipo === 'Fornitore' ? { bg: '#FDF3D0', fg: '#8A6000' } : { bg: STR_COLORS.bg, fg: STR_COLORS.primary }}>{t.tipo}</Pill>
              </div>
            </Card>
          ))}
        </div>
      </div>
      <STR_FAB onClick={onAdd} label="Tecnico" />
    </>
  );
}

// Menu delle categorie: scelta dalla tabella oppure aggiunta di una nuova categoria.
function CategoriaSelect({ value, onChange, categorie, onNuova, stile }) {
  const [modo, setModo] = useState('select');
  const [bozza, setBozza] = useState('');
  if (modo === 'nuova') return (
    <div style={{ display:'flex', gap:6 }}>
      <input autoFocus value={bozza} onChange={e => setBozza(e.target.value)} placeholder="Nome nuova categoria" style={{ ...stile, flex:1 }} />
      <button type="button" onClick={() => { const n = bozza.trim(); if (n) { onNuova && onNuova(n); onChange(n); } setModo('select'); setBozza(''); }} style={{ padding:'8px 12px', borderRadius:8, border:'none', background:'#33594E', color:'#fff', fontWeight:700 }}>OK</button>
    </div>
  );
  return (
    <select value={value || ''} onChange={e => { if (e.target.value === '__nuova__') setModo('nuova'); else onChange(e.target.value); }} style={stile}>
      <option value="">— nessuna —</option>
      {(categorie || []).map(c => <option key={c} value={c}>{c}</option>)}
      {value && !(categorie || []).includes(value) && <option value={value}>{value}</option>}
      <option value="__nuova__">➕ Nuova categoria…</option>
    </select>
  );
}

// Sezione "Giri bagni" nelle Scadenze di Struttura: giri, bagni comuni ed elementi con quantita' e frequenza.
function GiriBagniSection({ camere }) {
  const giriT = useSupaTable('giri_manutenzione', 'id', [], []);
  const luoghiT = useSupaTable('luoghi_bagno', 'id', [], []);
  const elementiT = useSupaTable('elementi_bagno', 'id', [], []);
  const [aperto, setAperto] = useState(null);
  const [nuovoGiro, setNuovoGiro] = useState(null);
  const [nuovoComune, setNuovoComune] = useState(null);
  const [nuovoElem, setNuovoElem] = useState({});
  const oggi = todayISO();
  const btn = { padding:'6px 10px', borderRadius:8, border:`1.5px solid ${BAGNI_T.primary}`, background:'#fff', color:BAGNI_T.primary, fontWeight:700, fontSize:12 };
  const inp = { padding:'7px 9px', borderRadius:8, border:`1.5px solid ${BAGNI_T.line}`, fontSize:13 };

  // Bagno di camera: creato in automatico per ogni camera (un solo bagno per camera).
  useEffect(() => {
    if (!luoghiT.ready || !camere || camere.length === 0) return;
    camere.forEach(c => {
      const nome = 'Bagno camera ' + c.codice;
      if (!luoghiT.rows.some(l => l.tipo === 'Camera' && l.nome === nome)) {
        luoghiT.save({ id: nuovoUuid(), tipo: 'Camera', nome, piano: c.piano || '', nuclei: c.nucleo ? [c.nucleo] : [], giro_id: null });
      }
    });
  }, [camere, luoghiT.ready, luoghiT.rows]);

  const completaGiro = async (g) => {
    const data = g.giorno_previsto || oggi;
    const idLuoghi = luoghiDelGiro(g, luoghiT.rows).map(l => l.id);
    const elementi = elementiT.rows.filter(e => idLuoghi.includes(e.luogo_id));
    for (const e of elementi) {
      await elementiT.save({ ...e, ultima_esecuzione: data, prossima_scadenza: aggiungiMesi(data, e.frequenza_mesi || 3) });
    }
  };
  const eliminaGiro = async (g) => {
    for (const l of luoghiT.rows.filter(x => x.giro_id === g.id)) await luoghiT.save({ ...l, giro_id: null });
    await giriT.remove(g);
    setAperto(null);
  };
  const conflittoNuclei = (nuclei, idGiro) => nuclei.filter(n => giriT.rows.some(g => g.id !== idGiro && (g.nuclei || []).includes(n)));

  return (
    <div style={{ marginTop: 8 }}>
      <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', marginBottom:8 }}>
        <SectionLabel theme={BAGNI_T}>Giri bagni</SectionLabel>
        <div style={{ display:'flex', gap:6 }}>
          <button type="button" onClick={() => setNuovoGiro({ id: nuovoUuid(), nome:'', giorno:'', nuclei:[] })} style={btn}>+ Giro</button>
          <button type="button" onClick={() => setNuovoComune({ id: nuovoUuid(), nome:'', piano:'', nuclei:[], giro_id:'' })} style={btn}>+ Bagno comune</button>
        </div>
      </div>

      {nuovoGiro && (
        <Card theme={BAGNI_T} style={{ marginBottom:10 }}>
          <input placeholder="Nome giro (es. Giro mattina)" value={nuovoGiro.nome} onChange={e => setNuovoGiro(p => ({ ...p, nome: e.target.value }))} style={{ ...inp, width:'100%', boxSizing:'border-box', marginBottom:8 }} />
          <input type="date" value={nuovoGiro.giorno} onChange={e => setNuovoGiro(p => ({ ...p, giorno: e.target.value }))} style={{ ...inp, marginBottom:8 }} />
          <div style={{ fontSize:12, color:BAGNI_T.muted, marginBottom:4 }}>Nuclei del giro (ogni nucleo in un solo giro)</div>
          <div style={{ display:'flex', flexWrap:'wrap', gap:8, marginBottom:8 }}>
            {NUCLEI.map(n => (
              <label key={n} style={{ fontSize:13, display:'flex', gap:4, alignItems:'center' }}>
                <input type="checkbox" checked={nuovoGiro.nuclei.includes(n)} onChange={() => setNuovoGiro(p => ({ ...p, nuclei: p.nuclei.includes(n) ? p.nuclei.filter(x => x !== n) : [...p.nuclei, n] }))} />{n}
              </label>
            ))}
          </div>
          {conflittoNuclei(nuovoGiro.nuclei, nuovoGiro.id).length > 0 && <div style={{ fontSize:12, color:'#B71C1C', marginBottom:6 }}>Già in un altro giro: {conflittoNuclei(nuovoGiro.nuclei, nuovoGiro.id).join(', ')}</div>}
          <div style={{ display:'flex', gap:8 }}>
            <button type="button" onClick={() => setNuovoGiro(null)} style={{ ...btn, flex:1 }}>Annulla</button>
            <button type="button" disabled={!nuovoGiro.nome.trim() || nuovoGiro.nuclei.length === 0 || conflittoNuclei(nuovoGiro.nuclei, nuovoGiro.id).length > 0}
              onClick={async () => { await giriT.save({ id: nuovoGiro.id, nome: nuovoGiro.nome.trim(), nuclei: nuovoGiro.nuclei, giorno_previsto: nuovoGiro.giorno || null }); setNuovoGiro(null); }}
              style={{ ...btn, flex:1, background: BAGNI_T.primary, color:'#fff' }}>Crea giro</button>
          </div>
        </Card>
      )}

      {nuovoComune && (
        <Card theme={BAGNI_T} style={{ marginBottom:10 }}>
          <input placeholder="Nome bagno comune (es. Bagno comune piano 1)" value={nuovoComune.nome} onChange={e => setNuovoComune(p => ({ ...p, nome: e.target.value }))} style={{ ...inp, width:'100%', boxSizing:'border-box', marginBottom:8 }} />
          <input placeholder="Piano" value={nuovoComune.piano} onChange={e => setNuovoComune(p => ({ ...p, piano: e.target.value }))} style={{ ...inp, marginBottom:8 }} />
          <div style={{ fontSize:12, color:BAGNI_T.muted, marginBottom:4 }}>Nuclei che lo usano</div>
          <div style={{ display:'flex', flexWrap:'wrap', gap:8, marginBottom:8 }}>
            {NUCLEI.map(n => (
              <label key={n} style={{ fontSize:13, display:'flex', gap:4, alignItems:'center' }}>
                <input type="checkbox" checked={nuovoComune.nuclei.includes(n)} onChange={() => setNuovoComune(p => ({ ...p, nuclei: p.nuclei.includes(n) ? p.nuclei.filter(x => x !== n) : [...p.nuclei, n] }))} />{n}
              </label>
            ))}
          </div>
          <select value={nuovoComune.giro_id} onChange={e => setNuovoComune(p => ({ ...p, giro_id: e.target.value }))} style={{ ...inp, width:'100%', boxSizing:'border-box', marginBottom:8 }}>
            <option value="">— giro (facoltativo) —</option>
            {giriT.rows.map(g => <option key={g.id} value={g.id}>{g.nome}</option>)}
          </select>
          <div style={{ display:'flex', gap:8 }}>
            <button type="button" onClick={() => setNuovoComune(null)} style={{ ...btn, flex:1 }}>Annulla</button>
            <button type="button" disabled={!nuovoComune.nome.trim()}
              onClick={async () => { await luoghiT.save({ id: nuovoComune.id, tipo:'Comune', nome: nuovoComune.nome.trim(), piano: nuovoComune.piano, nuclei: nuovoComune.nuclei, giro_id: nuovoComune.giro_id || null }); setNuovoComune(null); }}
              style={{ ...btn, flex:1, background: BAGNI_T.primary, color:'#fff' }}>Salva bagno</button>
          </div>
        </Card>
      )}

      {giriT.rows.map(g => {
        const ls = luoghiDelGiro(g, luoghiT.rows);
        const idLuoghi = ls.map(l => l.id);
        const dovuti = elementiT.rows.filter(e => idLuoghi.includes(e.luogo_id) && (!e.prossima_scadenza || e.prossima_scadenza <= (g.giorno_previsto || oggi))).length;
        return (
          <Card theme={BAGNI_T} key={g.id} style={{ marginBottom:10 }}>
            <button type="button" onClick={() => setAperto(aperto === g.id ? null : g.id)} style={{ width:'100%', background:'none', border:'none', padding:0, display:'flex', justifyContent:'space-between', alignItems:'center', textAlign:'left' }}>
              <span>
                <span style={{ display:'block', fontWeight:800, fontSize:14.5 }}>{g.nome}</span>
                <span style={{ display:'block', fontSize:12.5, color:BAGNI_T.muted }}>{(g.nuclei || []).join(', ') || 'nessun nucleo'} · {ls.length} luoghi · {dovuti} elementi da controllare</span>
              </span>
              <span style={{ color:BAGNI_T.muted }}>{aperto === g.id ? '▲' : '▼'}</span>
            </button>
            <div style={{ display:'flex', alignItems:'center', gap:8, marginTop:8, fontSize:13 }}>
              <span style={{ color:BAGNI_T.muted }}>Giorno del giro</span>
              <input type="date" value={g.giorno_previsto || ''} onChange={e => giriT.save({ ...g, giorno_previsto: e.target.value || null })} style={inp} />
            </div>
            {aperto === g.id && (
              <div>
                {ls.length === 0 && <div style={{ fontSize:12.5, color:BAGNI_T.muted, marginTop:8 }}>Nessun luogo in questo giro.</div>}
                {ls.map(l => (
                  <div key={l.id} style={{ borderTop:`1px solid ${BAGNI_T.line}`, paddingTop:8, marginTop:8 }}>
                    <div style={{ fontWeight:700, fontSize:13.5 }}>{l.nome}{l.piano ? ' · piano ' + l.piano : ''}</div>
                    {l.tipo === 'Comune' && (
                      <select value={l.giro_id || ''} onChange={e => luoghiT.save({ ...l, giro_id: e.target.value || null })} style={{ ...inp, marginTop:4 }}>
                        <option value="">— nessun giro —</option>
                        {giriT.rows.map(x => <option key={x.id} value={x.id}>{x.nome}</option>)}
                      </select>
                    )}
                    {elementiT.rows.filter(e => e.luogo_id === l.id).map(e => (
                      <div key={e.id} style={{ display:'flex', justifyContent:'space-between', alignItems:'center', fontSize:13, padding:'4px 0', gap:8 }}>
                        <span>{e.nome} × {e.quantita} · ogni {e.frequenza_mesi} mesi · prossima {e.prossima_scadenza ? fmtDate(e.prossima_scadenza) : 'da fare'}</span>
                        <button type="button" onClick={() => elementiT.remove(e)} title="Rimuovi" style={{ background:'none', border:'none', color:'#B71C1C', fontWeight:700, cursor:'pointer' }}>✕</button>
                      </div>
                    ))}
                    <div style={{ display:'flex', gap:6, marginTop:6, flexWrap:'wrap' }}>
                      <input placeholder="Elemento (es. maniglioni)" value={(nuovoElem[l.id] || {}).nome || ''} onChange={e => setNuovoElem(p => ({ ...p, [l.id]: { ...(p[l.id] || {}), nome: e.target.value } }))} style={{ ...inp, flex:1, minWidth:120 }} />
                      <input type="number" min="1" title="Quantità" value={(nuovoElem[l.id] || {}).quantita ?? 1} onChange={e => setNuovoElem(p => ({ ...p, [l.id]: { ...(p[l.id] || {}), quantita: e.target.value } }))} style={{ ...inp, width:64 }} />
                      <input type="number" min="1" title="Frequenza in mesi" value={(nuovoElem[l.id] || {}).frequenza ?? 3} onChange={e => setNuovoElem(p => ({ ...p, [l.id]: { ...(p[l.id] || {}), frequenza: e.target.value } }))} style={{ ...inp, width:64 }} />
                      <button type="button" onClick={async () => { const d = nuovoElem[l.id] || {}; if (!(d.nome || '').trim()) return; await elementiT.save({ id: nuovoUuid(), luogo_id: l.id, nome: d.nome.trim(), quantita: Number(d.quantita) || 1, frequenza_mesi: Number(d.frequenza) || 3, ultima_esecuzione: null, prossima_scadenza: null }); setNuovoElem(p => ({ ...p, [l.id]: {} })); }} style={btn}>+ Elemento</button>
                    </div>
                  </div>
                ))}
                <div style={{ display:'flex', gap:8, marginTop:12 }}>
                  <button type="button" disabled={ls.length === 0} onClick={() => completaGiro(g)} style={{ ...btn, flex:1, background: ls.length ? '#1F6B45' : '#B9C4C2', borderColor: 'transparent', color:'#fff' }}>Segna giro completato</button>
                  <button type="button" onClick={() => eliminaGiro(g)} style={{ ...btn, borderColor:'#B71C1C', color:'#B71C1C' }}>Elimina giro</button>
                </div>
              </div>
            )}
          </Card>
        );
      })}
      {giriT.rows.length === 0 && <div style={{ fontSize:12.5, color:BAGNI_T.muted }}>Nessun giro. Crea un giro per raggruppare i bagni di uno o più nuclei.</div>}
    </div>
  );
}

function TecnicoForm({ initial, onSave, onCancel, onDelete }) {
  const { isAdmin, puoEliminare } = usePermessi();
  const puoScrivere = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(initial || { id: uid(), nome: '', tipo: 'Esterno', specializzazione: '', indirizzo: '', telefono: '', email: '', note: '' });
  const catTec = useCategorieTecnici();
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
  return (
    <>
      <TopBar theme={STR_COLORS} title={initial ? 'Modifica tecnico' : 'Nuovo tecnico'} onBack={onCancel} />
      <div style={{ padding: 16, pointerEvents: puoScrivere ? 'auto' : 'none', opacity: puoScrivere ? 1 : 0.65 }}>
        <STR_Field label="Nome / Ragione sociale *"><input style={strInputStyle} value={f.nome} onChange={set('nome')} /></STR_Field>
        <STR_Field label="Tipo"><select style={strInputStyle} value={f.tipo} onChange={set('tipo')}>{STR_TIPI_TECNICO.map(t => <option key={t}>{t}</option>)}</select></STR_Field>
        <STR_Field label="Specializzazione"><CategoriaSelect value={f.specializzazione} onChange={(v) => setF(p => ({ ...p, specializzazione: v }))} categorie={unioneCategorie(catTec.categorie, [])} onNuova={catTec.aggiungi} stile={strInputStyle} /></STR_Field>
        <STR_Field label="Indirizzo"><input style={strInputStyle} value={f.indirizzo || ''} onChange={set('indirizzo')} placeholder="Via, civico, città" /></STR_Field>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <STR_Field label="Telefono"><input style={strInputStyle} value={f.telefono} onChange={set('telefono')} /></STR_Field>
          <STR_Field label="Email"><input style={strInputStyle} value={f.email} onChange={set('email')} /></STR_Field>
        </div>
        <STR_Field label="Note"><input style={strInputStyle} value={f.note} onChange={set('note')} /></STR_Field>
      </div>
      {puoScrivere && (
        <div style={{ padding: '0 16px' }}>
          <button onClick={() => onSave(f)} style={{ width: '100%', background: STR_COLORS.primary, color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 4 }}>
            Salva tecnico
          </button>
          {initial && puoEliminare && (
            <button onClick={() => setConfermaElimina(true)} style={{ width: '100%', background: 'none', border: 'none', color: STR_COLORS.danger, fontWeight: 600, fontSize: 13.5, padding: '14px 0 4px' }}>
              Elimina tecnico
            </button>
          )}
        </div>
      )}
      {confermaElimina && (
        <ConfirmDelete
          theme={STR_COLORS}
          onConfirm={() => { setConfermaElimina(false); onDelete(initial); }}
          onCancel={() => setConfermaElimina(false)}
        />
      )}
    </>
  );
}

/* ---------- Riepilogo (dashboard) ---------- */
function RiepilogoStrScreen({ camere, reparti, tecnici, interventi, manutenzioni, costi, onMenu, onHome, onOpenTecnici, onOpenCosti, onOpenFornitori, onOpenDitte, onOpenCamereConStato, onOpenInterventiConStato, onOpenScadenze }) {
  const fuoriServizio = camere.filter(c => c.stato === 'Fuori Servizio').length;
  const inManutenzioneCamere = camere.filter(c => c.stato === 'In Manutenzione').length;
  const aperti = interventi.filter(i => i.tipologia !== 'carrozzina' && i.stato === 'Aperto').length;
  const inCorso = interventi.filter(i => i.stato === 'In corso').length;
  const withAlert = manutenzioni.map(m => strAlertStatus(daysUntil(m.prossimaScadenza)));
  const scadute = withAlert.filter(s => s === 'SCADUTO').length;
  const inScadenza = withAlert.filter(s => s === 'IN SCADENZA').length;
  const costoTotale = costi.reduce((s, c) => s + (Number(c.importo) || 0), 0);

  const perTipoCosto = useMemo(() => {
    const map = {};
    STR_TIPI_COSTO.forEach(t => { map[t] = 0; });
    costi.forEach(c => { map[c.tipo] = (map[c.tipo] || 0) + (Number(c.importo) || 0); });
    return Object.entries(map);
  }, [costi]);
  const maxCosto = Math.max(1, ...perTipoCosto.map(([, v]) => v));

  function ClickableStatCard({ label, value, accent, onClick, disabled }) {
    return (
      <div onClick={disabled ? undefined : onClick} style={{ cursor: disabled ? 'default' : 'pointer' }}>
        <StatCard theme={STR_COLORS} label={disabled ? label : `${label} →`} value={value} accent={accent} />
      </div>
    );
  }

  return (
    <>
      <TopBar theme={STR_COLORS} title="Riepilogo" subtitle="Struttura · camere e interventi" onBack={onHome} backIcon={Home} right={<MenuButton onClick={onMenu} />} />
      <div style={{ padding: 14 }}>
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 6 }}>
          <ClickableStatCard label="Camere totali" value={camere.length} accent={STR_COLORS.primary} onClick={() => onOpenCamereConStato(null)} disabled={!camere.length} />
          <ClickableStatCard label="Fuori servizio" value={fuoriServizio} accent={fuoriServizio ? STR_COLORS.danger : STR_COLORS.ok} onClick={() => onOpenCamereConStato('Fuori Servizio')} disabled={!fuoriServizio} />
          <ClickableStatCard label="In manutenzione" value={inManutenzioneCamere} accent={inManutenzioneCamere ? STR_COLORS.amber : STR_COLORS.ok} onClick={() => onOpenCamereConStato('In Manutenzione')} disabled={!inManutenzioneCamere} />
          <ClickableStatCard label="Interventi aperti" value={aperti + inCorso} accent={(aperti + inCorso) ? STR_COLORS.danger : STR_COLORS.ok} onClick={() => onOpenInterventiConStato('Aperto')} disabled={!(aperti + inCorso)} />
          <ClickableStatCard label="Fuori termine" value={scadute} accent={scadute ? STR_COLORS.danger : STR_COLORS.ok} onClick={onOpenScadenze} disabled={!scadute} />
          <ClickableStatCard label="In scadenza (7gg)" value={inScadenza} accent={inScadenza ? STR_COLORS.amber : STR_COLORS.ok} onClick={onOpenScadenze} disabled={!inScadenza} />
        </div>
        <div style={{ marginBottom: 6 }}>
          <StatCard theme={STR_COLORS} label="Costo totale registrato" value={fmtEuro(costoTotale)} accent={STR_COLORS.primary} />
        </div>

        <SectionLabel theme={STR_COLORS}>Costi per tipo</SectionLabel>
        <Card theme={STR_COLORS}>
          {perTipoCosto.map(([tipo, v], i) => (
            <div key={tipo} style={{ marginTop: i ? 10 : 0 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12.5, marginBottom: 4 }}>
                <span>{tipo}</span><span style={{ color: STR_COLORS.muted }}>{fmtEuro(v)}</span>
              </div>
              <div style={{ height: 7, background: '#EEEAE0', borderRadius: 999 }}>
                <div style={{ height: '100%', width: `${(v / maxCosto) * 100}%`, background: STR_COLORS.amber, borderRadius: 999 }} />
              </div>
            </div>
          ))}
        </Card>

        <SectionLabel theme={STR_COLORS}>Anagrafiche e Costi</SectionLabel>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          <Card theme={STR_COLORS} onClick={onOpenTecnici}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}><Users size={17} color={STR_COLORS.primary} /><span style={{ fontWeight: 700, fontSize: 14 }}>Tecnici interni</span></div>
              <span style={{ fontSize: 12.5, color: STR_COLORS.muted }}>{tecnici.filter(t => t.tipo === 'Interno').length} →</span>
            </div>
          </Card>
          <Card theme={STR_COLORS} onClick={onOpenFornitori}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}><Building2 size={17} color={STR_COLORS.primary} /><span style={{ fontWeight: 700, fontSize: 14 }}>Fornitori</span></div>
              <span style={{ fontSize: 12.5, color: STR_COLORS.muted }}>{tecnici.filter(t => t.tipo === 'Fornitore').length} →</span>
            </div>
          </Card>
          <Card theme={STR_COLORS} onClick={onOpenDitte}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}><Wrench size={17} color={STR_COLORS.primary} /><span style={{ fontWeight: 700, fontSize: 14 }}>Ditte esterne</span></div>
              <span style={{ fontSize: 12.5, color: STR_COLORS.muted }}>{tecnici.filter(t => t.tipo === 'Esterno').length} →</span>
            </div>
          </Card>
          <Card theme={STR_COLORS} onClick={onOpenCosti}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}><Wallet size={17} color={STR_COLORS.primary} /><span style={{ fontWeight: 700, fontSize: 14 }}>Costi</span></div>
              <span style={{ fontSize: 12.5, color: STR_COLORS.muted }}>{costi.length} voci · {fmtEuro(costoTotale)} →</span>
            </div>
          </Card>
        </div>
      </div>
    </>
  );
}

/* ---------- Root ---------- */
// Un'attivita' e' visibile solo a chi ha il permesso del suo modulo (admin: tutto).
function attivitaVisibile(a, isAdmin, hasPerm) {
  if (isAdmin) return true;
  const mod = a._kind === 'ricorrente' ? (a.modulo || 'Struttura') : (a._source === 'mezzi' ? 'Mezzi' : (a._source === 'carrozzine' ? 'Ausili' : 'Struttura'));
  const chiave = { Mezzi: 'mezzi.visualizza', Struttura: 'struttura.visualizza', Ausili: 'carrozzine.visualizza' }[mod];
  return chiave ? !!hasPerm(chiave) : true;
}

/* ---- Agenda Struttura ---- */
const AGENDA_GIORNO_ABBR = ['DOM','LUN','MAR','MER','GIO','VEN','SAB'];

// Calcola ISO da un Date locale senza rischi UTC
function dateToISO(d) {
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
}

// Restituisce i 7 giorni: oggi + 6 successivi (mai giorni passati)
function calcolaSettimanaAgenda() {
  const oggi = new Date();
  oggi.setHours(0,0,0,0);
  return Array.from({ length: 7 }, (_, i) => {
    const d = new Date(oggi);
    d.setDate(oggi.getDate() + i);
    return { iso: dateToISO(d), giorno: d.getDate(), dow: d.getDay() };
  });
}

function StrutturaModule({ onHome, initialNotification, onOpenModulo }) {
  const camereT = useSupaTable('camere', 'codice_digicom', S_CAMERE);
  const repartiT = useSupaTable('reparti', 'codice', S_REPARTI);
  const tecniciT = useSupaTable('tecnici', 'id', S_TECNICI);
  const interventiT = useSupaTable('interventi', 'id', S_INTERVENTI, ['dataSegnalazione', 'dataChiusura']);
  const manutenzioniT = useSupaTable('manutenzioni', 'id', S_MANUTENZIONI, ['ultimaEsecuzione', 'prossimaScadenza']);
  const costiT = useSupaTable('costi', 'id', S_COSTI, ['data']);
  const camere = camereT.rows, reparti = repartiT.rows, tecnici = tecniciT.rows;
  const interventi = interventiT.rows, manutenzioni = manutenzioniT.rows, costi = costiT.rows;
  const ready = camereT.ready && repartiT.ready && tecniciT.ready && interventiT.ready && manutenzioniT.ready && costiT.ready;
  const dataError = camereT.error || repartiT.error || tecniciT.error || interventiT.error || manutenzioniT.error || costiT.error;
  const { nomeVisualizzato, hasPermission, isAdmin } = usePermessi();
  const tabConsentito = (key) => hasPermission(STRUTTURA_TAB_PERMESSI[key]);
  const navItemsConsentiti = STR_NAV_ITEMS.filter(([key]) => tabConsentito(key));
  const moduloConsentito = isAdmin || hasPermission(STRUTTURA_MODULO_PERMESSO);

  const [tab, setTab] = useState(() => (navItemsConsentiti[0] ? navItemsConsentiti[0][0] : 'camere'));
  const [subScreen, setSubScreen] = useState(null); // null | 'reparti' | 'tecnici' | ...
  const [view, setView] = useState(LIST_VIEW);
  const [toast, setToast] = useState('');
  const [showMenu, setShowMenu] = useState(false);
  const [filtroRiepilogo, setFiltroRiepilogo] = useState(null); // { tipo: 'camere_stato'|'interventi_stato', valore }
  useBackable(showMenu, setShowMenu);

  useBackable(tab, setTab);
  useBackable(subScreen, setSubScreen);
  useBackable(view, setView);

  // Ref che permette di navigare da Agenda a un record specifico senza che il cambio
  // di tab sovrascriva il view appena impostato.
  const skipViewResetRef = useRef(false);
  useEffect(() => {
    if (skipViewResetRef.current) { skipViewResetRef.current = false; return; }
    setView(LIST_VIEW); setFiltroRiepilogo(null);
  }, [tab, subScreen]);

  // Navigazione da Agenda: imposta il ref PRIMA di cambiare il tab.
  const navigaDaAgenda = (nuovoTab, nuovoView) => {
    skipViewResetRef.current = true;
    setTab(nuovoTab);
    setView(nuovoView);
  };

  // Apertura diretta di una manutenzione programmata arrivata dall'Agenda della Dashboard.
  const manutenzioneHandledRef = useRef(null);
  useEffect(() => {
    if (!initialNotification || initialNotification.tipo !== 'manutenzione_struttura') return;
    if (!manutenzioniT.ready) return;
    const key = initialNotification.link_id;
    if (manutenzioneHandledRef.current === key) return;
    const m = manutenzioni.find(x => x.id === key);
    if (!m) return;
    manutenzioneHandledRef.current = key;
    navigaDaAgenda('scadenze', { name: 'edit', m });
  }, [initialNotification, manutenzioniT.ready, manutenzioni]);

  // Se la scheda corrente non e' (piu') autorizzata, riporta l'utente
  // sulla prima scheda consentita. Controllo di navigazione, non solo di UI.
  useEffect(() => {
    if (tabConsentito(tab)) return;
    if (navItemsConsentiti[0]) setTab(navItemsConsentiti[0][0]);
  }, [tab, isAdmin]);

  // Apertura diretta da una notifica.
  const notificationHandledRef = useRef(null);
  useEffect(() => {
    if (!initialNotification || !ready) return;
    const notificationKey = `${initialNotification.tipo}:${initialNotification.link_id}`;
    if (notificationHandledRef.current === notificationKey) return;
    if (initialNotification.tipo === 'intervento_struttura' && tabConsentito('interventi')) {
      const i = interventi.find(x => x.id === initialNotification.link_id);
      if (i) {
        notificationHandledRef.current = notificationKey;
        setTab('interventi'); setView({ name: 'edit', i });
      }
    }
  }, [initialNotification, ready, interventi]);

  const flash = (msg) => { setToast(msg); setTimeout(() => setToast(''), 2400); };

  const saveCamera = async (c, originalDigicom) => {
    const digicomNuovo = (c.codice_digicom || '').trim();
    const numeroNuovo = (c.codice || '').trim();
    if (!numeroNuovo) { flash('Il numero camera non puo\' essere vuoto'); return; }
    if (!digicomNuovo) { flash('Il Codice Digicom non puo\' essere vuoto'); return; }
    if (camere.some(x => x.codice_digicom === digicomNuovo && x.codice_digicom !== originalDigicom)) { flash(`Esiste gia' una camera con Codice Digicom ${digicomNuovo}`); return; }
    if (camere.some(x => x.codice === numeroNuovo && x.piano === c.piano && x.nucleo === c.nucleo && x.codice_digicom !== digicomNuovo)) { flash(`Esiste gia' la camera ${numeroNuovo} su questo piano e nucleo`); return; }
    const cNorm = { ...c, codice: numeroNuovo, codice_digicom: digicomNuovo };
    if (originalDigicom && originalDigicom !== digicomNuovo) {
      // Il Codice Digicom e' la chiave: aggiorno la riga e sposto i collegamenti di interventi e manutenzioni
      const { data, error } = await supabase.from('camere').update(cNorm).eq('codice_digicom', originalDigicom).select().single();
      if (error) { flash(traduciErroreDati(error.message)); return; }
      camereT.setRows((prev) => prev.map((x) => (x.codice_digicom === originalDigicom ? data : x)));
      const { error: e2 } = await supabase.from('interventi').update({ cameraZona: digicomNuovo }).eq('cameraZona', originalDigicom);
      if (!e2) interventiT.setRows((prev) => prev.map((x) => (x.cameraZona === originalDigicom ? { ...x, cameraZona: digicomNuovo } : x)));
      const { error: e3 } = await supabase.from('manutenzioni').update({ cameraZona: digicomNuovo }).eq('cameraZona', originalDigicom);
      if (!e3) manutenzioniT.setRows((prev) => prev.map((x) => (x.cameraZona === originalDigicom ? { ...x, cameraZona: digicomNuovo } : x)));
      flash('Camera aggiornata');
      goBackMulti(1, setView, { name: 'detail', id: digicomNuovo });
    } else {
      const { error } = await camereT.save(cNorm);
      if (error) { flash(error.message); return; }
      flash('Camera salvata');
      goBack();
    }
  };
  const deleteCamera = async (c) => {
    const { error } = await camereT.remove(c);
    if (error) { flash(error.message); return; }
    flash('Camera eliminata');
    // La modifica si apre sempre dal dettaglio: eliminando, quel dettaglio
    // non avrebbe piu' senso (la camera non esiste piu'), quindi si salta
    // dritti alla lista invece di passare da una scheda ormai orfana.
    goBackMulti(2, setView, LIST_VIEW);
  };
  async function salvaOTorna(azione, entita, msgOk) {
    const { error } = await azione();
    if (error) { flash(error.message); return; }
    flash(msgOk);
    goBack();
  }
  const saveReparto = (r) => salvaOTorna(() => repartiT.save(r), 'reparto', 'Reparto salvato');
  const deleteReparto = (r) => salvaOTorna(() => repartiT.remove(r), 'reparto', 'Reparto eliminato');
  const saveTecnico = (t) => salvaOTorna(() => tecniciT.save(t), 'tecnico', 'Tecnico salvato');
  const deleteTecnico = (t) => salvaOTorna(() => tecniciT.remove(t), 'tecnico', 'Tecnico eliminato');
  const saveIntervento = async (i) => {
    const { error } = await interventiT.save(i);
    if (error) { flash(error.message); return; }
    flash('Intervento salvato');
    if (!i.id || !interventi.find(x => x.id === i.id)) {
      // è nuovo: invia notifica
      inviaNotifica({
        tipo: 'intervento_struttura',
        titolo: `🏥 Struttura: ${i.cameraZona || 'Nuovo intervento'}`,
        corpo: i.descrizione || 'Nuovo intervento aperto',
        linkId: i.id,
        inviata_da: i.segnalatoDa || nomeVisualizzato,
      });
    }
    goBack();
  };
  const deleteIntervento = (i) => salvaOTorna(async () => { await eliminaFoto(i.foto); return interventiT.remove(i); }, 'intervento', 'Intervento eliminato');
  const saveManutenzione = (m) => salvaOTorna(() => manutenzioniT.save(m), 'manutenzione', 'Scadenza salvata');
  const deleteManutenzione = (m) => salvaOTorna(() => manutenzioniT.remove(m), 'manutenzione', 'Scadenza eliminata');
  const saveCosto = (c) => salvaOTorna(() => costiT.save(c), 'costo', 'Costo salvato');
  const deleteCosto = (c) => salvaOTorna(() => costiT.remove(c), 'costo', 'Costo eliminato');
  // Intervento aperto dal dettaglio di una camera
  const saveInterventoDaCamera = async (i) => {
    const { error } = await interventiT.save(i);
    if (error) { flash(error.message); return; }
    flash('Intervento salvato');
    if (!i.id || !interventi.find(x => x.id === i.id)) {
      inviaNotifica({
        tipo: 'intervento_struttura',
        titolo: `🏥 Struttura: ${i.cameraZona || 'Camera'}`,
        corpo: i.descrizione || 'Nuovo intervento aperto',
        linkId: i.id,
        inviata_da: i.segnalatoDa || nomeVisualizzato,
      });
    }
    goBack();
  };
  const deleteInterventoDaCamera = (i) => salvaOTorna(async () => { await eliminaFoto(i.foto); return interventiT.remove(i); }, 'intervento', 'Intervento eliminato');

  const luoghi = useMemo(() => [...camere.map(c => c.codice_digicom), ...reparti.map(r => r.nome), 'Struttura (tutti i piani)'], [camere, reparti]);
  const tecniciNomi = useMemo(() => tecnici.map(t => t.nome), [tecnici]);
  const piani = useMemo(() => [...new Set(camere.map(c => c.piano).filter(Boolean))], [camere]);
  const nuclei = useMemo(() => [...new Set(camere.map(c => c.nucleo).filter(Boolean))], [camere]);
  const interventiIds = useMemo(() => interventi.map(i => i.id), [interventi]);

  const exportToExcel = () => {
    const wb = XLSX.utils.book_new();

    const wsCamere = XLSX.utils.json_to_sheet(camere.map(c => ({ 'Numero Camera': c.codice, 'Codice Digicom': c.codice_digicom, 'Piano': c.piano, 'Nucleo': c.nucleo, 'Tipo': c.tipo, 'Stato': c.stato, 'Note': c.note })));
    wsCamere['!cols'] = [14, 16, 14, 12, 16, 26].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, wsCamere, 'Camere');

    const wsReparti = XLSX.utils.json_to_sheet(reparti.map(r => ({ 'Codice': r.codice, 'Nome': r.nome, 'Categoria': r.categoria, 'Responsabile': r.responsabile, 'Note': r.note })));
    wsReparti['!cols'] = [10, 30, 16, 26, 26].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, wsReparti, 'Reparti_Zone');

    const wsTecnici = XLSX.utils.json_to_sheet(tecnici.map(t => ({ 'ID': t.id, 'Nome': t.nome, 'Tipo': t.tipo, 'Specializzazione': t.specializzazione, 'Telefono': t.telefono, 'Email': t.email, 'Note': t.note })));
    wsTecnici['!cols'] = [8, 26, 10, 26, 15, 26, 20].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, wsTecnici, 'Tecnici_Ditte');

    const dt = (iso) => (iso ? new Date(iso + 'T00:00:00') : '');
    const wsInterventi = XLSX.utils.json_to_sheet(interventi.map(i => ({
      'ID': i.id, 'Data Segnalazione': dt(i.dataSegnalazione), 'Camera/Zona': i.cameraZona, 'Descrizione': i.descrizione,
      'Priorita': i.priorita, 'Tecnico': i.tecnico, 'Stato': i.stato, 'Data Chiusura': dt(i.dataChiusura), 'Costo (EUR)': i.costo || 0, 'Note': i.note,
    })), { cellDates: true });
    wsInterventi['!cols'] = [8, 16, 14, 32, 10, 20, 12, 16, 12, 24].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, wsInterventi, 'Storico_Interventi');

    const wsManut = XLSX.utils.json_to_sheet(manutenzioni.map(m => ({
      'ID': m.id, 'Camera/Zona': m.cameraZona, 'Tipo': m.tipoManutenzione, 'Frequenza': m.frequenza,
      'Ultima Esecuzione': dt(m.ultimaEsecuzione), 'Prossima Scadenza': dt(m.prossimaScadenza),
      'Giorni alla Scadenza': daysUntil(m.prossimaScadenza), 'Stato Allerta': strAlertStatus(daysUntil(m.prossimaScadenza)), 'Tecnico': m.tecnico, 'Note': m.note,
    })), { cellDates: true });
    wsManut['!cols'] = [8, 22, 18, 14, 16, 16, 16, 14, 20, 24].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, wsManut, 'Manutenzioni_Programmate');

    const wsCosti = XLSX.utils.json_to_sheet(costi.map(c => ({
      'ID': c.id, 'ID Intervento': c.idIntervento, 'Tipo': c.tipo, 'Descrizione': c.descrizione, 'Fornitore': c.fornitore,
      'Numero Documento': c.numeroDocumento, 'Data': dt(c.data), 'Importo (EUR)': c.importo || 0, 'Stato Pagamento': c.statoPagamento, 'Note': c.note,
    })), { cellDates: true });
    wsCosti['!cols'] = [8, 14, 14, 28, 20, 16, 14, 12, 16, 20].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, wsCosti, 'Costi');

    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `registro_manutenzione_rsa_${stamp}.xlsx`);
    goBack();
    flash('File Excel scaricato');
  };

  // Gate d'ingresso al modulo: separato dal controllo sulle singole schede.
  if (!moduloConsentito) {
    return (
      <div style={{ minHeight: '100vh', background: STR_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: STR_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per accedere al modulo Struttura.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: STR_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  }

  if (!ready) {
    return (
      <div style={{ minHeight: '100vh', background: STR_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', color: STR_COLORS.muted, flexDirection: 'column', gap: 10, padding: 24, textAlign: 'center' }}>
        <span>Caricamento…</span>
        {dataError && <span style={{ color: STR_COLORS.red, fontSize: 13, maxWidth: 280 }}>{dataError}</span>}
      </div>
    );
  }

  const onMenu = () => setShowMenu(true);
  let content;

  // Le schermate secondarie (tecnici/fornitori/ditte/costi) sono raggiungibili
  // solo da dentro Riepilogo: restano protette dallo stesso permesso, senza
  // introdurre nuove chiavi. Controllo anche qui, non solo sui bottoni che le aprono.
  const subScreenConsentito = !subScreen || (isAdmin || tabConsentito('riepilogo'));

  if (subScreen && !subScreenConsentito) {
    content = (
      <div style={{ minHeight: '100vh', background: STR_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: STR_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per vedere questa sezione.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: STR_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  } else if (subScreen === 'tecnici') {
    if (view.name === 'add') content = <TecnicoForm onSave={saveTecnico} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <TecnicoForm initial={view.t} onSave={saveTecnico} onCancel={() => goBack()} onDelete={deleteTecnico} />;
    else content = <TecniciStrScreen tecnici={tecnici.filter(t => t.tipo === 'Interno')} titolo="Tecnici interni" onOpen={(t) => setView({ name: 'edit', t })} onAdd={() => setView({ name: 'add' })} onBack={() => setSubScreen(null)} />;
  } else if (subScreen === 'fornitori') {
    if (view.name === 'add') content = <TecnicoForm onSave={saveTecnico} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <TecnicoForm initial={view.t} onSave={saveTecnico} onCancel={() => goBack()} onDelete={deleteTecnico} />;
    else content = <TecniciStrScreen tecnici={tecnici.filter(t => t.tipo === 'Fornitore')} titolo="Fornitori" onOpen={(t) => setView({ name: 'edit', t })} onAdd={() => setView({ name: 'add' })} onBack={() => setSubScreen(null)} />;
  } else if (subScreen === 'ditte') {
    if (view.name === 'add') content = <TecnicoForm onSave={saveTecnico} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <TecnicoForm initial={view.t} onSave={saveTecnico} onCancel={() => goBack()} onDelete={deleteTecnico} />;
    else content = <TecniciStrScreen tecnici={tecnici.filter(t => t.tipo === 'Esterno')} titolo="Ditte esterne" onOpen={(t) => setView({ name: 'edit', t })} onAdd={() => setView({ name: 'add' })} onBack={() => setSubScreen(null)} />;
  } else if (!tabConsentito(tab)) {
    content = (
      <div style={{ minHeight: '100vh', background: STR_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: STR_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per vedere questa sezione.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: STR_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  } else if (tab === 'camere') {
    if (view.name === 'detail') content = <CameraDetail camera={camere.find(c => c.codice_digicom === view.id)} interventi={interventi} onBack={() => goBack()} onEdit={(c) => setView({ name: 'edit', c })} onOpenIntervento={(i) => setView({ name: 'intervento', i, cameraId: view.id })} />;
    else if (view.name === 'add') content = <CameraForm piani={piani} nuclei={nuclei} onSave={(c) => saveCamera(c)} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <CameraForm initial={view.c} piani={piani} nuclei={nuclei} onSave={(c) => saveCamera(c, view.c.codice_digicom)} onCancel={() => goBack()} onDelete={deleteCamera} />;
    else if (view.name === 'intervento') content = <InterventoForm initial={view.i} luoghi={luoghi} camere={camere} reparti={reparti} tecnici={tecniciNomi} onSave={saveInterventoDaCamera} onCancel={() => goBack()} onDelete={deleteInterventoDaCamera} />;
    else content = <CamereScreen camere={camere} onOpen={(c) => setView({ name: 'detail', id: c.codice_digicom })} onAdd={() => setView({ name: 'add' })} onMenu={onMenu} onHome={onHome} filtroStatoIniziale={filtroRiepilogo?.tipo === 'camere_stato' ? filtroRiepilogo.valore : ''} />;
  } else if (tab === 'interventi') {
    if (view.name === 'add') content = <InterventoForm luoghi={luoghi} camere={camere} reparti={reparti} tecnici={tecniciNomi} onSave={saveIntervento} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <InterventoForm initial={view.i} luoghi={luoghi} camere={camere} reparti={reparti} tecnici={tecniciNomi} onSave={saveIntervento} onCancel={() => goBack()} onDelete={deleteIntervento} />;
    else content = <InterventiScreen interventi={interventi} camere={camere} onOpen={(i) => setView({ name: 'edit', i })} onAdd={() => setView({ name: 'add' })} onMenu={onMenu} onHome={onHome} filtroStatoIniziale={filtroRiepilogo?.tipo === 'interventi_stato' ? filtroRiepilogo.valore : null} />;
  } else if (tab === 'scadenze') {
    if (view.name === 'add') content = <ManutenzioneForm luoghi={luoghi} tecnici={tecniciNomi} onSave={saveManutenzione} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <ManutenzioneForm initial={view.m} luoghi={luoghi} tecnici={tecniciNomi} onSave={saveManutenzione} onCancel={() => goBack()} onDelete={deleteManutenzione} />;
    else content = (<>
      <ScadenzeStrScreen manutenzioni={manutenzioni} onOpen={(m) => setView({ name: 'edit', m })} onAdd={() => setView({ name: 'add' })} onMenu={onMenu} onHome={onHome} />
      <div style={{ padding: '0 14px 14px' }}><ControlliRicorrenti modulo="Struttura" theme={STR_COLORS} /><GiriBagniSection camere={camereT.rows} /></div>
    </>);
  } else if (tab === 'reparti') {
    if (view.name === 'add') content = <RepartoForm reparti={reparti} onSave={saveReparto} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <RepartoForm reparti={reparti} initial={view.r} onSave={saveReparto} onCancel={() => goBack()} onDelete={deleteReparto} />;
    else content = <RepartiStrScreen reparti={reparti} onOpen={(r) => setView({ name: 'edit', r })} onAdd={() => setView({ name: 'add' })} onBack={() => goBack()} onRinominaEnd={() => repartiT.reload()} />;
  } else if (subScreen === 'costi') {
    if (view.name === 'add') content = <CostoForm interventiIds={interventiIds} tecnici={tecniciNomi} onSave={saveCosto} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <CostoForm initial={view.c} interventiIds={interventiIds} tecnici={tecniciNomi} onSave={saveCosto} onCancel={() => goBack()} onDelete={deleteCosto} />;
    else content = <CostiStrScreen costi={costi} onOpen={(c) => setView({ name: 'edit', c })} onAdd={() => setView({ name: 'add' })} onMenu={onMenu} onHome={onHome} onBack={() => setSubScreen(null)} />;
  } else if (tab === 'riepilogo') {
    content = <RiepilogoStrScreen camere={camere} reparti={reparti} tecnici={tecnici} interventi={interventi} manutenzioni={manutenzioni} costi={costi} onMenu={onMenu} onHome={onHome}
      onOpenTecnici={() => setSubScreen('tecnici')} onOpenCosti={() => setSubScreen('costi')}
      onOpenFornitori={() => setSubScreen('fornitori')} onOpenDitte={() => setSubScreen('ditte')}
      onOpenCamereConStato={(stato) => { setFiltroRiepilogo(stato ? { tipo: 'camere_stato', valore: stato } : null); setTab('camere'); }}
      onOpenInterventiConStato={(stato) => { setFiltroRiepilogo({ tipo: 'interventi_stato', valore: stato }); setTab('interventi'); }}
      onOpenScadenze={() => setTab('scadenze')}
    />;
  }

  const showBottomNav = view.name === 'list' && !['costi','tecnici','fornitori','ditte'].includes(subScreen);

  return (
    <div style={{ minHeight: '100vh', background: STR_COLORS.bg, fontFamily: 'Inter, sans-serif', color: STR_COLORS.ink, maxWidth: 480, margin: '0 auto', position: 'relative' }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Archivo:wght@700;800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');
        * { box-sizing: border-box; }
        input:focus, select:focus, textarea:focus { border-color: ${STR_COLORS.primary} !important; }
      `}</style>
      <div style={{ paddingBottom: showBottomNav ? 78 : 20 }}>{content}</div>
      {showBottomNav && <BottomNav theme={STR_COLORS} tab={tab} setTab={setTab} items={navItemsConsentiti} badges={{ interventi: interventi.filter(i => i.tipologia !== 'carrozzina' && i.stato === 'Aperto').length }} />}
      {showMenu && <MenuSheet theme={STR_COLORS} onClose={() => goBack()} onExport={exportToExcel} exportSub="Scarica camere, interventi, scadenze e costi in .xlsx" />}
      {toast && (
        <div style={{ position: 'fixed', bottom: showBottomNav ? 92 : 20, left: '50%', transform: 'translateX(-50%)', background: STR_COLORS.primaryDeep, color: '#fff', padding: '10px 18px', borderRadius: 999, fontSize: 13, fontWeight: 600, display: 'flex', alignItems: 'center', gap: 7, zIndex: 30, maxWidth: 400 }}>
          <Check size={15} /> {toast}
        </div>
      )}
    </div>
  );
}

/* =========================================================================
   HUB — schermata di ingresso con i moduli disponibili
   ========================================================================= */

// ============================================================
//  MODULO PROCEDURE
// ============================================================

const PROC_COLORS = {
  primary: '#5E3A8A', primaryDeep: '#3D2466',
  bg: '#F2EEF8', surface: '#FFFFFF', line: '#DDD8EE',
  ink: '#1E1530', muted: '#7A6A9A', danger: '#C0392B', ok: '#27AE60',
};

// Tipologie "base": si aggiungono a quelle gia' presenti nelle procedure salvate
// (stesso pattern gia' usato da STR_CATEGORIE_REPARTO / RepartoForm: nessuna
// tabella nuova, la tipologia resta una semplice stringa su procedure_manuali).
const PROC_TIPOLOGIE = ['Idraulico','Elettrico','Muratura/Edile','Climatizzazione','Antincendio','Informatica','Sicurezza','Generale'];
const PROC_FREQUENZE = ['Giornaliera','Settimanale','Ogni 2 settimane','Ogni 3 settimane','Mensile','Bimestrale','Trimestrale','Quadrimestrale','Semestrale','Annuale'];
const PROC_UNITA = ['pz','kg','lt','m','conf','scatola','rotolo','pacco'];

const PROC_STATI = ['Attiva', 'In revisione', 'Obsoleta'];
const PROC_STATO_STYLE = {
  'Attiva':       { bg: '#DCEEE3', fg: '#1F6B45' },
  'In revisione': { bg: '#FDF3D0', fg: '#8A6000' },
  'Obsoleta':     { bg: '#EAE7DC', fg: '#6E7972' },
};

const PROC_NAV_ITEMS = [
  ['procedure', BookOpen, 'Procedure'],
  ['ricorrenti', RefreshCw, 'Ricorrenti'],
  ['stagionali', CalendarClock, 'Stagionali'],
  ['rifiuti', Trash2, 'Rifiuti'],
];
// Nel DB esistono solo questi due permessi per Procedure (nessun permesso
// granulare per singola scheda procedure/ricorrenti).
const PROCEDURE_MODULO_PERMESSO = 'procedure.visualizza';
const PROCEDURE_MODIFICA_PERMESSO = 'procedure.modifica';

const PROC_BUCKET = 'procedure-files';

/* ---- Generazione PDF (jsPDF) ---- */
const PDF_MARGIN = 15;
const PDF_PAGE_W = 210; // A4 mm
const PDF_PAGE_H = 297;
const PDF_CONTENT_W = PDF_PAGE_W - PDF_MARGIN * 2;

function pdfCheckPageBreak(doc, y, neededHeight = 10) {
  if (y + neededHeight > PDF_PAGE_H - PDF_MARGIN) {
    doc.addPage();
    return PDF_MARGIN;
  }
  return y;
}

function pdfParagraph(doc, y, testo, opts = {}) {
  if (!testo) return y;
  const size = opts.size || 10.5;
  doc.setFont('helvetica', opts.bold ? 'bold' : 'normal');
  doc.setFontSize(size);
  doc.setTextColor(opts.color || '#1E1530');
  const lines = doc.splitTextToSize(testo, opts.width || PDF_CONTENT_W);
  for (const line of lines) {
    y = pdfCheckPageBreak(doc, y, size * 0.55);
    doc.text(line, PDF_MARGIN, y);
    y += size * 0.55;
  }
  return y + 2;
}

function pdfSectionTitle(doc, y, testo) {
  y = pdfCheckPageBreak(doc, y, 8);
  doc.setFont('helvetica', 'bold'); doc.setFontSize(11.5); doc.setTextColor('#1E1530');
  doc.text(testo, PDF_MARGIN, y);
  return y + 6;
}

function pdfLinkLine(doc, y, titolo, url) {
  y = pdfCheckPageBreak(doc, y, 10);
  const label = titolo && titolo.trim() ? titolo.trim() : url;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(10.5); doc.setTextColor('#3D2466');
  doc.textWithLink(label, PDF_MARGIN, y, { url });
  y += 5;
  // L'URL completo deve SEMPRE comparire nel PDF, anche quando il link ha un titolo leggibile.
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor('#7A6A9A');
  const urlLines = doc.splitTextToSize(url, PDF_CONTENT_W);
  for (const line of urlLines) {
    y = pdfCheckPageBreak(doc, y, 5);
    doc.textWithLink(line, PDF_MARGIN, y, { url });
    y += 4.5;
  }
  return y + 2;
}

// Disegna una procedura completa a partire dalla pagina corrente. Usata sia
// per la stampa singola sia per l'esportazione multipla (manuale).
function pdfScriviProcedura(doc, procedura, gruppiMap) {
  let y = PDF_MARGIN;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(17); doc.setTextColor('#1E1530');
  const titoloLines = doc.splitTextToSize(procedura.titolo || 'Senza titolo', PDF_CONTENT_W);
  titoloLines.forEach(line => { doc.text(line, PDF_MARGIN, y); y += 8; });
  y += 1;

  const meta = [
    procedura.tipologia ? `Tipologia: ${procedura.tipologia}` : null,
    `Versione: ${procedura.versione || 1}`,
    procedura.updated_at ? `Ultima modifica: ${fmtDate(String(procedura.updated_at).slice(0, 10))}${procedura.modificato_da ? ' - ' + procedura.modificato_da : ''}` : null,
    procedura.stato ? `Stato: ${procedura.stato}` : null,
  ].filter(Boolean).join('   ·   ');
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.setTextColor('#7A6A9A');
  y = pdfCheckPageBreak(doc, y, 8);
  doc.text(meta, PDF_MARGIN, y);
  y += 9;

  if (procedura.descrizione) y = pdfParagraph(doc, y, procedura.descrizione, { bold: true, size: 11 });

  if (procedura.steps) {
    y = pdfSectionTitle(doc, y, 'Procedura passo-passo');
    y = pdfParagraph(doc, y, procedura.steps);
  }

  const linkItems = [
    ...(procedura.link_items || []).filter(l => l && l.url),
    ...((procedura.videoLinks || []).filter(Boolean).map(u => ({ titolo: '', url: u }))),
  ];
  if (linkItems.length) {
    y = pdfSectionTitle(doc, y, 'Link');
    for (const l of linkItems) y = pdfLinkLine(doc, y, l.titolo, l.url);
  }

  if (procedura.files?.length) {
    y = pdfSectionTitle(doc, y, 'File allegati');
    doc.setFont('helvetica', 'normal'); doc.setFontSize(10); doc.setTextColor('#1E1530');
    for (const f of procedura.files) { y = pdfCheckPageBreak(doc, y, 6); doc.text('- ' + (f.nome || f.path || ''), PDF_MARGIN, y); y += 5.5; }
    y += 2;
  }

  if (procedura.immagini?.length) {
    y = pdfCheckPageBreak(doc, y, 6);
    doc.setFont('helvetica', 'italic'); doc.setFontSize(9.5); doc.setTextColor('#7A6A9A');
    doc.text(`${procedura.immagini.length} immagine/i allegata/e (consultabili nell'app).`, PDF_MARGIN, y);
    y += 7;
  }

  const tags = procedura.tags || [];
  if (tags.length) {
    y = pdfCheckPageBreak(doc, y, 8);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.setTextColor('#1E1530');
    doc.text('Tag:', PDF_MARGIN, y);
    doc.setFont('helvetica', 'normal'); doc.setTextColor('#7A6A9A');
    doc.text(tags.join(', '), PDF_MARGIN + 13, y);
    y += 6;
  }

  const gruppiNomi = (procedura.gruppi_ids || []).map(id => gruppiMap?.[id]).filter(Boolean);
  if (gruppiNomi.length) {
    y = pdfCheckPageBreak(doc, y, 8);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.setTextColor('#1E1530');
    doc.text('Gruppi autorizzati:', PDF_MARGIN, y);
    doc.setFont('helvetica', 'normal'); doc.setTextColor('#7A6A9A');
    doc.text(gruppiNomi.join(', '), PDF_MARGIN + 42, y);
    y += 6;
  }

  if (procedura.note) {
    y = pdfSectionTitle(doc, y, 'Note');
    y = pdfParagraph(doc, y, procedura.note);
  }

  return y;
}

// Escape dei testi inseriti nei documenti di stampa (evita che il contenuto rompa il documento).
function escapeHtml(s) {
  return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function stampaProceduraSingola(procedura, gruppiMap) {
  const doc = new jsPDF({ unit: 'mm', format: 'a4' });
  pdfScriviProcedura(doc, procedura, gruppiMap);
  const nomeFile = `Procedura - ${(procedura.titolo || 'senza-titolo').replace(/[\\/:*?"<>|]/g, '')}.pdf`;
  doc.save(nomeFile);
}

// Esportazione multipla: copertina + indice (numeri di pagina reali) + una procedura per pagina.
function esportaManualeProcedure(procedure, gruppiMap) {
  const doc = new jsPDF({ unit: 'mm', format: 'a4' });

  doc.setFont('helvetica', 'bold'); doc.setFontSize(26); doc.setTextColor('#1E1530');
  doc.text('MANUALE DELLE PROCEDURE', PDF_PAGE_W / 2, 130, { align: 'center' });
  doc.setFont('helvetica', 'normal'); doc.setFontSize(16); doc.setTextColor('#5E3A8A');
  doc.text('Il Melo', PDF_PAGE_W / 2, 145, { align: 'center' });
  doc.setFontSize(11); doc.setTextColor('#7A6A9A');
  doc.text(`Esportato il ${fmtDate(todayISO())}`, PDF_PAGE_W / 2, 160, { align: 'center' });

  doc.addPage();
  const indexPageNum = doc.internal.getNumberOfPages();
  doc.setFont('helvetica', 'bold'); doc.setFontSize(18); doc.setTextColor('#1E1530');
  doc.text('Indice', PDF_MARGIN, PDF_MARGIN + 5);

  const indiceEntries = [];
  procedure.forEach((p, i) => {
    doc.addPage();
    const paginaIniziale = doc.internal.getNumberOfPages();
    indiceEntries.push({ numero: i + 1, titolo: p.titolo || 'Senza titolo', tipologia: p.tipologia || '', pagina: paginaIniziale });
    pdfScriviProcedura(doc, p, gruppiMap);
  });

  // Torno alla pagina dell'indice ora che conosco i numeri di pagina reali.
  doc.setPage(indexPageNum);
  let y = PDF_MARGIN + 16;
  doc.setFont('helvetica', 'normal'); doc.setFontSize(10.5); doc.setTextColor('#1E1530');
  indiceEntries.forEach(e => {
    if (y > PDF_PAGE_H - PDF_MARGIN) return; // indice eccezionalmente lungo: si ferma qui
    doc.text(`${e.numero}.`, PDF_MARGIN, y);
    doc.text(e.titolo.slice(0, 55), PDF_MARGIN + 10, y);
    doc.setTextColor('#7A6A9A');
    doc.text(e.tipologia, PDF_MARGIN + 118, y);
    doc.text(String(e.pagina), PDF_PAGE_W - PDF_MARGIN, y, { align: 'right' });
    doc.setTextColor('#1E1530');
    y += 7;
  });

  doc.save(`Manuale delle Procedure - Il Melo - ${todayISO()}.pdf`);
}

function PROC_Field({ label, children }) {
  return (
    <label style={{ display: 'block', marginBottom: 14 }}>
      <span style={{ display: 'block', fontSize: 12, fontWeight: 600, color: PROC_COLORS.muted, marginBottom: 5, textTransform: 'uppercase', letterSpacing: '0.04em' }}>{label}</span>
      {children}
    </label>
  );
}
const procInputStyle = { width: '100%', boxSizing: 'border-box', padding: '11px 12px', borderRadius: 10, border: `1.5px solid ${PROC_COLORS.line}`, fontSize: 15, background: '#FAFAFE', fontFamily: 'Inter, sans-serif', outline: 'none', color: PROC_COLORS.ink };

function PROC_FAB({ onClick, label = 'Aggiungi', visible }) {
  const { isAdmin } = usePermessi();
  if (!isAdmin && !visible) return null;
  return <button onClick={onClick} style={{ position:'fixed', right:18, bottom:84, background:PROC_COLORS.primary, color:'#fff', border:'none', borderRadius:999, height:52, padding:'0 20px 0 16px', display:'flex', alignItems:'center', gap:7, fontWeight:700, fontSize:14.5, boxShadow:`0 6px 16px ${PROC_COLORS.primary}66`, zIndex:20 }}><Plus size={20} strokeWidth={2.6} />{label}</button>;
}

async function caricaProcFile(id, file) {
  const ext = (file.name.split('.').pop() || 'bin').toLowerCase().replace(/[^a-z0-9]/g, '');
  const path = `${id}/${Date.now()}-${Math.random().toString(36).slice(2,8)}.${ext}`;
  const { error } = await supabase.storage.from(PROC_BUCKET).upload(path, file, { upsert: false });
  if (error) throw error;
  return { nome: file.name, path, tipo: file.type };
}
async function eliminaProcFiles(items) {
  if (!items?.length) return;
  try { await supabase.storage.from(PROC_BUCKET).remove(items.map(i => i.path || i)); } catch {}
}
async function urlFirmateProcImmagini(immagini) {
  if (!immagini?.length) return {};
  const { data } = await supabase.storage.from(PROC_BUCKET).createSignedUrls(immagini.map(i => i.path || i), 3600);
  const map = {}; (data || []).forEach(d => { if (d.signedUrl && d.path) map[d.path] = d.signedUrl; }); return map;
}
async function urlFirmateFileProc(files) {
  if (!files?.length) return {};
  const { data } = await supabase.storage.from(PROC_BUCKET).createSignedUrls(files.map(f => f.path), 3600);
  const map = {}; (data || []).forEach(d => { if (d.signedUrl && d.path) map[d.path] = d.signedUrl; }); return map;
}
// Calcola la prossima scadenza usando vera aritmetica di calendario.
// Per frequenza Giornaliera con giorni selezionati: avanza di 1 giorno alla volta
// finché non trova un giorno della settimana incluso in `giorni`.
function calcProssima(ultima, frequenza, giorni, modulo) {
  if (!ultima) return '';
  const d = new Date(ultima + 'T00:00:00');
  const giorniSet = giorni instanceof Set ? giorni : new Set(giorni || []);
  switch (frequenza) {
    case 'Giornaliera': {
      d.setDate(d.getDate() + 1);
      if (giorniSet.size > 0) {
        // Avanza finché non si trova un giorno valido (max 7 iterazioni)
        for (let i = 0; i < 7; i++) {
          if (giorniSet.has(d.getDay())) break;
          d.setDate(d.getDate() + 1);
        }
      }
      break;
    }
    case 'Settimanale':      d.setDate(d.getDate() + 7);        break;
    case 'Ogni 2 settimane': d.setDate(d.getDate() + 14);       break;
    case 'Ogni 3 settimane': d.setDate(d.getDate() + 21);       break;
    case 'Mensile':          d.setMonth(d.getMonth() + 1);      break;
    case 'Bimestrale':       d.setMonth(d.getMonth() + 2);      break;
    case 'Trimestrale':
      if (modulo === 'Ausili') { d.setMonth(d.getMonth() + 3, 1); d.setMonth(d.getMonth() + 1, 0); }
      else d.setMonth(d.getMonth() + 3);
    break;
    case 'Quadrimestrale':   d.setMonth(d.getMonth() + 4);      break;
    case 'Semestrale':       d.setMonth(d.getMonth() + 6);      break;
    case 'Annuale':          d.setFullYear(d.getFullYear() + 1); break;
    default:                 d.setDate(d.getDate() + 7);        break;
  }
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
}

/* ---- Procedure ---- */
function ProcedureScreen({ procedure, tipologieDisponibili, onOpen, onAdd, onHome, isAdmin, onExport }) {
  const [filtro, setFiltro] = useState('');
  const [q, setQ] = useState('');

  const filtered = useMemo(() => {
    let list = filtro ? procedure.filter(p => p.tipologia === filtro) : procedure;
    const query = q.trim().toLowerCase();
    if (query) {
      list = list.filter(p => {
        const testo = [p.titolo, p.tipologia, p.descrizione, p.steps, ...(p.tags || [])].filter(Boolean).join(' ').toLowerCase();
        return testo.includes(query);
      });
    }
    return list;
  }, [procedure, filtro, q]);

  return (
    <>
      <TopBar theme={PROC_COLORS} title="Procedure" subtitle={`${procedure.length} procedure`} onBack={onHome} backIcon={Home}
        right={isAdmin ? <button onClick={onExport} title="Esporta procedure" style={{ background:'none', border:'none', color:PROC_COLORS.primary, fontWeight:700, fontSize:12.5, padding:'4px 6px' }}>Esporta</button> : null} />
      <div style={{ padding:'10px 14px 0' }}>
        <input placeholder="Cerca per titolo, tipologia, contenuto, tag…" style={{ ...procInputStyle, marginBottom:10 }} value={q} onChange={e => setQ(e.target.value)} />
      </div>
      <div style={{ padding:'0 14px 0', borderBottom:`1px solid ${PROC_COLORS.line}` }}>
        <div style={{ display:'flex', gap:6, overflowX:'auto', paddingBottom:10 }}>
          {tipologieDisponibili.map(t => (
            <button key={t} onClick={() => setFiltro(filtro === t ? '' : t)}
              style={{ border:'none', borderRadius:999, padding:'5px 12px', fontSize:12, fontWeight:700, cursor:'pointer', whiteSpace:'nowrap', flexShrink:0,
                background: filtro === t ? PROC_COLORS.primary : PROC_COLORS.bg,
                color: filtro === t ? '#fff' : PROC_COLORS.muted }}>
              {t}
            </button>
          ))}
        </div>
      </div>
      <div style={{ padding:14 }}>
        {filtered.length === 0 && <Empty theme={PROC_COLORS} icon={BookOpen} text="Nessuna procedura trovata." />}
        <div style={{ display:'flex', flexDirection:'column', gap:9 }}>
          {filtered.map(p => (
            <Card theme={PROC_COLORS} key={p.id} onClick={() => onOpen(p)}>
              <div style={{ display:'flex', justifyContent:'space-between', alignItems:'flex-start', gap:8 }}>
                <div style={{ minWidth:0 }}>
                  <div style={{ fontWeight:700, fontSize:14.5, marginBottom:4 }}>{p.titolo}</div>
                  {p.descrizione && <div style={{ fontSize:12.5, color:PROC_COLORS.muted, overflow:'hidden', textOverflow:'ellipsis', whiteSpace:'nowrap' }}>{p.descrizione}</div>}
                  {p.tags?.length > 0 && (
                    <div style={{ display:'flex', flexWrap:'wrap', gap:4, marginTop:6 }}>
                      {p.tags.slice(0,4).map(t => <span key={t} style={{ fontSize:10.5, color:PROC_COLORS.primary, background:PROC_COLORS.bg, borderRadius:999, padding:'2px 7px' }}>#{t}</span>)}
                    </div>
                  )}
                  {(p.immagini?.length > 0 || p.videoLinks?.length > 0 || p.link_items?.length > 0 || p.files?.length > 0) && (
                    <div style={{ display:'flex', gap:10, marginTop:6, fontSize:11, color:PROC_COLORS.muted }}>
                      {p.immagini?.length > 0 && <span><ImageIcon size={11} style={{ display:'inline', marginRight:3 }} />{p.immagini.length}</span>}
                      {(p.videoLinks?.length > 0 || p.link_items?.length > 0) && <span><ExternalLink size={11} style={{ display:'inline', marginRight:3 }} />{(p.videoLinks?.length||0) + (p.link_items?.length||0)} link</span>}
                      {p.files?.length > 0 && <span><FileText size={11} style={{ display:'inline', marginRight:3 }} />{p.files.length}</span>}
                    </div>
                  )}
                </div>
                <div style={{ display:'flex', flexDirection:'column', gap:5, alignItems:'flex-end', flexShrink:0 }}>
                  <Pill style={{ bg:PROC_COLORS.bg, fg:PROC_COLORS.primary }}>{p.tipologia}</Pill>
                  {p.stato && p.stato !== 'Attiva' && <Pill style={PROC_STATO_STYLE[p.stato] || PROC_STATO_STYLE.Attiva}>{p.stato}</Pill>}
                </div>
              </div>
            </Card>
          ))}
        </div>
      </div>
      <PROC_FAB onClick={onAdd} />
    </>
  );
}

/* ---- Checklist dei passi: spunte salvate sulla procedura (chi, quando) ---- */
// Applica la spunta di un passo all'esecuzione in corso (o ne apre una nuova). Funzione pura.
function applicaCampiEsecuzione(esecuzioni, patch, nome, totale, extra = {}) {
  const lista = esecuzioni || [];
  const aperta = lista.find(e => !e.completata);
  const adesso = new Date();
  const ora = String(adesso.getHours()).padStart(2, '0') + ':' + String(adesso.getMinutes()).padStart(2, '0');
  if (!aperta) return [...lista, { id: uid(), ...extra, data: todayISO(), ora, esecutore: nome, passi: [], valori: {}, completata: false, completataIl: null, ...patch }];
  return lista.map(e => (e.id === aperta.id ? { ...aperta, ...patch } : e));
}
function applicaValoreEsecuzione(esecuzioni, i, valore, nome, totale, extra = {}) {
  const lista = esecuzioni || [];
  const aperta = lista.find(e => !e.completata);
  const adesso = new Date();
  const ora = String(adesso.getHours()).padStart(2, '0') + ':' + String(adesso.getMinutes()).padStart(2, '0');
  if (!aperta) return [...lista, { id: uid(), ...extra, data: todayISO(), ora, esecutore: nome, passi: [], valori: { [i]: valore }, completata: false, completataIl: null }];
  return lista.map(e => (e.id === aperta.id ? { ...aperta, valori: { ...(aperta.valori || {}), [i]: valore } } : e));
}
function applicaSpuntaEsecuzione(esecuzioni, i, nome, totale, extra = {}) {
  const lista = esecuzioni || [];
  const aperta = lista.find(e => !e.completata);
  const adesso = new Date();
  const ora = String(adesso.getHours()).padStart(2, '0') + ':' + String(adesso.getMinutes()).padStart(2, '0');
  if (!aperta) {
    const completata = totale === 1;
    return [...lista, { id: uid(), ...extra, data: todayISO(), ora, esecutore: nome, passi: [i], completata, completataIl: completata ? adesso.toISOString() : null }];
  }
  const passi = aperta.passi.includes(i) ? aperta.passi.filter(x => x !== i) : [...aperta.passi, i];
  const completata = passi.length === totale;
  const nuova = { ...aperta, passi, completata, completataIl: completata ? adesso.toISOString() : null };
  return lista.map(e => (e.id === aperta.id ? nuova : e));
}

function CampoEsecuzione({ etichetta, tipo, valore, onSalva, theme, chiave }) {
  const [v, setV] = useBozza(chiave || 'campo-generico', valore == null ? '' : String(valore));
  return (
    <div>
      <div style={{ fontSize:12, color:theme.muted, fontWeight:600, marginBottom:3 }}>{etichetta}</div>
      <input type={tipo} value={v} onChange={e => setV(e.target.value)} onBlur={() => { if (v !== (valore == null ? '' : String(valore))) onSalva(v); }}
        style={{ width:'100%', maxWidth:'100%', minWidth:0, boxSizing:'border-box', padding:'8px 9px', borderRadius:8, border:`1.5px solid ${theme.line}`, fontSize:13, background:'#fff' }} />
    </div>
  );
}

function ChecklistPassi({ steps, esecuzioni, onSalva, extra, mostraDataKm, vehicle, onSalvaCampoVeicolo }) {
  const { nomeVisualizzato } = usePermessi();
  const items = (steps || '').split('\n').map(l => l.replace(/^\s*\d+[.)]\s*/, '').trim()).filter(Boolean);
  if (items.length === 0) return null;
  const lista = esecuzioni || [];
  const aperta = lista.find(e => !e.completata);
  const chkKey = `chk-${vehicle?.id || 'x'}-${aperta?.id || 'nuova'}`;
  const fatti = aperta ? aperta.passi : [];
  const valori = aperta ? (aperta.valori || {}) : {};
  const tipoDi = (testo) => (mostraDataKm ? tipoVoceChecklist(testo) : 'valore');
  const fatte = fatti.length;
  const tutte = fatte === items.length;
  const ultime = lista.filter(e => e.completata)
    .sort((x, y) => (y.completataIl || '').localeCompare(x.completataIl || ''))
    .slice(0, 5);
  const spunta = (i) => onSalva && onSalva(applicaSpuntaEsecuzione(lista, i, nomeVisualizzato, items.length, extra || {}));
  const azzera = () => onSalva && onSalva(lista.filter(e => !aperta || e.id !== aperta.id));
  return (
    <>
      <SectionLabel theme={PROC_COLORS}>Checklist ({fatte}/{items.length})</SectionLabel>
      <Card theme={PROC_COLORS} style={{ marginBottom:12 }}>
        {aperta && (
          <div style={{ fontSize:12, color:PROC_COLORS.muted, marginBottom:6 }}>
            In corso · avviata da {aperta.esecutore} alle {aperta.ora} del {fmtDate(aperta.data)}
          </div>
        )}
        {mostraDataKm && (
          <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:8, marginBottom:10 }}>
            <CampoEsecuzione chiave={chkKey + '-c1'} etichetta="Data" tipo="date" valore={aperta?.data || ''} theme={PROC_COLORS}
              onSalva={(val) => onSalva && onSalva(applicaCampiEsecuzione(esecuzioni, { data: val }, nomeVisualizzato, items.length, extra || {}))} />
            <CampoEsecuzione chiave={chkKey + '-c2'} etichetta="Km" tipo="number" valore={aperta?.km ?? ''} theme={PROC_COLORS}
              onSalva={(val) => { onSalva && onSalva(applicaCampiEsecuzione(esecuzioni, { km: val === '' ? null : Number(val) }, nomeVisualizzato, items.length, extra || {})); if (val !== '' && onSalvaCampoVeicolo && vehicle) onSalvaCampoVeicolo({ km: Math.max(Number(vehicle.km || 0), Number(val) || 0), km_aggiornato: todayISO() }); }} />
          </div>
        )}
        {mostraDataKm && (
          <div style={{ display:'flex', flexDirection:'column', gap:8, marginBottom:12 }}>
            <CampoEsecuzione chiave={chkKey + '-c3'} etichetta="Problemi rilevati" tipo="text" valore={aperta?.problemi || ''} theme={PROC_COLORS}
              onSalva={(val) => onSalva && onSalva(applicaCampiEsecuzione(esecuzioni, { problemi: val || null }, nomeVisualizzato, items.length, extra || {}))} />
            <CampoEsecuzione chiave={chkKey + '-c4'} etichetta="Riparazioni effettuate" tipo="text" valore={aperta?.riparazioni || ''} theme={PROC_COLORS}
              onSalva={(val) => onSalva && onSalva(applicaCampiEsecuzione(esecuzioni, { riparazioni: val || null }, nomeVisualizzato, items.length, extra || {}))} />
            <CampoEsecuzione chiave={chkKey + '-c5'} etichetta="Note" tipo="text" valore={aperta?.note || ''} theme={PROC_COLORS}
              onSalva={(val) => onSalva && onSalva(applicaCampiEsecuzione(esecuzioni, { note: val || null }, nomeVisualizzato, items.length, extra || {}))} />
          </div>
        )}
        {items.map((testo, i) => (
          <div key={i} style={{ borderTop: i ? `1px solid ${PROC_COLORS.line}` : 'none', padding:'8px 2px' }}>
            <label style={{ display:'flex', alignItems:'flex-start', gap:10, cursor:'pointer' }}>
              <input type="checkbox" checked={fatti.includes(i)} onChange={() => spunta(i)} style={{ width:20, height:20, marginTop:2, accentColor:PROC_COLORS.primary, flexShrink:0 }} />
              <span style={{ fontSize:14, lineHeight:1.5, textDecoration: fatti.includes(i) ? 'line-through' : 'none', color: fatti.includes(i) ? PROC_COLORS.muted : PROC_COLORS.ink }}>{testo}</span>
            </label>
            {/scorta/i.test(testo) && vehicle && vehicle.dotazione_scorta && <span style={{ background: '#E8E3D8', color: '#1F2A2E', borderRadius: 6, padding: '1px 8px', fontWeight: 700, fontSize: 12 }}>{vehicle.dotazione_scorta}</span>}
            {/paraflu/i.test(testo) && vehicle && vehicle.paraflu && <span style={{ background: vehicle.paraflu === 'Blu' ? '#1565C0' : '#E53935', color: '#FFFFFF', borderRadius: 6, padding: '1px 8px', fontWeight: 700, fontSize: 12 }}>{vehicle.paraflu}</span>}
            {/olio.*motore/i.test(testo) && vehicle && vehicle.olio_motore && <span style={{ background: '#E8E3D8', color: '#1F2A2E', borderRadius: 6, padding: '1px 8px', fontWeight: 700, fontSize: 12 }}>Olio {vehicle.olio_motore}</span>}
            {tipoDi(testo) === 'valore' && <ValoreVoce chiave={chkKey + '-v' + i} placeholder={suggerimentoValore(testo)} valore={valori[i] || ''} onSalva={(val) => onSalva && onSalva(applicaValoreEsecuzione(lista, i, val, nomeVisualizzato, items.length, extra || {}))} theme={PROC_COLORS} />}
            {(tipoDi(testo) === 'revisione' || tipoDi(testo) === 'assicurazione') && vehicle && (() => {
              const campo = tipoDi(testo) === 'revisione' ? 'revisione' : 'assicurazione';
              return <div style={{ marginLeft:30, marginTop:6 }}><CampoEsecuzione chiave={chkKey + '-c6'} etichetta={campo === 'revisione' ? 'Scadenza revisione' : 'Scadenza assicurazione'} tipo="date" valore={vehicle[campo] || ''} theme={PROC_COLORS} onSalva={(val) => onSalvaCampoVeicolo && onSalvaCampoVeicolo({ [campo]: val || null })} /></div>;
            })()}
          </div>
        ))}
        <div style={{ display:'flex', alignItems:'center', justifyContent:'space-between', marginTop:10, paddingTop:10, borderTop:`1px solid ${PROC_COLORS.line}` }}>
          {tutte
            ? <span style={{ fontSize:13, fontWeight:700, color:'#1F6B45' }}>✓ Tutti i passi completati</span>
            : <span style={{ fontSize:12.5, color:PROC_COLORS.muted }}>{items.length - fatte} passi da completare</span>}
          {fatte > 0 && <button type="button" onClick={azzera} style={{ background:'none', border:'none', color:PROC_COLORS.primary, fontWeight:700, fontSize:12.5 }}>Azzera</button>}
        </div>
      </Card>
      {ultime.length > 0 && (
        <>
          <SectionLabel theme={PROC_COLORS}>Esecuzioni completate</SectionLabel>
          <Card theme={PROC_COLORS} style={{ marginBottom:12 }}>
            {ultime.map((e, i) => (
              <div key={e.id} style={{ padding:'8px 2px', borderTop: i ? `1px solid ${PROC_COLORS.line}` : 'none', fontSize:13 }}>
                ✓ Eseguita il {fmtDate(e.data)} alle {e.ora} da <b>{e.esecutore}</b>
              </div>
            ))}
          </Card>
        </>
      )}
    </>
  );
}

function ProceduraDetail({ procedura, gruppiMap, onBack, onEdit, onDelete, onSalvaEsecuzioni }) {
  const { isAdmin, puoEliminare } = usePermessi();
  const puoScrivere = isAdmin;
  const [urls, setUrls] = useState({});
  const [fileUrls, setFileUrls] = useState({});
  const [zoom, setZoom] = useState(null);
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [erroreUrls, setErroreUrls] = useState('');

  useEffect(() => {
    let m = true;
    if (procedura.immagini?.length) {
      urlFirmateProcImmagini(procedura.immagini)
        .then(u => { if (m) setUrls(u); })
        .catch(() => { if (m) setErroreUrls('Impossibile caricare le immagini. Verificare che il bucket "procedure-files" esista su Supabase.'); });
    }
    if (procedura.files?.length) {
      urlFirmateFileProc(procedura.files)
        .then(u => { if (m) setFileUrls(u); })
        .catch(() => {});
    }
    return () => { m = false; };
  }, [procedura.id, procedura.immagini?.length]);

  const gruppiNomi = (procedura.gruppi_ids || []).map(id => gruppiMap?.[id]).filter(Boolean);
  const linkItems = [...(procedura.link_items || []).filter(l => l && l.url), ...((procedura.videoLinks || []).filter(Boolean).map(u => ({ titolo: '', url: u })))];

  return (
    <>
      <TopBar theme={PROC_COLORS} title={procedura.titolo} subtitle={procedura.tipologia} onBack={onBack} />
      <div style={{ padding:14 }}>
        <div style={{ display:'flex', flexWrap:'wrap', gap:6, marginBottom:12 }}>
          <Pill style={PROC_STATO_STYLE[procedura.stato] || PROC_STATO_STYLE.Attiva}>{procedura.stato || 'Attiva'}</Pill>
          <Pill style={{ bg:PROC_COLORS.bg, fg:PROC_COLORS.muted }}>Versione {procedura.versione || 1}</Pill>
        </div>
        {(procedura.updated_at || procedura.modificato_da) && (
          <div style={{ fontSize:12, color:PROC_COLORS.muted, marginBottom:12 }}>
            Ultima modifica: {procedura.updated_at ? fmtDate(String(procedura.updated_at).slice(0,10)) : '—'}{procedura.modificato_da ? ` · ${procedura.modificato_da}` : ''}
          </div>
        )}

        {procedura.descrizione && <Card theme={PROC_COLORS} style={{ marginBottom:12 }}><p style={{ margin:0, fontSize:14, lineHeight:1.6 }}>{procedura.descrizione}</p></Card>}
        <ChecklistPassi steps={procedura.steps} esecuzioni={procedura.esecuzioni || []} onSalva={onSalvaEsecuzioni} />

        {procedura.immagini?.length > 0 && (
          <>
            <SectionLabel theme={PROC_COLORS}>Immagini ({procedura.immagini.length})</SectionLabel>
            {erroreUrls && <div style={{ fontSize:12, color:PROC_COLORS.danger, marginBottom:8 }}>{erroreUrls}</div>}
            <div style={{ display:'flex', gap:8, flexWrap:'wrap', marginBottom:16 }}>
              {procedura.immagini.map((img, i) => {
                const key = img?.path || img;
                const url = urls[key];
                return (
                  <div key={i} onClick={() => url && setZoom(url)}
                    style={{ width:90, height:90, borderRadius:10, overflow:'hidden', background:PROC_COLORS.bg, border:`1px solid ${PROC_COLORS.line}`, cursor:url?'pointer':'default', flexShrink:0, display:'flex', alignItems:'center', justifyContent:'center' }}>
                    {url
                      ? <img src={url} alt="" style={{ width:'100%', height:'100%', objectFit:'cover' }} />
                      : <ImageIcon size={22} color={PROC_COLORS.muted} />
                    }
                  </div>
                );
              })}
            </div>
          </>
        )}

        {linkItems.length > 0 && (
          <>
            <SectionLabel theme={PROC_COLORS}>Link</SectionLabel>
            <Card theme={PROC_COLORS} style={{ marginBottom:12 }}>
              {linkItems.map((l, i) => (
                <div key={i} style={{ padding:i?'10px 0 0':'0', marginTop:i?10:0, borderTop:i?`1px solid ${PROC_COLORS.line}`:'none' }}>
                  <div style={{ display:'flex', alignItems:'center', gap:10 }}>
                    <ExternalLink size={15} color={PROC_COLORS.primary} style={{ flexShrink:0 }} />
                    <a href={l.url} target="_blank" rel="noopener noreferrer" style={{ color:PROC_COLORS.primary, fontSize:13.5, fontWeight:600, wordBreak:'break-all' }}>
                      {l.titolo?.trim() || l.url.replace(/^https?:\/\//, '').slice(0,50)}
                    </a>
                  </div>
                  {l.titolo?.trim() && <div style={{ fontSize:11.5, color:PROC_COLORS.muted, marginLeft:25, marginTop:2, wordBreak:'break-all' }}>{l.url}</div>}
                </div>
              ))}
            </Card>
          </>
        )}
        {procedura.files?.length > 0 && (<><SectionLabel theme={PROC_COLORS}>File allegati</SectionLabel><Card theme={PROC_COLORS} style={{ marginBottom:12 }}>{procedura.files.map((file, i) => { const url = fileUrls[file?.path]; return (<div key={i} style={{ padding:i?'10px 0 0':'0', borderTop:i?`1px solid ${PROC_COLORS.line}`:'none', display:'flex', alignItems:'center', gap:10 }}><FileText size={15} color={PROC_COLORS.primary} style={{ flexShrink:0 }} />{url?<a href={url} target="_blank" rel="noopener noreferrer" style={{ color:PROC_COLORS.primary, fontSize:13.5, fontWeight:600 }}>{file.nome}</a>:<span style={{ fontSize:13.5, color:PROC_COLORS.muted }}>{file.nome}</span>}</div>); })}</Card></>)}

        {procedura.tags?.length > 0 && (
          <>
            <SectionLabel theme={PROC_COLORS}>Tag</SectionLabel>
            <div style={{ display:'flex', flexWrap:'wrap', gap:6, marginBottom:12 }}>
              {procedura.tags.map(t => <span key={t} style={{ fontSize:12, color:PROC_COLORS.primary, background:PROC_COLORS.bg, borderRadius:999, padding:'4px 10px', fontWeight:600 }}>#{t}</span>)}
            </div>
          </>
        )}

        {gruppiNomi.length > 0 && (
          <>
            <SectionLabel theme={PROC_COLORS}>Gruppi autorizzati</SectionLabel>
            <div style={{ display:'flex', flexWrap:'wrap', gap:6, marginBottom:12 }}>
              {gruppiNomi.map(n => <Pill key={n} style={{ bg:PROC_COLORS.bg, fg:PROC_COLORS.primary }}>{n}</Pill>)}
            </div>
          </>
        )}

        {procedura.note && (<><SectionLabel theme={PROC_COLORS}>Note</SectionLabel><Card theme={PROC_COLORS} style={{ marginBottom:12 }}><p style={{ margin:0, fontSize:13.5, color:PROC_COLORS.muted }}>{procedura.note}</p></Card></>)}

        <button onClick={() => stampaProceduraSingola(procedura, gruppiMap)} style={{ width:'100%', background:PROC_COLORS.bg, border:`1.5px solid ${PROC_COLORS.line}`, color:PROC_COLORS.primary, borderRadius:12, padding:'12px', fontWeight:700, fontSize:14, marginBottom:12, display:'flex', alignItems:'center', justifyContent:'center', gap:8 }}>
          🖨 Stampa procedura
        </button>

        {/* Pulsanti modifica/elimina espliciti */}
        {puoScrivere && (
          <div style={{ marginTop:8 }}>
            <button onClick={onEdit} style={{ width:'100%', background:PROC_COLORS.primary, color:'#fff', border:'none', borderRadius:12, padding:'13px', fontWeight:700, fontSize:15, marginBottom:10 }}>
              Modifica procedura
            </button>
            {puoEliminare && (
              <button onClick={() => setConfermaElimina(true)} style={{ width:'100%', background:'none', border:'none', color:PROC_COLORS.danger, fontWeight:600, fontSize:13.5, padding:'4px 0 16px' }}>
                Elimina procedura
              </button>
            )}
          </div>
        )}
      </div>

      {zoom && (<div onClick={() => setZoom(null)} style={{ position:'fixed', inset:0, background:'rgba(0,0,0,0.9)', zIndex:100, display:'flex', alignItems:'center', justifyContent:'center', padding:20 }}><button onClick={() => setZoom(null)} style={{ position:'absolute', top:16, right:16, background:'rgba(255,255,255,0.15)', border:'none', borderRadius:999, width:38, height:38, color:'#fff', display:'flex', alignItems:'center', justifyContent:'center' }}><XIcon size={18} /></button><img src={zoom} alt="" style={{ maxWidth:'100%', maxHeight:'100%', objectFit:'contain', borderRadius:6 }} onClick={e => e.stopPropagation()} /></div>)}
      {confermaElimina && <ConfirmDelete theme={PROC_COLORS} message={`Eliminare "${procedura.titolo}"?`} onConfirm={() => { setConfermaElimina(false); onDelete(procedura); }} onCancel={() => setConfermaElimina(false)} />}
    </>
  );
}

function ProceduraForm({ initial, tipologieDisponibili, gruppi, gruppiSelezionati, onSave, onCancel, onDelete }) {
  const { isAdmin, puoEliminare, nomeVisualizzato } = usePermessi();
  const puoScrivere = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(() => {
    const base = initial || { id:uid(), titolo:'', tipologia:tipologieDisponibili[0]||'Generale', descrizione:'', steps:'', videoLinks:[], files:[], immagini:[], note:'', stato:'Attiva' };
    const { gruppi_ids, ...pulito } = base;
    return pulito;
  });
  const [nuovaTipologia, setNuovaTipologia] = useState(false);
  const [nuoveImmagini, setNuoveImmagini] = useState([]);
  const [nuoviFiles, setNuoviFiles] = useState([]);
  const [immaginiDaRimuovere, setImmaginiDaRimuovere] = useState([]);
  const [filesDaRimuovere, setFilesDaRimuovere] = useState([]);
  const [linkItems, setLinkItems] = useState(() => initial?.link_items?.length ? initial.link_items : (initial?.videoLinks || []).map(u => ({ titolo:'', url:u })));
  const [tags, setTags] = useState(initial?.tags || []);
  const [tagInput, setTagInput] = useState('');
  const [gruppiSel, setGruppiSel] = useState(() => new Set(gruppiSelezionati || []));
  const [salvataggio, setSalvataggio] = useState(false);
  const [errore, setErrore] = useState('');
  const imgRef = useRef(null); const fileRef = useRef(null);
  const anteprimeImg = useMemo(() => nuoveImmagini.map(f => URL.createObjectURL(f)), [nuoveImmagini]);
  useEffect(() => { return () => { anteprimeImg.forEach(url => URL.revokeObjectURL(url)); }; }, [anteprimeImg]);
  const set = (k) => (e) => setF(prev => ({ ...prev, [k]: e.target.value }));

  function addTag() {
    const t = tagInput.trim().toLowerCase();
    if (t && !tags.includes(t)) setTags(p => [...p, t]);
    setTagInput('');
  }
  function toggleGruppo(id) {
    setGruppiSel(p => { const n = new Set(p); if (n.has(id)) n.delete(id); else n.add(id); return n; });
  }

  async function handleSave() {
    if (!f.titolo.trim()) { setErrore('Il titolo è obbligatorio.'); return; }
    setSalvataggio(true); setErrore('');
    try {
      if (immaginiDaRimuovere.length) await eliminaProcFiles(immaginiDaRimuovere);
      if (filesDaRimuovere.length) await eliminaProcFiles(filesDaRimuovere);
      const nuoviImg = [];
      for (const img of nuoveImmagini) nuoviImg.push(await caricaProcFile(f.id, img));
      const nuoviF = [];
      for (const file of nuoviFiles) nuoviF.push(await caricaProcFile(f.id, file));
      const record = {
        ...f,
        immagini: [...(f.immagini||[]).filter(x => !immaginiDaRimuovere.includes(x)), ...nuoviImg],
        files: [...(f.files||[]).filter(x => !filesDaRimuovere.find(d => d.path===x.path)), ...nuoviF],
        videoLinks: f.videoLinks || [], // legacy: non piu' modificabile da qui, resta visibile in sola lettura
        link_items: linkItems.filter(l => l.url && l.url.trim()),
        tags,
        stato: f.stato || 'Attiva',
        versione: (Number(f.versione) || 0) + 1,
        modificato_da: nomeVisualizzato,
        updated_at: new Date().toISOString(),
      };
      delete record.gruppi_ids; // campo derivato lato client, non e' una colonna della tabella
      onSave({ record, gruppiIds: [...gruppiSel] });
    } catch(e) { setErrore('Errore: ' + e.message); setSalvataggio(false); }
  }

  const xBtn = (onClick) => (<button type="button" onClick={onClick} style={{ background:'none', border:'none', color:PROC_COLORS.danger, padding:4, display:'flex', alignItems:'center', justifyContent:'center' }}><XIcon size={15} /></button>);
  const thumbStyle = { position:'relative', width:72, height:72, borderRadius:10, overflow:'hidden', background:PROC_COLORS.bg, border:`1px solid ${PROC_COLORS.line}`, flexShrink:0 };
  const xOverlay = (onClick) => (<button type="button" onClick={onClick} style={{ position:'absolute', top:2, right:2, background:'rgba(0,0,0,0.55)', border:'none', borderRadius:999, width:20, height:20, color:'#fff', display:'flex', alignItems:'center', justifyContent:'center' }}><XIcon size={12} /></button>);


  return (
    <>
      <TopBar theme={PROC_COLORS} title={initial ? 'Modifica procedura' : 'Nuova procedura'} onBack={onCancel} />
      <div style={{ padding:16, pointerEvents:puoScrivere?'auto':'none', opacity:puoScrivere?1:0.65 }}>
        <PROC_Field label="Titolo *"><input style={procInputStyle} value={f.titolo} onChange={set('titolo')} placeholder="Es. Spurgo radiatori" /></PROC_Field>

        <PROC_Field label="Tipologia">
          {!nuovaTipologia ? (
            <select style={procInputStyle} value={f.tipologia} onChange={e => {
              if (e.target.value === '__nuova__') { setNuovaTipologia(true); setF(p => ({ ...p, tipologia:'' })); }
              else setF(p => ({ ...p, tipologia: e.target.value }));
            }}>
              {tipologieDisponibili.map(t => <option key={t} value={t}>{t}</option>)}
              <option value="__nuova__">➕ Aggiungi nuova tipologia…</option>
            </select>
          ) : (
            <div style={{ display:'flex', gap:8, alignItems:'center' }}>
              <input style={{ ...procInputStyle, flex:1 }} value={f.tipologia} onChange={set('tipologia')} placeholder="Scrivi la nuova tipologia…" autoFocus />
              <button type="button" onClick={() => { if (!f.tipologia.trim()) setF(p => ({ ...p, tipologia: tipologieDisponibili[0] || 'Generale' })); setNuovaTipologia(false); }}
                style={{ background:PROC_COLORS.primary, color:'#fff', border:'none', borderRadius:8, padding:'10px 14px', fontWeight:700, fontSize:13 }}>OK</button>
            </div>
          )}
        </PROC_Field>

        <PROC_Field label="Stato"><select style={procInputStyle} value={f.stato || 'Attiva'} onChange={set('stato')}>{PROC_STATI.map(s => <option key={s}>{s}</option>)}</select></PROC_Field>

        <PROC_Field label="Descrizione breve"><input style={procInputStyle} value={f.descrizione} onChange={set('descrizione')} placeholder="Scopo e contesto" /></PROC_Field>
        <PROC_Field label="Procedura passo-passo"><textarea style={{ ...procInputStyle, minHeight:120, resize:'vertical' }} value={f.steps} onChange={set('steps')} placeholder={'1. Primo passo\n2. Secondo passo\n3. ...'} /></PROC_Field>

        <SectionLabel theme={PROC_COLORS}>Immagini</SectionLabel>
        <div style={{ display:'flex', flexWrap:'wrap', gap:8, marginBottom:14 }}>
          {(f.immagini||[]).filter(img => !immaginiDaRimuovere.includes(img)).map((img, i) => (
            <div key={i} style={thumbStyle}><div style={{ width:'100%', height:'100%', display:'flex', alignItems:'center', justifyContent:'center' }}><ImageIcon size={20} color={PROC_COLORS.muted} /></div>{xOverlay(() => setImmaginiDaRimuovere(p => [...p, img]))}</div>
          ))}
          {nuoveImmagini.map((file, i) => (
            <div key={`n${i}`} style={thumbStyle}><img src={anteprimeImg[i]} alt="" style={{ width:'100%', height:'100%', objectFit:'cover' }} />{xOverlay(() => setNuoveImmagini(p => p.filter((_,idx)=>idx!==i)))}</div>
          ))}
          <button type="button" onClick={() => imgRef.current?.click()} style={{ width:72, height:72, borderRadius:10, border:`1.5px dashed ${PROC_COLORS.line}`, background:'none', display:'flex', flexDirection:'column', alignItems:'center', justifyContent:'center', color:PROC_COLORS.muted, gap:3, flexShrink:0 }}><Plus size={18}/><span style={{ fontSize:10 }}>Immagine</span></button>
          <input ref={imgRef} type="file" accept="image/*" multiple style={{ display:'none' }} onChange={e => { setNuoveImmagini(p=>[...p,...Array.from(e.target.files||[])]); e.target.value=''; }} />
        </div>

        <SectionLabel theme={PROC_COLORS}>Link</SectionLabel>
        <div style={{ marginBottom:14 }}>
          {(f.videoLinks || []).length > 0 && (
            <div style={{ fontSize:11.5, color:PROC_COLORS.muted, marginBottom:8 }}>
              {f.videoLinks.length} link salvati in precedenza (senza titolo) — restano visibili nel dettaglio, non modificabili qui sotto.
            </div>
          )}
          {linkItems.map((l, i) => (
            <div key={i} style={{ border:`1px solid ${PROC_COLORS.line}`, borderRadius:10, padding:10, marginBottom:8 }}>
              <input style={{ ...procInputStyle, marginBottom:6, fontSize:13 }} value={l.titolo} onChange={e => setLinkItems(p => p.map((x,idx)=>idx===i?{...x,titolo:e.target.value}:x))} placeholder="Titolo leggibile (es. Manuale del produttore)" />
              <div style={{ display:'flex', gap:8, alignItems:'center' }}>
                <input style={{ ...procInputStyle, flex:1, fontSize:13 }} value={l.url} onChange={e => setLinkItems(p => p.map((x,idx)=>idx===i?{...x,url:e.target.value}:x))} placeholder="https://..." />
                {xBtn(() => setLinkItems(p => p.filter((_,idx)=>idx!==i)))}
              </div>
            </div>
          ))}
          <button type="button" onClick={() => setLinkItems(p=>[...p,{ titolo:'', url:'' }])} style={{ fontSize:13, color:PROC_COLORS.primary, background:'none', border:'none', fontWeight:600, padding:0, display:'flex', alignItems:'center', gap:5 }}><Plus size={14}/> Aggiungi link</button>
        </div>

        <SectionLabel theme={PROC_COLORS}>File allegati</SectionLabel>
        <div style={{ marginBottom:14 }}>
          {(f.files||[]).filter(file => !filesDaRimuovere.find(x=>x.path===file.path)).map((file, i) => (
            <div key={i} style={{ display:'flex', alignItems:'center', gap:8, padding:'8px 0', borderBottom:`1px solid ${PROC_COLORS.line}` }}>
              <FileText size={14} color={PROC_COLORS.primary} />
              <span style={{ flex:1, fontSize:13 }}>{file.nome}</span>
              {xBtn(() => setFilesDaRimuovere(p=>[...p,file]))}
            </div>
          ))}
          {nuoviFiles.map((file, i) => (
            <div key={`n${i}`} style={{ display:'flex', alignItems:'center', gap:8, padding:'8px 0', borderBottom:`1px solid ${PROC_COLORS.line}` }}>
              <FileText size={14} color={PROC_COLORS.primary} />
              <span style={{ flex:1, fontSize:13 }}>{file.name}</span>
              {xBtn(() => setNuoviFiles(p=>p.filter((_,idx)=>idx!==i)))}
            </div>
          ))}
          <button type="button" onClick={() => fileRef.current?.click()} style={{ fontSize:13, color:PROC_COLORS.primary, background:'none', border:'none', fontWeight:600, padding:'8px 0', display:'flex', alignItems:'center', gap:5 }}><Plus size={14}/> Allega file</button>
          <input ref={fileRef} type="file" multiple style={{ display:'none' }} onChange={e => { setNuoviFiles(p=>[...p,...Array.from(e.target.files||[])]); e.target.value=''; }} />
        </div>

        <SectionLabel theme={PROC_COLORS}>Tag / parole chiave</SectionLabel>
        <div style={{ display:'flex', flexWrap:'wrap', gap:6, marginBottom:8 }}>
          {tags.map(t => (
            <span key={t} style={{ display:'flex', alignItems:'center', gap:4, fontSize:12, color:PROC_COLORS.primary, background:PROC_COLORS.bg, borderRadius:999, padding:'4px 6px 4px 10px', fontWeight:600 }}>
              #{t}
              <button type="button" onClick={() => setTags(p => p.filter(x => x !== t))} style={{ background:'none', border:'none', color:PROC_COLORS.primary, display:'flex', padding:2 }}><XIcon size={12} /></button>
            </span>
          ))}
        </div>
        <div style={{ display:'flex', gap:8, marginBottom:14 }}>
          <input style={{ ...procInputStyle, flex:1 }} value={tagInput} onChange={e => setTagInput(e.target.value)}
            onKeyDown={e => { if (e.key === 'Enter' || e.key === ',') { e.preventDefault(); addTag(); } }}
            placeholder="Es. caldaia, emergenza, inverno… (Invio per aggiungere)" />
          <button type="button" onClick={addTag} style={{ background:PROC_COLORS.bg, border:`1.5px solid ${PROC_COLORS.line}`, color:PROC_COLORS.primary, borderRadius:8, padding:'0 16px', fontWeight:700, fontSize:13 }}>+</button>
        </div>

        {gruppi && gruppi.length > 0 && (
          <>
            <SectionLabel theme={PROC_COLORS}>Gruppi autorizzati a vedere questa procedura</SectionLabel>
            <div style={{ fontSize:12, color:PROC_COLORS.muted, marginBottom:8 }}>Se non selezioni nessun gruppo, la procedura sarà visibile solo agli amministratori.</div>
            <Card theme={PROC_COLORS} style={{ marginBottom:14, padding:'4px 14px' }}>
              {gruppi.map((g, i) => (
                <label key={g.id} style={{ display:'flex', alignItems:'center', gap:10, padding:'10px 0', borderTop:i?`1px solid ${PROC_COLORS.line}`:'none' }}>
                  <input type="checkbox" checked={gruppiSel.has(g.id)} onChange={() => toggleGruppo(g.id)} style={{ width:18, height:18, accentColor:PROC_COLORS.primary }} />
                  <span style={{ fontSize:13.5 }}>{g.nome}</span>
                </label>
              ))}
            </Card>
          </>
        )}

        <PROC_Field label="Note"><input style={procInputStyle} value={f.note||''} onChange={set('note')} /></PROC_Field>
      </div>
      {puoScrivere && (
        <div style={{ padding:'0 16px' }}>
          {errore && <div style={{ background:'#F7DCD9', color:'#A3352A', padding:'10px 12px', borderRadius:10, fontSize:12.5, marginBottom:12 }}>{errore}</div>}
          <button onClick={handleSave} disabled={salvataggio} style={{ width:'100%', background:PROC_COLORS.primary, color:'#fff', border:'none', borderRadius:12, padding:'14px', fontWeight:700, fontSize:15, marginBottom:8, opacity:salvataggio?0.6:1 }}>{salvataggio?'Salvataggio…':'Salva procedura'}</button>
          {initial && puoEliminare && <button onClick={() => setConfermaElimina(true)} style={{ width:'100%', background:'none', border:'none', color:PROC_COLORS.danger, fontWeight:600, fontSize:13.5, padding:'8px 0 16px' }}>Elimina procedura</button>}
        </div>
      )}
      {confermaElimina && <ConfirmDelete theme={PROC_COLORS} message={`Eliminare "${initial?.titolo}"?`} onConfirm={() => { setConfermaElimina(false); onDelete(initial); }} onCancel={() => setConfermaElimina(false)} />}
    </>
  );
}

function EsportaProcedureModal({ procedure, tipologieDisponibili, gruppiMap, onClose }) {
  const [selezionate, setSelezionate] = useState(new Set()); // vuoto = tutte
  const [esportando, setEsportando] = useState(false);
  const toggle = (t) => setSelezionate(p => { const n = new Set(p); if (n.has(t)) n.delete(t); else n.add(t); return n; });

  const daEsportare = selezionate.size === 0 ? procedure : procedure.filter(p => selezionate.has(p.tipologia));

  function conferma() {
    if (!daEsportare.length) return;
    setEsportando(true);
    setTimeout(() => {
      esportaManualeProcedure(daEsportare, gruppiMap);
      setEsportando(false);
      onClose();
    }, 50); // lascia dipingere lo stato "Esportando…" prima del lavoro sincrono di jsPDF
  }

  return (
    <div style={{ position:'fixed', inset:0, background:'rgba(0,0,0,0.5)', zIndex:100, display:'flex', alignItems:'flex-end', justifyContent:'center' }} onClick={onClose}>
      <div onClick={e => e.stopPropagation()} style={{ background:'#fff', borderRadius:'18px 18px 0 0', padding:20, width:'100%', maxWidth:480, maxHeight:'80vh', overflowY:'auto' }}>
        <div style={{ fontWeight:700, fontSize:16, marginBottom:4 }}>Esporta procedure</div>
        <div style={{ fontSize:12.5, color:PROC_COLORS.muted, marginBottom:14 }}>Seleziona una o più tipologie, oppure lascia vuoto per esportarle tutte ({procedure.length}).</div>
        <div style={{ display:'flex', flexWrap:'wrap', gap:6, marginBottom:16 }}>
          {tipologieDisponibili.map(t => (
            <button key={t} onClick={() => toggle(t)}
              style={{ border:'none', borderRadius:999, padding:'7px 13px', fontSize:12.5, fontWeight:700, cursor:'pointer',
                background: selezionate.has(t) ? PROC_COLORS.primary : PROC_COLORS.bg,
                color: selezionate.has(t) ? '#fff' : PROC_COLORS.muted }}>
              {t}
            </button>
          ))}
        </div>
        <div style={{ fontSize:12.5, color:PROC_COLORS.muted, marginBottom:14 }}>{daEsportare.length} procedure verranno incluse nel PDF.</div>
        <div style={{ display:'flex', gap:10 }}>
          <button onClick={onClose} style={{ flex:1, padding:12, borderRadius:10, border:`1.5px solid ${PROC_COLORS.line}`, background:'#fff', fontWeight:600 }}>Annulla</button>
          <button onClick={conferma} disabled={esportando || !daEsportare.length} style={{ flex:1, padding:12, borderRadius:10, border:'none', background:PROC_COLORS.primary, color:'#fff', fontWeight:700, opacity:(esportando || !daEsportare.length)?0.6:1 }}>
            {esportando ? 'Esportando…' : 'Esporta PDF'}
          </button>
        </div>
      </div>
    </div>
  );
}

/* ---- Manutenzioni Ricorrenti ---- */
function RicorrentiScreen({ items, onOpen, onAdd, onHome, titolo }) {
  const lista = [...items].map(r => ({ ...r, days: r.prossimaScadenza ? daysUntil(r.prossimaScadenza) : null })).sort((a,b) => (a.days??9999)-(b.days??9999));
  return (
    <>
      <TopBar theme={PROC_COLORS} title={titolo || "Manutenzioni ricorrenti"} subtitle={`${items.length} attività`} onBack={onHome} backIcon={Home} />
      <div style={{ padding:14 }}>
        {lista.length === 0 && <Empty theme={PROC_COLORS} icon={RefreshCw} text="Nessuna manutenzione ricorrente." />}
        <div style={{ display:'flex', flexDirection:'column', gap:9 }}>
          {lista.map(r => {
            const u = r.days != null ? urgencyOf(r.days, { urgentDays:7, soonDays:30 }) : 'ok';
            return (
              <Card theme={PROC_COLORS} key={r.id} onClick={() => onOpen(r)}>
                <div style={{ display:'flex', justifyContent:'space-between', alignItems:'flex-start', gap:8 }}>
                  <div style={{ minWidth:0 }}>
                    <div style={{ fontWeight:700, fontSize:14.5, marginBottom:3 }}>{r.titolo}</div>
                    <div style={{ fontSize:12, color:PROC_COLORS.muted, marginBottom:4 }}>{r.frequenza}{r.categoria ? ' · ' + r.categoria : ''}</div>
                    {r.ultimaEsecuzione && <div style={{ fontSize:12, color:PROC_COLORS.muted }}>Ultima: {fmtDate(r.ultimaEsecuzione)}</div>}
                  </div>
                  <div style={{ textAlign:'right', flexShrink:0 }}>
                    {r.days != null ? <><Pill style={URGENCY_STYLE[u]}>{r.days < 0 ? 'Scaduta' : `${r.days} gg`}</Pill><div style={{ fontSize:11, color:PROC_COLORS.muted, marginTop:5 }}>{fmtDate(r.prossimaScadenza)}</div></> : <Pill style={{ bg:PROC_COLORS.bg, fg:PROC_COLORS.muted }}>N/D</Pill>}
                  </div>
                </div>
              </Card>
            );
          })}
        </div>
      </div>
      <PROC_FAB onClick={onAdd} />
    </>
  );
}

const CATEGORIE_RIC_BASE = ['Impianti', 'Antincendio', 'Sicurezza', 'Gas medicale', 'Ascensori', 'Mezzi', 'Generale'];

/* ---- Dettaglio di una ricorrenza: passi a checklist, esecuzioni, modifica ---- */
function RicorrenteDetail({ r, onBack, onEdit, onSalvaEsecuzioni }) {
  const { isAdmin, hasPermission } = usePermessi();
  const puoModificare = isAdmin || hasPermission('procedure.modifica');
  const ambito = !r.modulo || r.modulo === 'Generale' ? 'Generale' : `${r.modulo}${r.modulo === 'Ausili' ? ' · ' + descrizioneAmbitoAusili(r.ambito) : (r.ambito && r.ambito !== 'Tutti' ? ' · ' + r.ambito : '')}`;
  const senzaPassi = !(r.passi || '').trim();
  return (
    <>
      <TopBar theme={PROC_COLORS} title={r.titolo || 'Procedura'} subtitle={`${r.tipo === 'Stagionale' ? 'Stagionale' : 'Ricorrente'} · ${r.frequenza || ''}`} onBack={onBack} backIcon={Home} />
      <div style={{ padding:14 }}>
        <Card theme={PROC_COLORS} style={{ marginBottom:12 }}>
          <InfoRow theme={PROC_COLORS} icon={Hash} label="Ambito" value={ambito} />
          <InfoRow theme={PROC_COLORS} icon={CalendarClock} label="Ultima esecuzione" value={fmtDate(r.ultimaEsecuzione)} />
          <InfoRow theme={PROC_COLORS} icon={CalendarClock} label="Prossima scadenza" value={fmtDate(r.prossimaScadenza)} />
          {r.responsabile && <InfoRow theme={PROC_COLORS} icon={Hash} label="Responsabile" value={r.responsabile} />}
        </Card>
        {r.descrizione && <Card theme={PROC_COLORS} style={{ marginBottom:12 }}><p style={{ margin:0, fontSize:14, lineHeight:1.6 }}>{r.descrizione}</p></Card>}
        {senzaPassi
          ? <Card theme={PROC_COLORS} style={{ marginBottom:12 }}><p style={{ margin:0, fontSize:13, color:PROC_COLORS.muted }}>Nessun passo definito. Aggiungi i passi dal form di modifica per usare la checklist.</p></Card>
          : <ChecklistPassi steps={r.passi} esecuzioni={r.esecuzioni || []} onSalva={onSalvaEsecuzioni} />}
        {puoModificare && (
          <button onClick={onEdit} style={{ width:'100%', background:PROC_COLORS.primary, color:'#fff', border:'none', borderRadius:12, padding:'13px', fontWeight:700, fontSize:15, marginTop:8 }}>Modifica procedura</button>
        )}
      </div>
    </>
  );
}

// Ambito delle procedure del modulo Ausili: tipologia, piano e nucleo. Le procedure vecchie hanno solo il nucleo.
const AUSILI_TIPI = ['Carrozzina', 'Deambulatore', 'Verticalizzatore', 'Sollevatore'];
const parseAmbitoAusili = (v) => {
  const base = { tipo: 'Tutti', piano: 'Tutti', nucleo: 'Tutti' };
  if (!v || v === 'Tutti') return base;
  if (v.startsWith('ausili|')) { v.slice(7).split(';').forEach(p => { const [k, val] = p.split('='); if (k && val !== undefined) base[k] = val; }); return base; }
  return { ...base, nucleo: v };
};
const encodeAmbitoAusili = (o) => (o.tipo === 'Tutti' && o.piano === 'Tutti' && o.nucleo === 'Tutti' ? 'Tutti' : `ausili|tipo=${o.tipo};piano=${o.piano};nucleo=${o.nucleo}`);
const descrizioneAmbitoAusili = (v) => { const o = parseAmbitoAusili(v); return [o.tipo !== 'Tutti' ? o.tipo : 'Tutti gli ausili', o.piano !== 'Tutti' ? o.piano : null, o.nucleo !== 'Tutti' ? 'Nucleo ' + o.nucleo : null].filter(Boolean).join(' · '); };
const ausiliNelDAmbito = (v, ausili, camere, titolo) => {
  const gonfiaggio = /gonfi/i.test(titolo || '');
  const o = parseAmbitoAusili(v);
  const pianoDelNucleo = (n) => { const c = (camere || []).find(x => x.nucleo === n); return c ? c.piano : null; };
  return (ausili || []).filter(w => (o.tipo === 'Tutti' || w.categoria === o.tipo) && (o.nucleo === 'Tutti' || w.nucleo === o.nucleo) && (o.piano === 'Tutti' || pianoDelNucleo(w.nucleo) === o.piano) && (!gonfiaggio || w.categoria !== 'Carrozzina' || w.tipoGomma !== 'Piena'));
};
function AmbitoAusili({ ambito, setAmbito }) {
  const camereA = useSupaTable('camere', 'codice_digicom', [], []);
  const o = parseAmbitoAusili(ambito);
  const coppie = (camereA.rows || []).filter(c => c.nucleo).map(c => ({ nucleo: c.nucleo, piano: c.piano }));
  const piani = [...new Set(coppie.map(x => x.piano).filter(Boolean))];
  const nuclei = [...new Set(coppie.filter(x => o.piano === 'Tutti' || x.piano === o.piano).map(x => x.nucleo))];
  const cambia = (nuovo) => setAmbito(encodeAmbitoAusili({ ...o, ...nuovo }));
  return (
    <>
      <PROC_Field label="Tipologia"><select style={procInputStyle} value={o.tipo} onChange={e => cambia({ tipo: e.target.value })}>{['Tutti', ...AUSILI_TIPI].map(t => <option key={t} value={t}>{t === 'Tutti' ? 'Tutti gli ausili' : t}</option>)}</select></PROC_Field>
      <PROC_Field label="Piano"><select style={procInputStyle} value={o.piano} onChange={e => cambia({ piano: e.target.value, nucleo: 'Tutti' })}><option value="Tutti">Tutti i piani</option>{piani.map(p => <option key={p} value={p}>{p}</option>)}</select></PROC_Field>
      <PROC_Field label="Nucleo"><select style={procInputStyle} value={o.nucleo} onChange={e => { const n = e.target.value; if (n === 'Tutti') { cambia({ nucleo: 'Tutti' }); return; } const p = coppie.find(x => x.nucleo === n)?.piano; cambia({ nucleo: n, piano: p || o.piano }); }}><option value="Tutti">Tutti i nuclei</option>{nuclei.map(n => <option key={n} value={n}>{n}</option>)}</select></PROC_Field>
    </>
  );
}

// Selettore dei mezzi per l'ambito: carica i veicoli solo quando serve (evita un secondo collegamento alla stessa tabella).
function AmbitoMezzi({ ambito, setAmbito }) {
  const veicoliT = useSupaTable('vehicles', 'id', [], []);
  return (
    <PROC_Field label="Ambito (mezzi)"><select style={procInputStyle} value={ambito} onChange={e => setAmbito(e.target.value)}>
      <option value="Tutti">Tutti i mezzi</option>
      {(veicoliT.rows || []).map(v => <option key={'mezzo:' + v.id} value={'mezzo:' + v.id}>{v.targa}{v.marca ? ` · ${v.marca} ${v.modello || ''}` : ''}</option>)}
    </select></PROC_Field>
  );
}

function RicorrenteForm({ initial, onSave, onCancel, onDelete, tipoIniziale, categorieDisponibili }) {
  const { isAdmin, puoEliminare } = usePermessi();
  const puoScrivere = isAdmin;
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(() => initial || { id:uid(), titolo:'', categoria:'', frequenza:'Mensile', descrizione:'', ultimaEsecuzione:'', prossimaScadenza:'', responsabile:'', note:'' });
  // Giorni della settimana selezionati (0=Dom, 1=Lun … 6=Sab).
  // Visibili solo per frequenze giornaliere o settimanali.
  const [giorni, setGiorni] = useState(() => new Set(initial?.giorni || []));
  // Modulo di origine e ambito: per gli ausili l'ambito e' il nucleo (o "Tutti").
  const [modulo, setModulo] = useState(initial?.modulo || (initial ? 'Struttura' : 'Generale'));
  // Tipo: Ordinaria (ricorrenze classiche) oppure Stagionale (cambio di stagione: semestrale o annuale).
  const [tipo, setTipo] = useState(initial?.tipo || tipoIniziale || 'Ordinaria');
  const [passi, setPassi] = useState(initial?.passi || '');
  // Categorie: di base + quelle gia' usate nelle ricorrenze + quelle aggiunte ora.
  const [nuovaCategoria, setNuovaCategoria] = useState(false);
  const [categorieLocali, setCategorieLocali] = useState([]);
  const tutteCategorie = [...new Set([...CATEGORIE_RIC_BASE, ...(categorieDisponibili || []), ...categorieLocali, ...(f.categoria ? [f.categoria] : [])])].filter(Boolean).sort();
  const [ambito, setAmbito] = useState(initial?.ambito || 'Tutti');
  // Piani e nuclei della struttura: letti dalle camere (stessa sorgente della scheda Camere).
  const camereT = useSupaTable('camere', 'codice_digicom', [], []);
  const pianiCamere = [...new Set((camereT.rows || []).map(c => c.piano).filter(Boolean))].sort();
  const nucleiCamere = [...new Set((camereT.rows || []).map(c => c.nucleo).filter(Boolean))].sort();

  const mostraGiorni = ['Giornaliera','Settimanale','Ogni 2 settimane','Ogni 3 settimane'].includes(f.frequenza);
  const GIORNI_LABEL = ['D','L','M','M','G','V','S'];
  const GIORNI_NOME  = ['Dom','Lun','Mar','Mer','Gio','Ven','Sab'];

  const toggleGiorno = (i) => setGiorni(prev => {
    const n = new Set(prev);
    if (n.has(i)) n.delete(i); else n.add(i);
    return n;
  });

  const set = (k) => (e) => {
    const v = e.target.value;
    setF(prev => {
      const n = { ...prev, [k]: v };
      if (k === 'ultimaEsecuzione' && v) n.prossimaScadenza = calcProssima(v, n.frequenza, giorni, n.modulo);
      if (k === 'frequenza' && prev.ultimaEsecuzione) n.prossimaScadenza = calcProssima(prev.ultimaEsecuzione, v, giorni, n.modulo);
      return n;
    });
  };

  function segnaOggi() {
    const oggi = todayISO();
    setF(prev => ({ ...prev, ultimaEsecuzione:oggi, prossimaScadenza:calcProssima(oggi, prev.frequenza, giorni, prev.modulo) }));
  }

  function handleSave() {
    const modEff = (isTagliando({ tipo }) || tipo === 'Lavaggio') ? 'Mezzi' : modulo;
    const record = { ...f, giorni: [...giorni], modulo: modEff, tipo, passi, ambito: (!isTagliando({ tipo }) && tipo !== 'Lavaggio' && (modEff === 'Ausili' || modEff === 'Struttura' || modEff === 'Mezzi')) ? ambito : 'Tutti' };
    onSave(record);
  }

  return (
    <>
      <TopBar theme={PROC_COLORS} title={initial ? 'Modifica ricorrente' : 'Nuova ricorrente'} onBack={onCancel} />
      <div style={{ padding:16, pointerEvents:puoScrivere?'auto':'none', opacity:puoScrivere?1:0.65 }}>
        <PROC_Field label="Titolo *"><input style={procInputStyle} value={f.titolo} onChange={set('titolo')} placeholder="Es. Cambio bombole Sapio" /></PROC_Field>
        <PROC_Field label="Categoria">
          {!nuovaCategoria ? (
            <select style={procInputStyle} value={f.categoria || ''} onChange={e => { if (e.target.value === '__nuova__') { setNuovaCategoria(true); setF(p => ({ ...p, categoria: '' })); } else setF(p => ({ ...p, categoria: e.target.value })); }}>
              <option value="">— nessuna —</option>
              {tutteCategorie.map(c => <option key={c} value={c}>{c}</option>)}
              <option value="__nuova__">➕ Aggiungi nuova categoria…</option>
            </select>
          ) : (
            <div style={{ display:'flex', gap:8, alignItems:'center' }}>
              <input autoFocus style={{ ...procInputStyle, flex:1 }} value={f.categoria || ''} onChange={set('categoria')} placeholder="Nome nuova categoria…" />
              <button type="button" onClick={() => { const c = (f.categoria || '').trim(); if (c) setCategorieLocali(p => [...p, c]); else setF(p => ({ ...p, categoria: '' })); setNuovaCategoria(false); }} style={{ background:PROC_COLORS.primary, color:'#fff', border:'none', borderRadius:8, padding:'10px 14px', fontWeight:700, fontSize:13 }}>OK</button>
            </div>
          )}
        </PROC_Field>
        <PROC_Field label="Frequenza"><select style={procInputStyle} value={tipo === 'Lavaggio' && !['Trimestrale','Quadrimestrale','Semestrale'].includes(f.frequenza) ? 'Trimestrale' : f.frequenza} onChange={set('frequenza')}>{(tipo === 'Stagionale' ? ['Semestrale','Annuale'] : tipo === 'Lavaggio' ? ['Trimestrale','Quadrimestrale','Semestrale'] : PROC_FREQUENZE).map(fr => <option key={fr}>{fr}</option>)}</select></PROC_Field>

        {mostraGiorni && (
          <div style={{ marginBottom:14 }}>
            <div style={{ fontSize:12, fontWeight:600, color:PROC_COLORS.muted, textTransform:'uppercase', letterSpacing:'0.04em', marginBottom:8 }}>
              Giorni della settimana
            </div>
            <div style={{ display:'flex', gap:8 }}>
              {GIORNI_LABEL.map((lbl, i) => (
                <button key={i} type="button" onClick={() => toggleGiorno(i)}
                  title={GIORNI_NOME[i]}
                  style={{
                    width:38, height:38, borderRadius:999, border:'none', fontWeight:700, fontSize:13,
                    background: giorni.has(i) ? PROC_COLORS.primary : PROC_COLORS.bg,
                    color: giorni.has(i) ? '#fff' : PROC_COLORS.muted,
                    cursor:'pointer',
                    // Domenica in rosso se non selezionata
                    outline: i === 0 ? `2px solid ${PROC_COLORS.danger}22` : 'none',
                  }}>
                  {lbl}
                </button>
              ))}
            </div>
            {giorni.size === 0 && <div style={{ fontSize:11.5, color:PROC_COLORS.muted, marginTop:6 }}>Nessun giorno selezionato: l'attività apparirà ogni giorno.</div>}
          </div>
        )}

        <PROC_Field label="Tipo"><select style={procInputStyle} value={tipo} onChange={e => { const t = e.target.value; setTipo(t); if (t === 'Stagionale' && !['Semestrale','Annuale'].includes(f.frequenza)) setF(p => ({ ...p, frequenza: 'Semestrale' })); if (t === 'Tagliando ordinario') setF(p => ({ ...p, frequenza: 'Annuale' })); if (t === 'Tagliandino interno') setF(p => ({ ...p, frequenza: 'Trimestrale' })); }}>{['Ordinaria','Stagionale','Tagliandino interno','Lavaggio'].map(t => <option key={t}>{t}</option>)}</select></PROC_Field>
        <PROC_Field label="Modulo"><select style={procInputStyle} value={modulo} onChange={e => { setModulo(e.target.value); setAmbito('Tutti'); }}>{['Generale','Struttura','Mezzi','Ausili'].map(m => <option key={m}>{m}</option>)}</select></PROC_Field>
        {modulo === 'Ausili' && <AmbitoAusili ambito={ambito} setAmbito={setAmbito} />}
        {modulo === 'Mezzi' && !isTagliando({ tipo }) && tipo !== 'Lavaggio' && <AmbitoMezzi ambito={ambito} setAmbito={setAmbito} />}
        {modulo === 'Struttura' && (
          <PROC_Field label="Ambito (struttura)"><select style={procInputStyle} value={ambito} onChange={e => setAmbito(e.target.value)}>
            <option value="Tutti">Tutta la struttura</option>
            {pianiCamere.map(p => <option key={'piano:' + p} value={'piano:' + p}>Piano {p}</option>)}
            {nucleiCamere.map(n => <option key={'nucleo:' + n} value={'nucleo:' + n}>Nucleo {n}</option>)}
          </select></PROC_Field>
        )}
        <PROC_Field label="Descrizione"><textarea style={{ ...procInputStyle, minHeight:70, resize:'vertical' }} value={f.descrizione||''} onChange={set('descrizione')} /></PROC_Field>
        <PROC_Field label="Passi (uno per riga)"><textarea style={{ ...procInputStyle, minHeight:110, resize:'vertical' }} value={passi} onChange={e => setPassi(e.target.value)} placeholder={'1. Chiudere la valvola\n2. Aprire lo scarico\n3. Verificare la pressione'} /></PROC_Field>
        <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:12 }}>
          <PROC_Field label="Ultima esecuzione"><input type="date" style={procInputStyle} value={f.ultimaEsecuzione||''} onChange={set('ultimaEsecuzione')} /></PROC_Field>
          <PROC_Field label="Prossima scadenza"><input type="date" style={procInputStyle} value={f.prossimaScadenza||''} onChange={set('prossimaScadenza')} /></PROC_Field>
        </div>
        <button type="button" onClick={segnaOggi} style={{ width:'100%', background:PROC_COLORS.bg, border:`1.5px solid ${PROC_COLORS.line}`, borderRadius:10, padding:'11px', fontWeight:700, fontSize:13.5, color:PROC_COLORS.primary, marginBottom:14, display:'flex', alignItems:'center', justifyContent:'center', gap:7 }}>
          <Check size={15} /> Segna come eseguita oggi
        </button>
        <PROC_Field label="Responsabile"><input style={procInputStyle} value={f.responsabile||''} onChange={set('responsabile')} /></PROC_Field>
        <PROC_Field label="Note"><input style={procInputStyle} value={f.note||''} onChange={set('note')} /></PROC_Field>
      </div>
      {puoScrivere && (
        <div style={{ padding:'0 16px' }}>
          <button onClick={handleSave} style={{ width:'100%', background:PROC_COLORS.primary, color:'#fff', border:'none', borderRadius:12, padding:'14px', fontWeight:700, fontSize:15, marginBottom:8 }}>Salva</button>
          {initial && puoEliminare && <button onClick={() => setConfermaElimina(true)} style={{ width:'100%', background:'none', border:'none', color:PROC_COLORS.danger, fontWeight:600, fontSize:13.5, padding:'8px 0 16px' }}>Elimina</button>}
        </div>
      )}
      {confermaElimina && <ConfirmDelete theme={PROC_COLORS} message={`Eliminare "${initial?.titolo}"?`} onConfirm={() => { setConfermaElimina(false); onDelete(initial); }} onCancel={() => setConfermaElimina(false)} />}
    </>
  );
}

/* ---- Armadi ---- */
/* ---- Magazzino (ex "Armadi" di Procedure: stessa tabella "armadi", nuovo modulo) ---- */
const MAGAZZINO_COLORS = {
  primary: '#3B5169', primaryDeep: '#243746',
  bg: '#EDF0F3', surface: '#FFFFFF', line: '#D6DEE5',
  ink: '#1B242C', muted: '#6E7C89', danger: '#C0392B', ok: '#27AE60',
};
const MAGAZZINO_TIPI = ['Elettrico','Idraulico','Medicale','Attrezzature','DPI','Documenti','Generale'];
const CONTENUTO_TIPOLOGIE_BASE = ['Attrezzi','Consumabili','Dispositivi','Documentazione','Materiali','Nastri','Ricambi','Altro'];
const MAGAZZINO_MODULO_PERMESSO = 'magazzino.visualizza';
const MAGAZZINO_MODIFICA_PERMESSO = 'magazzino.modifica';
const magInputStyle = procInputStyle;

function magHaScortaBassa(armadio) {
  return (armadio.contenuto || []).some(r => r.soglia_minima !== '' && r.soglia_minima != null && Number(r.quantita) <= Number(r.soglia_minima));
}

function MagazzinoScreen({ armadi, reparti, onOpen, onAdd, onHome, puoScrivere }) {
  const [q, setQ] = useState('');
  const [filtroPiano, setFiltroPiano] = useState('');
  const [filtroBassa, setFiltroBassa] = useState(false);

  // Piani: stessa lista di STR_PIANI_REPARTO filtrata a quelli che hanno almeno un reparto
  // registrato. Stessa sorgente del modulo Struttura, nessuna lista parallela.
  const pianiConReparti = useMemo(() =>
    STR_PIANI_REPARTO.filter(p => (reparti||[]).some(r => r.piano === p)),
  [reparti]);

  const filtered = useMemo(() => {
    let list = armadi;
    if (filtroPiano) list = list.filter(a => a.piano === filtroPiano);
    if (filtroBassa) list = list.filter(magHaScortaBassa);
    if (q.trim()) {
      const qLow = q.trim().toLowerCase();
      list = list.filter(a => {
        const base = `${a.numero||''} ${a.posizione||''} ${a.tipologia||''} ${a.note||''} ${a.macrogruppo||''}`.toLowerCase();
        const contenuto = (a.contenuto||[]).map(r => `${r.elemento||''}`).join(' ').toLowerCase();
        return base.includes(qLow) || contenuto.includes(qLow);
      });
    }
    return list;
  }, [armadi, filtroPiano, filtroBassa, q]);

  const totaleBasse = armadi.filter(magHaScortaBassa).length;
  const chipStyle = (attivo) => ({
    border: 'none', borderRadius: 999, padding: '5px 13px', fontSize: 12, fontWeight: 700,
    cursor: 'pointer', whiteSpace: 'nowrap', flexShrink: 0,
    background: attivo ? MAGAZZINO_COLORS.primary : MAGAZZINO_COLORS.bg,
    color: attivo ? '#fff' : MAGAZZINO_COLORS.muted,
  });

  return (
    <>
      <TopBar theme={MAGAZZINO_COLORS} title="Magazzino" subtitle={`${armadi.length} armadi`} onBack={onHome} backIcon={Home} />

      {pianiConReparti.length > 0 && (
        <div style={{ borderBottom: `1px solid ${MAGAZZINO_COLORS.line}`, background: MAGAZZINO_COLORS.surface }}>
          <div style={{ display: 'flex', gap: 6, overflowX: 'auto', padding: '8px 14px 10px' }}>
            <button onClick={() => setFiltroPiano('')} style={chipStyle(!filtroPiano)}>Tutti</button>
            {pianiConReparti.map(p => (
              <button key={p} onClick={() => setFiltroPiano(filtroPiano === p ? '' : p)} style={chipStyle(filtroPiano === p)}>{p}</button>
            ))}
          </div>
        </div>
      )}

      <div style={{ padding: 14 }}>
        <input placeholder="Cerca armadio, contenuto, posizione, note…" style={{ ...magInputStyle, marginBottom: 10 }} value={q} onChange={e => setQ(e.target.value)} />
        {totaleBasse > 0 && (
          <button onClick={() => setFiltroBassa(v => !v)} style={{ display: 'flex', alignItems: 'center', gap: 7, background: filtroBassa ? '#F7DCD9' : MAGAZZINO_COLORS.bg, color: filtroBassa ? '#A3352A' : MAGAZZINO_COLORS.muted, border: `1.5px solid ${filtroBassa ? '#F7DCD9' : MAGAZZINO_COLORS.line}`, borderRadius: 999, padding: '5px 13px', fontSize: 12.5, fontWeight: 700, marginBottom: 12, cursor: 'pointer' }}>
            ⚠️ Scorta bassa ({totaleBasse})
            {filtroBassa && <span style={{ fontSize: 11 }}>× rimuovi filtro</span>}
          </button>
        )}
        {filtered.length === 0 && <Empty theme={MAGAZZINO_COLORS} icon={Package} text={filtroBassa ? 'Nessun armadio con scorta bassa.' : 'Nessun armadio registrato.'} />}
        <div style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
          {filtered.map(a => {
            const scortaBassa = magHaScortaBassa(a);
            return (
              <Card theme={MAGAZZINO_COLORS} key={a.id} onClick={() => onOpen(a)}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 8 }}>
                  <div style={{ minWidth: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 14.5, marginBottom: 3 }}>Armadio {a.numero}</div>
                    {a.macrogruppo && <div style={{ fontSize: 13, fontWeight: 700, color: MAGAZZINO_COLORS.primary, marginBottom: 2 }}>{a.macrogruppo}</div>}
                    <div style={{ fontSize: 12, color: MAGAZZINO_COLORS.muted }}>{a.posizione || '— posizione non impostata —'}</div>
                    {a.contenuto?.length > 0 && <div style={{ fontSize: 11.5, color: MAGAZZINO_COLORS.muted, marginTop: 4 }}>{a.contenuto.length} {a.contenuto.length === 1 ? 'voce' : 'voci'}</div>}
                  </div>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 5, alignItems: 'flex-end', flexShrink: 0 }}>
                    <Pill style={{ bg: MAGAZZINO_COLORS.bg, fg: MAGAZZINO_COLORS.primary }}>{a.tipologia || 'Generale'}</Pill>
                    {scortaBassa && <Pill style={{ bg: '#F7DCD9', fg: '#A3352A' }}>⚠️ Scorta bassa</Pill>}
                  </div>
                </div>
              </Card>
            );
          })}
        </div>
      </div>
      {puoScrivere && <PROC_FAB onClick={onAdd} />}
    </>
  );
}

function MagazzinoDetail({ armadio, onBack, onEdit, puoScrivere }) {
  const [zoom, setZoom] = useState(null);
  const righeConBassa = (armadio.contenuto || []).filter(r => r.soglia_minima !== '' && r.soglia_minima != null && Number(r.quantita) <= Number(r.soglia_minima));

  return (
    <>
      <TopBar theme={MAGAZZINO_COLORS} title={`Armadio ${armadio.numero}`} subtitle={armadio.tipologia || armadio.posizione} onBack={onBack} />
      <div style={{ padding: 14 }}>
        {armadio.macrogruppo && (
          <div style={{ fontSize: 22, fontWeight: 800, color: MAGAZZINO_COLORS.primary, marginBottom: 10, letterSpacing: '-0.02em', lineHeight: 1.2 }}>
            {armadio.macrogruppo}
          </div>
        )}
        {righeConBassa.length > 0 && (
          <div style={{ background: '#F7DCD9', color: '#A3352A', borderRadius: 10, padding: '10px 14px', marginBottom: 12, fontSize: 13, fontWeight: 600 }}>
            ⚠️ Scorta bassa su {righeConBassa.length} {righeConBassa.length === 1 ? 'elemento' : 'elementi'}: {righeConBassa.map(r => r.elemento).join(', ')}
          </div>
        )}
        <Card theme={MAGAZZINO_COLORS} style={{ marginBottom: 12 }}>
          <InfoRow theme={MAGAZZINO_COLORS} icon={MapPin} label="Posizione" value={armadio.posizione || '—'} />
          <InfoRow theme={MAGAZZINO_COLORS} icon={Hash} label="Tipologia" value={armadio.tipologia || '—'} />
        </Card>



        {armadio.contenuto?.length > 0 && (
          <>
            <SectionLabel theme={MAGAZZINO_COLORS}>Contenuto</SectionLabel>
            <Card theme={MAGAZZINO_COLORS} style={{ marginBottom: 12 }}>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr auto auto auto', gap: '6px 12px', fontSize: 11.5, fontWeight: 700, color: MAGAZZINO_COLORS.muted, paddingBottom: 8, borderBottom: `1px solid ${MAGAZZINO_COLORS.line}`, marginBottom: 4 }}>
                <span>Elemento</span><span style={{ textAlign: 'right' }}>Qtà</span><span>U.M.</span><span style={{ textAlign: 'right' }}>Min.</span>
              </div>
              {armadio.contenuto.map((r, i) => {
                const bassa = r.soglia_minima !== '' && r.soglia_minima != null && Number(r.quantita) <= Number(r.soglia_minima);
                return (
                  <div key={i} style={{ display: 'grid', gridTemplateColumns: '1fr auto auto auto', gap: '4px 12px', fontSize: 13.5, padding: '7px 0', borderTop: i ? `1px solid ${MAGAZZINO_COLORS.line}` : 'none', alignItems: 'center' }}>
                    <span style={{ fontWeight: bassa ? 700 : 400 }}>{r.elemento}{bassa && <span style={{ marginLeft: 6, fontSize: 10, fontWeight: 700, color: MAGAZZINO_COLORS.danger, background: '#F7DCD9', borderRadius: 4, padding: '1px 5px' }}>!</span>}</span>
                    <span style={{ textAlign: 'right', fontWeight: 700, color: bassa ? MAGAZZINO_COLORS.danger : MAGAZZINO_COLORS.ink }}>{r.quantita}</span>
                    <span style={{ color: MAGAZZINO_COLORS.muted }}>{r.unita}</span>
                    <span style={{ textAlign: 'right', fontSize: 11.5, color: MAGAZZINO_COLORS.muted }}>{r.soglia_minima ?? '—'}</span>
                  </div>
                );
              })}
            </Card>
          </>
        )}

        {armadio.contenuto?.length === 0 && (
          <div style={{ textAlign: 'center', color: MAGAZZINO_COLORS.muted, fontSize: 13, padding: '16px 0' }}>Nessun contenuto registrato.</div>
        )}

        {armadio.note && (<><SectionLabel theme={MAGAZZINO_COLORS}>Note</SectionLabel><Card theme={MAGAZZINO_COLORS} style={{ marginBottom: 12 }}><p style={{ margin: 0, fontSize: 13.5, color: MAGAZZINO_COLORS.muted }}>{armadio.note}</p></Card></>)}

        {/* Pulsante Modifica prominente in fondo — permette di aggiungere nuovo contenuto */}
        {puoScrivere && (
          <button onClick={onEdit} style={{ width: '100%', background: MAGAZZINO_COLORS.primary, color: '#fff', border: 'none', borderRadius: 12, padding: '14px', fontWeight: 700, fontSize: 15, marginTop: 8, marginBottom: 16, display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 8 }}>
            ✏️ Modifica armadio / Aggiungi contenuto
          </button>
        )}
      </div>
      {zoom && (<div onClick={() => setZoom(null)} style={{ position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.9)', zIndex: 100, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 20 }}><img src={zoom} alt="" style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain', borderRadius: 6 }} /></div>)}
    </>
  );
}

function MagazzinoForm({ initial, camere, reparti, armadi, onSave, onCancel, onDelete, puoScrivere, puoEliminare }) {
  const [confermaElimina, setConfermaElimina] = useState(false);
  const [f, setF] = useState(initial || { id:uid(), numero:'', posizione:'', tipologia:'Generale', note:'', macrogruppo:'' });
  const [righe, setRighe] = useState(initial?.contenuto || []);
  // Cascata Piano → Tipologia (categoria reparto) → Zona (reparto.nome)
  // Stessa gerarchia della scheda Reparti del modulo Struttura:
  // STR_PIANI_REPARTO per i piani, r.categoria per la tipologia, r.nome per la zona.
  const [pianoSel, setPianoSel] = useState(initial?.piano || '');
  const [categoriaSel, setCategoriaSel] = useState(initial?.categoria_reparto || '');
  const [zonaCodice, setZonaCodice] = useState(initial?.zona_codice || '');
  const [posizioneLibera, setPosizioneLibera] = useState(initial?.posizione_libera || '');
  const [macrogruppo, setMacrogruppo] = useState(initial?.macrogruppo || '');

  const [salvataggio, setSalvataggio] = useState(false);
  const [errore, setErrore] = useState('');
  // Tipologie per le righe di contenuto: base + estratte da tutti gli armadi + aggiunte in sessione.
  // Persistenza senza modifiche DB: le tipologie esistono già nel campo JSONB "contenuto".
  const [tipologieLocali, setTipologieLocali] = useState([]);
  const [nuovaTipologiaRiga, setNuovaTipologiaRiga] = useState(null); // indice riga | null
  const tutteTipologieContenuto = useMemo(() => {
    const daDati = (armadi||[]).flatMap(a => (a.contenuto||[]).map(r => r.tipologia)).filter(Boolean);
    return [...new Set([...CONTENUTO_TIPOLOGIE_BASE, ...daDati, ...tipologieLocali])].sort();
  }, [armadi, tipologieLocali]);
  // Tipologie generali dell'armadio: distinte da macrogruppo e dalle tipologie del contenuto.
  // Stessa strategia di persistenza: estratte dal campo tipologia degli armadi esistenti.
  const [nuovaArmadiTipologia, setNuovaArmadiTipologia] = useState(false);
  const [tipologieArmadiLocali, setTipologieArmadiLocali] = useState([]);
  const tutteTipologieArmadio = useMemo(() => {
    const daDati = (armadi||[]).map(a => a.tipologia).filter(Boolean);
    return [...new Set([...MAGAZZINO_TIPI, ...daDati, ...tipologieArmadiLocali])].sort();
  }, [armadi, tipologieArmadiLocali]);
  const set = (k) => (e) => setF(prev => ({ ...prev, [k]:e.target.value }));
  const setR = (i, campo, val) => setRighe(p => p.map((r,idx) => idx===i ? { ...r, [campo]:val } : r));

  // Piani: STR_PIANI_REPARTO filtrati a quelli che hanno almeno un reparto registrato.
  const pianiDisponibili = useMemo(() =>
    STR_PIANI_REPARTO.filter(p => (reparti||[]).some(r => r.piano === p)),
  [reparti]);
  // Categorie disponibili per il piano selezionato.
  const categoriePerPiano = useMemo(() =>
    !pianoSel ? [] : [...new Set((reparti||[]).filter(r => r.piano === pianoSel).map(r => r.categoria).filter(Boolean))].sort(),
  [reparti, pianoSel]);
  // Zone (reparti) per piano + categoria.
  const zonePerCategoria = useMemo(() =>
    !pianoSel || !categoriaSel ? [] : (reparti||[]).filter(r => r.piano === pianoSel && r.categoria === categoriaSel).sort((a,b) => a.nome.localeCompare(b.nome)),
  [reparti, pianoSel, categoriaSel]);

  // Resetta i livelli dipendenti solo quando l'utente cambia attivamente
  // la selezione superiore — NON al primo mount.
  // Due ref SEPARATI: con un singolo ref condiviso il primo effect lo imposta a
  // false e il secondo lo trova già false, azzerando zonaCodice anche al primo
  // mount (bug: perdita di Zona/Reparto alla riapertura in modifica).
  const pianoFirstRun = useRef(true);
  const categoriaFirstRun = useRef(true);
  useEffect(() => {
    if (pianoFirstRun.current) { pianoFirstRun.current = false; return; }
    setCategoriaSel('');
    setZonaCodice('');
  }, [pianoSel]);
  useEffect(() => {
    if (categoriaFirstRun.current) { categoriaFirstRun.current = false; return; }
    setZonaCodice('');
  }, [categoriaSel]);

  // Ricostruisce la stringa posizione leggibile ad ogni variazione.
  useEffect(() => {
    const zonaNome = zonePerCategoria.find(r => r.codice === zonaCodice)?.nome || '';
    const pos = [pianoSel, categoriaSel, zonaNome, posizioneLibera].filter(Boolean).join(' · ');
    if (pos) setF(prev => ({ ...prev, posizione: pos }));
  }, [pianoSel, categoriaSel, zonaCodice, posizioneLibera, zonePerCategoria]);

  async function handleSave() {
    if (!f.numero.trim()) { setErrore('Il numero armadio è obbligatorio.'); return; }
    setSalvataggio(true); setErrore('');
    try {
      const zonaNome = zonePerCategoria.find(r => r.codice === zonaCodice)?.nome || '';
      const record = {
        ...f,
        contenuto: righe,
        piano: pianoSel,
        categoria_reparto: categoriaSel,
        zona_codice: zonaCodice,
        posizione_libera: posizioneLibera,
        posizione: [pianoSel, categoriaSel, zonaNome, posizioneLibera].filter(Boolean).join(' · '),
        macrogruppo: macrogruppo.trim(),
      };
      onSave(record);
    } catch (e) { setErrore('Errore: ' + e.message); setSalvataggio(false); }
  }






  return (
    <>
      <TopBar theme={MAGAZZINO_COLORS} title={initial ? 'Modifica armadio' : 'Nuovo armadio'} onBack={onCancel} />
      <div style={{ padding:16, pointerEvents:puoScrivere?'auto':'none', opacity:puoScrivere?1:0.65 }}>
        <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:12 }}>
          <PROC_Field label="Numero *"><input style={magInputStyle} value={f.numero} onChange={set('numero')} placeholder="Es. A01" /></PROC_Field>
          <PROC_Field label="Tipologia armadio">
            {!nuovaArmadiTipologia ? (
              <select style={magInputStyle} value={f.tipologia} onChange={e => {
                if (e.target.value === '__nuova__') { setNuovaArmadiTipologia(true); setF(p => ({ ...p, tipologia: '' })); }
                else setF(p => ({ ...p, tipologia: e.target.value }));
              }}>
                <option value="">— tipo —</option>
                {tutteTipologieArmadio.map(t => <option key={t} value={t}>{t}</option>)}
                <option value="__nuova__">➕ Aggiungi nuova…</option>
              </select>
            ) : (
              <div style={{ display:'flex', gap:6, alignItems:'center' }}>
                <input autoFocus style={{ ...magInputStyle, flex:1 }} value={f.tipologia} onChange={set('tipologia')} placeholder="Nuova tipologia armadio…" />
                <button type="button" onClick={() => {
                  const t = f.tipologia.trim();
                  if (t && !tutteTipologieArmadio.includes(t)) setTipologieArmadiLocali(p => [...p, t]);
                  setNuovaArmadiTipologia(false);
                }} style={{ background:MAGAZZINO_COLORS.primary, color:'#fff', border:'none', borderRadius:8, padding:'10px 12px', fontWeight:700, fontSize:13, flexShrink:0 }}>OK</button>
              </div>
            )}
          </PROC_Field>
        </div>

        <PROC_Field label="Macrogruppo">
          <input list="macrogruppi-list" style={magInputStyle} value={macrogruppo} onChange={e => setMacrogruppo(e.target.value)} placeholder="Es. Sollevatori, DPI, Cancelleria…" />
          <datalist id="macrogruppi-list">
            {[...new Set((armadi||[]).map(a => a.macrogruppo).filter(Boolean))].sort().map(m => <option key={m} value={m} />)}
          </datalist>
        </PROC_Field>

        {/* Posizione a cascata: Piano → Tipologia di spazio → Zona/Reparto.
            Stessa gerarchia e sorgente dati (STR_PIANI_REPARTO + reparti.categoria + reparti.nome)
            già usata dalla scheda Reparti del modulo Struttura. */}
        <div style={{ background:MAGAZZINO_COLORS.bg, borderRadius:12, padding:'12px 14px', marginBottom:14, border:`1px solid ${MAGAZZINO_COLORS.line}` }}>
          <div style={{ fontSize:12, fontWeight:700, color:MAGAZZINO_COLORS.muted, textTransform:'uppercase', letterSpacing:'0.04em', marginBottom:10 }}>Posizione armadio</div>

          <PROC_Field label="Piano">
            <select style={magInputStyle} value={pianoSel} onChange={e => setPianoSel(e.target.value)}>
              <option value="">— seleziona piano —</option>
              {pianiDisponibili.map(p => <option key={p} value={p}>{p}</option>)}
            </select>
          </PROC_Field>

          {pianoSel && (
            <PROC_Field label="Tipologia di spazio">
              <select style={magInputStyle} value={categoriaSel} onChange={e => setCategoriaSel(e.target.value)} disabled={categoriePerPiano.length === 0}>
                <option value="">{categoriePerPiano.length === 0 ? '— nessuna tipologia per questo piano —' : '— seleziona tipologia —'}</option>
                {categoriePerPiano.map(c => <option key={c} value={c}>{c}</option>)}
              </select>
            </PROC_Field>
          )}

          {pianoSel && categoriaSel && (
            <PROC_Field label="Zona / Reparto">
              <select style={magInputStyle} value={zonaCodice} onChange={e => setZonaCodice(e.target.value)} disabled={zonePerCategoria.length === 0}>
                <option value="">{zonePerCategoria.length === 0 ? '— nessuna zona per questa tipologia —' : '— seleziona zona/reparto —'}</option>
                {zonePerCategoria.map(r => <option key={r.codice} value={r.codice}>{r.nome}</option>)}
              </select>
            </PROC_Field>
          )}

          <PROC_Field label="Posizione specifica (facoltativa)">
            <input style={magInputStyle} value={posizioneLibera} onChange={e => setPosizioneLibera(e.target.value)} placeholder="Es. Scaffale 2, ripiano superiore, Armadio 4A" />
          </PROC_Field>
          {f.posizione && <div style={{ fontSize:12.5, color:MAGAZZINO_COLORS.primary, fontWeight:600, marginTop:6 }}>✓ {f.posizione}</div>}
        </div>



        <SectionLabel theme={MAGAZZINO_COLORS}>Contenuto</SectionLabel>
        {righe.length > 0 && (
          <div style={{ marginBottom:8 }}>
            {righe.map((r, i) => (
              <div key={i} style={{ border:`1px solid ${MAGAZZINO_COLORS.line}`, borderRadius:10, padding:'10px 10px 8px', marginBottom:8 }}>
                {/* Riga 1: Tipologia elemento */}
                {nuovaTipologiaRiga === i ? (
                  <div style={{ display:'flex', gap:6, marginBottom:8 }}>
                    <input
                      autoFocus
                      style={{ ...magInputStyle, flex:1, padding:'7px 10px', fontSize:13 }}
                      value={r.tipologia || ''}
                      onChange={e => setR(i, 'tipologia', e.target.value)}
                      placeholder="Nome nuova tipologia…"
                    />
                    <button type="button" onClick={() => {
                      const t = (r.tipologia || '').trim();
                      if (t && !tutteTipologieContenuto.includes(t)) setTipologieLocali(p => [...p, t]);
                      setNuovaTipologiaRiga(null);
                    }} style={{ background:MAGAZZINO_COLORS.primary, color:'#fff', border:'none', borderRadius:8, padding:'7px 12px', fontWeight:700, fontSize:13, flexShrink:0 }}>OK</button>
                    <button type="button" onClick={() => { setR(i,'tipologia',''); setNuovaTipologiaRiga(null); }}
                      style={{ background:'none', border:`1px solid ${MAGAZZINO_COLORS.line}`, borderRadius:8, padding:'7px 10px', fontSize:13, color:MAGAZZINO_COLORS.muted, flexShrink:0 }}>✕</button>
                  </div>
                ) : (
                  <select
                    style={{ ...magInputStyle, padding:'7px 10px', fontSize:13, marginBottom:8 }}
                    value={r.tipologia || ''}
                    onChange={e => {
                      if (e.target.value === '__nuova__') { setR(i,'tipologia',''); setNuovaTipologiaRiga(i); }
                      else setR(i, 'tipologia', e.target.value);
                    }}>
                    <option value="">— tipo elemento (facoltativo) —</option>
                    {tutteTipologieContenuto.map(t => <option key={t} value={t}>{t}</option>)}
                    <option value="__nuova__">➕ Aggiungi nuova tipologia…</option>
                  </select>
                )}
                {/* Riga 2: Elemento, Qtà, Unità, Soglia, Rimuovi */}
                <div style={{ display:'grid', gridTemplateColumns:'1fr 60px 70px 70px 36px', gap:6 }}>
                  <input style={{ ...magInputStyle, padding:'7px 10px', fontSize:13 }} value={r.elemento} onChange={e => setR(i,'elemento',e.target.value)} placeholder="Es. Fusibili 16A" />
                  <input type="number" min="0" style={{ ...magInputStyle, padding:'7px 8px', fontSize:13 }} value={r.quantita} onChange={e => setR(i,'quantita',e.target.value)} />
                  <select style={{ ...magInputStyle, padding:'7px 4px', fontSize:13 }} value={r.unita||'pz'} onChange={e => setR(i,'unita',e.target.value)}>{PROC_UNITA.map(u => <option key={u}>{u}</option>)}</select>
                  <input type="number" min="0" style={{ ...magInputStyle, padding:'7px 6px', fontSize:13 }} value={r.soglia_minima ?? ''} onChange={e => setR(i,'soglia_minima',e.target.value)} placeholder="—" title="Scorta bassa quando Qtà ≤ questo valore" />
                  <button type="button" onClick={() => { setRighe(p => p.filter((_,idx) => idx!==i)); if (nuovaTipologiaRiga===i) setNuovaTipologiaRiga(null); }}
                    style={{ background:'none', border:'none', color:MAGAZZINO_COLORS.danger, padding:4, display:'flex', alignItems:'center', justifyContent:'center' }}><XIcon size={15} /></button>
                </div>
              </div>
            ))}
          </div>
        )}
        <button type="button" onClick={() => setRighe(p => [...p, { elemento:'', quantita:'', unita:'pz', soglia_minima:'', tipologia:'' }])} style={{ fontSize:13, color:MAGAZZINO_COLORS.primary, background:'none', border:'none', fontWeight:600, padding:'4px 0', display:'flex', alignItems:'center', gap:5, marginBottom:14 }}><Plus size={14}/> Aggiungi voce</button>
        <PROC_Field label="Note"><textarea rows={3} style={{ ...magInputStyle, resize:'vertical', minHeight:70 }} value={f.note||''} onChange={set('note')} placeholder="Informazioni aggiuntive sull'armadio…" /></PROC_Field>
      </div>
      {puoScrivere && (
        <div style={{ padding:'0 16px' }}>
          {errore && <div style={{ background:'#F7DCD9', color:'#A3352A', padding:'10px 12px', borderRadius:10, fontSize:12.5, marginBottom:12 }}>{errore}</div>}
          <button onClick={handleSave} disabled={salvataggio} style={{ width:'100%', background:MAGAZZINO_COLORS.primary, color:'#fff', border:'none', borderRadius:12, padding:'14px', fontWeight:700, fontSize:15, marginBottom:8, opacity:salvataggio?0.6:1 }}>{salvataggio?'Salvataggio…':'Salva armadio'}</button>
          {initial && puoEliminare && <button onClick={() => setConfermaElimina(true)} style={{ width:'100%', background:'none', border:'none', color:MAGAZZINO_COLORS.danger, fontWeight:600, fontSize:13.5, padding:'8px 0 16px' }}>Elimina armadio</button>}
        </div>
      )}
      {confermaElimina && <ConfirmDelete theme={MAGAZZINO_COLORS} message={`Eliminare armadio ${initial?.numero}?`} onConfirm={() => { setConfermaElimina(false); onDelete(initial); }} onCancel={() => setConfermaElimina(false)} />}
    </>
  );
}

function MagazzinoModule({ onHome, initialNotification }) {
  const { hasPermission, isAdmin } = usePermessi();
  const moduloConsentito = isAdmin || hasPermission(MAGAZZINO_MODULO_PERMESSO);
  const puoScrivere = isAdmin || hasPermission(MAGAZZINO_MODIFICA_PERMESSO);
  const armT = useSupaTable('armadi', 'id', []);
  // Sola lettura: riuso le tabelle gia' gestite dal modulo Struttura per piano/reparto/zona,
  // senza creare un secondo elenco indipendente.
  const camereT = useSupaTable('camere', 'codice_digicom', []);
  const repartiT = useSupaTable('reparti', 'codice', []);
  const ready = armT.ready && camereT.ready && repartiT.ready;
  const [view, setView] = useState({ name:'list' });
  const [toast, setToast] = useState('');
  useBackable(view, setView);

  const flash = (msg) => { setToast(msg); setTimeout(() => setToast(''), 2400); };

  async function salva(record, msg) {
    if (!puoScrivere) { flash('Non hai i permessi per modificare.'); return; }
    const { error } = await armT.save(record);
    if (error) { flash('Errore: ' + error.message); return; }
    flash(msg); goBack();
  }
  async function elimina(record, msg) {
    if (!puoScrivere) { flash('Non hai i permessi per modificare.'); return; }
    const { error } = await armT.remove(record);
    if (error) { flash('Errore: ' + error.message); return; }
    flash(msg);
    // Dopo eliminazione torna alla lista saltando il back stack (evita schermata bianca
    // che si verifica quando goBack() torna alla vista detail/edit di un armadio non più esistente).
    __skipPushFor.add(setView);
    setView({ name: 'list' });
  }

  if (!moduloConsentito) {
    return (
      <div style={{ minHeight: '100vh', background: MAGAZZINO_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: MAGAZZINO_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per accedere al modulo Magazzino.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: MAGAZZINO_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  }
  if (!ready) return <div style={{ minHeight:'100vh', background:MAGAZZINO_COLORS.bg, display:'flex', alignItems:'center', justifyContent:'center', color:MAGAZZINO_COLORS.muted }}>Caricamento…</div>;

  const arm = armT.rows;
  let content;
  if (view.name === 'detail') {
    const a = arm.find(x => x.id === view.id);
    content = a
      ? <MagazzinoDetail armadio={a} onBack={() => goBack()} onEdit={() => setView({ name:'edit', id:a.id })} puoScrivere={puoScrivere} />
      : null;
  } else if (view.name === 'add') {
    content = <MagazzinoForm camere={camereT.rows} reparti={repartiT.rows} armadi={arm} onSave={r => salva(r, 'Armadio salvato')} onCancel={() => goBack()} puoScrivere={puoScrivere} puoEliminare={puoScrivere} />;
  } else if (view.name === 'edit') {
    const a = arm.find(x => x.id === view.id);
    content = a
      ? <MagazzinoForm initial={a} camere={camereT.rows} reparti={repartiT.rows} armadi={arm} onSave={r => salva(r, 'Aggiornato')} onCancel={() => goBack()} onDelete={r => elimina(r, 'Eliminato')} puoScrivere={puoScrivere} puoEliminare={puoScrivere} />
      : null;
  } else {
    content = <MagazzinoScreen armadi={arm} reparti={repartiT.rows} onOpen={a => setView({ name:'detail', id:a.id })} onAdd={() => setView({ name:'add' })} onHome={onHome} puoScrivere={puoScrivere} />;
  }

  return (
    <div style={{ minHeight:'100vh', background:MAGAZZINO_COLORS.bg, fontFamily:'Inter, sans-serif', color:MAGAZZINO_COLORS.ink, maxWidth:480, margin:'0 auto', position:'relative' }}>
      <style>{GLOBAL_FONTS}</style>
      <div>{content}</div>
      {toast && <div style={{ position:'fixed', bottom:20, left:'50%', transform:'translateX(-50%)', background:MAGAZZINO_COLORS.primaryDeep, color:'#fff', padding:'10px 18px', borderRadius:999, fontSize:13, fontWeight:600, display:'flex', alignItems:'center', gap:7, zIndex:30 }}><Check size={15} /> {toast}</div>}
    </div>
  );
}

/* ---- Modulo Root ---- */
function ProcedureModule({ onHome, initialNotification }) {
  const { hasPermission, isAdmin, gruppoIds } = usePermessi();
  const moduloConsentito = isAdmin || hasPermission(PROCEDURE_MODULO_PERMESSO);
  const puoModificare = isAdmin || hasPermission(PROCEDURE_MODIFICA_PERMESSO);
  const procT  = useSupaTable('procedure_manuali', 'id', []);
  const ricT   = useSupaTable('manutenzioni_ricorrenti', 'id', [], ['ultimaEsecuzione','prossimaScadenza']);
  const gruppiT = useSupaTable('gruppi', 'id', []);
  const [procGruppi, setProcGruppi] = useState([]);
  const [procGruppiReady, setProcGruppiReady] = useState(false);
  const ready = procT.ready && ricT.ready && gruppiT.ready && procGruppiReady;
  const [tab, setTab]   = useState(() => initialNotification?.tipo === 'ricorrente' ? 'ricorrenti' : 'procedure');
  const [view, setView] = useState({ name:'list' });
  const [showExport, setShowExport] = useState(false);
  const [toast, setToast] = useState('');

  useBackable(tab, setTab);
  useBackable(view, setView);
  useEffect(() => { setView({ name:'list' }); }, [tab]);

  // Apertura diretta di una ricorrente arrivata dall'Agenda. Il tab e' gia' 'ricorrenti'
  // dal montaggio, quindi nessun cambio di tab sovrascrive la vista impostata qui.
  const ricorrenteHandledRef = useRef(null);
  useEffect(() => {
    if (!initialNotification || initialNotification.tipo !== 'ricorrente') return;
    if (!ricT.ready) return;
    const key = initialNotification.link_id;
    if (ricorrenteHandledRef.current === key) return;
    const r = ricT.rows.find(x => x.id === key);
    if (!r) return;
    ricorrenteHandledRef.current = key;
    setView({ name:'detail', id: r.id });
  }, [initialNotification, ricT.ready, ricT.rows]);

  // Collegamento procedure <-> gruppi (tabella ponte, riusa i "gruppi" gia' esistenti nell'app).
  useEffect(() => {
    let mounted = true;
    supabase.from('procedure_gruppi').select('*').then(({ data, error }) => {
      if (!mounted) return;
      if (!error) setProcGruppi(data || []);
      setProcGruppiReady(true);
    });
    const channel = supabase.channel('sync-procedure_gruppi')
      .on('postgres_changes', { event: '*', schema: 'public', table: 'procedure_gruppi' }, () => {
        supabase.from('procedure_gruppi').select('*').then(({ data }) => { if (mounted && data) setProcGruppi(data); });
      })
      .subscribe();
    return () => { mounted = false; supabase.removeChannel(channel); };
  }, []);

  const flash = (msg) => { setToast(msg); setTimeout(() => setToast(''), 2400); };

  const gruppiMap = useMemo(() => Object.fromEntries(gruppiT.rows.map(g => [g.id, g.nome])), [gruppiT.rows]);
  const tipologieDisponibili = useMemo(() => [...new Set([...PROC_TIPOLOGIE, ...procT.rows.map(p => p.tipologia).filter(Boolean)])].sort(), [procT.rows]);

  const procConGruppi = useMemo(() => procT.rows.map(p => ({
    ...p,
    gruppi_ids: procGruppi.filter(pg => pg.procedura_id === p.id).map(pg => pg.gruppo_id),
  })), [procT.rows, procGruppi]);

  // Visibilita': l'admin vede tutto (incluse le obsolete). Un utente normale vede solo le
  // procedure Attive/In revisione associate a un gruppo a cui appartiene. Una procedura
  // senza alcun gruppo NON e' visibile automaticamente a tutti.
  const procedureVisibili = useMemo(() => {
    if (isAdmin) return procConGruppi;
    const miei = new Set(gruppoIds);
    return procConGruppi.filter(p => (p.stato || 'Attiva') !== 'Obsoleta' && p.gruppi_ids.some(gid => miei.has(gid)));
  }, [procConGruppi, isAdmin, gruppoIds]);

  async function salvaProcedura({ record, gruppiIds }) {
    if (!puoModificare) { flash('Non hai i permessi per modificare.'); return; }
    const esistente = procT.rows.find(x => x.id === record.id);
    const { error, data } = await procT.save({ ...record, esecuzioni: esistente?.esecuzioni ?? record.esecuzioni ?? [] });
    if (error) { flash('Errore: ' + error.message); return; }
    const proceduraId = data?.id || record.id;
    await supabase.from('procedure_gruppi').delete().eq('procedura_id', proceduraId);
    if (gruppiIds.length) await supabase.from('procedure_gruppi').insert(gruppiIds.map(gid => ({ procedura_id: proceduraId, gruppo_id: gid })));
    setProcGruppi(prev => [...prev.filter(pg => pg.procedura_id !== proceduraId), ...gruppiIds.map(gid => ({ procedura_id: proceduraId, gruppo_id: gid }))]);
    flash('Procedura salvata');
    goBack();
  }
  // Salva le spunte/esecuzioni direttamente sulla procedura (non si perdono se esci o ricarichi).
  async function salvaEsecuzioni(procedura, nuove) {
    const { gruppi_ids, ...base } = procedura;
    const { error } = await procT.save({ ...base, esecuzioni: nuove });
    if (error) flash('Errore: ' + error.message);
  }
  async function eliminaProcedura(record) {
    if (!puoModificare) { flash('Non hai i permessi per modificare.'); return; }
    const { error } = await procT.remove(record);
    if (error) { flash('Errore: ' + error.message); return; }
    await supabase.from('procedure_gruppi').delete().eq('procedura_id', record.id);
    setProcGruppi(prev => prev.filter(pg => pg.procedura_id !== record.id));
    flash('Eliminata');
    goBack();
  }
  // Completare tutti i passi di una ricorrenza la registra come eseguita: aggiorna ultima e prossima scadenza.
  async function salvaEsecuzioniRic(r, nuove) {
    const prima = (r.esecuzioni || []).filter(e => e.completata).length;
    const dopo = nuove.filter(e => e.completata).length;
    const oggiLocale = todayISO();
    const date = dopo > prima
      ? { ultimaEsecuzione: oggiLocale, prossimaScadenza: (!r.frequenza || r.frequenza === 'Una Tantum') ? '' : calcProssima(oggiLocale, r.frequenza, r.giorni, r.modulo) }
      : {};
    const { error } = await ricT.save({ ...r, esecuzioni: nuove, ...date });
    if (error) flash('Errore: ' + error.message);
  }
  async function salva(tbl, record, msg) {
    if (!puoModificare) { flash('Non hai i permessi per modificare.'); return; }
    const tableOf = { manutenzioni_ricorrenti: ricT };
    const corrente = tbl === 'manutenzioni_ricorrenti' ? ricT.rows.find(x => x.id === record.id) : null;
    const { error } = await tableOf[tbl].save(corrente ? { ...record, esecuzioni: corrente.esecuzioni ?? [] } : record);
    if (error) { flash('Errore: ' + error.message); return; }
    flash(msg); goBack();
  }
  async function elimina(tbl, record, msg) {
    if (!puoModificare) { flash('Non hai i permessi per modificare.'); return; }
    const tableOf = { manutenzioni_ricorrenti: ricT };
    const { error } = await tableOf[tbl].remove(record);
    if (error) { flash('Errore: ' + error.message); return; }
    flash(msg); goBack();
  }

  // Gate d'ingresso al modulo.
  if (!moduloConsentito) {
    return (
      <div style={{ minHeight: '100vh', background: PROC_COLORS.bg, display: 'flex', alignItems: 'center', justifyContent: 'center', flexDirection: 'column', gap: 12, padding: 24, textAlign: 'center' }}>
        <span style={{ color: PROC_COLORS.ink, fontWeight: 700 }}>Non hai i permessi per accedere al modulo Procedure.</span>
        <button onClick={onHome} style={{ padding: '10px 18px', border: 0, borderRadius: 10, background: PROC_COLORS.primary, color: '#fff', fontWeight: 700 }}>Torna alla Home</button>
      </div>
    );
  }

  if (!ready) return <div style={{ minHeight:'100vh', background:PROC_COLORS.bg, display:'flex', alignItems:'center', justifyContent:'center', color:PROC_COLORS.muted }}>Caricamento…</div>;

  let content;
  if (tab === 'rifiuti') {
    content = <RifiutiModule onHome={onHome} />;
  } else if (tab === 'procedure') {
    if (view.name === 'detail') {
      const p = procedureVisibili.find(x => x.id === view.id) || procConGruppi.find(x => x.id === view.id);
      content = p ? <ProceduraDetail procedura={p} gruppiMap={gruppiMap} onBack={() => goBack()} onEdit={() => setView({ name:'edit', p })} onDelete={r => eliminaProcedura(r)} onSalvaEsecuzioni={(nuove) => salvaEsecuzioni(p, nuove)} /> : null;
    }
    else if (view.name === 'add') content = <ProceduraForm tipologieDisponibili={tipologieDisponibili} gruppi={gruppiT.rows} onSave={salvaProcedura} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <ProceduraForm initial={view.p} tipologieDisponibili={tipologieDisponibili} gruppi={gruppiT.rows} gruppiSelezionati={view.p.gruppi_ids} onSave={salvaProcedura} onCancel={() => goBack()} onDelete={r => eliminaProcedura(r)} />;
    else content = <ProcedureScreen procedure={procedureVisibili} tipologieDisponibili={tipologieDisponibili} onOpen={p => setView({ name:'detail', id:p.id })} onAdd={() => setView({ name:'add' })} onHome={onHome} isAdmin={isAdmin} onExport={() => setShowExport(true)} />;
  } else {
    const categorieRic = [...new Set((ricT.rows || []).map(r => r.categoria).filter(Boolean))].sort();
    const stagionali = tab === 'stagionali';
    const listaRic = ricT.rows.filter(r => stagionali ? r.tipo === 'Stagionale' : (r.tipo !== 'Stagionale' && !isTagliando(r) && r.tipo !== 'Lavaggio'));
    if (view.name === 'detail') {
      const rr = ricT.rows.find(x => x.id === view.id);
      content = rr ? <RicorrenteDetail r={rr} onBack={() => goBack()} onEdit={() => setView({ name:'edit', r: rr })} onSalvaEsecuzioni={(nuove) => salvaEsecuzioniRic(rr, nuove)} /> : null;
    }
    else if (view.name === 'add') content = <RicorrenteForm categorieDisponibili={categorieRic} tipoIniziale={stagionali ? 'Stagionale' : 'Ordinaria'} onSave={r => salva('manutenzioni_ricorrenti', r, 'Salvata')} onCancel={() => goBack()} />;
    else if (view.name === 'edit') content = <RicorrenteForm categorieDisponibili={categorieRic} initial={view.r} onSave={r => salva('manutenzioni_ricorrenti', r, 'Aggiornata')} onCancel={() => goBack()} onDelete={r => elimina('manutenzioni_ricorrenti', r, 'Eliminata')} />;
    else content = <RicorrentiScreen titolo={stagionali ? 'Procedure stagionali' : 'Manutenzioni ricorrenti'} items={listaRic} onOpen={r => setView({ name:'detail', id:r.id })} onAdd={() => setView({ name:'add' })} onHome={onHome} />;
  }

  return (
    <div style={{ minHeight:'100vh', background:PROC_COLORS.bg, fontFamily:'Inter, sans-serif', color:PROC_COLORS.ink, maxWidth:480, margin:'0 auto', position:'relative' }}>
      <style>{GLOBAL_FONTS}</style>
      <div style={{ paddingBottom:78 }}>{content}</div>
      {view.name === 'list' && <BottomNav theme={PROC_COLORS} tab={tab} setTab={setTab} items={PROC_NAV_ITEMS} />}
      {toast && <div style={{ position:'fixed', bottom:view.name==='list'?92:20, left:'50%', transform:'translateX(-50%)', background:PROC_COLORS.primaryDeep, color:'#fff', padding:'10px 18px', borderRadius:999, fontSize:13, fontWeight:600, display:'flex', alignItems:'center', gap:7, zIndex:30 }}><Check size={15} /> {toast}</div>}
      {showExport && <EsportaProcedureModal procedure={procConGruppi} tipologieDisponibili={tipologieDisponibili} gruppiMap={gruppiMap} onClose={() => setShowExport(false)} />}
    </div>
  );
}

/* =========================================================================
   MODULO AGENDA — cruscotto operativo trasversale
   L'Agenda è un modulo principale dell'Hub e aggrega le attività provenienti
   da Struttura, Mezzi, Carrozzine/Ausili e Procedure/Ricorrenti.
   Non crea un archivio parallelo: legge i record delle tabelle esistenti.
   ========================================================================= */
const AGENDA_MODULO_PERMESSO = 'agenda.visualizza';

// Una ricorrente compare in un giorno se: e' la sua prossimaScadenza, oppure
// (Giornaliera/Settimanali) il giorno della settimana rientra nei giorni configurati.
// Giornaliera senza giorni configurati = ogni giorno.
function ricorrenteAppareIl(r, iso) {
  if (r.prossimaScadenza === iso) return true;
  const dow = new Date(iso + 'T00:00:00').getDay();
  const giorniArr = Array.isArray(r.giorni) && r.giorni.length > 0 ? r.giorni : null;
  if (r.frequenza === 'Giornaliera') return giorniArr ? giorniArr.some(g => Number(g) === dow) : true;
  if (['Settimanale', 'Ogni 2 settimane', 'Ogni 3 settimane'].includes(r.frequenza) && giorniArr) {
    return giorniArr.some(g => Number(g) === dow);
  }
  return false;
}

function costruisciAttivitaAgenda(interventiRows, manutenzioniRows, ricorrentiRows, maintsRows, veicoliRows = [], carrozzineRows = [], bagniRows = {}) {
    const interventi = (interventiRows || [])
      .filter(i => i.tipologia !== 'carrozzina' && i.stato !== 'Chiuso' && i.stato !== 'Annullato')
      .map(i => ({ ...i, _source: 'struttura', _date: i.dataSegnalazione, _kind: 'intervento' }));

    const ausili = (interventiRows || [])
      .filter(i => i.tipologia === 'carrozzina' && i.stato !== 'Chiuso' && i.stato !== 'Annullato')
      .map(i => ({ ...i, _source: 'carrozzine', _date: i.dataSegnalazione, _kind: 'intervento' }));

    const manutenzioni = (manutenzioniRows || [])
      .filter(m => m.prossimaScadenza)
      .map(m => ({ ...m, _source: 'struttura', _date: m.prossimaScadenza, _kind: 'manutenzione' }));

    // Include anche le ricorrenti senza prossimaScadenza se ricorrono per giorni della settimana:
    // il giorno lo decide ricorrenteAppareIl, non la data singola.
    const ricorrenti = (ricorrentiRows || [])
      .filter(r => r.prossimaScadenza || r.frequenza === 'Giornaliera' || (Array.isArray(r.giorni) && r.giorni.length > 0))
      .map(r => ({ ...r, _source: 'struttura', _date: r.prossimaScadenza || null, _kind: 'ricorrente' }));

    const mezzi = (maintsRows || [])
      .filter(m => m.stato !== 'Completato' && m.stato !== 'Chiuso' && m.data && !(m.descrizione || '').startsWith('Cambio gomme'))
      .map(m => ({ ...m, _source: 'mezzi', _date: m.data, _kind: 'mezzo' }));

    // Componenti degli ausili da sistemare o mancanti: restano in agenda finche' non vengono aggiornati.
    const ausiliDaSistemare = (carrozzineRows || []).flatMap(w => Object.entries(w.c || {})
      .filter(([, v]) => v === 'Da sistemare' || v === 'Mancante')
      .map(([k]) => ({ label: (COMPONENTI.find(([ck]) => ck === k) || [k, k])[1],
        id: 'ausilio-' + w.id + '-' + k, titolo: `Sistemare ${(COMPONENTI.find(([ck]) => ck === k) || [k, k])[1].toLowerCase()}`,
        cameraZona: `Ausilio ${fmtAusilioId(w)} · ${labelOf(w)}`,
        priorita: w.c[k] === 'Mancante' ? 'Alta' : 'Media', _source: 'carrozzine', _kind: 'ausilio', _date: null, link_id: w.id,
      })));
    // Cambio gomme programmato: e' un intervento con data di appuntamento, nel giorno e all'ora scelti.
    const gomme = (maintsRows || []).filter(m => m.stato === 'Programmato' && m.appuntamento && (m.descrizione || '').startsWith('Cambio gomme')).map(m => ({
      id: 'gomme-' + m.id, titolo: 'Cambio gomme', targa: m.targa, marca: '', modello: '',
      orario: m.appuntamento_ora || '', _source: 'mezzi', _date: m.appuntamento, _kind: 'appuntamento',
    }));
    return [...interventi, ...ausili, ...manutenzioni, ...ricorrenti, ...mezzi, ...gomme, ...ausiliDaSistemare, ...attivitaGiriBagni(bagniRows)];
}

function filtraAttivitaGiorno(tutte, selectedISO, oggiISO) {
    const oggi = selectedISO === oggiISO;
    return tutte.filter(a => {
      if (a._date === selectedISO) return true;
      if (a._kind === 'ricorrente' && ricorrenteAppareIl(a, selectedISO)) return true;
      // Le attività aperte di Struttura/Ausili restano visibili oggi come attività pendenti.
      // Intervento aperto con data passata: resta in agenda oggi finche' non viene chiuso.
      if (oggi && (a._kind === 'manutenzione' || a._kind === 'ricorrente') && a.ultimaEsecuzione === oggiISO) return true;
      return oggi && (a._kind === 'intervento' || a._kind === 'mezzo' || a._kind === 'ausilio') && !a._date;
    }).sort((x, y) => (x._date ? 0 : 1) - (y._date ? 0 : 1));
}

function AgendaModule({ onHome, onOpenModule }) {
  const { hasPermission, isAdmin } = usePermessi();
  const moduloConsentito = isAdmin || hasPermission(AGENDA_MODULO_PERMESSO) || hasPermission('struttura.visualizza');

  const interventiT = useSupaTable('interventi', 'id', [], ['dataSegnalazione', 'dataChiusura']);
  const manutenzioniT = useSupaTable('manutenzioni', 'id', [], ['ultimaEsecuzione', 'prossimaScadenza']);
  const ricorrentiT = useSupaTable('manutenzioni_ricorrenti', 'id', [], ['ultimaEsecuzione', 'prossimaScadenza']);
  const maintsT = useSupaTable('maints', 'id', [], ['data']);
  const carrozzineT = useSupaTable('carrozzine', 'id', [], ['data']);
  // Checklist ausili: quale attivita' ha la checklist aperta.
  const [checklistAperta, setChecklistAperta] = useState(null);
  // Avvisi dentro l'app (al posto dei pop-up del browser)
  const [avviso, setAvviso] = useState('');
  useEffect(() => { if (!avviso) return undefined; const t = setTimeout(() => setAvviso(''), 2600); return () => clearTimeout(t); }, [avviso]);
  const [scopeExport, setScopeExport] = useState('giorno');
  // Ausili che rientrano nell'ambito di una procedura (tutti, oppure un nucleo).
  const ausiliDellAmbito = (rec) => ausiliNelDAmbito(rec.ambito, carrozzineT.rows, camereT.rows, rec.titolo);
  // Spunta/togli un ausilio. Quando sono spuntati tutti, la procedura risulta eseguita
  // e la prossima scadenza viene calcolata come per "Segna come eseguita".
  const segnaRicorrenteEseguita = async (rec) => {
    const oggiLocale = todayISO();
    const prossima = (!rec.frequenza || rec.frequenza === 'Una Tantum') ? '' : calcProssima(oggiLocale, rec.frequenza, rec.giorni, rec.modulo);
    const { _source, _date, _kind, ...pulito } = rec;
    const { error } = await ricorrentiT.save({ ...pulito, completati: [], ultimaEsecuzione: oggiLocale, prossimaScadenza: prossima });
    if (error) setAvviso('Errore: ' + error.message); else setAvviso('Procedura segnata come eseguita');
  };
  const toggleAusilio = async (rec, ausilioId) => {
    const { _source, _date, _kind, ...pulito } = rec;
    const fatti = new Set((rec.completati || []).map(String));
    if (fatti.has(ausilioId)) fatti.delete(ausilioId); else fatti.add(ausilioId);
    const ids = ausiliDellAmbito(rec).map(w => String(w.id));
    const tuttiFatti = ids.length > 0 && ids.every(id => fatti.has(id));
    if (tuttiFatti) {
      const oggiLocale = todayISO();
      const prossima = (!rec.frequenza || rec.frequenza === 'Una Tantum') ? '' : calcProssima(oggiLocale, rec.frequenza, rec.giorni, rec.modulo);
      const { error } = await ricorrentiT.save({ ...pulito, completati: [], ultimaEsecuzione: oggiLocale, prossimaScadenza: prossima });
      if (error) setAvviso('Errore: ' + error.message);
    } else {
      const { error } = await ricorrentiT.save({ ...pulito, completati: [...fatti] });
      if (error) setAvviso('Errore: ' + error.message);
    }
  };
  const camereT = useSupaTable('camere', 'codice_digicom', [], []);
  const veicoliAgendaT = useSupaTable('vehicles', 'id', [], []);
  const carrozzineAgendaT = useSupaTable('carrozzine', 'id', [], []);
  const giriAgendaT = useSupaTable('giri_manutenzione', 'id', [], []);
  const luoghiAgendaT = useSupaTable('luoghi_bagno', 'id', [], []);
  const elementiAgendaT = useSupaTable('elementi_bagno', 'id', [], []);

  const ready = interventiT.ready && manutenzioniT.ready && ricorrentiT.ready && maintsT.ready;
  const dataError = interventiT.error || manutenzioniT.error || ricorrentiT.error || maintsT.error;

  const tutteAttivita = useMemo(() => costruisciAttivitaAgenda(interventiT.rows, manutenzioniT.rows, ricorrentiT.rows, maintsT.rows, veicoliAgendaT.rows, carrozzineAgendaT.rows, { giri: giriAgendaT.rows, luoghi: luoghiAgendaT.rows, elementi: elementiAgendaT.rows }), [interventiT.rows, manutenzioniT.rows, ricorrentiT.rows, maintsT.rows, veicoliAgendaT.rows, carrozzineAgendaT.rows, giriAgendaT.rows, luoghiAgendaT.rows, elementiAgendaT.rows]);

  const sette = useMemo(calcolaSettimanaAgenda, []);
  const oggiISO = sette[0].iso;
  const [selectedISO, setSelectedISO] = useState(oggiISO);
  const sel = sette.find(d => d.iso === selectedISO) || sette[0];

  // Attivita' in ritardo: interventi, manutenzioni e anomalie mezzi con data passata, non ancora chiusi.
  const attivitaRitardo = useMemo(() => tutteAttivita
    .filter(a => attivitaVisibile(a, isAdmin, hasPermission))
    .filter(a => (a._kind === 'intervento' || a._kind === 'manutenzione' || a._kind === 'mezzo' || a._kind === 'ricorrente' || a._kind === 'giro') && a._date && a._date < oggiISO)
    .sort((x, y) => (((x.priorita === 'Alta' || x.priorita === 'Urgente') ? 0 : 1) - ((y.priorita === 'Alta' || y.priorita === 'Urgente') ? 0 : 1)) || (x._date || '').localeCompare(y._date || '')),
  [tutteAttivita, isAdmin, hasPermission, oggiISO]);
  const attivitaGiorno = useMemo(() => selectedISO === '__ritardo__'
    ? attivitaRitardo
    : filtraAttivitaGiorno(tutteAttivita.filter(a => attivitaVisibile(a, isAdmin, hasPermission)), selectedISO, oggiISO),
  [tutteAttivita, selectedISO, oggiISO, isAdmin, hasPermission, attivitaRitardo]);

  const urgenti = attivitaGiorno.filter(a => a.priorita === 'Alta' || a.priorita === 'Urgente');
  const altre = attivitaGiorno.filter(a => !urgenti.includes(a));

  const sourceLabel = { struttura: 'Struttura', mezzi: 'Mezzi', carrozzine: 'Carrozzine' };
  const sourceIcon = { struttura: '🏢', mezzi: '🚗', carrozzine: '🦽' };

  const apriAttivita = (a) => {
    if (!onOpenModule) return;
    // Le ricorrenti hanno _source 'struttura' ma vivono in Procedure → Ricorrenti:
    // vanno gestite prima, altrimenti finiscono in Struttura.
    if (a._kind === 'giro') return; // il giro si completa dalla scheda Struttura → Scadenze
    if (a._kind === 'ricorrente') onOpenModule('procedure', { tipo: 'ricorrente', link_id: a.id });
    else if (a._kind === 'manutenzione') onOpenModule('struttura', { tipo: 'manutenzione_struttura', link_id: a.id });
    else if (a._source === 'struttura') onOpenModule('struttura', { tipo: 'intervento_struttura', link_id: a.id });
    else if (a._kind === 'ausilio') onOpenModule('carrozzine', { tipo: 'ausilio', link_id: a.link_id });
    else if (a._source === 'carrozzine') onOpenModule('carrozzine', { tipo: 'segnalazione_carrozzine', link_id: a.id });
    else if (a._source === 'mezzi') onOpenModule('mezzi', { tipo: 'anomalia_mezzi', link_id: a.id });
  };

  function DayButton({ giorno, large }) {
    const selected = giorno.iso === selectedISO;
    const sun = giorno.dow === 0;
    return <button onClick={() => setSelectedISO(giorno.iso)} style={{
      width:'100%', padding:large?'14px 4px':'10px 4px', borderRadius:12, border:'none',
      background:selected?STR_COLORS.primary:STR_COLORS.surface, color:selected?'#fff':(sun?STR_COLORS.danger:STR_COLORS.ink),
      cursor:'pointer', display:'flex', flexDirection:'column', alignItems:'center', gap:2,
      boxShadow:selected?'0 2px 8px rgba(0,0,0,0.15)':'none'
    }}>
      <span style={{fontSize:large?11:10,fontWeight:700,letterSpacing:'0.05em',color:selected?'rgba(255,255,255,.8)':(sun?STR_COLORS.danger:STR_COLORS.muted)}}>{AGENDA_GIORNO_ABBR[giorno.dow]}</span>
      <span style={{fontSize:large?18:15,fontWeight:800,lineHeight:1}}>{giorno.giorno}</span>
      {giorno.iso===oggiISO && <span style={{fontSize:9,fontWeight:700,letterSpacing:'.08em',opacity:selected?.75:1,color:selected?'#fff':STR_COLORS.primary}}>OGGI</span>}
    </button>;
  }

  // Righe da esportare: giorno selezionato, oppure i 7 giorni visibili (attivita' visibili a chi esporta).
  const righeEsporto = () => {
    const tipoDi = (a) => a._kind === 'appuntamento' ? 'Appuntamento' : a._kind === 'ricorrente' ? 'Ricorrente' : a._kind === 'manutenzione' ? 'Manutenzione' : a._kind === 'mezzo' ? 'Mezzo' : 'Intervento';
    const origineDi = (a) => a._kind === 'ricorrente' ? (a.modulo || 'Struttura') : (a._source === 'mezzi' ? 'Mezzi' : (a._source === 'carrozzine' ? 'Ausili' : 'Struttura'));
    const dettaglioDi = (a) => a._kind === 'ricorrente'
      ? [a.frequenza, a.ambito && a.ambito !== 'Tutti' ? a.ambito : ''].filter(Boolean).join(' · ')
      : (a.cameraZona || a.targa || a.officina || a.tecnico || a.responsabile || '');
    const riga = (a, iso, ritardo) => ({
      Data: iso ? fmtDate(iso) : '',
      Tipo: tipoDi(a),
      Attivita: a.titolo || a.descrizione || a.tipoManutenzione || a.targa || '—',
      Origine: origineDi(a),
      Dettaglio: dettaglioDi(a),
      Priorita: a.priorita || '',
      Stato: ritardo ? 'In ritardo' : (a._date ? '' : 'Senza data'),
    });
    if (scopeExport === 'ritardo') return attivitaRitardo.map(a => riga(a, a._date, true));
    const giorni = scopeExport === 'giorno' ? [selectedISO] : sette.map(g => g.iso);
    const visibili = tutteAttivita.filter(a => attivitaVisibile(a, isAdmin, hasPermission));
    const out = [];
    giorni.forEach(iso => {
      filtraAttivitaGiorno(visibili, iso, oggiISO).forEach(a => out.push(riga(a, iso, false)));
    });
    return out;
  };
  const esportaAgendaExcel = () => {
    const righe = righeEsporto();
    if (!righe.length) { setAvviso('Nessuna attività da esportare.'); return; }
    const ws = XLSX.utils.json_to_sheet(righe);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Agenda');
    XLSX.writeFile(wb, scopeExport === 'ritardo' ? `Agenda in ritardo ${oggiISO}.xlsx` : (scopeExport === 'giorno' ? `Agenda ${selectedISO}.xlsx` : `Agenda ${oggiISO} settimana.xlsx`));
  };
  const stampaAgenda = () => {
    const righe = righeEsporto();
    if (!righe.length) { setAvviso('Nessuna attività da stampare.'); return; }
    const titolo = scopeExport === 'ritardo' ? 'Agenda · attività in ritardo' : (scopeExport === 'giorno' ? `Agenda · ${fmtDate(selectedISO)}` : `Agenda · dal ${fmtDate(oggiISO)} per 7 giorni`);
    const corpo = righe.map(r => `<tr><td>${escapeHtml(r.Data)}</td><td>${escapeHtml(r.Tipo)}</td><td><b>${escapeHtml(r.Attivita)}</b></td><td>${escapeHtml(r.Origine)}</td><td>${escapeHtml(r.Dettaglio)}</td><td>${escapeHtml(r.Priorita)}</td><td>${escapeHtml(r.Stato)}</td></tr>`).join('');
    const html = `<!DOCTYPE html><html lang="it"><head><meta charset="UTF-8"><title>${escapeHtml(titolo)}</title><style>
      body{font-family:Arial,Helvetica,sans-serif;color:#1B2A2E;padding:16mm}
      h1{font-size:18pt;margin:0 0 4mm} .sub{color:#667;font-size:10pt;margin-bottom:6mm}
      table{width:100%;border-collapse:collapse;font-size:10.5pt} th{background:#25454F;color:#fff;text-align:left;padding:6px;font-size:10pt}
      td{border-bottom:1px solid #d8dfe2;padding:7px 6px;vertical-align:top} tr:nth-child(even) td{background:#f5f8f9}
      @page{size:A4 landscape;margin:12mm} </style></head><body>
      <h1>${escapeHtml(titolo)}</h1><div class="sub">Il Melo · stampato il ${escapeHtml(fmtDate(todayISO()))}</div>
      <table><thead><tr><th>Data</th><th>Tipo</th><th>Attività</th><th>Origine</th><th>Dettaglio</th><th>Priorità</th><th>Stato</th></tr></thead><tbody>${corpo}</tbody></table>
      </body></html>`;
    const w = window.open('', '_blank', 'width=1000,height=800');
    if (!w) { setAvviso('Il browser ha bloccato la finestra di stampa. Abilita i popup per questa pagina.'); return; }
    w.document.open(); w.document.write(html); w.document.close();
    w.onload = () => { w.focus(); w.print(); };
    setTimeout(() => { try { w.focus(); w.print(); } catch (e) {} }, 500);
  };

  // Segna una manutenzione come eseguita: oggi diventa l'ultima esecuzione e la prossima
  // scadenza viene ricalcolata dalla frequenza. Usa il record originale in Supabase.
  const segnaManutenzioneEseguita = async (a) => {
    const oggiLocale = todayISO();
    const prossima = (!a.frequenza || a.frequenza === 'Una Tantum') ? '' : calcProssima(oggiLocale, a.frequenza, undefined, a.modulo);
    const { _source, _date, _kind, ...pulito } = a;
    const { error } = await manutenzioniT.save({ ...pulito, ultimaEsecuzione: oggiLocale, prossimaScadenza: prossima });
    if (error) setAvviso('Errore: ' + error.message); else setAvviso('Attività segnata come eseguita');
  };

  function ActivityCard({ a }) {
    const title = a.descrizione || a.titolo || a.tipoManutenzione || a.tipo || 'Attività';
    const ausiliN = a._kind === 'ricorrente' && a.modulo === 'Ausili'
      ? ausiliDellAmbito(a).length
      : null;
    // Struttura: conteggio delle camere attive nell'ambito (tutta la struttura, un piano o un nucleo)
    const struttN = a._kind === 'ricorrente' && a.modulo === 'Struttura'
      ? (camereT.rows || []).filter(c => (c.stato || 'Attiva') === 'Attiva' && (
          !a.ambito || a.ambito === 'Tutti' ||
          (a.ambito.startsWith('piano:') ? c.piano === a.ambito.slice(6) : (a.ambito.startsWith('nucleo:') ? c.nucleo === a.ambito.slice(7) : true))
        )).length
      : null;
    const struttLabel = a.ambito && a.ambito.startsWith('piano:') ? `Piano ${a.ambito.slice(6)}`
      : (a.ambito && a.ambito.startsWith('nucleo:') ? `Nucleo ${a.ambito.slice(7)}` : 'Tutta la struttura');
    const mezziN = a._kind === 'ricorrente' && a.modulo === 'Mezzi'
      ? (a.ambito && a.ambito.startsWith('mezzo:') ? 1 : (veicoliAgendaT.rows || []).length) : null;
    const mezziLabel = a.ambito && a.ambito.startsWith('mezzo:')
      ? ((veicoliAgendaT.rows || []).find(v => v.id === a.ambito.slice(6))?.targa || 'Mezzo') : 'Tutti i mezzi';
    const dateText = a._kind === 'appuntamento' ? `Appuntamento cambio gomme${a.orario ? ' · ore ' + a.orario : ''}` : a._kind === 'ricorrente'
      ? (ausiliN !== null ? `Ricorrente · Ausili ${a.ambito && a.ambito !== 'Tutti' ? a.ambito : 'tutti'} · ${ausiliN} ausili`
          : (struttN !== null ? `Ricorrente · Struttura · ${struttLabel} · ${struttN} camere` : (mezziN !== null ? `Ricorrente · Mezzi · ${mezziLabel} · ${mezziN} ${mezziN === 1 ? 'mezzo' : 'mezzi'}` : 'Ricorrente')))
      : (a._kind === 'manutenzione' ? 'Manutenzione programmata' : 'Intervento');
    const inRitardo = (a._kind === 'intervento' || a._kind === 'manutenzione' || a._kind === 'mezzo' || a._kind === 'ricorrente' || a._kind === 'giro') && a._date && a._date < oggiISO;
    // Eseguita solo nel giorno che si sta guardando: un'esecuzione di lunedi' non vale per martedi'.
    const fatta = (a._kind === 'manutenzione' || a._kind === 'ricorrente') && a.ultimaEsecuzione === selectedISO && selectedISO === oggiISO;
    const puoSegnare = a._kind === 'manutenzione' && (isAdmin || hasPermission('struttura.scadenze'));
    return <div role="button" onClick={() => apriAttivita(a)} style={{width:'100%',textAlign:'left',background:fatta?'#F3FAF6':STR_COLORS.surface,border:fatta?'2px solid #1F6B45':inRitardo?'2px solid #B71C1C':`1px solid ${STR_COLORS.line}`,opacity:fatta?0.85:1,borderRadius:12,padding:'12px 14px',marginBottom:8,cursor:'pointer',boxSizing:'border-box'}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',gap:8}}>
        <div style={{minWidth:0,flex:1}}>
          <div style={{fontWeight:700,fontSize:13.5,marginBottom:3,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',textDecoration:fatta?'line-through':'none',color:fatta?STR_COLORS.muted:STR_COLORS.ink}}>{fatta ? '✓ ' : ''}{title}</div>
          <div style={{fontSize:11.5,color:STR_COLORS.muted}}>{sourceIcon[a._source] || '•'} {sourceLabel[a._source] || a._source} · {dateText}{!a._date && a._kind !== 'ricorrente' && <span style={{marginLeft:6,fontSize:10,fontWeight:700,background:'#E8E5DC',color:'#79715F',padding:'1px 6px',borderRadius:999}}>Senza data</span>}{inRitardo && <span style={{marginLeft:6,fontSize:10,fontWeight:700,background:'#FDECEA',color:'#B71C1C',padding:'1px 6px',borderRadius:999}}>In ritardo · da eseguire</span>}</div>
          {(a.cameraZona || a.targa || a.officina) && <div style={{fontSize:11.5,color:STR_COLORS.muted,marginTop:2}}>{a.cameraZona || a.targa || a.officina}</div>}
          {(a.tecnico || a.responsabile) && <div style={{fontSize:12.5,fontWeight:700,color:STR_COLORS.ink,marginTop:4}}>👤 {a.tecnico || a.responsabile}</div>}
        </div>
        {a.priorita && <span style={{fontSize:10,fontWeight:700,background:(STR_PRIORITA_STYLE[a.priorita]||STR_PRIORITA_STYLE.Media).bg,color:(STR_PRIORITA_STYLE[a.priorita]||STR_PRIORITA_STYLE.Media).fg,padding:'2px 7px',borderRadius:999,flexShrink:0}}>{a.priorita}</span>}
      </div>
      {fatta && <div style={{marginTop:8,fontSize:12.5,fontWeight:700,color:'#1F6B45'}}>✓ Eseguita oggi</div>}
      {a._kind === 'ricorrente' && a.modulo === 'Ausili' && !fatta && (() => {
        const ausili = ausiliDellAmbito(a);
        const fatti = new Set((a.completati || []).map(String));
        const aperta = checklistAperta === a.id;
        return (
          <div onClick={(e) => e.stopPropagation()} style={{marginTop:10}}>
            <button type="button" onClick={(e) => { e.stopPropagation(); setChecklistAperta(aperta ? null : a.id); }} style={{width:'100%',background:'#F2EEF8',color:'#3D2466',border:'none',borderRadius:10,padding:'9px',fontWeight:700,fontSize:12.5,cursor:'pointer'}}>
              Checklist ausili · {ausili.filter(w => fatti.has(String(w.id))).length}/{ausili.length} {aperta ? '▲' : '▼'}
            </button>
            {aperta && (
              <div style={{marginTop:8,display:'flex',flexDirection:'column',gap:4}}>
                {ausili.length === 0 && <div style={{fontSize:12,color:STR_COLORS.muted}}>Nessun ausilio in questo ambito.</div>}
                {ausili.map(w => {
                  const id = String(w.id);
                  const fatto = fatti.has(id);
                  return (
                    <label key={id} style={{display:'flex',alignItems:'center',gap:10,padding:'6px 4px',fontSize:13,cursor:'pointer'}}>
                      <input type="checkbox" checked={fatto} onChange={() => toggleAusilio(a, id)} style={{width:18,height:18}} />
                      <span style={{textDecoration: fatto ? 'line-through' : 'none', color: fatto ? STR_COLORS.muted : STR_COLORS.ink}}>{fmtAusilioId(w)} · {labelOf(w)}</span>
                    </label>
                  );
                })}
              </div>
            )}
          </div>
        );
      })()}
      {a._kind === 'ricorrente' && a.modulo !== 'Ausili' && !fatta && (isAdmin || hasPermission('procedure.modifica')) && (
        <button type="button" onClick={(e) => { e.stopPropagation(); segnaRicorrenteEseguita(a); }} style={{marginTop:10,width:'100%',background:'#E7F4EC',color:'#1F6B45',border:'none',borderRadius:10,padding:'9px',fontWeight:700,fontSize:12.5,cursor:'pointer'}}>✓ Segna come eseguita</button>
      )}
      {puoSegnare && !fatta && <button type="button" onClick={(e) => { e.stopPropagation(); segnaManutenzioneEseguita(a); }} style={{marginTop:10,width:'100%',background:'#E7F4EC',color:'#1F6B45',border:'none',borderRadius:10,padding:'9px',fontWeight:700,fontSize:12.5,cursor:'pointer'}}>✓ Segna come eseguita</button>}
    </div>;
  }

  if (!moduloConsentito) return <div style={{minHeight:'100vh',background:STR_COLORS.bg,display:'flex',alignItems:'center',justifyContent:'center',padding:24,textAlign:'center'}}><div><div style={{fontWeight:700,color:STR_COLORS.ink,marginBottom:12}}>Non hai i permessi per accedere all'Agenda.</div><button onClick={onHome} style={{padding:'10px 18px',border:0,borderRadius:10,background:STR_COLORS.primary,color:'#fff',fontWeight:700}}>Torna alla Home</button></div></div>;
  if (!ready) return <div style={{minHeight:'100vh',background:STR_COLORS.bg,display:'flex',alignItems:'center',justifyContent:'center',color:STR_COLORS.muted}}>Caricamento Agenda…</div>;

  return <div style={{minHeight:'100vh',background:STR_COLORS.bg,fontFamily:'Inter, sans-serif',color:STR_COLORS.ink,maxWidth:480,margin:'0 auto',position:'relative'}}>
    <style>{GLOBAL_FONTS}</style>
    <TopBar theme={STR_COLORS} title="Agenda" subtitle={`${AGENDA_GIORNO_ABBR[sel.dow]} ${sel.giorno} — ${attivitaGiorno.length} attività · v2`} onBack={onHome} backIcon={Home} />
      {avviso && <div onClick={() => setAvviso('')} style={{position:'fixed',bottom:92,left:'50%',transform:'translateX(-50%)',background:avviso.startsWith('Errore') ? '#B71C1C' : '#25454F',color:'#fff',padding:'11px 18px',borderRadius:999,fontSize:13,fontWeight:700,zIndex:40,maxWidth:360,textAlign:'center',boxShadow:'0 4px 14px rgba(0,0,0,.2)'}}>{avviso}</div>}
      <div style={{display:'flex',gap:8,alignItems:'center',padding:'10px 14px 0',flexWrap:'wrap'}}>
        <div style={{display:'flex',background:'#F2EEF8',borderRadius:999,padding:3}}>
          {[['giorno','Giorno'],['settimana','Settimana'],['ritardo','In ritardo']].map(([k,l]) => (
            <button key={k} type="button" onClick={() => setScopeExport(k)} style={{border:'none',borderRadius:999,padding:'5px 12px',fontSize:12,fontWeight:700,cursor:'pointer',background:scopeExport===k?'#25454F':'transparent',color:scopeExport===k?'#fff':'#25454F'}}>{l}</button>
          ))}
        </div>
        <button type="button" onClick={() => esportaAgendaExcel()} style={{border:'none',borderRadius:10,padding:'7px 12px',fontSize:12.5,fontWeight:700,background:'#E7F4EC',color:'#1F6B45',cursor:'pointer'}}>Esporta Excel</button>
        <button type="button" onClick={() => stampaAgenda()} style={{border:'none',borderRadius:10,padding:'7px 12px',fontSize:12.5,fontWeight:700,background:'#E8EEF5',color:'#1E4D73',cursor:'pointer'}}>Stampa</button>
      </div>
    {dataError && <div style={{margin:'10px 14px 0',padding:'9px 11px',borderRadius:10,background:'#F7DCD9',color:'#A3352A',fontSize:12}}>Alcuni dati non sono disponibili: {dataError}</div>}
    <div style={{padding:'14px 14px 0'}}>
      <button type="button" onClick={() => setSelectedISO('__ritardo__')} style={{width:'100%',border:'none',borderRadius:12,padding:'10px 14px',fontWeight:800,fontSize:13,cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'space-between',background:selectedISO==='__ritardo__'?'#B71C1C':'#FDECEA',color:selectedISO==='__ritardo__'?'#fff':'#B71C1C'}}>
        <span>⚠️ In ritardo</span><span>{attivitaRitardo.length}</span>
      </button>
    </div>
    <div style={{padding:'10px 14px 0',display:'flex',flexDirection:'column',gap:8}}>
      <DayButton giorno={sette[0]} large />
      <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:8}}>{sette.slice(1,4).map(d=><DayButton key={d.iso} giorno={d} />)}</div>
      <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:8}}>{sette.slice(4,7).map(d=><DayButton key={d.iso} giorno={d} />)}</div>
    </div>
    <div style={{padding:'16px 14px 90px'}}>
      {attivitaGiorno.length===0 && <Empty theme={STR_COLORS} icon={CalendarClock} text="Nessuna attività programmata per questo giorno." />}
      {urgenti.length>0 && <div style={{marginBottom:18}}><div style={{fontFamily:"'Archivo', sans-serif",fontWeight:800,fontSize:11.5,textTransform:'uppercase',letterSpacing:'.06em',marginBottom:10}}>🔴 Urgenti ({urgenti.length})</div>{urgenti.map(a=><ActivityCard key={`${a._source}-${a._kind}-${a.id}`} a={a}/>)}</div>}
      {altre.length>0 && <div><div style={{fontFamily:"'Archivo', sans-serif",fontWeight:800,fontSize:11.5,textTransform:'uppercase',letterSpacing:'.06em',marginBottom:10}}>📋 Attività ({altre.length})</div>{altre.map(a=><ActivityCard key={`${a._source}-${a._kind}-${a.id}`} a={a}/>)}</div>}
    </div>
  </div>;
}

const HUB_COLORS = {
  bg: '#EFEDE6',
  surface: '#FFFFFF',
  ink: '#20221F',
  muted: '#75786F',
  line: '#DEDBCE',
};

const MODULES = [
  {
    key: 'agenda',
    name: 'Agenda',
    desc: '',
    icon: CalendarClock,
    color: '#B71C1C',
    colorSoft: '#FDECEA',
    stat: (d, ac, ag) => {
      const tot = ag?.totale ?? 0, alta = ag?.alta ?? 0, rit = ag?.ritardo ?? 0;
      const pallino = (pieno) => <span style={{display:'inline-block',width:9,height:9,borderRadius:999,background: pieno ? '#B71C1C' : 'transparent',border:'2px solid #B71C1C',boxSizing:'border-box',marginRight:5,verticalAlign:'middle'}} />;
      return (
        <span style={{display:'inline-flex',alignItems:'center',gap:10,flexWrap:'wrap'}}>
          <span>{tot === 0 ? 'Nessuna attività oggi' : `${tot} attività oggi`}</span>
          {alta > 0 && <span style={{display:'inline-flex',alignItems:'center'}}>{pallino(true)}{alta} urgenti</span>}
          {rit > 0 && <span style={{display:'inline-flex',alignItems:'center'}}>{pallino(false)}{rit} in ritardo</span>}
        </span>
      );
    },
    isMain: true,
  },
  {
    key: 'mezzi',
    name: 'Mezzi',
    desc: 'Veicoli aziendali, interventi e scadenze',
    icon: Car,
    color: '#25454F',
    colorSoft: '#DCE7E9',
    stat: (d) => `${d.vehicles.length} veicoli`,
  },
  {
    key: 'carrozzine',
    name: 'Ausili',
    desc: 'Carrozzine e deambulatori',
    icon: Armchair,
    color: '#33594E',
    colorSoft: '#DCEAE3',
    stat: (d) => `${d.carrozzine.length} ausili`,
  },
  {
    key: 'struttura',
    name: 'Struttura',
    desc: 'Camere, interventi, scadenze e costi',
    icon: BedDouble,
    color: '#6E4A2E',
    colorSoft: '#EDE3D6',
    stat: (d) => `${d.camere.length} camere`,
  },
  {
    key: 'procedure',
    name: 'Procedure',
    desc: 'Procedure operative e documentazione',
    icon: ClipboardList,
    color: '#7A3E48',
    colorSoft: '#F0E1E4',
    stat: () => 'Procedure operative',
  },
  {
    key: 'magazzino',
    name: 'Magazzino',
    desc: 'Armadi, dotazioni e scorte',
    icon: Package,
    color: '#3B5169',
    colorSoft: '#D8E2EC',
    stat: (d) => `${(d.armadi || []).length} armadi`,
  },
  {
    key: 'rifiuti',
    name: 'Rifiuti',
    desc: 'Smaltimento, codici EER e schede di carico',
    icon: Trash2,
    color: '#2E5A3C',
    colorSoft: '#E1EFE4',
    stat: () => 'Codici EER e schede',
  },
];
function HubScreen({ onOpen, counts, alertCounts, agendaStats, nomeVisualizzato, role, permessiUtente, onSignOut, onOpenUsers, onOpenGruppi, onOpenProfilo, onOpenNotifiche, onOpenNotification }) {
  const [pannelloAperto, setPannelloAperto] = useState(false);
  const [menuAperto, setMenuAperto] = useState(false);
  const moduliVisibili = role === 'admin'
    ? MODULES
    : MODULES.filter(m => {
        if (!permessiUtente) return false;
        return [...permessiUtente].some(
          p => p === `${m.key}.visualizza` || p.startsWith(`${m.key}.`)
        );
      });

return (
  <div style={{ minHeight: '100vh', background: HUB_COLORS.bg, fontFamily: 'Inter, sans-serif', color: HUB_COLORS.ink, maxWidth: 480, margin: '0 auto' }}>
    <style>{GLOBAL_FONTS}</style>
    <div style={{ background: '#1C2321', padding: '34px 20px 30px', color: '#fff' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
        <div style={{ width: 46, height: 46, borderRadius: 13, background: 'rgba(255,255,255,0.12)', display: 'flex', alignItems: 'center', justifyContent: 'center', marginBottom: 14 }}>
          <WrenchHub size={24} />
        </div>
        <div style={{ display: 'flex', gap: 8, alignItems: 'center', position: 'relative' }}>
          <NotificationBell onOpenNotification={onOpenNotification} />
          <button type="button" onClick={() => setMenuAperto(!menuAperto)} title="Menu" aria-label="Menu" style={{ background: 'rgba(255,255,255,0.12)', border: 'none', borderRadius: 12, width: 40, height: 40, display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#FFFFFF', cursor: 'pointer' }}>
            <Menu size={20} />
          </button>
          {menuAperto && (
            <>
              <div onClick={() => setMenuAperto(false)} style={{ position: 'fixed', inset: 0, zIndex: 40 }} />
              <div style={{ position: 'absolute', top: 48, right: 0, zIndex: 50, background: '#FFFFFF', borderRadius: 14, boxShadow: '0 12px 30px rgba(0,0,0,0.25)', padding: 6, minWidth: 230 }}>
              {role === 'admin' && (
                <>
              <button type="button" onClick={() => { setMenuAperto(false); onOpenUsers(); }} style={{ display: 'flex', alignItems: 'center', gap: 12, width: '100%', border: 'none', background: 'transparent', padding: '10px 12px', borderRadius: 10, fontSize: 14, fontWeight: 600, color: '#1F2A2E', cursor: 'pointer', textAlign: 'left' }}>
                <UserCog size={18} color="#1F6B45" />
                Gestione utenti
              </button>
              <button type="button" onClick={() => { setMenuAperto(false); onOpenGruppi(); }} style={{ display: 'flex', alignItems: 'center', gap: 12, width: '100%', border: 'none', background: 'transparent', padding: '10px 12px', borderRadius: 10, fontSize: 14, fontWeight: 600, color: '#1F2A2E', cursor: 'pointer', textAlign: 'left' }}>
                <Users size={18} color="#1F6B45" />
                Gruppi e permessi
              </button>
              <button type="button" onClick={() => { setMenuAperto(false); onOpenNotifiche(); }} style={{ display: 'flex', alignItems: 'center', gap: 12, width: '100%', border: 'none', background: 'transparent', padding: '10px 12px', borderRadius: 10, fontSize: 14, fontWeight: 600, color: '#1F2A2E', cursor: 'pointer', textAlign: 'left' }}>
                <BellOff size={18} color="#8A6000" />
                Gestione notifiche
              </button>
                  <div style={{ height: 1, background: '#EEE9DD', margin: '6px 8px' }} />
                </>
              )}
              <button type="button" onClick={() => { setMenuAperto(false); onSignOut(); }} style={{ display: 'flex', alignItems: 'center', gap: 12, width: '100%', border: 'none', background: 'transparent', padding: '10px 12px', borderRadius: 10, fontSize: 14, fontWeight: 600, color: '#A3352A', cursor: 'pointer', textAlign: 'left' }}>
                <LogOut size={18} color="#A3352A" />
                Esci
              </button>
              </div>
            </>
          )}
        </div>
        </div>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12 }}>
          <div style={{ minWidth: 0 }}>
            <div style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: 26 }}>Manutenzione</div>
            <div style={{ fontSize: 13.5, opacity: 0.7, marginTop: 4 }}>Scegli un modulo per iniziare</div>
          </div>
          <button type="button" onClick={() => setPannelloAperto(true)} title="Pannello utente" aria-label="Pannello utente" style={{ width: 66, height: 66, borderRadius: 18, border: 'none', background: '#F2B233', color: '#1F2A2E', boxShadow: '0 4px 12px rgba(242,178,51,0.45)', display: 'flex', alignItems: 'center', justifyContent: 'center', cursor: 'pointer', flexShrink: 0 }}>
            <UserRound size={34} />
          </button>
        </div>
        {pannelloAperto && <PannelloUtente onClose={() => setPannelloAperto(false)} />}
        <div style={{ fontSize: 13.5, opacity: 0.85, marginTop: 12 }}>{nomeVisualizzato}</div>
      </div>

      <div style={{ padding: 16, display: 'flex', flexDirection: 'column', gap: 12 }}>
        {moduliVisibili.map(m => {
          const Icon = m.icon;
          return (
            <div
              key={m.key}
              onClick={() => onOpen(m.key)}
              style={{
                background: m.isMain ? m.colorSoft : HUB_COLORS.surface,
                border: m.isMain ? `2px solid ${m.color}30` : `1px solid ${HUB_COLORS.line}`,
                borderRadius: 16, padding: 16, display: 'flex', alignItems: 'center', gap: 14, cursor: 'pointer',
                boxShadow: m.isMain ? '0 2px 10px rgba(183,28,28,0.10)' : 'none',
              }}
            >
              <div style={{ width: 50, height: 50, borderRadius: 13, background: m.isMain ? `${m.color}18` : m.colorSoft, display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0 }}>
                <Icon size={m.isMain ? 27 : 24} color={m.color} />
              </div>
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontFamily: "'Archivo', sans-serif", fontWeight: 800, fontSize: m.isMain ? 20 : 16.5, marginBottom: m.isMain ? 4 : 2, color: m.isMain ? m.color : HUB_COLORS.ink }}>{m.name}</div>
                {m.desc && <div style={{ fontSize: 12.5, color: HUB_COLORS.muted, marginBottom: 6 }}>{m.desc}</div>}
                <div style={{ display: 'flex', alignItems: 'center', gap: 7 }}>
  <span style={{ fontSize: 11, fontWeight: 700, color: m.color, background: m.isMain ? `${m.color}18` : m.colorSoft, padding: '2.5px 8px', borderRadius: 999 }}>
    {m.stat(counts, alertCounts, agendaStats)}
  </span>

  {alertCounts?.[m.key] > 0 && (
    <span style={{
      minWidth: 21,
      height: 21,
      padding: '0 6px',
      borderRadius: 999,
      background: '#E53935',
      color: '#fff',
      fontSize: 11,
      fontWeight: 800,
      display: 'inline-flex',
      alignItems: 'center',
      justifyContent: 'center',
      boxSizing: 'border-box'
    }}>
      {alertCounts[m.key]}
    </span>
  )}
</div>
              </div>
              <ChevronRight size={19} color={HUB_COLORS.muted} />
            </div>
          );
        })}

        <div style={{ border: `1.5px dashed ${HUB_COLORS.line}`, borderRadius: 16, padding: '20px 16px', textAlign: 'center', color: HUB_COLORS.muted, fontSize: 12.5 }}>
          Altri moduli in arrivo
        </div>
      </div>
    </div>
  );
}

/* =========================================================================
   APP RADICE — passa dall'Hub ai moduli, mantenendo ciascuno indipendente
   ========================================================================= */

/* ============================================================
   NOTIFICHE PUSH — Service Worker + Web Push
   ============================================================ */

const VAPID_PUBLIC_KEY = import.meta.env.VITE_VAPID_PUBLIC_KEY || '';

function urlBase64ToUint8Array(base64String) {
  try {
    const padding = '='.repeat((4 - base64String.length % 4) % 4);
    const base64 = (base64String + padding).replace(/-/g, '+').replace(/_/g, '/');
    const rawData = window.atob(base64);
    return Uint8Array.from([...rawData].map((char) => char.charCodeAt(0)));
  } catch (e) {
    if (process.env.NODE_ENV === 'development') console.warn('Invalid VAPID key:', e);
    return null;
  }
}

async function registerPush(userId) {
  if (!('serviceWorker' in navigator) || !('PushManager' in window) || !VAPID_PUBLIC_KEY) return;
  try {
    // Se userId non passato, ottieni dalla sessione attiva
    if (!userId) {
      const { data: sessionData } = await supabase.auth.getSession();
      userId = sessionData?.session?.user?.id;
    }
    if (!userId) return;

    const vapidKey = urlBase64ToUint8Array(VAPID_PUBLIC_KEY);
    if (!vapidKey) return;
    const registration = await navigator.serviceWorker.register((import.meta.env.BASE_URL || '/') + 'sw.js');
    await navigator.serviceWorker.ready;

    const existing = await registration.pushManager.getSubscription();
    const subscription = existing || await registration.pushManager.subscribe({
      userVisibleOnly: true,
      applicationServerKey: vapidKey
    });

    const json = subscription.toJSON();
    if (!json.endpoint || !json.keys?.p256dh || !json.keys?.auth) {
      throw new Error('Subscription push non valida');
    }

    const { error } = await supabase
      .from('push_subscriptions')
      .upsert({
        user_id: userId,
        endpoint: json.endpoint,
        p256dh: json.keys.p256dh,
        auth: json.keys.auth,
      }, { onConflict: 'endpoint' });

    if (error) {
      if (process.env.NODE_ENV === 'development') console.error('Errore salvataggio subscription push:', error);
    }
  } catch (e) {
    if (process.env.NODE_ENV === 'development') console.error('Push registration failed:', e);
  }
}

function playNotificationSound() {
  try {
    const ctx = new (window.AudioContext || window.webkitAudioContext)();
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.connect(gain);
    gain.connect(ctx.destination);
    osc.type = 'sine';
    osc.frequency.setValueAtTime(880, ctx.currentTime);
    osc.frequency.setValueAtTime(1100, ctx.currentTime + 0.1);
    gain.gain.setValueAtTime(0.3, ctx.currentTime);
    gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.4);
    osc.start();
    osc.stop(ctx.currentTime + 0.4);
    if (navigator.vibrate) navigator.vibrate([200, 100, 200]);
  } catch (e) {
    if (process.env.NODE_ENV === 'development') console.warn('playNotificationSound failed:', e);
  }
}

class ErroreSchermata extends React.Component {
  constructor(props) { super(props); this.state = { errore: null }; }
  static getDerivedStateFromError(errore) { return { errore }; }
  render() {
    if (this.state.errore) return (
      <div style={{ minHeight:'100vh', background:'#F3F1EA', display:'flex', flexDirection:'column', alignItems:'center', justifyContent:'center', padding:24, textAlign:'center', fontFamily:'Inter, sans-serif' }}>
        <div style={{ fontWeight:800, fontSize:18, marginBottom:8 }}>Questa schermata non si è aperta</div>
        <div style={{ fontSize:13, color:'#6E7972', marginBottom:16, maxWidth:360 }}>{String((this.state.errore && this.state.errore.message) || 'Errore imprevisto')}</div>
        <button type="button" onClick={() => window.location.reload()} style={{ padding:'11px 18px', borderRadius:12, border:'none', background:'#25454F', color:'#fff', fontWeight:700 }}>Ricarica l'app</button>
      </div>
    );
    return this.props.children;
  }
}

export default function ManutenzioneApp(props) {
  return <ErroreSchermata><ManutenzioneAppBase {...props} /></ErroreSchermata>;
}

function ManutenzioneAppBase() {
  if (!supabaseConfigured) {
    return (
      <div style={{ minHeight: '100vh', background: '#1C2321', color: '#fff', display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 24, fontFamily: 'sans-serif', textAlign: 'center' }}>
        <div style={{ maxWidth: 380 }}>
          <div style={{ fontWeight: 800, fontSize: 20, marginBottom: 10 }}>Configurazione mancante</div>
          <div style={{ fontSize: 14, opacity: 0.8, lineHeight: 1.5 }}>
            Mancano le variabili <code>VITE_SUPABASE_URL</code> e <code>VITE_SUPABASE_ANON_KEY</code>.<br /><br />
            Su GitHub: <b>Settings → Secrets and variables → Actions</b>, verifica che i due secret esistano con questi nomi esatti, poi rilancia il deploy (<b>Actions → il workflow più recente → Re-run all jobs</b>).
          </div>
        </div>
      </div>
    );
  }

  const [screen, setScreen] = useState('hub'); // 'hub' | 'mezzi' | 'carrozzine' | 'struttura' | 'utenti' | 'gruppi' | 'profilo' | 'notifiche'
  const [notificationTarget, setNotificationTarget] = useState(null);
  const [counts, setCounts] = useState({ vehicles: [], carrozzine: [], camere: [] });
  const [alertCounts, setAlertCounts] = useState({ mezzi: 0, carrozzine: 0, struttura: 0 });
  const { session, profile, permessi, gruppoIds, refreshProfile, passwordRecovery, clearPasswordRecovery, authLoading, signOut } = useAuth();
  // Dati dell'Agenda per il conteggio della card: stesse regole della schermata Agenda.
  const [agendaRows, setAgendaRows] = useState({ interventi: [], manutenzioni: [], ricorrenti: [], maints: [], veicoli: [], carrozzine: [], bagni: { giri: [], luoghi: [], elementi: [] } });
  useEffect(() => {
    if (!session) return undefined;
    let mounted = true;
    const carica = async () => {
      const [i, m, r, mt, vv, cc, gg, ll, ee] = await Promise.all([
        supabase.from('interventi').select('*'),
        supabase.from('manutenzioni').select('*'),
        supabase.from('manutenzioni_ricorrenti').select('*'),
        supabase.from('maints').select('*'),
        supabase.from('vehicles').select('*'),
        supabase.from('carrozzine').select('*'),
        supabase.from('giri_manutenzione').select('*'),
        supabase.from('luoghi_bagno').select('*'),
        supabase.from('elementi_bagno').select('*'),
      ]);
      if (!mounted) return;
      setAgendaRows({ interventi: i.data || [], manutenzioni: m.data || [], ricorrenti: r.data || [], maints: mt.data || [], veicoli: vv.data || [], carrozzine: cc.data || [], bagni: { giri: gg.data || [], luoghi: ll.data || [], elementi: ee.data || [] } });
    };
    carica();
    const ch = supabase.channel('hub-agenda')
      .on('postgres_changes', { event: '*', schema: 'public', table: 'interventi' }, carica)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'manutenzioni' }, carica)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'manutenzioni_ricorrenti' }, carica)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'maints' }, carica)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'vehicles' }, carica)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'carrozzine' }, carica)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'giri_manutenzione' }, carica)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'luoghi_bagno' }, carica)
      .on('postgres_changes', { event: '*', schema: 'public', table: 'elementi_bagno' }, carica)
      .subscribe();
    return () => { mounted = false; supabase.removeChannel(ch); };
  }, [session]);

  const agendaStats = useMemo(() => {
    const oggi = todayISO();
    const adminRadice = profile?.role === 'admin';
    const giorno = filtraAttivitaGiorno(costruisciAttivitaAgenda(agendaRows.interventi, agendaRows.manutenzioni, agendaRows.ricorrenti, agendaRows.maints, agendaRows.veicoli, agendaRows.carrozzine, agendaRows.bagni).filter(a => attivitaVisibile(a, adminRadice, (c) => !!(permessi && permessi.has(c)))), oggi, oggi);
    const visibili = costruisciAttivitaAgenda(agendaRows.interventi, agendaRows.manutenzioni, agendaRows.ricorrenti, agendaRows.maints, agendaRows.veicoli, agendaRows.carrozzine, agendaRows.bagni).filter(a => attivitaVisibile(a, adminRadice, (c) => !!(permessi && permessi.has(c))));
    const ritardo = visibili.filter(a => (a._kind === 'intervento' || a._kind === 'manutenzione' || a._kind === 'mezzo') && a._date && a._date < oggi).length;
    // Urgenti: quelle di oggi + quelle scadute ad alta priorita' (una sola volta ciascuna).
    // In ritardo: solo le scadute NON urgenti, cosi' nessuna attivita' e' contata due volte.
    const giornoAperte = giorno.filter(a => !((a._kind === 'manutenzione' || a._kind === 'ricorrente') && a.ultimaEsecuzione === oggi));
    const aperte = visibili.filter(a => a._kind === 'intervento' || a._kind === 'manutenzione' || a._kind === 'mezzo' || a._kind === 'ricorrente');
    const isUrg = (a) => a.priorita === 'Alta' || a.priorita === 'Urgente';
    const isRit = (a) => !!(a._date && a._date < oggi);
    const urgenti = giornoAperte.filter(isUrg).length + aperte.filter(a => isRit(a) && isUrg(a)).length;
    const soloRitardo = aperte.filter(a => isRit(a) && !isUrg(a)).length;
    return { totale: giornoAperte.length, alta: urgenti, ritardo: soloRitardo };
  }, [agendaRows, permessi, profile]);
  const notificheCtx = useNotifications(session?.user?.id || null, profile?.role || 'lettore');

  useEffect(() => {
    if (session?.user?.id) registerPush(session.user.id);
  }, [session?.user?.id]);

  useHardwareBack();
  useBackable(screen, setScreen);

  const goHome = () => {
    setNotificationTarget(null);
    setScreen('hub');
  };

  const openNotificationTarget = (n) => {
    const modulo = NOTIFICA_TIPI[n?.tipo]?.modulo;
    if (!modulo || !n?.link_id) return;
    setNotificationTarget(n);
    setScreen(modulo);
  };

  // Carica conteggi reali da Supabase per l'Hub
  useEffect(() => {
    if (!session) return;
    let mounted = true;
    (async () => {
const [
  vRes,
  cRes,
  caRes,
  armRes,
  vAlertRes,
  cAlertRes,
  caAlertRes,
] = await Promise.all([
  supabase.from('vehicles').select('*', { count: 'exact', head: true }),
  supabase.from('carrozzine').select('*', { count: 'exact', head: true }),
  supabase.from('camere').select('*', { count: 'exact', head: true }),
  supabase.from('armadi').select('*', { count: 'exact', head: true }),

  // Segnalazioni aperte Mezzi
  supabase
    .from('maints')
    .select('*', { count: 'exact', head: true })
    .eq('tipo', 'Segnalazione anomalia')
    .neq('stato', 'Chiuso'),

  // Segnalazioni aperte Carrozzine
  supabase
    .from('interventi')
    .select('*', { count: 'exact', head: true })
    .eq('tipologia', 'carrozzina')
    .neq('stato', 'Chiuso'),

  // Interventi aperti Struttura
  supabase
    .from('interventi')
    .select('*', { count: 'exact', head: true })
    .neq('stato', 'Chiuso')
    .or('tipologia.is.null,tipologia.neq.carrozzina'),

]);
      if (!mounted) return;
      const vc = vRes.count ?? 0;
      const cc = cRes.count ?? 0;
      const ca = caRes.count ?? 0;
      const arm = armRes.count ?? 0;
      setCounts({
        vehicles: Array(vc || 0).fill(null),
        carrozzine: Array(cc || 0).fill(null),
        camere: Array(ca || 0).fill(null),
        armadi: Array(arm || 0).fill(null),
      });

setAlertCounts({
  mezzi: vAlertRes.count ?? 0,
  carrozzine: cAlertRes.count ?? 0,
  struttura: caAlertRes.count ?? 0,
});
    })();
    return () => { mounted = false; };
  }, [session]);

  if (authLoading) {
    return (
      <div style={{ minHeight: '100vh', background: '#1C2321', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#fff', fontFamily: 'Inter, sans-serif', fontSize: 13.5, opacity: 0.7 }}>
        Caricamento…
      </div>
    );
  }
  if (!session) return <AuthScreen />;
  if (passwordRecovery) return <NewPasswordScreen onDone={clearPasswordRecovery} />;

  const role = profile?.role || 'lettore';
  const nome = profile?.nome || '';
  const cognome = profile?.cognome || '';

  return (
    <NotificheContext.Provider value={notificheCtx}>
    <RoleContext.Provider value={{ role, email: session.user.email, nome, cognome, userId: session.user.id, permessi, gruppoIds }}>
      {screen === 'agenda' && <AgendaModule onHome={goHome} onOpenModule={(modulo, target) => { setNotificationTarget(target || null); setScreen(modulo); }} />}
      {screen === 'mezzi' && <MezziModule onHome={goHome} initialNotification={notificationTarget} />}
      {screen === 'carrozzine' && <CarrozzineModule onHome={goHome} initialNotification={notificationTarget} />}
      {screen === 'struttura' && <StrutturaModule onHome={goHome} initialNotification={notificationTarget} onOpenModulo={(modulo, target) => { setNotificationTarget(target); setScreen(modulo); }} />}
      {screen === 'procedure' && <ProcedureModule onHome={goHome} initialNotification={notificationTarget} />}
      {screen === 'magazzino' && <MagazzinoModule onHome={goHome} initialNotification={notificationTarget} />}
          {screen === 'rifiuti' && <RifiutiModule onHome={goHome} />}
      {screen === 'utenti' && <UtentiScreen onHome={() => setScreen('hub')} myUserId={session.user.id} />}
      {screen === 'gruppi' && <GruppiScreen onHome={() => setScreen('hub')} />}
      {screen === 'gestione-notifiche' && <GestioneNotificheScreen onHome={() => setScreen('hub')} myUserId={session.user.id} />}
      {screen === 'profilo' && (
        <ProfiloScreen onHome={() => setScreen('hub')} profile={{ ...profile, email: session.user.email }} onSaved={refreshProfile} />
      )}
      {screen === 'hub' && (
        <HubScreen
          onOpen={setScreen}
          counts={counts}
          alertCounts={alertCounts}
          agendaStats={agendaStats}
          nomeVisualizzato={nomeVisualizzato({ nome, cognome, email: session.user.email })}
          role={role}
          permessiUtente={permessi}
          onSignOut={signOut}
          onOpenUsers={() => setScreen('utenti')}
          onOpenGruppi={() => setScreen('gruppi')}
          onOpenProfilo={() => setScreen('profilo')}
          onOpenNotifiche={() => setScreen('gestione-notifiche')}
          onOpenNotification={openNotificationTarget}
        />
      )}
    </RoleContext.Provider>
    </NotificheContext.Provider>
  );
}