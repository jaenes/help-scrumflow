/* =====================================================================
   HeLP ScrumFlow – Plattform-Schicht

   Zwei Modi mit derselben Schnittstelle:
   - "demo": Beispielklasse im localStorage dieses Browsers
   - "m365": Anmeldung über das Schulkonto (in Teams per Nested App
             Authentication), Daten in SharePoint-Listen des Klassenteams
             (Weg A: Wer im Team ist, kann die Projekte des Teams lesen;
             Teambesitzer:innen gelten als Lehrkräfte)

   „Ort“ = ein Klassenteam mit seiner SharePoint-Seite und den vier Listen –
   oder ein privater Kanal darin: Der hat eine eigene SharePoint-Seite, die
   nur seine Mitglieder sehen (auch Teambesitzer:innen und Admins nicht, solange
   sie nicht Mitglied des Kanals sind).
   In einer Team-Registerkarte gibt es genau einen Ort, in der persönlichen
   App alle Teams, in denen man Mitglied ist und in denen ScrumFlow läuft.

   Lesen synchron aus dem Zwischenspeicher (P.projekte() …),
   Schreiben asynchron (await P.speichereAufgabe(…) …).
   ===================================================================== */
(() => {
'use strict';

const MSAL_URL = 'https://cdn.jsdelivr.net/npm/@azure/msal-browser@5.27.0/+esm';
const TEAMS_URL = 'https://res.cdn.office.net/teams-js/2.56.0/js/MicrosoftTeams.min.js';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const SCOPES = ['User.Read', 'Sites.ReadWrite.All', 'GroupMember.Read.All', 'Team.ReadBasic.All', 'Channel.ReadBasic.All', 'ChannelMember.Read.All'];
const SCOPES_LISTEN = ['Sites.Manage.All'];
const SCOPE_AKTIVITAET = 'TeamsActivity.Send';   // nur wenn config.benachrichtigungen = true (Admin-Zustimmung nötig)
const LISTEN = { projekte: 'ScrumFlow Projekte', aufgaben: 'ScrumFlow Aufgaben', kommentare: 'ScrumFlow Kommentare', verlauf: 'ScrumFlow Verlauf' };
const SPALTEN = {
  projekte: [{ name: 'Daten', text: { allowMultipleLines: true, textType: 'plain' } }],
  aufgaben: [{ name: 'ProjektId', text: {} }, { name: 'Daten', text: { allowMultipleLines: true, textType: 'plain' } }],
  kommentare: [{ name: 'ProjektId', text: {} }, { name: 'AufgabeId', text: {} }, { name: 'Text', text: { allowMultipleLines: true, textType: 'plain' } }],
  // Stand-ups, Ereignisse (Zeitleiste) und Planning-Poker-Stimmen: je ein Eintrag, damit sich niemand gegenseitig überschreibt
  verlauf: [{ name: 'ProjektId', text: {} }, { name: 'Art', text: {} }, { name: 'Daten', text: { allowMultipleLines: true, textType: 'plain' } }],
};

const url = new URL(location.href);
const imTeams = url.searchParams.get('teams') === '1';

/* ---------------------------------------------------------------- Hilfen */
const lokal = {
  lies(k, d) { try { const v = localStorage.getItem('sf.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  schreib(k, v) { try { localStorage.setItem('sf.' + k, JSON.stringify(v)); } catch { /* blockiert */ } },
  loesch(k) { try { localStorage.removeItem('sf.' + k); } catch { /* egal */ } },
};
const kopie = o => JSON.parse(JSON.stringify(o));
const neueId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const ladeSkript = src => new Promise((ok, fehler) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => fehler(new Error('Konnte ' + src + ' nicht laden')); document.head.appendChild(s); });
class Fehler extends Error { constructor(text, extern = false, status = 0) { super(text); this.extern = extern; this.status = status; } }

/* ---------------------------------------------------------------- Zustand */
const P = {
  modus: 'demo',
  imTeams,
  config: null,
  nutzer: { id: 'demo', name: 'Demo', mail: '' },
  ansicht: 'team',          // team: Registerkarte im Klassenteam · persoenlich: App in der linken Leiste / Browser
  lehrkraft: false,         // Teambesitzer:in oder in der Lehrkräfte-Gruppe
  admin: false,             // Scrum-Admin laut config.admins: darf Projekte abschließen, sichern und löschen
  teams: { team: '', teamId: '', kanal: '', theme: 'default' },
  hinweise: [],
};
const daten = { orte: [], projekte: [], aufgaben: [], kommentare: [], verlauf: [] };
// SharePoint-Listeneintrag zu jedem Objekt (id → { ort, item })
const items = {};

/* ====================================================================
   START
   ==================================================================== */
P.start = async (meldung = () => {}) => {
  try { const r = await fetch('config.json', { cache: 'no-store' }); if (r.ok) P.config = await r.json(); } catch { /* offline */ }
  const c = P.config || {};
  P.modus = c.clientId && c.tenantId && url.searchParams.get('demo') !== '1' ? 'm365' : 'demo';
  if (c.benachrichtigungen && !SCOPES.includes(SCOPE_AKTIVITAET)) SCOPES.push(SCOPE_AKTIVITAET);

  if (imTeams) { meldung('Verbinde mit Teams …'); await teamsStart(); }
  P.ansicht = P.teams.teamId ? 'team' : 'persoenlich';

  if (P.modus === 'demo') { demoStart(); return P; }

  meldung('Anmeldung …');
  await anmelden();
  meldung('Lade Projekte …');
  if (P.ansicht === 'team') await teamLaden(meldung);
  else await alleTeamsLaden(meldung);
  return P;
};

/* ---------------------------------------------------------------- Teams */
async function teamsStart() {
  await ladeSkript(TEAMS_URL);
  const T = window.microsoftTeams;
  const zeit = new Promise((_, nein) => setTimeout(() => nein(new Error('Zeitüberschreitung')), 8000));
  try { await Promise.race([T.app.initialize(), zeit]); }
  catch (e) {
    console.warn('Teams-Start:', e);
    throw new Fehler('ScrumFlow wurde mit der Teams-Adresse geöffnet, läuft aber nicht in Teams. Im Browser bitte die Adresse ohne „?teams=1“ verwenden.');
  }
  const ctx = await T.app.getContext();
  P.teams = {
    team: ctx.team?.displayName || '',
    teamId: ctx.team?.groupId || '',
    rolle: ctx.team?.userRole,                       // 0 = Besitzer:in, 1 = Mitglied, 2 = Gast
    kanal: ctx.channel?.displayName || '',
    kanalId: ctx.channel?.id || '',
    katalogId: ctx.app?.appId?.toString?.() || '',
    kanalTyp: ctx.channel?.membershipType || '',      // Regular · Private · Shared
    unterseite: ctx.page?.subPageId || '',             // aus einem Link in einer Benachrichtigung
    spSeite: ctx.sharePointSite?.teamSitePath ? { host: ctx.sharePointSite.teamSiteDomain, pfad: ctx.sharePointSite.teamSitePath } : null,
    theme: ctx.app?.theme || 'default',
    seite: ctx.page?.frameContext || '',
    nutzer: ctx.user?.displayName || '',
    mail: ctx.user?.userPrincipalName || '',
  };
  setzeTheme(P.teams.theme);
  T.app.registerOnThemeChangeHandler(setzeTheme);
}
function setzeTheme(t) { document.documentElement.dataset.theme = t === 'dark' || t === 'contrast' ? 'dark' : 'light'; }
P.teamsSDK = () => window.microsoftTeams;
P.appUrl = () => (P.config?.appUrl || location.origin + location.pathname.replace(/[^/]*$/, ''));
P.oeffneExtern = (link) => {
  if (imTeams && window.microsoftTeams) window.microsoftTeams.app.openLink(link);
  else window.open(link, '_blank', 'noopener');
};
/* Teams-Chat mit vorbereiteter Nachricht (ersetzt die E-Mail-Erinnerungen aus der Base44-Fassung) */
P.chatLink = (mails, text) => {
  const u = new URL('https://teams.microsoft.com/l/chat/0/0');
  u.searchParams.set('users', mails.join(','));
  if (text) u.searchParams.set('message', text);
  return u.href;
};

/* ====================================================================
   DEMO
   ==================================================================== */
const DEMO_LEUTE = {
  berger: { id: 'l-berger', name: 'Frau Berger', mail: 'berger@schule.example', besitzer: true },
  yilmaz: { id: 'l-yilmaz', name: 'Herr Yilmaz', mail: 'yilmaz@schule.example', besitzer: true },
  mia: { id: 's-mia', name: 'Mia Schneider', mail: 'mia.schneider@schule.example' },
  leon: { id: 's-leon', name: 'Leon Weber', mail: 'leon.weber@schule.example' },
  aylin: { id: 's-aylin', name: 'Aylin Demir', mail: 'aylin.demir@schule.example' },
  jonas: { id: 's-jonas', name: 'Jonas Fischer', mail: 'jonas.fischer@schule.example' },
  sophie: { id: 's-sophie', name: 'Sophie Wagner', mail: 'sophie.wagner@schule.example' },
  elias: { id: 's-elias', name: 'Elias Hoffmann', mail: 'elias.hoffmann@schule.example' },
  lena: { id: 's-lena', name: 'Lena Schäfer', mail: 'lena.schaefer@schule.example' },
  noah: { id: 's-noah', name: 'Noah Becker', mail: 'noah.becker@schule.example' },
};
const person = p => ({ id: p.id, name: p.name, mail: p.mail });

const DOD_VORSCHLAG = ['Ergebnis liegt im Teams-Ordner des Projekts', 'Ein anderes Teammitglied hat es geprüft', 'Rechtschreibung und Quellen sind geprüft'];
P.DOD_VORSCHLAG = DOD_VORSCHLAG;

function demoBeispiel() {
  const L = DEMO_LEUTE, tag = 864e5, std = 36e5;
  const heute = new Date(); heute.setHours(8, 0, 0, 0);
  const t = (tage, stunden = 0) => new Date(heute.getTime() + tage * tag + stunden * std).toISOString();
  const projekte = [
    { id: 'p-web', name: 'Website für die Schülerfirma', kuerzel: 'WEB1', farbe: 'pink',
      userStory: 'Als Kundin der Schülerfirma\nmöchte ich das Angebot online ansehen und bestellen,\ndamit ich nicht extra in die Pause kommen muss.',
      mitglieder: [L.mia, L.leon, L.aylin].map(person), betreuung: person(L.berger), sprintAktuell: 2,
      sprints: [{ nr: 1, start: t(-9), ende: t(-2), ziel: 'Design steht und die Startseite ist online.', po: person(L.mia), sm: person(L.leon) },
        { nr: 2, start: t(-2), ende: t(5), ziel: 'Kund:innen können das Sortiment ansehen und bestellen.', po: person(L.mia), sm: person(L.aylin) }, { nr: 3, start: t(5), ende: t(12) }],
      zeitraum: { start: t(-9), ende: t(12), von: person(L.berger) }, termineFest: true,
      dod: DOD_VORSCHLAG.slice(),
      retros: [{ sprint: 1, gut: 'Wir haben uns schnell auf ein Design geeinigt.', schwierig: 'Die Bilder der Produkte haben gefehlt.', besser: 'Früher bei der Schülerfirma nachfragen, was wir brauchen.', datum: t(-2), von: person(L.leon) }],
      nachricht: { text: 'Die Schülerfirma wünscht sich zusätzlich eine Seite mit Öffnungszeiten. Bitte ins Product Backlog aufnehmen.', von: person(L.berger), datum: t(-1) },
      angelegt: t(-10), angelegtVon: person(L.mia) },
    { id: 'p-vid', name: 'Erklärvideo Datenschutz', kuerzel: 'VID2', farbe: 'tuerkis',
      userStory: 'Als Schüler:in der Klasse 9\nmöchte ich in drei Minuten verstehen, was mit meinen Daten in Apps passiert,\ndamit ich bewusster entscheide, was ich teile.',
      mitglieder: [L.jonas, L.sophie].map(person), betreuung: person(L.yilmaz), sprintAktuell: 1,
      sprints: [{ nr: 1, start: t(0, 0), ende: t(0, 2) }, { nr: 2, start: t(0, 2), ende: t(0, 4) }, { nr: 3, start: t(0, 4), ende: t(0, 6) }], dod: DOD_VORSCHLAG.slice(),
      retros: [], nachricht: null, angelegt: t(-1), angelegtVon: person(L.jonas) },
    { id: 'p-umf', name: 'Umfrage Mensa-Essen', kuerzel: 'UMF', farbe: 'violett',
      userStory: 'Als Mensa-Team\nmöchten wir wissen, welche Gerichte gut ankommen,\ndamit weniger Essen weggeworfen wird.',
      mitglieder: [L.elias, L.lena, L.noah].map(person), betreuung: person(L.berger), sprintAktuell: 1,
      sprints: [{ nr: 1, start: t(-3), ende: t(4), ziel: 'Der Fragebogen hängt in der Mensa aus.', po: person(L.lena), sm: person(L.elias) }], dod: DOD_VORSCHLAG.slice(), retros: [], nachricht: null, angelegt: t(-4), angelegtVon: person(L.elias) },
  ];
  let r = 0;
  const a = (projektId, titel, status, extra = {}) => ({ id: 'a' + (++r), projektId, titel, status, prio: 'mittel', punkte: null, sprint: null, zustaendig: null, beschreibung: '', reihenfolge: r, dateien: [], ...extra });
  const aufgaben = [
    a('p-web', 'Startseite gestalten', 'erledigt', { sprint: 1, punkte: 3, zustaendig: person(L.aylin), prio: 'hoch' }),
    a('p-web', 'Farben und Logo festlegen', 'erledigt', { sprint: 1, punkte: 2, zustaendig: person(L.mia) }),
    a('p-web', 'Produktfotos machen', 'arbeit', { sprint: 2, punkte: 3, zustaendig: person(L.leon), beschreibung: 'Alle 12 Produkte vor weißem Hintergrund, quadratisch.' }),
    a('p-web', 'Bestellformular bauen', 'todo', { sprint: 2, punkte: 5, zustaendig: person(L.mia), prio: 'hoch' }),
    a('p-web', 'Impressum mit der Schulleitung klären', 'review', { sprint: 2, punkte: 1, zustaendig: person(L.aylin) }),
    a('p-web', 'Seite mit Öffnungszeiten', 'backlog', { prio: 'niedrig' }),
    a('p-web', 'Test mit fünf Mitschüler:innen', 'backlog', { punkte: 2 }),
    a('p-vid', 'Drehbuch schreiben', 'arbeit', { sprint: 1, punkte: 3, zustaendig: person(L.sophie), prio: 'hoch' }),
    a('p-vid', 'Beispiele für App-Berechtigungen sammeln', 'todo', { sprint: 1, punkte: 2, zustaendig: person(L.jonas) }),
    a('p-vid', 'Sprechertext aufnehmen', 'backlog', { punkte: 2 }),
    a('p-vid', 'Schnitt und Untertitel', 'backlog', { punkte: 5 }),
    a('p-umf', 'Fragebogen entwerfen', 'erledigt', { sprint: 1, punkte: 3, zustaendig: person(L.lena) }),
    a('p-umf', 'Fragebogen in Forms anlegen', 'review', { sprint: 1, punkte: 2, zustaendig: person(L.noah) }),
    a('p-umf', 'Plakat mit QR-Code für die Mensa', 'arbeit', { sprint: 1, punkte: 2, zustaendig: person(L.elias) }),
    a('p-umf', 'Ergebnisse auswerten', 'backlog', { punkte: 5 }),
  ];
  const kommentare = [
    { id: 'k1', aufgabeId: 'a3', projektId: 'p-web', text: 'Ich bringe am Donnerstag die Fotobox mit.', von: person(L.leon), datum: t(-1, 3), lehrkraft: false },
    { id: 'k2', aufgabeId: 'a5', projektId: 'p-web', text: 'Schaut euch die Vorlage im Kursnotizbuch an, da steht alles drin.', von: person(L.berger), datum: t(-1, 5), lehrkraft: true },
  ];
  const v = (projektId, art, wer, wann, felder) => ({ id: 'v' + (++r), projektId, art, von: person(wer), datum: wann, ...felder });
  const verlauf = [
    v('p-web', 'ereignis', L.mia, t(-10), { text: 'hat das Projekt angelegt' }),
    v('p-web', 'ereignis', L.aylin, t(-4, 5), { text: '„Startseite gestalten“ → Erledigt', aufgabeId: 'a1' }),
    v('p-web', 'ereignis', L.mia, t(-3, 2), { text: '„Farben und Logo festlegen“ → Erledigt', aufgabeId: 'a2' }),
    v('p-web', 'ereignis', L.leon, t(-2), { text: 'hat Sprint 1 abgeschlossen (Retrospektive eingetragen)' }),
    v('p-web', 'ereignis', L.leon, t(-1, 3), { text: '„Produktfotos machen“ → In Arbeit', aufgabeId: 'a3' }),
    v('p-web', 'ereignis', L.aylin, t(-1, 4), { text: '„Impressum mit der Schulleitung klären“ → Review', aufgabeId: 'a5' }),
    v('p-web', 'standup', L.leon, t(-1, 2), { sprint: 2, gemacht: 'Liste der Produkte von der Schülerfirma geholt.', naechstes: 'Produktfotos machen.', hindernis: 'Wir haben keinen weißen Hintergrund für die Fotos.', geloest: false }),
    v('p-web', 'standup', L.mia, t(-1, 2), { sprint: 2, gemacht: 'Entwurf für das Bestellformular.', naechstes: 'Formular in Forms bauen.', hindernis: '', geloest: false }),
    v('p-vid', 'ereignis', L.jonas, t(-1), { text: 'hat das Projekt angelegt' }),
    v('p-umf', 'ereignis', L.elias, t(-4), { text: 'hat das Projekt angelegt' }),
    v('p-umf', 'ereignis', L.lena, t(-4, 4), { text: '„Fragebogen entwerfen“ → Erledigt', aufgabeId: 'a12' }),
    v('p-umf', 'ereignis', L.noah, t(-4, 5), { text: '„Fragebogen in Forms anlegen“ → Review', aufgabeId: 'a13' }),
  ];
  aufgaben.find(x => x.id === 'a1').erledigtAm = t(-4, 5);
  aufgaben.find(x => x.id === 'a2').erledigtAm = t(-3, 2);
  aufgaben.find(x => x.id === 'a12').erledigtAm = t(-4, 4);
  return { projekte, aufgaben, kommentare, verlauf };
}

function demoStart() {
  const gespeichert = lokal.lies('demo', null);
  const d = gespeichert || demoBeispiel();
  daten.projekte = d.projekte; daten.aufgaben = d.aufgaben; daten.kommentare = d.kommentare; daten.verlauf = d.verlauf || [];
  const ort = { nr: 0, name: P.teams.team || 'BG 12b · Wirtschaft', teamId: 'demo', mitglieder: Object.values(DEMO_LEUTE).map(p => ({ ...p, besitzer: !!p.besitzer })) };
  daten.orte = [ort];
  [...daten.projekte, ...daten.aufgaben, ...daten.kommentare, ...daten.verlauf].forEach(o => { o._ort = 0; });
  if (P.ansicht === 'persoenlich' && !imTeams) P.ansicht = lokal.lies('demo.ansicht', 'team');
  P.setzeDemoRolle(lokal.lies('demo.rolle', 'schueler'));
}
function demoSichern() {
  const ohne = l => l.map(o => { const k = { ...o }; delete k._ort; return k; });
  lokal.schreib('demo', { projekte: ohne(daten.projekte), aufgaben: ohne(daten.aufgaben), kommentare: ohne(daten.kommentare), verlauf: ohne(daten.verlauf) });
}
P.setzeDemoRolle = (rolle) => {
  if (P.modus !== 'demo') return;
  lokal.schreib('demo.rolle', rolle);
  P.lehrkraft = rolle === 'lehrkraft' || rolle === 'admin';
  P.admin = rolle === 'admin';
  P.nutzer = person(P.lehrkraft ? DEMO_LEUTE.berger : DEMO_LEUTE.mia);
};
P.demoRolle = () => (P.admin ? 'admin' : P.lehrkraft ? 'lehrkraft' : 'schueler');
P.setzeDemoAnsicht = (a) => { if (P.modus === 'demo') { P.ansicht = a; lokal.schreib('demo.ansicht', a); } };
P.demoZuruecksetzen = () => { lokal.loesch('demo'); demoStart(); };

/* ====================================================================
   MICROSOFT 365: Anmeldung und Graph
   ==================================================================== */
let msal, pca, konto;

async function anmelden() {
  const c = P.config;
  msal = await import(MSAL_URL);
  const konf = {
    auth: { clientId: c.clientId, authority: `https://login.microsoftonline.com/${c.tenantId}`, redirectUri: P.appUrl() },
    cache: { cacheLocation: 'localStorage' },
  };
  if (imTeams) {
    if (!window.microsoftTeams.nestedAppAuth.isNAAChannelRecommended()) {
      throw new Fehler('Diese Teams-Version unterstützt die Anmeldung von ScrumFlow noch nicht. Bitte das neue Teams verwenden oder ScrumFlow im Browser öffnen.', true);
    }
    pca = await msal.createNestablePublicClientApplication(konf);
    const anfrage = { scopes: SCOPES, account: pca.getActiveAccount() || undefined };
    try { konto = (await pca.ssoSilent(anfrage)).account; }
    catch { konto = (await pca.acquireTokenPopup(anfrage)).account; }
  } else {
    pca = await msal.createStandardPublicClientApplication(konf);
    const ergebnis = await pca.handleRedirectPromise();
    konto = ergebnis?.account || pca.getActiveAccount() || pca.getAllAccounts()[0];
    if (!konto) { await pca.loginRedirect({ scopes: SCOPES, redirectStartPage: location.href }); await new Promise(() => {}); }
  }
  pca.setActiveAccount(konto);
  const claims = konto.idTokenClaims || {};
  P.nutzer = { id: claims.oid || konto.localAccountId, name: konto.name || claims.name || konto.username, mail: (claims.preferred_username || konto.username || '').toLowerCase() };
  P.admin = (c.admins || []).map(x => String(x).toLowerCase().trim()).some(x => x && (x === P.nutzer.mail || x === P.nutzer.id));

  // Lehrkraft über die (optionale) Lehrkräfte-Gruppe – in einem Team zählt zusätzlich die Besitzerrolle
  const g = P.config.gruppen?.lehrkraefte;
  if (g) {
    if ((claims.groups || []).includes(g)) P.lehrkraftGruppe = true;
    else {
      try { P.lehrkraftGruppe = (await graph('/me/checkMemberGroups', { method: 'POST', body: JSON.stringify({ groupIds: [g] }) })).value?.includes(g); }
      catch (e) { console.warn('Gruppenprüfung nicht möglich', e); }
    }
  }
}

async function token(scopes = SCOPES) {
  try { return (await pca.acquireTokenSilent({ scopes, account: konto })).accessToken; }
  catch {
    if (imTeams) return (await pca.acquireTokenPopup({ scopes })).accessToken;
    await pca.acquireTokenRedirect({ scopes, account: konto, redirectStartPage: location.href }); return new Promise(() => {});
  }
}
let graphErsatz = null;   // nur für automatische Tests
async function graph(pfad, opt = {}) {
  if (graphErsatz) return graphErsatz(pfad, opt);
  const { scopes, roh, ...rest } = opt;
  const headers = { Authorization: 'Bearer ' + await token(scopes), Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly', ...(rest.headers || {}) };
  if (!roh) headers['Content-Type'] = 'application/json';
  const r = await fetch(pfad.startsWith('http') ? pfad : GRAPH + pfad, { ...rest, headers });
  if (r.status === 204) return null;
  const d = await r.json().catch(() => null);
  if (!r.ok) throw new Fehler(`Microsoft Graph: ${d?.error?.message || r.status}`, false, r.status);
  return d;
}
async function alleSeiten(pfad) {
  let liste = [], naechste = pfad;
  while (naechste) { const d = await graph(naechste); liste = liste.concat(d.value || []); naechste = d['@odata.nextLink']; }
  return liste;
}
/* mehrere Aufgaben mit begrenzter Parallelität */
async function parallel(liste, n, f) {
  const erg = []; let i = 0;
  await Promise.all(Array.from({ length: Math.min(n, liste.length) }, async () => { while (i < liste.length) { const k = i++; erg[k] = await f(liste[k], k); } }));
  return erg;
}

/* ---------------------------------------------------------------- Orte (Klassenteams) */
async function listenIds(siteId) {
  const d = await graph(`/sites/${siteId}/lists?$select=id,displayName&$top=999`);
  const ids = {};
  for (const [k, name] of Object.entries(LISTEN)) ids[k] = d.value.find(l => l.displayName === name)?.id || null;
  return ids;
}
async function legeListenAn(siteId, ids, meldung) {
  for (const [k, spalten] of Object.entries(SPALTEN)) {
    if (ids[k]) continue;
    meldung(`Lege Liste „${LISTEN[k]}“ an …`);
    const l = await graph(`/sites/${siteId}/lists`, { method: 'POST', scopes: SCOPES_LISTEN, body: JSON.stringify({ displayName: LISTEN[k], columns: spalten, list: { template: 'genericList', contentTypesEnabled: false } }) });
    ids[k] = l.id;
  }
}
const istPrivat = typ => /private|shared/i.test(typ || '');
/* SharePoint-Seite eines privaten (oder geteilten) Kanals */
async function kanalSeite(teamId, kanalId) {
  const f = await graph(`/teams/${teamId}/channels/${encodeURIComponent(kanalId)}/filesFolder?$select=parentReference,sharepointIds`);
  if (f.parentReference?.siteId) return f.parentReference.siteId;
  const u = new URL(f.sharepointIds.siteUrl);
  return (await graph(`/sites/${u.hostname}:${u.pathname}?$select=id`)).id;
}
/* Mitglieder eines Orts: im privaten Kanal nur die Kanalmitglieder – Lehrkraft ist, wer das Klassenteam besitzt */
async function mitgliederLaden(ort) {
  const teamId = typeof ort === 'string' ? ort : ort.teamId, kanal = typeof ort === 'object' ? ort.kanal : null;
  // Kanalmitglieder bringen Name und Mail mit. /groups/…/members liefert mit GroupMember.Read.All nur IDs.
  // Ohne privaten Kanal: Mitglieder des Hauptkanals = alle Teammitglieder.
  let kanalId = kanal?.privat ? kanal.id : null;
  if (!kanalId) { try { kanalId = (await graph(`/teams/${teamId}/primaryChannel?$select=id`)).id; } catch (e) { console.warn('Hauptkanal', e); } }
  if (kanalId) {
    try {
      const [km, besitzer] = await Promise.all([
        alleSeiten(`/teams/${teamId}/channels/${encodeURIComponent(kanalId)}/members`),
        alleSeiten(`/groups/${teamId}/owners/microsoft.graph.user?$select=id&$top=999`),
      ]);
      const b = new Set(besitzer.map(o => o.id));
      return km.filter(m => m.userId).map(m => ({ id: m.userId, name: m.displayName || m.email || '?', mail: (m.email || '').toLowerCase(), besitzer: b.has(m.userId) || (m.roles || []).includes('owner') && !kanal?.privat }))
        .sort((x, y) => (y.besitzer - x.besitzer) || x.name.localeCompare(y.name, 'de'));
    } catch (e) { if (kanal?.privat) throw e; console.warn('Kanalmitglieder', e); }
  }
  const [mitglieder, besitzer] = await Promise.all([
    alleSeiten(`/groups/${teamId}/members/microsoft.graph.user?$select=id,displayName,mail,userPrincipalName&$top=999`),
    alleSeiten(`/groups/${teamId}/owners/microsoft.graph.user?$select=id&$top=999`),
  ]);
  const b = new Set(besitzer.map(o => o.id));
  const alle = new Map(mitglieder.map(m => [m.id, m]));
  besitzer.forEach(o => { if (!alle.has(o.id)) alle.set(o.id, o); });
  return [...alle.values()].map(m => ({ id: m.id, name: m.displayName || m.mail || '?', mail: (m.mail || m.userPrincipalName || '').toLowerCase(), besitzer: b.has(m.id) }))
    .sort((x, y) => (y.besitzer - x.besitzer) || x.name.localeCompare(y.name, 'de'));
}

async function teamLaden(meldung) {
  const t = P.teams, privat = istPrivat(t.kanalTyp) && t.kanalId;
  let s;
  if (privat) {
    try { s = { id: await kanalSeite(t.teamId, t.kanalId) }; }
    catch (e) { if (!t.spSeite) throw new Fehler('Die SharePoint-Seite dieses privaten Kanals ist nicht erreichbar. (' + e.message + ')'); }
  }
  if (!s) s = t.spSeite ? await graph(`/sites/${t.spSeite.host}:${t.spSeite.pfad}?$select=id`) : await graph(`/groups/${t.teamId}/sites/root?$select=id`);
  const ids = await listenIds(s.id);
  if (Object.values(ids).some(v => !v)) {
    try { await legeListenAn(s.id, ids, meldung); }
    catch (e) { throw new Fehler('ScrumFlow konnte die Listen in diesem Team nicht anlegen. Eine Teambesitzerin oder ein Teambesitzer sollte ScrumFlow einmal öffnen. (' + e.message + ')'); }
  }
  const kanal = privat ? { id: t.kanalId, name: t.kanal, privat: true } : null;
  let mitglieder = [];
  try { mitglieder = await mitgliederLaden({ teamId: t.teamId, kanal }); }
  catch (e) { console.warn(e); P.hinweise.push(privat ? 'Die Mitglieder des privaten Kanals konnten nicht geladen werden (Berechtigung ChannelMember.Read.All?).' : 'Die Teammitglieder konnten nicht geladen werden (Berechtigung GroupMember.Read.All?).'); }
  daten.orte = [{ nr: 0, name: privat ? `${t.team} · 🔒 ${t.kanal}` : t.team, teamId: t.teamId, kanal, site: s.id, listen: ids, mitglieder }];
  const ich = mitglieder.find(m => m.id === P.nutzer.id);
  P.lehrkraft = !!(ich?.besitzer || (!mitglieder.length && t.rolle === 0) || P.lehrkraftGruppe);
  await ortLaden(daten.orte[0]);
}

async function alleTeamsLaden(meldung) {
  let teams = [];
  try { teams = await alleSeiten('/me/joinedTeams?$select=id,displayName'); }
  catch (e) { console.warn(e); P.hinweise.push('Deine Teams konnten nicht geladen werden (Berechtigung Team.ReadBasic.All?).'); }
  meldung(`Suche ScrumFlow in ${teams.length} Teams …`);
  const mitListen = async (siteId, ort) => {
    const ids = await listenIds(siteId);
    if (!ids.projekte) return null;
    if (!ids.verlauf) { try { await legeListenAn(siteId, ids, () => {}); } catch { /* nur lesen */ } }
    return { ...ort, site: siteId, listen: ids, mitglieder: null };
  };
  const orte = await parallel(teams, 6, async (team) => {
    const gefunden = [];
    try { const s = await graph(`/groups/${team.id}/sites/root?$select=id`); gefunden.push(await mitListen(s.id, { name: team.displayName, teamId: team.id, kanal: null })); } catch { /* kein Zugriff */ }
    // private Kanäle, in denen man Mitglied ist (nur die liefert Graph)
    let kanaele = [];
    try { kanaele = (await alleSeiten(`/teams/${team.id}/channels?$select=id,displayName,membershipType`)).filter(k => istPrivat(k.membershipType)); } catch { /* Berechtigung fehlt */ }
    for (const k of kanaele) {
      try { gefunden.push(await mitListen(await kanalSeite(team.id, k.id), { name: `${team.displayName} · 🔒 ${k.displayName}`, teamId: team.id, kanal: { id: k.id, name: k.displayName, privat: true } })); } catch { /* kein Zugriff */ }
    }
    return gefunden;
  });
  daten.orte = orte.flat().filter(Boolean).map((o, nr) => ({ ...o, nr }));
  P.lehrkraft = !!P.lehrkraftGruppe;
  await parallel(daten.orte, 6, ortLaden);
}

async function ortLaden(ort) {
  const s = ort.site, l = ort.listen;
  const [pr, au, ko, ve] = await Promise.all([
    alleSeiten(`/sites/${s}/lists/${l.projekte}/items?$expand=fields($select=Title,Daten)&$top=500`),
    alleSeiten(`/sites/${s}/lists/${l.aufgaben}/items?$expand=fields($select=Title,ProjektId,Daten)&$top=2000`),
    alleSeiten(`/sites/${s}/lists/${l.kommentare}/items?$expand=fields($select=ProjektId,AufgabeId,Text)&$top=2000`),
    l.verlauf ? alleSeiten(`/sites/${s}/lists/${l.verlauf}/items?$expand=fields($select=ProjektId,Art,Daten)&$top=2000`) : Promise.resolve([]),
  ]);
  const json = t => { try { return JSON.parse(t); } catch { return null; } };
  const weg = o => o._ort !== ort.nr;
  daten.projekte = daten.projekte.filter(weg); daten.aufgaben = daten.aufgaben.filter(weg); daten.kommentare = daten.kommentare.filter(weg); daten.verlauf = daten.verlauf.filter(weg);
  pr.forEach(e => { const p = json(e.fields.Daten); if (!p) return; p.id = 'p' + ort.nr + '-' + e.id; p.name = e.fields.Title || p.name; p._ort = ort.nr; items[p.id] = { ort: ort.nr, item: e.id }; stand(p, e); daten.projekte.push(p); });
  const projektId = sp => daten.projekte.find(p => p._ort === ort.nr && items[p.id].item === sp)?.id;
  au.forEach(e => { const a = json(e.fields.Daten); const pid = projektId(e.fields.ProjektId); if (!a || !pid) return; a.id = 'a' + ort.nr + '-' + e.id; a.titel = e.fields.Title || a.titel; a.projektId = pid; a._ort = ort.nr; items[a.id] = { ort: ort.nr, item: e.id }; stand(a, e); daten.aufgaben.push(a); });
  const aufgabeId = sp => daten.aufgaben.find(a => a._ort === ort.nr && items[a.id].item === sp)?.id;
  ko.forEach(e => {
    const aid = aufgabeId(e.fields.AufgabeId); if (!aid) return;
    const von = e.createdBy?.user || {};
    const k = { id: 'k' + ort.nr + '-' + e.id, aufgabeId: aid, projektId: daten.aufgaben.find(a => a.id === aid).projektId, text: e.fields.Text || '', von: { id: von.id, name: von.displayName || '?' }, datum: e.createdDateTime, _ort: ort.nr };
    k.lehrkraft = !!ort.mitglieder?.find(m => m.id === k.von.id)?.besitzer;
    items[k.id] = { ort: ort.nr, item: e.id }; daten.kommentare.push(k);
  });
  ve.forEach(e => {
    const pid = projektId(e.fields.ProjektId), f = json(e.fields.Daten); if (!pid || !f) return;
    if (f.aufgabeId) f.aufgabeId = aufgabeId(f.aufgabeId) || null;
    const von = e.createdBy?.user || {};
    const v = { ...f, id: 'v' + ort.nr + '-' + e.id, projektId: pid, art: e.fields.Art, von: { id: von.id, name: von.displayName || '?' }, datum: e.createdDateTime, _ort: ort.nr };
    items[v.id] = { ort: ort.nr, item: e.id }; daten.verlauf.push(v);
  });
}

/* Neu laden (alle 30 s, solange die Seite sichtbar ist) – meldet, ob sich etwas geändert hat */
P.aktualisieren = async () => {
  if (P.modus === 'demo') return false;
  const vorher = JSON.stringify([daten.projekte, daten.aufgaben, daten.kommentare, daten.verlauf]);
  await parallel(daten.orte, 4, ortLaden);
  return JSON.stringify([daten.projekte, daten.aufgaben, daten.kommentare, daten.verlauf]) !== vorher;
};

/* ====================================================================
   LESEN
   ==================================================================== */
const sortiert = l => l.slice().sort((a, b) => String(b.angelegt || '').localeCompare(String(a.angelegt || '')));
P.orte = () => daten.orte;
P.ort = nr => daten.orte[nr];
P.projekte = () => sortiert(daten.projekte);
P.projekt = id => daten.projekte.find(p => p.id === id) || null;
P.aufgaben = projektId => daten.aufgaben.filter(a => a.projektId === projektId).sort((a, b) => (a.reihenfolge || 0) - (b.reihenfolge || 0));
P.kommentare = aufgabeId => daten.kommentare.filter(k => k.aufgabeId === aufgabeId).sort((a, b) => String(a.datum).localeCompare(String(b.datum)));
P.anzahlKommentare = aufgabeId => daten.kommentare.filter(k => k.aufgabeId === aufgabeId).length;
P.kommentareVon = projektId => daten.kommentare.filter(k => k.projektId === projektId);
P.verlauf = (projektId, art) => daten.verlauf.filter(v => v.projektId === projektId && (!art || v.art === art)).sort((a, b) => String(b.datum).localeCompare(String(a.datum)));
/* letzte Aktivität: Verlauf, Kommentare */
P.letzteAktivitaet = projektId => [...P.verlauf(projektId).map(v => v.datum), ...P.kommentareVon(projektId).map(k => k.datum)].sort().pop() || P.projekt(projektId)?.angelegt || null;

/* Mitglieder des Klassenteams (für Auswahl von Teammitgliedern und Betreuung) */
P.mitglieder = async (ortNr = 0) => {
  const ort = daten.orte[ortNr];
  if (!ort) return [];
  if (!ort.mitglieder && P.modus === 'm365') {
    try { ort.mitglieder = await mitgliederLaden(ort); } catch (e) { console.warn(e); ort.mitglieder = []; }
  }
  return ort.mitglieder || [];
};
P.istMitglied = p => !!p && (p.mitglieder || []).some(m => m.id === P.nutzer.id);
P.istBetreuung = p => !!p && p.betreuung?.id === P.nutzer.id;
P.istTeambesitz = p => !!p && P.ansicht === 'team' && P.lehrkraft;
/* Weg A: lesen dürfen alle im Team; bearbeiten zeigt die App nur Projektmitgliedern, der Betreuung und Teambesitzer:innen */
P.darfBearbeiten = p => P.istMitglied(p) || P.istBetreuung(p) || P.istTeambesitz(p);
P.darfSteuern = p => P.istBetreuung(p) || P.istTeambesitz(p) || (!!p && P.admin);   // Stakeholder-Nachricht, Abnahme, Projekt löschen

/* ====================================================================
   SCHREIBEN
   ==================================================================== */
const ohneIntern = o => { const k = kopie(o); ['id', '_ort', 'projektId', 'titel', 'name', '_v', '_b'].forEach(x => delete k[x]); return k; };

/* --------------------------------------------------------------------
   Konflikterkennung (Projekte und Aufgaben)
   Jedes geladene Objekt trägt seinen SharePoint-ETag (_v) und den Stand,
   den man beim Öffnen gesehen hat (_b). Gespeichert wird mit If-Match.
   Hat jemand anderes inzwischen gespeichert (412), werden die Änderungen
   Feld für Feld zusammengeführt; nur wenn beide dasselbe Feld geändert
   haben, entscheidet die Person über P.beiKonflikt.
   -------------------------------------------------------------------- */
const INTERN = ['id', '_ort', 'projektId', '_v', '_b'];
const vergleichbar = o => { const k = kopie(o); INTERN.forEach(x => delete k[x]); return k; };
function stand(obj, e) { obj._v = e.eTag || e.fields?.['@odata.etag'] || null; obj._b = JSON.stringify(vergleichbar(obj)); }
const gleich = (x, y) => JSON.stringify(x ?? null) === JSON.stringify(y ?? null);
/* Drei-Wege-Zusammenführung auf Feldebene – rein, ohne Seiteneffekte (P._zusammenfuehren für Tests) */
function zusammenfuehren(basis, meins, deren) {
  const ergebnis = {}, konflikte = [];
  new Set([...Object.keys(basis), ...Object.keys(meins), ...Object.keys(deren)]).forEach(k => {
    const b = basis[k], m = meins[k], d = deren[k];
    if (gleich(m, b)) { if (d !== undefined) ergebnis[k] = d; }            // ich habe nichts geändert → deren Stand
    else if (gleich(d, b) || gleich(d, m)) { if (m !== undefined) ergebnis[k] = m; } // nur ich (oder beide gleich)
    else { konflikte.push({ feld: k, meins: m, deren: d }); if (m !== undefined) ergebnis[k] = m; }
  });
  return { ergebnis, konflikte };
}
P._zusammenfuehren = zusammenfuehren;
P._test = { daten, items, mitgliederLaden, ortLaden: o => ortLaden(o), teamLaden: m => teamLaden(m || (() => {})), alleTeamsLaden: m => alleTeamsLaden(m || (() => {})), setzeGraph: f => { graphErsatz = f; P.modus = 'm365'; } };
P.beiKonflikt = async () => true;   // die Oberfläche ersetzt das durch einen Dialog: true = meine Version, false = die andere

async function spItemLesen(liste, obj) {
  const ort = ortVon(obj);
  return graph(`/sites/${ort.site}/lists/${ort.listen[liste]}/items/${items[obj.id].item}?$expand=fields($select=Title,Daten)`);
}
/* speichert obj (Projekt oder Aufgabe) mit Konfliktprüfung; liefert das tatsächlich gespeicherte Objekt */
async function sicherSchreiben(liste, obj, felderVon) {
  const ort = ortVon(obj), basisPfad = `/sites/${ort.site}/lists/${ort.listen[liste]}/items/${items[obj.id].item}/fields`;
  const titelFeld = liste === 'projekte' ? 'name' : 'titel';
  let aktuell = obj;
  for (let versuch = 0; versuch < 4; versuch++) {
    try {
      const antwort = await graph(basisPfad, { method: 'PATCH', body: JSON.stringify(felderVon(aktuell)), headers: aktuell._v ? { 'If-Match': aktuell._v } : {} });
      aktuell._v = antwort?.['@odata.etag'] || null;
      aktuell._b = JSON.stringify(vergleichbar(aktuell));
      if (!aktuell._v) { try { stand(aktuell, await spItemLesen(liste, aktuell)); } catch { /* beim nächsten Laden */ } }
      return aktuell;
    } catch (e) {
      if (e.status !== 412) throw e;
      // jemand war schneller: Serverstand holen und zusammenführen
      const e2 = await spItemLesen(liste, aktuell);
      const deren = JSON.parse(e2.fields.Daten || '{}'); deren[titelFeld] = e2.fields.Title || deren[titelFeld];
      const basis = aktuell._b ? JSON.parse(aktuell._b) : {};
      const { ergebnis, konflikte } = zusammenfuehren(basis, vergleichbar(aktuell), deren);
      let mitMeinem = true;
      if (konflikte.length) mitMeinem = await P.beiKonflikt({ art: liste === 'projekte' ? 'Projekt' : 'Aufgabe', titel: aktuell[titelFeld], konflikte, von: e2.lastModifiedBy?.user?.displayName || 'jemand anderes' });
      if (!mitMeinem) konflikte.forEach(k => { if (k.deren === undefined) delete ergebnis[k.feld]; else ergebnis[k.feld] = k.deren; });
      const neu = { ...ergebnis, id: aktuell.id, _ort: aktuell._ort, ...(aktuell.projektId ? { projektId: aktuell.projektId } : {}) };
      stand(neu, e2);
      if (gleich(vergleichbar(neu), deren)) { neu._b = JSON.stringify(deren); return neu; }   // nichts mehr zu speichern
      aktuell = neu;
    }
  }
  throw new Fehler('Speichern nicht möglich, weil gerade sehr viele gleichzeitig ändern. Bitte gleich noch einmal versuchen.');
}
const ortVon = o => daten.orte[o._ort ?? 0];

async function spSchreiben(liste, obj, fields) {
  const ort = ortVon(obj), eintrag = items[obj.id];
  const basis = `/sites/${ort.site}/lists/${ort.listen[liste]}/items`;
  if (eintrag) { await graph(`${basis}/${eintrag.item}/fields`, { method: 'PATCH', body: JSON.stringify(fields) }); return; }
  const neu = await graph(basis, { method: 'POST', body: JSON.stringify({ fields }) });
  return neu;
}
async function spLoeschen(liste, obj) {
  const ort = ortVon(obj), eintrag = items[obj.id];
  if (!eintrag) return;
  await graph(`/sites/${ort.site}/lists/${ort.listen[liste]}/items/${eintrag.item}`, { method: 'DELETE' });
  delete items[obj.id];
}

P.speichereProjekt = async (p) => {
  const neu = !p.id;
  if (!p.kanalId) p.kanalId = daten.orte[p._ort ?? 0]?.kanal?.id || (P.ansicht === 'team' ? P.teams.kanalId : '') || undefined;
  if (neu) Object.assign(p, { angelegt: new Date().toISOString(), angelegtVon: { id: P.nutzer.id, name: P.nutzer.name }, _ort: p._ort ?? 0, sprintAktuell: p.sprintAktuell || 1, retros: p.retros || [], sprints: p.sprints || [] });
  if (P.modus === 'demo') {
    if (neu) { p.id = 'p-' + neueId(); daten.projekte.push(p); }
    else Object.assign(P.projekt(p.id), p);
    demoSichern(); return p;
  }
  const felder = x => ({ Title: x.name, Daten: JSON.stringify(ohneIntern(x)) });
  if (neu) {
    const erg = await spSchreiben('projekte', p, felder(p));
    p.id = 'p' + p._ort + '-' + erg.id; items[p.id] = { ort: p._ort, item: erg.id }; stand(p, erg); daten.projekte.push(p);
    return p;
  }
  const gespeichert = await sicherSchreiben('projekte', p, felder);
  const ziel = P.projekt(p.id); Object.keys(ziel).forEach(k => delete ziel[k]); Object.assign(ziel, gespeichert);
  return ziel;
};

P.loescheProjekt = async (id) => {
  const p = P.projekt(id); if (!p) return;
  const aufgaben = P.aufgaben(id), kommentare = daten.kommentare.filter(k => k.projektId === id);
  if (P.modus === 'm365') {
    await parallel(daten.verlauf.filter(v => v.projektId === id), 4, v => spLoeschen('verlauf', v));
    await parallel(kommentare, 4, k => spLoeschen('kommentare', k));
    await parallel(aufgaben, 4, a => spLoeschen('aufgaben', a));
    await spLoeschen('projekte', p);
  }
  daten.kommentare = daten.kommentare.filter(k => k.projektId !== id);
  daten.verlauf = daten.verlauf.filter(v => v.projektId !== id);
  daten.aufgaben = daten.aufgaben.filter(a => a.projektId !== id);
  daten.projekte = daten.projekte.filter(x => x.id !== id);
  if (P.modus === 'demo') demoSichern();
};

P.speichereAufgabe = async (a) => {
  const neu = !a.id;
  const p = P.projekt(a.projektId);
  a._ort = p._ort;
  if (neu && a.reihenfolge == null) a.reihenfolge = Math.max(0, ...P.aufgaben(a.projektId).map(x => x.reihenfolge || 0)) + 1;
  if (P.modus === 'demo') {
    if (neu) { a.id = 'a-' + neueId(); daten.aufgaben.push(a); } else Object.assign(daten.aufgaben.find(x => x.id === a.id), a);
    demoSichern(); return a;
  }
  const felder = x => ({ Title: x.titel, ProjektId: String(items[p.id].item), Daten: JSON.stringify(ohneIntern(x)) });
  if (neu) {
    const erg = await spSchreiben('aufgaben', a, felder(a));
    a.id = 'a' + a._ort + '-' + erg.id; items[a.id] = { ort: a._ort, item: erg.id }; stand(a, erg); daten.aufgaben.push(a);
    return a;
  }
  const gespeichert = await sicherSchreiben('aufgaben', a, felder);
  const ziel = daten.aufgaben.find(x => x.id === a.id); Object.keys(ziel).forEach(k => delete ziel[k]); Object.assign(ziel, gespeichert);
  return ziel;
};
/* Mehrere Aufgaben auf einmal (Sprint abschließen) */
P.speichereAufgaben = async (liste) => { await parallel(liste, 4, a => P.speichereAufgabe(a)); };

P.loescheAufgabe = async (id) => {
  const a = daten.aufgaben.find(x => x.id === id); if (!a) return;
  const ks = daten.kommentare.filter(k => k.aufgabeId === id);
  if (P.modus === 'm365') { await parallel(ks, 4, k => spLoeschen('kommentare', k)); await spLoeschen('aufgaben', a); }
  daten.kommentare = daten.kommentare.filter(k => k.aufgabeId !== id);
  daten.aufgaben = daten.aufgaben.filter(x => x.id !== id);
  if (P.modus === 'demo') demoSichern();
};

P.sendeKommentar = async (aufgabeId, text) => {
  const a = daten.aufgaben.find(x => x.id === aufgabeId);
  const k = { aufgabeId, projektId: a.projektId, text, von: { id: P.nutzer.id, name: P.nutzer.name }, datum: new Date().toISOString(), lehrkraft: P.lehrkraft, _ort: a._ort };
  if (P.modus === 'demo') { k.id = 'k-' + neueId(); daten.kommentare.push(k); demoSichern(); return k; }
  const erg = await spSchreiben('kommentare', k, { Title: 'Kommentar', ProjektId: String(items[a.projektId].item), AufgabeId: String(items[aufgabeId].item), Text: text });
  k.id = 'k' + k._ort + '-' + erg.id; items[k.id] = { ort: k._ort, item: erg.id }; daten.kommentare.push(k);
  return k;
};
P.loescheKommentar = async (id) => {
  const k = daten.kommentare.find(x => x.id === id); if (!k) return;
  if (P.modus === 'm365') await spLoeschen('kommentare', k);
  daten.kommentare = daten.kommentare.filter(x => x.id !== id);
  if (P.modus === 'demo') demoSichern();
};

/* Verlauf: Stand-up, Ereignis, Poker-Stimme. felder ohne id/projektId/art/von/datum */
const nurFelder = v => { const k = kopie(v); ['id', 'projektId', 'art', 'von', 'datum', '_ort'].forEach(x => delete k[x]); return k; };
P.schreibeVerlauf = async (projektId, art, felder) => {
  const p = P.projekt(projektId);
  const v = { ...kopie(felder), projektId, art, von: { id: P.nutzer.id, name: P.nutzer.name }, datum: new Date().toISOString(), _ort: p._ort };
  if (P.modus === 'demo') { v.id = 'v-' + neueId(); daten.verlauf.push(v); demoSichern(); return v; }
  const ort = ortVon(p);
  if (!ort.listen.verlauf) return v;   // Liste fehlt (nur lesend) – still weiter
  const spFelder = nurFelder(v);
  if (spFelder.aufgabeId) spFelder.aufgabeId = items[spFelder.aufgabeId]?.item || null;
  const erg = await spSchreiben('verlauf', v, { Title: art, ProjektId: String(items[projektId].item), Art: art, Daten: JSON.stringify(spFelder) });
  v.id = 'v' + v._ort + '-' + erg.id; items[v.id] = { ort: v._ort, item: erg.id }; daten.verlauf.push(v);
  return v;
};
P.aendereVerlauf = async (v) => {
  const alt = daten.verlauf.find(x => x.id === v.id); if (!alt) return;
  Object.assign(alt, v);
  if (P.modus === 'demo') { demoSichern(); return; }
  const spFelder = nurFelder(alt);
  if (spFelder.aufgabeId) spFelder.aufgabeId = items[spFelder.aufgabeId]?.item || null;
  await spSchreiben('verlauf', alt, { Daten: JSON.stringify(spFelder) });
};
/* Ereignis für die Zeitleiste – Fehler bremsen die eigentliche Aktion nicht */
P.ereignis = (projektId, text, felder = {}) => { P.schreibeVerlauf(projektId, 'ereignis', { text, ...felder }).catch(e => console.warn('Verlauf', e)); };

/* Dateien: im Dateien-Bereich des Klassenteams, Ordner „ScrumFlow/<Projekt>“ */
const DEMO_MAX = 400 * 1024;
P.ladeDateiHoch = async (projektId, datei) => {
  const p = P.projekt(projektId);
  if (P.modus === 'demo') {
    if (datei.size > DEMO_MAX) return { name: datei.name, url: '', hinweis: 'Im Demo-Modus werden nur kleine Dateien (bis 400 KB) gespeichert.' };
    const url = await new Promise((ok, nein) => { const r = new FileReader(); r.onload = () => ok(r.result); r.onerror = nein; r.readAsDataURL(datei); });
    return { name: datei.name, url };
  }
  if (datei.size > 4 * 1024 * 1024) throw new Fehler('Dateien bis 4 MB lassen sich direkt hochladen. Größere Dateien bitte im Dateien-Bereich des Teams ablegen und hier verlinken.');
  const ort = ortVon(p);
  const pfad = `ScrumFlow/${sauber(p.name)}/${sauber(datei.name)}`.split('/').map(encodeURIComponent).join('/');
  const erg = await graph(`/sites/${ort.site}/drive/root:/${pfad}:/content?@microsoft.graph.conflictBehavior=rename`, { method: 'PUT', body: datei, roh: true, headers: { 'Content-Type': datei.type || 'application/octet-stream' } });
  return { name: erg.name, url: erg.webUrl };
};

/* ====================================================================
   ABSCHLUSS (Scrum-Admin): Bericht sichern, hochgeladene Dateien löschen
   ==================================================================== */
const sauber = s => String(s).replace(/[\\/:*?"<>|#%]/g, '-').trim();
/* Datei im Dateien-Bereich des Klassenteams ablegen (Ordner wird angelegt). Demo: null → die Oberfläche lädt herunter */
P.sichereDatei = async (ortNr, ordner, name, inhalt, typ = 'text/html') => {
  if (P.modus === 'demo') return null;
  const ort = daten.orte[ortNr];
  const pfad = [...ordner.split('/'), name].map(x => encodeURIComponent(sauber(x))).join('/');
  const erg = await graph(`/sites/${ort.site}/drive/root:/${pfad}:/content?@microsoft.graph.conflictBehavior=rename`, { method: 'PUT', body: new Blob([inhalt], { type: typ }), roh: true, headers: { 'Content-Type': typ } });
  return erg.webUrl;
};
/* hochgeladene Dateien eines Projekts (Ordner ScrumFlow/<Projekt>) löschen – landen im Papierkorb der Teamseite */
P.loescheProjektDateien = async (projektId) => {
  const p = P.projekt(projektId); if (!p || P.modus === 'demo') return;
  const ort = ortVon(p);
  try { await graph(`/sites/${ort.site}/drive/root:/ScrumFlow/${encodeURIComponent(sauber(p.name))}`, { method: 'DELETE' }); }
  catch (e) { if (e.status !== 404) throw e; }
};

/* ====================================================================
   BENACHRICHTIGUNGEN im Teams-Aktivitätsfeed
   Arten (müssen im Manifest unter activities stehen): abnahme, rueckmeldung,
   hindernis, nachricht, zugewiesen, kommentar, sprint
   ==================================================================== */
P.benachrichtigungen = [];          // Demo: Protokoll zum Ausprobieren
P.beiBenachrichtigung = null;       // Demo: Oberfläche zeigt einen Hinweis
let aktivitaetAus = false;
const ortSchluessel = o => o ? (o.kanal?.id || o.teamId) : '';
const linkZiel = (p, aufgabeId) => [ortSchluessel(daten.orte[p._ort]), items[p.id]?.item, aufgabeId && items[aufgabeId]?.item].filter(Boolean).join('~');
P.benachrichtige = (projektId, empfaenger, art, text, aufgabeId = null) => {
  const p = P.projekt(projektId); if (!p) return;
  const ids = [...new Set((empfaenger || []).filter(e => e?.id && e.id !== P.nutzer.id).map(e => e.id))];
  if (!ids.length) return;
  const namen = ids.map(id => (empfaenger.find(e => e.id === id) || {}).name);
  if (P.modus === 'demo') {
    const eintrag = { an: namen, art, text, projekt: p.name, datum: new Date().toISOString() };
    P.benachrichtigungen.push(eintrag); P.beiBenachrichtigung?.(eintrag); return;
  }
  const c = P.config;
  if (!c.benachrichtigungen || !c.teams?.appId || aktivitaetAus) return;
  const ort = ortVon(p);
  const kontext = { subEntityId: linkZiel(p, aufgabeId) };
  if (p.kanalId) kontext.channelId = p.kanalId;
  // Apps aus dem Schulkatalog verlinkt Teams über die Katalog-ID (Teams Admin Center), sonst über die Manifest-ID
  const appId = P.teams.katalogId || c.teams.katalogId || c.teams.appId;
  const webUrl = `https://teams.microsoft.com/l/entity/${appId}/scrumflow?context=${encodeURIComponent(JSON.stringify(kontext))}`;
  const kurz = text.length > 140 ? text.slice(0, 137) + '…' : text;
  parallel(ids, 3, userId => graph(`/teams/${ort.teamId}/sendActivityNotification`, { method: 'POST', body: JSON.stringify({
    topic: { source: 'text', value: p.name, webUrl },
    activityType: art,
    previewText: { content: kurz },
    templateParameters: [{ name: 'text', value: kurz }],
    recipient: { '@odata.type': 'microsoft.graph.aadUserNotificationRecipient', userId },
  }) })).catch(e => {
    console.warn('Benachrichtigung nicht gesendet', e);
    if (e.status === 403 || e.status === 401) aktivitaetAus = true;   // Berechtigung fehlt – nicht bei jeder Aktion neu versuchen
  });
};
/* Link aus einer Benachrichtigung → Adresse in der App */
P.zielAusLink = () => {
  const roh = P.teams.unterseite; if (!roh) return null;
  const [schluessel, pItem, aItem] = roh.split('~');
  const ort = daten.orte.find(o => ortSchluessel(o) === schluessel); if (!ort) return null;
  const p = daten.projekte.find(x => x._ort === ort.nr && String(items[x.id]?.item) === pItem); if (!p) return null;
  const a = aItem && daten.aufgaben.find(x => x._ort === ort.nr && String(items[x.id]?.item) === aItem);
  return '#/p/' + encodeURIComponent(p.id) + (a ? '/a/' + encodeURIComponent(a.id) : '');
};

P.Fehler = Fehler;
window.P = P;
})();
