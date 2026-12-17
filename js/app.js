/* =====================================================================
   HeLP ScrumFlow – Oberfläche
   Reines JavaScript ohne Build-Schritt. Daten über js/plattform.js (P).
   Nachbau der Base44-Fassung „ScrumFlow“: Projekte, Kanban-Board,
   Sprintplanung, Sprint-Review mit Retrospektive, Lehrkraft-Ansicht.
   ===================================================================== */
(() => {
'use strict';

/* ---------------------------------------------------------------- Hilfen */
const $ = (s, w = document) => w.querySelector(s);
const $$ = (s, w = document) => [...w.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const kopie = o => JSON.parse(JSON.stringify(o));
const STD = 36e5, TAG = 864e5;

const STATUS = [
  { id: 'backlog', name: 'Backlog', info: 'Product Backlog' },
  { id: 'todo', name: 'To Do', info: 'Sprint Backlog' },
  { id: 'arbeit', name: 'In Arbeit', info: '' },
  { id: 'review', name: 'Review', info: 'wartet auf Prüfung' },
  { id: 'erledigt', name: 'Erledigt', info: 'Definition of Done erfüllt' },
];
const STATUS_NAME = Object.fromEntries(STATUS.map(s => [s.id, s.name]));
const PRIO = { niedrig: { name: 'Niedrig', farbe: '#8D889A' }, mittel: { name: 'Mittel', farbe: '#2F7DE1' }, hoch: { name: 'Hoch', farbe: '#E11D48' } };
const FARBEN = { pink: '#FE0176', tuerkis: '#14B8A6', violett: '#5B5BD6', orange: '#F08A24', blau: '#2F7DE1', gruen: '#16A34A' };
const farbe = p => FARBEN[p?.farbe] || FARBEN.pink;

const initialen = name => String(name || '?').replace(/^(Frau|Herr)\s+/, '').split(/\s+/).map(w => w[0]).slice(0, 2).join('').toUpperCase();
const farbton = id => { let h = 0; for (const c of String(id || '')) h = (h * 31 + c.charCodeAt(0)) % 360; return h; };
const avatar = (p, gross = false) => p ? `<span class="avatar ${gross ? 'gross' : ''}" style="--h:${farbton(p.id)}" title="${esc(p.name)}">${esc(initialen(p.name))}</span>` : '';
const avatare = (liste, max = 5) => `<span class="avatare">${liste.slice(0, max).map(m => avatar(m)).join('')}${liste.length > max ? `<span class="avatar" style="--h:0;background:var(--text-3)">+${liste.length - max}</span>` : ''}</span>`;

const fmt = {
  datum: iso => iso ? new Date(iso).toLocaleDateString('de-DE', { day: '2-digit', month: '2-digit', year: 'numeric' }) : '–',
  kurz: iso => iso ? new Date(iso).toLocaleDateString('de-DE', { day: '2-digit', month: '2-digit' }) : '–',
  zeit: iso => iso ? new Date(iso).toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit' }) : '',
  wann: iso => iso ? new Date(iso).toLocaleString('de-DE', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : '',
};
const kurzerSprint = s => s && (new Date(s.ende) - new Date(s.start)) < TAG;
const sprintZeitraum = s => {
  if (!s) return '';
  if (kurzerSprint(s)) return `${fmt.kurz(s.start)} · ${fmt.zeit(s.start)}–${fmt.zeit(s.ende)} Uhr`;
  return `${fmt.datum(s.start)} – ${fmt.datum(s.ende)}`;
};
const restText = ms => {
  const a = Math.abs(ms);
  if (a < STD) return `${Math.max(1, Math.round(a / 6e4))} Min.`;
  if (a < 2 * TAG) return `${Math.round(a / STD)} Std.`;
  return `${Math.round(a / TAG)} Tage`;
};
/* datetime-local ⇄ ISO */
const lokalInput = iso => { if (!iso) return ''; const d = new Date(iso); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 16); };
const ausInput = v => v ? new Date(v).toISOString() : '';

function toast(t) {
  const el = $('#toast'); el.textContent = t; el.classList.add('an');
  clearTimeout(toast.t); toast.t = setTimeout(() => el.classList.remove('an'), 2800);
}
function fehlerMelden(e) { console.error(e); toast('Fehler: ' + (e.message || e)); }

/* ---------------------------------------------------------------- Dialoge
   Eigene Dialoge statt confirm()/alert() – in Teams sind Browser-Dialoge blockiert */
function dialog({ titel, inhalt = '', fuss = '', breit = false, beimOeffnen }) {
  const hg = document.createElement('div');
  hg.className = 'dlg-hg';
  hg.innerHTML = `<div class="dlg ${breit ? 'breit' : ''}" role="dialog" aria-modal="true" aria-label="${esc(titel)}">
    <div class="dlg-kopf"><h2>${esc(titel)}</h2><button class="knopf geist klein" data-zu aria-label="Schließen">✕</button></div>
    <div class="dlg-inhalt">${inhalt}</div>${fuss ? `<div class="dlg-fuss">${fuss}</div>` : ''}</div>`;
  let unten = false;
  const zu = () => { hg.remove(); document.removeEventListener('keydown', taste); dialog.offen = Math.max(0, dialog.offen - 1); };
  const taste = e => { if (e.key === 'Escape' && hg === $$('.dlg-hg').pop()) zu(); };
  hg.addEventListener('mousedown', e => { unten = e.target === hg; });
  hg.addEventListener('click', e => { if ((e.target === hg && unten) || e.target.closest('[data-zu]')) zu(); });
  document.addEventListener('keydown', taste);
  document.body.appendChild(hg);
  dialog.offen = (dialog.offen || 0) + 1;
  const el = $('.dlg', hg);
  beimOeffnen?.(el, zu);
  ($('[autofocus]', el) || $('input, textarea, select, button.primaer', el))?.focus();
  return { el, zu };
}
function frage(text, ja = 'OK', gefahr = false) {
  return new Promise(fertig => {
    let antwort = false;
    const { el, zu } = dialog({ titel: 'Bitte bestätigen', inhalt: `<p style="margin:0">${esc(text)}</p>`,
      fuss: `<div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf ${gefahr ? 'gefahr voll' : 'primaer'}" data-ja>${esc(ja)}</button></div>` });
    $('[data-ja]', el).addEventListener('click', () => { antwort = true; zu(); });
    new MutationObserver((_, o) => { if (!document.body.contains(el)) { o.disconnect(); fertig(antwort); } }).observe(document.body, { childList: true });
    $('[data-ja]', el).focus();
  });
}

/* ---------------------------------------------------------------- Konfetti zum Sprint-Abschluss */
function konfetti() {
  if (matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const c = document.createElement('canvas'); c.className = 'konfetti'; document.body.appendChild(c);
  const g = c.getContext('2d'); c.width = innerWidth; c.height = innerHeight;
  const farben = ['#FE0176', '#C6005C', '#8B0045', '#4FD8CB', '#FFD43B'];
  const teile = Array.from({ length: 160 }, (_, i) => {
    const links = i % 2 === 0;
    return { x: links ? 0 : c.width, y: c.height * .65, vx: (links ? 1 : -1) * (4 + Math.random() * 8), vy: -(7 + Math.random() * 9), w: 6 + Math.random() * 6, h: 4 + Math.random() * 4, r: Math.random() * 6, vr: (Math.random() - .5) * .3, f: farben[i % farben.length] };
  });
  const start = performance.now();
  const schritt = t => {
    g.clearRect(0, 0, c.width, c.height);
    teile.forEach(p => { p.vy += .25; p.vx *= .99; p.x += p.vx; p.y += p.vy; p.r += p.vr; g.save(); g.translate(p.x, p.y); g.rotate(p.r); g.fillStyle = p.f; g.fillRect(-p.w / 2, -p.h / 2, p.w, p.h); g.restore(); });
    if (t - start < 3200) requestAnimationFrame(schritt); else c.remove();
  };
  requestAnimationFrame(schritt);
}

/* ---------------------------------------------------------------- Zustand */
const zustand = { nurAktuell: false, lkNurMeine: null, lkSuche: '', lkAnsicht: 'ampel', verlaufPerson: '' };
const aktuellerSprint = p => (p.sprints || []).find(s => s.nr === (p.sprintAktuell || 1)) || null;
const stats = projektId => {
  const a = P.aufgaben(projektId);
  return { gesamt: a.length, erledigt: a.filter(x => x.status === 'erledigt').length, arbeit: a.filter(x => x.status === 'arbeit' || x.status === 'review').length, offen: a.filter(x => x.status === 'todo' || x.status === 'backlog').length };
};

/* ====================================================================
   GLEICHZEITIGES BEARBEITEN: Rückfrage, wenn zwei dasselbe Feld geändert haben
   ==================================================================== */
const FELDNAME = { titel: 'Titel', name: 'Name', beschreibung: 'Beschreibung', status: 'Status', prio: 'Priorität', punkte: 'Story Points', sprint: 'Sprint', zustaendig: 'Zuständig',
  dateien: 'Dateien', reihenfolge: 'Reihenfolge im Board', poker: 'Planning Poker', abgenommen: 'Abnahme', erledigtAm: 'erledigt am', kuerzel: 'Kürzel', farbe: 'Farbe', userStory: 'User Story',
  mitglieder: 'Projektteam', betreuung: 'Betreuung', sprints: 'Sprintplanung', sprintAktuell: 'aktueller Sprint', retros: 'Retrospektiven', nachricht: 'Nachricht der Lehrkraft', dod: 'Definition of Done' };
const wertText = (feld, v) => {
  if (v == null || v === '') return '– leer –';
  if (feld === 'status') return STATUS_NAME[v] || v;
  if (feld === 'prio') return PRIO[v]?.name || v;
  if (v.name) return v.name;
  if (v.text) return v.text;
  if (Array.isArray(v)) return v.map(x => x?.name || x?.ziel || x?.text || (typeof x === 'object' ? '…' : x)).join(', ') || '– leer –';
  if (typeof v === 'object') return v.von?.name ? `${v.von.name}` : '(geändert)';
  return String(v);
};
P.beiKonflikt = ({ art, titel, konflikte, von }) => new Promise(fertig => {
  let wahl = null;
  const { el, zu } = dialog({
    titel: 'Gleichzeitig geändert',
    inhalt: `<p style="margin:0 0 10px"><b>${esc(von)}</b> hat ${art === 'Projekt' ? 'das Projekt' : 'die Aufgabe'} „${esc(titel)}“ gerade auch bearbeitet. Alles andere ist zusammengeführt – nur hier habt ihr beide dasselbe geändert:</p>
      <table class="tabelle konflikt"><thead><tr><th></th><th>deine Version</th><th>Version von ${esc(von.split(' ')[0])}</th></tr></thead><tbody>
      ${konflikte.map(k => `<tr><td><b>${esc(FELDNAME[k.feld] || k.feld)}</b></td><td>${esc(wertText(k.feld, k.meins))}</td><td>${esc(wertText(k.feld, k.deren))}</td></tr>`).join('')}</tbody></table>`,
    fuss: `<div class="rechts"><button class="knopf" id="kf-deren">Version von ${esc(von.split(' ')[0])} behalten</button><button class="knopf primaer" id="kf-meins">Meine speichern</button></div>`,
  });
  $('#kf-meins', el).addEventListener('click', () => { wahl = true; zu(); });
  $('#kf-deren', el).addEventListener('click', () => { wahl = false; zu(); });
  new MutationObserver((_, o) => { if (!document.body.contains(el)) { o.disconnect(); fertig(wahl ?? false); } }).observe(document.body, { childList: true });
});

/* ====================================================================
   BENACHRICHTIGUNGEN (Teams-Aktivitätsfeed; im Demo-Modus als Hinweis)
   ==================================================================== */
P.beiBenachrichtigung = e => setTimeout(() => toast(`🔔 Teams-Benachrichtigung an ${e.an.join(', ')}: ${e.text}`), 1600);
const empfaengerAufgabe = (p, a) => a.zustaendig ? [a.zustaendig] : (p.mitglieder || []);
/* Statuswechsel: Zeitleiste + ggf. Bitte um Abnahme an die Betreuung */
function statusGemeldet(p, a, vorher) {
  if (vorher === a.status) return;
  P.ereignis(p.id, `„${a.titel}“ → ${STATUS_NAME[a.status]}`, { aufgabeId: a.id });
  if (a.status === 'review' && p.betreuung) P.benachrichtige(p.id, [p.betreuung], 'abnahme', `„${a.titel}“ wartet auf deine Abnahme`, a.id);
}

/* ====================================================================
   KOPF UND FUSS
   ==================================================================== */
function kopf(aktiv) {
  const links = [['', 'Projekte'], ...(P.lehrkraft ? [['lehrkraft', 'Lehrkraft-Ansicht']] : []), ['scrum', 'Scrum-Ablauf'], ...(P.admin ? [['verwaltung', 'Verwaltung']] : [])];
  $('#kopf-nav').innerHTML = links.map(([h, t]) => `<a href="#/${h}" class="${aktiv === h ? 'aktiv' : ''}">${t}</a>`).join('');
  const r = $('#kopf-rechts');
  if (P.modus === 'demo') {
    r.innerHTML = `<span class="label">Demo als</span><div class="segment" role="radiogroup" aria-label="Rolle im Demo-Modus">
      <button role="radio" data-rolle="schueler" aria-checked="${P.demoRolle() === 'schueler'}">Schüler:in</button>
      <button role="radio" data-rolle="lehrkraft" aria-checked="${P.demoRolle() === 'lehrkraft'}">Lehrkraft</button>
      <button role="radio" data-rolle="admin" aria-checked="${P.demoRolle() === 'admin'}" title="Scrum-Admin: Projekte abschließen und löschen">Admin</button></div>`;
    $$('[data-rolle]', r).forEach(b => b.addEventListener('click', () => {
      P.setzeDemoRolle(b.dataset.rolle);
      toast(P.admin ? 'Du siehst ScrumFlow jetzt als Frau Berger mit Admin-Rechten (Menüpunkt „Verwaltung“).' : P.lehrkraft ? 'Du siehst ScrumFlow jetzt als Frau Berger (Teambesitzerin).' : 'Du siehst ScrumFlow jetzt als Mia Schneider (Schülerin).');
      if ((!P.lehrkraft && location.hash.startsWith('#/lehrkraft')) || (!P.admin && location.hash.startsWith('#/verwaltung'))) location.hash = '#/'; else route();
    }));
  } else {
    r.innerHTML = `${P.ansicht === 'team' ? `<span class="pille rand" title="Klassenteam">👥 ${esc(P.ort(0)?.name || '')}</span>` : ''}${avatar(P.nutzer)}<span class="nur-breit">${esc(P.nutzer.name)}</span>`;
  }
  const ort = P.ansicht === 'team' ? P.ort(0)?.name : 'alle deine Klassenteams';
  $('#fuss').innerHTML = `HeLP ScrumFlow · ${esc(ort || '')}${P.modus === 'demo' ? ' · Demo mit Beispielklasse – Änderungen bleiben in diesem Browser · <a href="#" id="demo-reset">Beispiel zurücksetzen</a>' : ''} · <a href="datenschutz.html" target="_blank" rel="noopener">Datenschutz</a>`;
  $('#demo-reset')?.addEventListener('click', async e => { e.preventDefault(); if (await frage('Alle Änderungen im Demo-Modus verwerfen und das Beispiel neu laden?', 'Zurücksetzen', true)) { P.demoZuruecksetzen(); location.hash = '#/'; route(); } });
}

/* ====================================================================
   PROJEKTE
   ==================================================================== */
function projektKarte(p, nurLesen = false) {
  const s = stats(p.id), sp = aktuellerSprint(p);
  const anteil = s.gesamt ? Math.round(s.erledigt / s.gesamt * 100) : 0;
  return `<a class="pkarte ${nurLesen ? 'lesen' : ''}" href="#/p/${encodeURIComponent(p.id)}" style="--f:${farbe(p)}">
    <div class="streifen"></div>
    <div class="innen">
      <div class="zeile">${p.kuerzel ? `<span class="pille mono rand">${esc(p.kuerzel)}</span>` : ''}<span class="pille" style="--p:${farbe(p)}">Sprint ${p.sprintAktuell || 1}${sp ? '' : ' · ungeplant'}</span>${nurLesen ? '<span class="pille rand">nur lesen</span>' : ''}${P.ansicht === 'persoenlich' && P.orte().length > 1 ? `<span class="pille rand">${esc(P.ort(p._ort)?.name || '')}</span>` : ''}</div>
      <h2>${esc(p.name)}</h2>
      ${p.userStory ? `<div class="story">${esc(p.userStory)}</div>` : ''}
      <div><div class="balken gruen" title="${s.erledigt} von ${s.gesamt} Aufgaben erledigt"><span style="width:${anteil}%"></span></div>
        <div class="leise klein-text" style="margin-top:4px">${s.erledigt} von ${s.gesamt} Aufgaben erledigt</div></div>
      ${p.zeitraum?.ende ? `<div class="klein-text" style="${Date.now() > new Date(p.zeitraum.ende) ? 'color:var(--rot)' : ''}">📅 Abgabe ${fmt.datum(p.zeitraum.ende)}${Date.now() < new Date(p.zeitraum.ende) ? ` · noch ${restText(new Date(p.zeitraum.ende) - Date.now())}` : ''}</div>` : ''}
      <div class="fuss-zeile">${avatare(p.mitglieder || [])}<span>${p.betreuung ? `betreut von ${esc(p.betreuung.name)}` : 'ohne Betreuung'}</span></div>
    </div></a>`;
}

function seiteProjekte() {
  kopf('');
  const alle = P.projekte();
  const meine = alle.filter(p => P.istMitglied(p) || P.istBetreuung(p));
  const andere = P.ansicht === 'team' ? alle.filter(p => !meine.includes(p)) : [];
  const kannAnlegen = P.orte().length > 0;
  const titel = P.lehrkraft ? 'Projekte' : 'Meine Projekte';
  $('#app').innerHTML = `
    <div class="kopfzeile"><div><h1><b>${titel}</b></h1>
      <p>${P.ansicht === 'team' ? `Scrum-Projekte im Klassenteam <b>${esc(P.ort(0)?.name || '')}</b>` : 'Deine Scrum-Projekte aus allen Klassenteams'}</p></div>
      <div class="knopf-reihe"><a class="knopf" href="#/scrum">📋 <span class="nur-breit">Scrum-Ablauf</span></a>
        ${kannAnlegen ? '<button class="knopf primaer" id="neu">＋ Neues Projekt</button>' : ''}</div></div>
    ${!kannAnlegen ? `<div class="hinweis">ScrumFlow ist noch in keinem deiner Klassenteams eingerichtet. Füge ScrumFlow im Klassenteam als Registerkarte hinzu (im Kanal oben auf <b>＋</b>) – dann erscheinen die Projekte hier.</div>` : ''}
    ${P.lehrkraft && P.ansicht === 'team' ? `<p class="leise klein-text" style="margin:-8px 0 16px">Als Teambesitzer:in siehst du hier die Projekte, die du betreust. Alle Projekte der Klasse findest du in der <a href="#/lehrkraft">Lehrkraft-Ansicht</a>.</p>` : ''}
    <div class="raster">${meine.map(p => projektKarte(p)).join('')}
      ${kannAnlegen ? `<button class="neu-karte" id="neu2">＋ ${meine.length ? 'Weiteres Projekt anlegen' : 'Erstes Projekt anlegen'}</button>` : ''}</div>
    ${andere.length ? `<h2 class="abschnitt">Weitere Projekte im Klassenteam</h2>
      <p class="leise klein-text" style="margin:-6px 0 12px">Scrum lebt von Transparenz: Ihr könnt euch die Boards der anderen Gruppen ansehen. Bearbeiten können sie nur die Gruppenmitglieder und die Lehrkräfte.</p>
      <div class="raster">${andere.map(p => projektKarte(p, !P.darfBearbeiten(p))).join('')}</div>` : ''}`;
  $('#neu')?.addEventListener('click', () => projektDialog(null));
  $('#neu2')?.addEventListener('click', () => projektDialog(null));
}

/* ---------------------------------------------------------------- Projekt anlegen / bearbeiten */
/* Projekte in einem privaten Kanal sieht nur, wer Mitglied des Kanals ist */
function privatHinweis(el, ortNr, leute) {
  const o = P.ort(ortNr), box = $('#pd-privat', el); if (!box) return;
  if (!o?.kanal?.privat) { box.innerHTML = ''; return; }
  const lk = leute.filter(m => m.besitzer).length;
  box.innerHTML = `<p class="hinweis" style="margin:0 0 12px">🔒 <b>Privater Kanal „${esc(o.kanal.name)}“:</b> Dieses Projekt sehen nur die Mitglieder des Kanals – auch Lehrkräfte und Admins nur, wenn sie im Kanal sind.
    ${lk ? '' : '<br><b>Noch keine Lehrkraft im Kanal.</b> Fügt eure betreuende Lehrkraft dem Kanal hinzu, damit sie das Projekt sehen und abnehmen kann.'}</p>`;
}
async function projektDialog(projekt) {
  const neu = !projekt;
  const p = neu ? { name: '', kuerzel: '', userStory: '', farbe: Object.keys(FARBEN)[P.projekte().length % 6], mitglieder: [{ id: P.nutzer.id, name: P.nutzer.name, mail: P.nutzer.mail }], betreuung: null, _ort: 0 } : kopie(projekt);
  if (P.lehrkraft && neu) p.mitglieder = [];
  const orte = P.orte();
  let leute = await P.mitglieder(p._ort);
  const darfLoeschen = !neu && (P.darfSteuern(projekt) || projekt.angelegtVon?.id === P.nutzer.id);

  const lehrkraefte = () => leute.filter(m => m.besitzer);
  // Projektteam: alle Teammitglieder – erst Schüler:innen, dann Teambesitzer:innen (auch Lehrkräfte können mitmachen)
  const kandidatenAlle = () => [...leute.filter(m => !m.besitzer), ...leute.filter(m => m.besitzer)];
  const zeichneMitglieder = (el) => {
    const suche = ($('#pd-suche', el)?.value || '').toLowerCase();
    const gewaehlt = new Set(p.mitglieder.map(m => m.id));
    $('#pd-chips', el).innerHTML = p.mitglieder.map(m => `<span class="chip">${avatar(m)}${esc(m.name)}<button type="button" data-raus="${esc(m.id)}" aria-label="${esc(m.name)} entfernen">×</button></span>`).join('') || '<span class="leise klein-text">Noch niemand im Projektteam.</span>';
    const kandidaten = kandidatenAlle().filter(m => !suche || m.name.toLowerCase().includes(suche));
    $('#pd-personen', el).innerHTML = kandidaten.map(m => `<label><input type="checkbox" data-id="${esc(m.id)}" ${gewaehlt.has(m.id) ? 'checked' : ''}>${avatar(m)}<span>${esc(m.name)}${m.besitzer ? ' <small class="leise">· Teambesitzer:in</small>' : ''}</span></label>`).join('')
      || `<div class="leise klein-text" style="padding:8px">${leute.length ? 'Niemand gefunden.' : 'Die Teammitglieder konnten nicht geladen werden.'}</div>`;
  };

  const { el, zu } = dialog({
    titel: neu ? 'Neues Projekt' : 'Projekt bearbeiten',
    inhalt: `
      ${neu && orte.length > 1 ? `<label class="feld">Klassenteam<select id="pd-ort">${orte.map(o => `<option value="${o.nr}">${esc(o.name)}</option>`).join('')}</select></label>` : ''}
      <div id="pd-privat"></div>
      <label class="feld">Projektname<input id="pd-name" value="${esc(p.name)}" placeholder="z. B. Website für die Schülerfirma" autofocus></label>
      <div class="feld-reihe">
        <label class="feld">Kürzel <small>z. B. Stakeholder oder Lernsituation</small><input id="pd-kuerzel" value="${esc(p.kuerzel)}" maxlength="10" placeholder="WEB1" style="text-transform:uppercase"></label>
        <div class="feld">Farbe<div class="farbwahl">${Object.entries(FARBEN).map(([k, f]) => `<label style="--f:${f}" title="${k}"><input type="radio" name="pd-farbe" value="${k}" ${p.farbe === k ? 'checked' : ''}></label>`).join('')}</div></div>
      </div>
      <label class="feld">User Story <small>Worum geht es im Lernprodukt?</small>
        <textarea id="pd-story" rows="3" placeholder="Als <Rolle>&#10;möchte ich/wir <Ziel>,&#10;damit <Nutzen>.">${esc(p.userStory)}</textarea></label>
      <label class="feld">Definition of Done <small>Wann ist eine Aufgabe wirklich fertig? Ein Punkt pro Zeile – wird beim Verschieben nach „Erledigt“ abgefragt.</small>
        <textarea id="pd-dod" rows="3">${esc((p.dod ?? P.DOD_VORSCHLAG).join('\n'))}</textarea></label>
      <label class="feld">Betreuende Lehrkraft <small>sieht das Projekt in ihrer Übersicht und darf mitarbeiten</small>
        <select id="pd-betreuung"><option value="">– noch keine –</option>${lehrkraefte().map(m => `<option value="${esc(m.id)}" ${p.betreuung?.id === m.id ? 'selected' : ''}>${esc(m.name)}</option>`).join('')}</select></label>
      <div class="feld">Projektteam <small>Mitglieder des Klassenteams – auch Teambesitzer:innen</small>
        <div class="chips" id="pd-chips"></div>
        <input class="eingabe" id="pd-suche" placeholder="Namen suchen …" style="margin-bottom:6px">
        <div class="personen" id="pd-personen"></div></div>`,
    fuss: `${darfLoeschen ? '<button class="knopf gefahr" id="pd-loeschen">Projekt löschen</button>' : ''}
      <div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer" id="pd-speichern">${neu ? 'Anlegen' : 'Speichern'}</button></div>`,
    beimOeffnen: (el) => {
      zeichneMitglieder(el);
      $('#pd-suche', el).addEventListener('input', () => zeichneMitglieder(el));
      $('#pd-personen', el).addEventListener('change', e => {
        const m = leute.find(x => x.id === e.target.dataset.id); if (!m) return;
        if (e.target.checked) p.mitglieder.push({ id: m.id, name: m.name, mail: m.mail }); else p.mitglieder = p.mitglieder.filter(x => x.id !== m.id);
        zeichneMitglieder(el);
      });
      $('#pd-chips', el).addEventListener('click', e => { const id = e.target.dataset.raus; if (id) { p.mitglieder = p.mitglieder.filter(x => x.id !== id); zeichneMitglieder(el); } });
      privatHinweis(el, p._ort, leute);
      $('#pd-ort', el)?.addEventListener('change', async e => { p._ort = +e.target.value; leute = await P.mitglieder(p._ort); p.betreuung = null; zeichneMitglieder(el); privatHinweis(el, p._ort, leute);
        $('#pd-betreuung', el).innerHTML = '<option value="">– noch keine –</option>' + lehrkraefte().map(m => `<option value="${esc(m.id)}">${esc(m.name)}</option>`).join(''); });
    },
  });
  $('#pd-speichern', el).addEventListener('click', async () => {
    p.name = $('#pd-name', el).value.trim();
    if (!p.name) { $('#pd-name', el).focus(); toast('Bitte einen Projektnamen eingeben.'); return; }
    p.kuerzel = $('#pd-kuerzel', el).value.trim().toUpperCase();
    p.userStory = $('#pd-story', el).value.trim();
    p.farbe = $('input[name="pd-farbe"]:checked', el)?.value || 'pink';
    p.dod = $('#pd-dod', el).value.split('\n').map(x => x.trim()).filter(Boolean);
    const b = leute.find(m => m.id === $('#pd-betreuung', el).value);
    p.betreuung = b ? { id: b.id, name: b.name, mail: b.mail } : ($('#pd-betreuung', el).value === '' ? null : p.betreuung);
    if (!p.mitglieder.length) { toast('Das Projektteam braucht mindestens eine Person.'); return; }
    $('#pd-speichern', el).disabled = true;
    try {
      const erg = await P.speichereProjekt(p);
      if (neu) P.ereignis(erg.id, 'hat das Projekt angelegt');
      zu(); toast(neu ? 'Projekt angelegt' : 'Gespeichert');
      if (neu) location.hash = '#/p/' + encodeURIComponent(erg.id); else route();
    } catch (e) { fehlerMelden(e); $('#pd-speichern', el).disabled = false; }
  });
  $('#pd-loeschen', el)?.addEventListener('click', async () => {
    if (!await frage(`Projekt „${projekt.name}“ mit allen Aufgaben und Kommentaren löschen?`, 'Löschen', true)) return;
    try { await P.loescheProjekt(projekt.id); zu(); toast('Projekt gelöscht'); location.hash = '#/'; } catch (e) { fehlerMelden(e); }
  });
}

/* ====================================================================
   BOARD
   ==================================================================== */
function aufgabenKarte(a) {
  const pr = PRIO[a.prio] || PRIO.mittel, k = P.anzahlKommentare(a.id);
  return `<div class="karte" tabindex="0" data-id="${esc(a.id)}" role="button" aria-label="${esc(a.titel)}, ${STATUS_NAME[a.status]}">
    <span class="prio" style="--p:${pr.farbe}" title="Priorität ${pr.name}"></span>
    <h3>${esc(a.titel)}</h3>
    ${a.beschreibung ? `<div class="beschr">${esc(a.beschreibung)}</div>` : ''}
    <div class="unten"><span class="meta">
      ${a.punkte != null && a.punkte !== '' ? `<span title="Story Points">⚡ ${esc(a.punkte)}</span>` : ''}
      ${a.sprint ? `<span title="Sprint">S${esc(a.sprint)}</span>` : ''}
      ${a.dateien?.length ? `<span title="Dateien">📎 ${a.dateien.length}</span>` : ''}
      ${k ? `<span title="Kommentare">💬 ${k}</span>` : ''}
      ${a.abgenommen ? '<span title="von der Lehrkraft abgenommen" style="color:var(--s-erledigt)">✓ abgenommen</span>' : `<span class="pille" style="--p:${pr.farbe};font-size:11px;padding:0 7px">${pr.name}</span>`}</span>
      ${avatar(a.zustaendig)}</div></div>`;
}

function sprintLeiste(p) {
  const sp = aktuellerSprint(p), nr = p.sprintAktuell || 1;
  if (!sp) {
    return `<div class="sprintleiste warn"><div class="uhr">📅</div><div class="mitte"><b>Sprint ${nr} – noch nicht geplant</b>
      <span class="leise klein-text">Im Sprint Planning legt ihr Zeitraum, Sprintziel und Rollen fest und wählt die Aufgaben aus dem Backlog. Ein Sprint kann ein paar Stunden (Projekttag) oder mehrere Tage lang sein.</span></div>
      ${P.darfBearbeiten(p) ? '<button class="knopf primaer" data-aktion="planning">🎯 Sprint Planning</button>' : ''}</div>`;
  }
  const jetzt = Date.now(), s = new Date(sp.start).getTime(), e = new Date(sp.ende).getTime();
  const anteil = Math.max(0, Math.min(100, (jetzt - s) / (e - s) * 100));
  const vorbei = jetzt > e, nochNicht = jetzt < s;
  const offen = P.aufgaben(p.id).filter(a => a.sprint === nr && (a.status === 'todo' || a.status === 'arbeit')).length;
  const status = nochNicht ? `<span class="pille" style="--p:var(--blau)">beginnt in ${restText(s - jetzt)}</span>`
    : vorbei ? `<span class="pille" style="--p:var(--rot)">seit ${restText(jetzt - e)} vorbei</span>`
    : `<span class="pille" style="--p:var(--s-erledigt)">läuft · noch ${restText(e - jetzt)}</span>`;
  const darf = P.darfBearbeiten(p);
  return `<div class="sprintleiste ${vorbei ? 'warn' : ''}"><div class="uhr">⏱</div><div class="mitte">
      <div class="oben"><span><b>Sprint ${nr}</b> <span class="leise">· ${sprintZeitraum(sp)}</span></span><span class="knopf-reihe" style="gap:6px">${status}${offen ? `<span class="leise klein-text">${offen} offen</span>` : ''}</span></div>
      <div class="balken ${vorbei ? 'rot' : ''}"><span style="width:${anteil}%"></span></div>
      ${sp.ziel ? `<div class="sprintziel">🎯 <b>Sprintziel:</b> ${esc(sp.ziel)}${sp.po || sp.sm ? `<span class="rollen">${sp.po ? `<span class="pille rand" title="Product Owner">PO · ${esc(sp.po.name)}</span>` : ''}${sp.sm ? `<span class="pille rand" title="Scrum Master">SM · ${esc(sp.sm.name)}</span>` : ''}</span>` : ''}</div>`
        : `<div class="klein-text" style="color:var(--orange)">Noch kein Sprintziel – macht zuerst das Sprint Planning: Ziel festlegen, Rollen verteilen, Aufgaben aus dem Backlog auswählen.</div>`}
      ${vorbei ? `<span class="klein-text" style="color:var(--rot)">Zeit für das Sprint Review: Ergebnisse zeigen, Retrospektive machen und den Sprint abschließen.</span>` : ''}</div>
    <div class="knopf-reihe">${darf ? `<button class="knopf klein ${sp.ziel ? '' : 'primaer'}" data-aktion="planning">🎯 <span class="nur-breit">Sprint Planning</span></button>
      <button class="knopf klein" data-aktion="standup" title="Kurzer Check-in: gemacht, als Nächstes, Hindernisse">🗣 <span class="nur-breit">Stand-up</span></button>
      <button class="knopf klein" data-aktion="erinnern" title="Erinnerung im Teams-Chat">🔔</button>` : ''}
      <a class="knopf klein ${vorbei ? 'primaer' : ''}" href="#/p/${encodeURIComponent(p.id)}/sprint">Sprint Review</a></div></div>`;
}

function seiteBoard(id) {
  const p = P.projekt(id);
  kopf('');
  if (!p) { $('#app').innerHTML = '<div class="leer">Dieses Projekt gibt es nicht (mehr). <a href="#/">Zu den Projekten</a></div>'; return; }
  const darf = P.darfBearbeiten(p);
  $('#app').classList.add('breit');
  const alle = P.aufgaben(p.id), nr = p.sprintAktuell || 1;
  const sichtbar = a => !zustand.nurAktuell || a.status === 'backlog' || a.sprint === nr;
  $('#app').innerHTML = `
    <div class="board-kopf">
      <div class="board-titel"><a class="zurueck" href="#/" aria-label="Zurück zu den Projekten">←</a>
        <div class="farbe" style="--f:${farbe(p)}">↻</div>
        <div><h1>${esc(p.name)}</h1><div class="zeile">${p.kuerzel ? `<span class="pille mono rand">${esc(p.kuerzel)}</span>` : ''}
          ${avatare(p.mitglieder || [], 6)}<span>${(p.mitglieder || []).map(m => esc(m.name.split(' ')[0])).join(', ')}</span>
          ${p.betreuung ? `<span>· betreut von ${esc(p.betreuung.name)}</span>` : ''}</div></div></div>
      <div class="knopf-reihe">
        ${P.ort(p._ort)?.kanal?.privat ? `<span class="pille rand" title="Nur Mitglieder des privaten Kanals „${esc(P.ort(p._ort).kanal.name)}“ sehen dieses Projekt">🔒 privat</span>` : ''}
        ${p.userStory ? '<button class="knopf klein" data-aktion="story">📖 <span class="nur-breit">User Story</span></button>' : ''}
        <a class="knopf klein" href="#/p/${encodeURIComponent(p.id)}/verlauf">🕑 <span class="nur-breit">Verlauf</span></a>
        ${darf ? '<button class="knopf klein" data-aktion="sprints">📅 <span class="nur-breit">Termine</span></button>' : ''}
        ${darf ? '<button class="knopf klein" data-aktion="einstellungen">⚙︎ <span class="nur-breit">Einstellungen</span></button>' : ''}
        ${darf ? '<button class="knopf primaer klein" data-aktion="neu">＋ Aufgabe</button>' : ''}</div></div>
    ${!darf ? `<div class="hinweis" style="margin-bottom:14px">Du siehst dieses Board nur zum Lesen – du bist nicht in diesem Projektteam.</div>` : ''}
    ${p.nachricht?.text ? `<div class="nachricht"><span style="font-size:20px">💬</span><div><b>Nachricht vom Stakeholder${p.nachricht.von ? ` · ${esc(p.nachricht.von.name)}` : ''}</b><p>${esc(p.nachricht.text)}</p></div></div>` : ''}
    ${hindernisseHTML(p)}
    ${projektLeiste(p)}
    ${sprintLeiste(p)}
    <div class="filterzeile"><label style="display:flex;gap:6px;align-items:center;cursor:pointer"><input type="checkbox" id="nur-aktuell" ${zustand.nurAktuell ? 'checked' : ''}> nur Aufgaben aus Sprint ${nr} (plus Backlog)</label>
      ${darf ? '<span class="leise klein-text nur-breit">· Karten ziehen, um den Status zu ändern</span>' : ''}</div>
    <div class="board ${darf ? '' : 'nurlesen'}" id="board">${STATUS.map(s => {
      const liste = alle.filter(a => a.status === s.id && sichtbar(a));
      return `<section class="spalte" data-status="${s.id}" style="--s:var(--s-${s.id})" aria-label="${s.name}">
        <div class="spalte-kopf"><h2>${s.name}${s.info ? `<small>${s.info}</small>` : ''}</h2><span class="zahl">${liste.length}</span></div>
        <div class="spalte-liste">${liste.map(aufgabenKarte).join('')}</div>
        ${darf ? `<button class="spalte-plus" data-neu="${s.id}">＋ Aufgabe</button>` : ''}</section>`;
    }).join('')}</div>`;

  const app = $('#app');
  $('#nur-aktuell').addEventListener('change', e => { zustand.nurAktuell = e.target.checked; seiteBoard(id); });
  app.onclick = e => {
    const akt = e.target.closest('[data-aktion]')?.dataset.aktion;
    if (akt === 'neu') aufgabeDialog(p, null, 'backlog');
    if (akt === 'einstellungen') projektDialog(p);
    if (akt === 'sprints') sprintPlaner(p);
    if (akt === 'erinnern') erinnern(p);
    if (akt === 'planning') sprintPlanning(p);
    if (akt === 'standup') standup(p);
    const gel = e.target.closest('[data-geloest]')?.dataset.geloest;
    if (gel) hindernisGeloest(p, gel);
    if (akt === 'story') dialog({ titel: 'User Story', inhalt: `<p style="white-space:pre-wrap;font-size:17px;margin:0 0 8px">${esc(p.userStory)}</p>` });
    const neuIn = e.target.closest('[data-neu]')?.dataset.neu;
    if (neuIn) aufgabeDialog(p, null, neuIn);
  };
  app.onkeydown = e => {
    const k = e.target.closest?.('.karte');
    if (k && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); aufgabeDialog(p, P.aufgaben(p.id).find(a => a.id === k.dataset.id)); }
  };
  ziehenEinrichten($('#board'), p, darf);
  if (zustand.planningOeffnen === p.id) { zustand.planningOeffnen = null; if (darf) setTimeout(() => sprintPlanning(p), 300); }
}

/* ---------------------------------------------------------------- Ziehen (Maus, Stift, Finger)
   Maus: sofort ziehen · Finger: kurz gedrückt halten, damit das Board noch scrollt */
function ziehenEinrichten(board, p, darf) {
  let zug = null;
  const oeffne = id => aufgabeDialog(p, P.aufgaben(p.id).find(a => a.id === id));
  board.addEventListener('pointerdown', e => {
    const karte = e.target.closest('.karte'); if (!karte || e.button > 0) return;
    zug = { karte, id: karte.dataset.id, x: e.clientX, y: e.clientY, aktiv: false, pointer: e.pointerId, touch: e.pointerType === 'touch' };
    if (!darf) return;
    if (zug.touch) zug.timer = setTimeout(() => { if (zug && !zug.weg) starte(e); }, 380);
  });
  const starte = (e) => {
    const r = zug.karte.getBoundingClientRect();
    zug.aktiv = true; zug.dx = zug.x - r.left; zug.dy = zug.y - r.top;
    zug.geist = zug.karte.cloneNode(true); zug.geist.classList.add('geist-karte'); zug.geist.style.width = r.width + 'px';
    document.body.appendChild(zug.geist);
    zug.platz = document.createElement('div'); zug.platz.className = 'platzhalter'; zug.platz.style.height = r.height + 'px';
    zug.karte.after(zug.platz); zug.karte.classList.add('zieht');
    document.body.classList.add('zieht-gerade');
    try { board.setPointerCapture(zug.pointer); } catch { /* egal */ }
    navigator.vibrate?.(15);
    bewege(e.clientX ?? zug.x, e.clientY ?? zug.y);
  };
  const bewege = (x, y) => {
    zug.geist.style.left = (x - zug.dx) + 'px'; zug.geist.style.top = (y - zug.dy) + 'px';
    const unter = document.elementFromPoint(x, y)?.closest('.spalte');
    $$('.spalte', board).forEach(s => s.classList.toggle('ziel', s === unter));
    if (unter) {
      const liste = $('.spalte-liste', unter);
      const karten = $$('.karte:not(.zieht)', liste);
      const vor = karten.find(k => { const r = k.getBoundingClientRect(); return y < r.top + r.height / 2; });
      vor ? liste.insertBefore(zug.platz, vor) : liste.appendChild(zug.platz);
    }
    // am Rand automatisch scrollen
    const br = board.getBoundingClientRect();
    if (x < br.left + 40) board.scrollLeft -= 14; else if (x > br.right - 40) board.scrollLeft += 14;
  };
  board.addEventListener('pointermove', e => {
    if (!zug || e.pointerId !== zug.pointer) return;
    const weit = Math.hypot(e.clientX - zug.x, e.clientY - zug.y) > 6;
    if (!zug.aktiv) {
      if (zug.touch) { if (weit) { zug.weg = true; clearTimeout(zug.timer); } return; }
      if (darf && weit) starte(e); else return;
    }
    e.preventDefault(); bewege(e.clientX, e.clientY);
  });
  board.addEventListener('touchmove', e => { if (zug?.aktiv) e.preventDefault(); }, { passive: false });
  const ende = async (e, abbruch = false) => {
    if (!zug || (e && e.pointerId !== zug.pointer)) return;
    const z = zug; zug = null; clearTimeout(z.timer);
    if (!z.aktiv) { if (!abbruch && !z.weg) oeffne(z.id); return; }
    document.body.classList.remove('zieht-gerade');
    z.geist.remove(); $$('.spalte', board).forEach(s => s.classList.remove('ziel'));
    const spalte = z.platz.closest('.spalte');
    if (abbruch || !spalte) { z.platz.remove(); z.karte.classList.remove('zieht'); return; }
    // neue Reihenfolge: zwischen den Nachbarn
    const status = spalte.dataset.status;
    const nachbar = el => el && el.classList?.contains('karte') ? P.aufgaben(p.id).find(a => a.id === el.dataset.id) : null;
    let vorher = z.platz.previousElementSibling, nachher = z.platz.nextElementSibling;
    if (vorher === z.karte) vorher = vorher.previousElementSibling;
    if (nachher === z.karte) nachher = nachher.nextElementSibling;
    const v = nachbar(vorher), n = nachbar(nachher);
    const a = kopie(P.aufgaben(p.id).find(x => x.id === z.id));
    a.reihenfolge = v && n ? (v.reihenfolge + n.reihenfolge) / 2 : v ? v.reihenfolge + 1 : n ? n.reihenfolge - 1 : 0;
    const alterStatus = a.status;
    z.karte.classList.remove('zieht'); z.platz.replaceWith(z.karte);
    if (status === 'erledigt' && alterStatus !== 'erledigt' && !await dodPruefen(p, a)) { seiteBoard(p.id); return; }
    statusSetzen(a, status, p);
    try { await P.speichereAufgabe(a); statusGemeldet(p, a, alterStatus); } catch (err) { fehlerMelden(err); }
    seiteBoard(p.id);
  };
  board.addEventListener('pointerup', e => ende(e));
  board.addEventListener('pointercancel', e => ende(e, true));
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && zug?.aktiv) ende(null, true); });
}
/* Status ändern – kommt eine Aufgabe aus dem Backlog in den Sprint, bekommt sie den aktuellen Sprint */
function statusSetzen(a, status, p) {
  if (a.status === status) return;
  a.status = status;
  if (status !== 'backlog' && !a.sprint) a.sprint = p.sprintAktuell || 1;
  if (status === 'erledigt') a.erledigtAm = new Date().toISOString(); else delete a.erledigtAm;
}

/* ---------------------------------------------------------------- Aufgabe */
async function aufgabeDialog(p, aufgabe, startStatus = 'backlog') {
  const neu = !aufgabe, darf = P.darfBearbeiten(p);
  const a = neu ? { projektId: p.id, titel: '', beschreibung: '', status: startStatus, prio: 'mittel', punkte: null, sprint: startStatus === 'backlog' ? null : (p.sprintAktuell || 1), zustaendig: null, dateien: [] } : kopie(aufgabe);
  const dis = darf ? '' : 'disabled';
  const sprints = [...new Set([...(p.sprints || []).map(s => s.nr), p.sprintAktuell || 1, a.sprint].filter(Boolean))].sort((x, y) => x - y);
  const naechster = Math.max(...sprints) + 1;
  const zeichneDateien = el => {
    $('#ad-dateien', el).innerHTML = a.dateien.map((d, i) => `<div class="datei">📄 ${d.url ? `<a href="${esc(d.url)}" data-datei="${i}" ${d.url.startsWith('data:') ? `download="${esc(d.name)}"` : 'target="_blank" rel="noopener"'}>${esc(d.name)}</a>` : `<span class="name">${esc(d.name)}</span>`}
      ${darf ? `<button type="button" class="knopf geist klein" data-weg="${i}" aria-label="${esc(d.name)} entfernen">✕</button>` : ''}</div>`).join('') || '<span class="leise klein-text">Keine Dateien.</span>';
  };
  const zeichneKommentare = el => {
    if (neu) return;
    const ks = P.kommentare(a.id);
    $('#ad-kommentare', el).innerHTML = ks.map(k => `<div class="kommentar"><div class="wer">${avatar(k.von)}${esc(k.von.name)}${k.lehrkraft ? '<span class="pille" style="--p:var(--orange);font-size:10.5px">Lehrkraft</span>' : ''}<time>${fmt.wann(k.datum)}</time>
      ${k.von.id === P.nutzer.id ? `<button class="weg" data-kweg="${esc(k.id)}" title="Kommentar löschen">✕</button>` : ''}</div><p>${esc(k.text)}</p></div>`).join('') || '<span class="leise klein-text">Noch keine Kommentare.</span>';
  };
  const { el, zu } = dialog({
    titel: neu ? 'Neue Aufgabe' : (darf ? 'Aufgabe bearbeiten' : 'Aufgabe'), breit: true,
    inhalt: `
      ${!neu && a.status === 'review' && P.darfSteuern(p) ? `<div class="abnahme"><span>👀 <b>Wartet auf Abnahme.</b> Entspricht das Ergebnis den Erwartungen?</span>
        <span class="knopf-reihe"><button type="button" class="knopf klein" id="ad-zurueck">↩ Zurückgeben</button><button type="button" class="knopf klein primaer" id="ad-abnehmen">✓ Abnehmen</button></span></div>` : ''}
      ${a.abgenommen ? `<p class="klein-text" style="color:var(--s-erledigt);margin:0 0 10px">✓ Abgenommen von ${esc(a.abgenommen.von.name)} am ${fmt.datum(a.abgenommen.datum)}</p>` : ''}
      <label class="feld">Titel<input id="ad-titel" value="${esc(a.titel)}" placeholder="Was ist zu tun?" ${dis} ${neu ? 'autofocus' : ''}></label>
      <label class="feld">Beschreibung<textarea id="ad-beschr" rows="3" placeholder="Details, Akzeptanzkriterien … (optional)" ${dis}>${esc(a.beschreibung)}</textarea></label>
      <div class="feld-reihe">
        <label class="feld">Status<select id="ad-status" ${dis}>${STATUS.map(s => `<option value="${s.id}" ${a.status === s.id ? 'selected' : ''}>${s.name}</option>`).join('')}</select></label>
        <label class="feld">Priorität<select id="ad-prio" ${dis}>${Object.entries(PRIO).map(([k, v]) => `<option value="${k}" ${a.prio === k ? 'selected' : ''}>${v.name}</option>`).join('')}</select></label>
        <label class="feld">Story Points${!neu && darf ? (a.status === 'backlog'
          ? ' <button type="button" class="knopf geist klein" id="ad-poker" style="align-self:flex-start;padding:0 4px" title="Gemeinsam schätzen">🃏 Poker</button>'
          : ' <button type="button" class="knopf geist klein" disabled style="align-self:flex-start;padding:0 4px" title="Geschätzt wird im Product Backlog – vor dem Sprint Planning">🃏 Poker</button>') : ''}<input id="ad-punkte" type="number" min="0" step="1" inputmode="numeric" value="${a.punkte ?? ''}" placeholder="z. B. 3" ${dis}></label>
        <label class="feld">Sprint<select id="ad-sprint" ${dis}><option value="">– keiner –</option>${[...sprints, naechster].map(n => `<option value="${n}" ${a.sprint === n ? 'selected' : ''}>Sprint ${n}${n === (p.sprintAktuell || 1) ? ' (aktuell)' : ''}</option>`).join('')}</select></label>
      </div>
      <label class="feld">Zuständig<select id="ad-wer" ${dis}><option value="">– niemand –</option>${(p.mitglieder || []).map(m => `<option value="${esc(m.id)}" ${a.zustaendig?.id === m.id ? 'selected' : ''}>${esc(m.name)}</option>`).join('')}
        ${a.zustaendig && !(p.mitglieder || []).some(m => m.id === a.zustaendig.id) ? `<option value="${esc(a.zustaendig.id)}" selected>${esc(a.zustaendig.name)}</option>` : ''}</select></label>
      <hr class="trenner">
      <div class="unterkopf">Dateien ${darf ? `<label class="knopf klein" style="cursor:pointer">⬆︎ Hochladen<input type="file" id="ad-datei" multiple hidden></label>` : ''}</div>
      <div class="dateien" id="ad-dateien"></div>
      ${P.modus === 'm365' && darf ? '<p class="leise klein-text" style="margin:6px 0 0">Dateien landen im Dateien-Bereich des Klassenteams, Ordner „ScrumFlow“.</p>' : ''}
      ${neu ? '' : `<hr class="trenner"><div class="unterkopf">Kommentare</div><div class="kommentare" id="ad-kommentare"></div>
        ${darf ? `<textarea class="eingabe" id="ad-kommentar" rows="2" placeholder="Kommentar schreiben …"></textarea>
        <div class="knopf-reihe" style="justify-content:flex-end;margin-top:6px"><button class="knopf klein dunkel" id="ad-senden">Senden</button></div>` : ''}`}`,
    fuss: darf ? `${neu ? '' : '<button class="knopf gefahr" id="ad-loeschen">Löschen</button>'}
      <div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer" id="ad-speichern">Speichern</button></div>`
      : '<div class="rechts"><button class="knopf" data-zu>Schließen</button></div>',
    beimOeffnen: el => { zeichneDateien(el); zeichneKommentare(el); },
  });

  $('#ad-dateien', el).addEventListener('click', e => {
    const w = e.target.closest('[data-weg]'); if (w) { a.dateien.splice(+w.dataset.weg, 1); zeichneDateien(el); return; }
    const l = e.target.closest('a[data-datei]');
    if (l && P.imTeams && !l.hasAttribute('download')) { e.preventDefault(); P.oeffneExtern(l.href); }
  });
  $('#ad-datei', el)?.addEventListener('change', async e => {
    const dateien = [...e.target.files]; e.target.value = '';
    for (const d of dateien) {
      toast(`Lade „${d.name}“ hoch …`);
      try { const erg = await P.ladeDateiHoch(p.id, d); if (erg.hinweis) toast(erg.hinweis); a.dateien.push({ name: erg.name, url: erg.url }); zeichneDateien(el); }
      catch (err) { fehlerMelden(err); }
    }
  });
  $('#ad-senden', el)?.addEventListener('click', async () => {
    const t = $('#ad-kommentar', el).value.trim(); if (!t) return;
    $('#ad-senden', el).disabled = true;
    try {
      await P.sendeKommentar(a.id, t); $('#ad-kommentar', el).value = ''; zeichneKommentare(el);
      P.benachrichtige(p.id, a.zustaendig ? [a.zustaendig] : P.lehrkraft ? (p.mitglieder || []) : [], 'kommentar', `Kommentar zu „${a.titel}“: ${t}`, a.id);
    }
    catch (err) { fehlerMelden(err); }
    $('#ad-senden', el).disabled = false;
  });
  $('#ad-kommentare', el)?.addEventListener('click', async e => {
    const id = e.target.closest('[data-kweg]')?.dataset.kweg; if (!id) return;
    if (!await frage('Diesen Kommentar löschen?', 'Löschen', true)) return;
    try { await P.loescheKommentar(id); zeichneKommentare(el); } catch (err) { fehlerMelden(err); }
  });
  $('#ad-poker', el)?.addEventListener('click', () => pokerDialog(p, a.id, wert => { $('#ad-punkte', el).value = wert; }));
  $('#ad-abnehmen', el)?.addEventListener('click', async () => {
    const neuA = kopie(aufgabe); statusSetzen(neuA, 'erledigt', p);
    neuA.abgenommen = { von: { id: P.nutzer.id, name: P.nutzer.name }, datum: new Date().toISOString() };
    try { await P.speichereAufgabe(neuA); P.ereignis(p.id, `hat „${a.titel}“ abgenommen ✓`, { aufgabeId: a.id }); P.benachrichtige(p.id, empfaengerAufgabe(p, a), 'rueckmeldung', `„${a.titel}“ wurde abgenommen ✓`, a.id); zu(); toast('Abgenommen'); route(); } catch (err) { fehlerMelden(err); }
  });
  $('#ad-zurueck', el)?.addEventListener('click', () => {
    const { el: d, zu: zu2 } = dialog({ titel: 'Zurückgeben', inhalt: `<p class="leise klein-text" style="margin:0 0 8px">Was fehlt noch? Der Hinweis erscheint als Kommentar an der Aufgabe, die Aufgabe geht zurück nach „In Arbeit“.</p><textarea class="eingabe" id="zg-text" rows="4" autofocus></textarea>`,
      fuss: '<div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer" id="zg-ok">Zurückgeben</button></div>' });
    $('#zg-ok', d).addEventListener('click', async () => {
      const t = $('#zg-text', d).value.trim(); if (!t) { toast('Bitte kurz schreiben, was noch fehlt.'); return; }
      const neuA = kopie(aufgabe); statusSetzen(neuA, 'arbeit', p);
      try { await P.speichereAufgabe(neuA); await P.sendeKommentar(a.id, '↩ Zurückgegeben: ' + t); P.ereignis(p.id, `hat „${a.titel}“ zurückgegeben`, { aufgabeId: a.id }); P.benachrichtige(p.id, empfaengerAufgabe(p, a), 'rueckmeldung', `„${a.titel}“ zurückgegeben: ${t}`, a.id); zu2(); zu(); toast('Zurückgegeben'); route(); } catch (err) { fehlerMelden(err); }
    });
  });
  $('#ad-loeschen', el)?.addEventListener('click', async () => {
    if (!await frage(`Aufgabe „${a.titel}“ löschen?`, 'Löschen', true)) return;
    try { await P.loescheAufgabe(a.id); zu(); toast('Aufgabe gelöscht'); route(); } catch (err) { fehlerMelden(err); }
  });
  $('#ad-speichern', el)?.addEventListener('click', async () => {
    a.titel = $('#ad-titel', el).value.trim();
    if (!a.titel) { $('#ad-titel', el).focus(); toast('Bitte einen Titel eingeben.'); return; }
    a.beschreibung = $('#ad-beschr', el).value.trim();
    a.prio = $('#ad-prio', el).value;
    const pkt = $('#ad-punkte', el).value; a.punkte = pkt === '' ? null : Math.max(0, Math.round(+pkt));
    a.sprint = $('#ad-sprint', el).value ? +$('#ad-sprint', el).value : null;
    const st = $('#ad-status', el).value, vorher = neu ? null : a.status;
    if (st === 'erledigt' && vorher !== 'erledigt' && !await dodPruefen(p, a)) return;
    if (neu) { a.status = st; if (st !== 'backlog' && !a.sprint) a.sprint = p.sprintAktuell || 1; if (st === 'erledigt') a.erledigtAm = new Date().toISOString(); }
    else statusSetzen(a, st, p);
    const wer = $('#ad-wer', el).value, zustaendigVorher = neu ? null : aufgabe.zustaendig?.id;
    a.zustaendig = wer ? ((p.mitglieder || []).find(m => m.id === wer) || a.zustaendig) : null;
    if (a.zustaendig) a.zustaendig = { id: a.zustaendig.id, name: a.zustaendig.name };
    $('#ad-speichern', el).disabled = true;
    try {
      await P.speichereAufgabe(a);
      if (neu) P.ereignis(p.id, `hat „${a.titel}“ angelegt`, { aufgabeId: a.id });
      else statusGemeldet(p, a, vorher);
      if (a.zustaendig && a.zustaendig.id !== zustaendigVorher) P.benachrichtige(p.id, [a.zustaendig], 'zugewiesen', `Du bist jetzt zuständig für „${a.titel}“`, a.id);
      zu(); route();
    } catch (err) { fehlerMelden(err); $('#ad-speichern', el).disabled = false; }
  });
}

/* ---------------------------------------------------------------- Sprints planen (tabellarisch, wie in der Base44-Fassung) */
const zeitraumText = z => z ? sprintZeitraum(z) : '';
/* Termine: Projektzeitraum (Lehrkraft), Sprints. Mit einer Liste von Projekten plant die Lehrkraft für mehrere Gruppen gleichzeitig. */
function sprintPlaner(projekt) {
  const ps = (Array.isArray(projekt) ? projekt : [projekt]).map(x => P.projekt(x.id) || x);
  const p = ps[0], steuern = ps.every(x => P.darfSteuern(x));
  const nurLesen = !steuern && (p.termineFest || !P.darfBearbeiten(p));
  const zr = { start: p.zeitraum?.start || '', ende: p.zeitraum?.ende || '' };
  const zeilen = (p.sprints?.length ? p.sprints : [{ nr: 1, start: zr.start || (() => { const d = new Date(); d.setMinutes(0, 0, 0); return d.toISOString(); })(), ende: null }]).map(s => {
    const ms = s.ende ? new Date(s.ende) - new Date(s.start) : 7 * TAG;
    const stunden = ms < TAG;
    return { start: s.start, dauer: stunden ? Math.round(ms / STD) : Math.round(ms / TAG), einheit: stunden ? 'std' : 'tage' };
  });
  const endeVon = z => z.start && z.dauer ? new Date(new Date(z.start).getTime() + z.dauer * (z.einheit === 'std' ? STD : TAG)).toISOString() : '';
  const dis = nurLesen ? 'disabled' : '';
  const zeichne = el => {
    $('#sp-zeilen', el).innerHTML = zeilen.map((z, i) => {
      const nr = i + 1, ende = endeVon(z), drueber = zr.ende && ende && new Date(ende) > new Date(zr.ende);
      return `<tr class="${nr === (p.sprintAktuell || 1) && ps.length === 1 ? 'aktuell' : ''}"><td class="nr">S${nr}</td>
        <td><input type="datetime-local" data-i="${i}" data-f="start" value="${lokalInput(z.start)}" aria-label="Beginn Sprint ${nr}" ${dis}></td>
        <td><div class="dauer"><input type="number" min="1" data-i="${i}" data-f="dauer" value="${z.dauer}" aria-label="Dauer Sprint ${nr}" ${dis}>
          <select data-i="${i}" data-f="einheit" aria-label="Einheit" ${dis}><option value="std" ${z.einheit === 'std' ? 'selected' : ''}>Std.</option><option value="tage" ${z.einheit === 'tage' ? 'selected' : ''}>Tage</option></select></div></td>
        <td class="ende" ${drueber ? 'style="color:var(--rot)" title="endet nach dem Projektende"' : ''}>${ende ? (z.einheit === 'std' ? `${fmt.kurz(ende)} ${fmt.zeit(ende)}` : fmt.datum(ende)) : '–'}${drueber ? ' ⚠️' : ''}</td>
        <td>${nurLesen ? '' : `<button class="knopf geist klein" data-loesch="${i}" ${zeilen.length === 1 ? 'disabled' : ''} aria-label="Sprint ${nr} entfernen">🗑</button>`}</td></tr>`;
    }).join('');
  };
  const { el, zu } = dialog({
    titel: ps.length > 1 ? `Termine für ${ps.length} Projekte` : 'Termine und Sprints', breit: true,
    inhalt: `${ps.length > 1 ? `<p class="klein-text" style="margin:0 0 10px">Gilt für: <b>${ps.map(x => esc(x.name)).join(', ')}</b>. Sprintziele und Rollen der Gruppen bleiben erhalten.</p>` : ''}
      <div class="unterkopf">Projektzeitraum</div>
      ${steuern ? `<div class="feld-reihe"><label class="feld">Projektstart<input type="datetime-local" id="sp-pstart" value="${lokalInput(zr.start)}"></label>
        <label class="feld">Projektende / Abgabe<input type="datetime-local" id="sp-pende" value="${lokalInput(zr.ende)}"></label></div>
        <label class="knopf-reihe klein-text" style="margin:-4px 0 6px"><input type="checkbox" id="sp-fest" ${ps.some(x => x.termineFest) ? 'checked' : ''}> Nur Lehrkräfte dürfen Projektzeitraum und Sprinttermine ändern</label>`
      : `<p class="klein-text" style="margin:0 0 6px">${zr.start ? `${zeitraumText(zr)}${p.zeitraum?.von ? ` <span class="leise">· festgelegt von ${esc(p.zeitraum.von.name)}</span>` : ''}` : '<span class="leise">Noch nicht festgelegt – das macht die betreuende Lehrkraft.</span>'}</p>`}
      <div class="unterkopf" style="margin-top:12px">Sprints</div>
      ${nurLesen ? `<p class="leise klein-text" style="margin:0 0 10px">🔒 Die Termine legt die Lehrkraft fest.</p>` : `<p class="leise klein-text" style="margin:0 0 10px">Pro Sprint Beginn und Dauer – das Ende wird berechnet. Mit „＋“ kommt der nächste Sprint direkt im Anschluss.</p>`}
      <table class="sprinttabelle"><thead><tr><th>#</th><th>Beginn</th><th>Dauer</th><th>Ende</th><th></th></tr></thead><tbody id="sp-zeilen"></tbody></table>
      ${nurLesen ? '' : `<div class="knopf-reihe" style="margin-top:8px;justify-content:space-between"><button class="knopf geist klein" id="sp-plus">＋ Sprint hinzufügen</button>
        <span class="knopf-reihe klein-text" id="sp-auf-reihe" ${zr.start && zr.ende ? '' : 'hidden'}>Projektzeitraum in <input type="number" id="sp-anzahl" min="1" max="20" value="${Math.max(1, zeilen.length)}" style="width:60px"> Sprints <button class="knopf klein" id="sp-aufteilen">gleichmäßig aufteilen</button></span></div>`}`,
    fuss: nurLesen ? '<div class="rechts"><button class="knopf primaer" data-zu>Schließen</button></div>' : `<div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer" id="sp-speichern">Speichern${ps.length > 1 ? ` (${ps.length} Projekte)` : ''}</button></div>`,
    beimOeffnen: zeichne,
  });
  if (nurLesen) return;
  const zeitraumLesen = () => {
    if (!steuern) return;
    zr.start = ausInput($('#sp-pstart', el).value); zr.ende = ausInput($('#sp-pende', el).value);
    $('#sp-auf-reihe', el).hidden = !(zr.start && zr.ende);
  };
  $('#sp-pstart', el)?.addEventListener('change', () => { zeitraumLesen(); if (zr.start && zeilen.length === 1 && !p.sprints?.length) zeilen[0].start = zr.start; zeichne(el); });
  $('#sp-pende', el)?.addEventListener('change', () => { zeitraumLesen(); zeichne(el); });
  $('#sp-zeilen', el).addEventListener('change', e => {
    const i = e.target.dataset.i, f = e.target.dataset.f; if (i == null) return;
    zeilen[i][f] = f === 'start' ? ausInput(e.target.value) : f === 'dauer' ? Math.max(1, +e.target.value || 1) : e.target.value;
    zeichne(el);
  });
  $('#sp-zeilen', el).addEventListener('click', e => { const i = e.target.closest('[data-loesch]')?.dataset.loesch; if (i != null) { zeilen.splice(+i, 1); zeichne(el); } });
  $('#sp-plus', el).addEventListener('click', () => {
    const letzte = zeilen[zeilen.length - 1];
    zeilen.push({ start: letzte ? endeVon(letzte) || letzte.start : new Date().toISOString(), dauer: letzte?.dauer || 7, einheit: letzte?.einheit || 'tage' });
    zeichne(el);
  });
  $('#sp-aufteilen', el)?.addEventListener('click', () => {
    zeitraumLesen();
    const n = Math.max(1, Math.min(20, +$('#sp-anzahl', el).value || 1));
    const gesamt = new Date(zr.ende) - new Date(zr.start);
    if (!(gesamt > 0)) { toast('Das Projektende muss nach dem Start liegen.'); return; }
    const einheit = gesamt / n >= TAG ? 'tage' : 'std', schritt = einheit === 'tage' ? TAG : STD;
    const einheiten = Math.max(n, Math.floor(gesamt / schritt)), basis = Math.floor(einheiten / n), rest = einheiten - basis * n;
    zeilen.length = 0;
    let t = new Date(zr.start).getTime();
    for (let i = 0; i < n; i++) { const dauer = basis + (i < rest ? 1 : 0); zeilen.push({ start: new Date(t).toISOString(), dauer, einheit }); t += dauer * schritt; }
    zeichne(el);
  });
  $('#sp-speichern', el).addEventListener('click', async () => {
    zeitraumLesen();
    if (zeilen.some(z => !z.start)) { toast('Bitte bei jedem Sprint einen Beginn eintragen.'); return; }
    if (steuern && zr.start && zr.ende && new Date(zr.ende) <= new Date(zr.start)) { toast('Das Projektende muss nach dem Start liegen.'); return; }
    $('#sp-speichern', el).disabled = true;
    try {
      for (const q of ps) {
        const neu = kopie(P.projekt(q.id));
        const alt = neu.sprints || [];
        neu.sprints = zeilen.map((z, i) => ({ ...(alt.find(s => s.nr === i + 1) || {}), nr: i + 1, start: z.start, ende: endeVon(z) }));
        let geaendert = false;
        if (steuern) {
          const vorher = JSON.stringify(neu.zeitraum ? [neu.zeitraum.start, neu.zeitraum.ende] : null);
          neu.zeitraum = zr.start || zr.ende ? { start: zr.start || null, ende: zr.ende || null, von: { id: P.nutzer.id, name: P.nutzer.name } } : null;
          geaendert = vorher !== JSON.stringify(neu.zeitraum ? [neu.zeitraum.start, neu.zeitraum.ende] : null);
          neu.termineFest = $('#sp-fest', el).checked;
        }
        await P.speichereProjekt(neu);
        P.ereignis(q.id, neu.zeitraum && geaendert ? `hat den Projektzeitraum festgelegt: ${zeitraumText(neu.zeitraum)}` : 'hat die Sprinttermine geändert');
        if (steuern && !P.istMitglied(q)) P.benachrichtige(q.id, q.mitglieder || [], 'nachricht', neu.zeitraum?.ende ? `Termine festgelegt: ${neu.sprints.length} Sprints, Abgabe ${fmt.datum(neu.zeitraum.ende)}` : `Die Sprinttermine wurden geändert (${neu.sprints.length} Sprints)`);
      }
      zu(); toast(ps.length > 1 ? `Termine für ${ps.length} Projekte gespeichert` : 'Termine gespeichert'); route();
    } catch (e) { fehlerMelden(e); $('#sp-speichern', el).disabled = false; }
  });
}
/* Lehrkraft: Projekte auswählen, dann gemeinsam terminieren */
function termineMehrere(projekte) {
  const auswahl = new Set(projekte.filter(p => P.istBetreuung(p)).map(p => p.id));
  const { el, zu } = dialog({
    titel: 'Termine für mehrere Projekte',
    inhalt: `<p class="leise klein-text" style="margin:0 0 10px">Für Unterrichtsprojekte, die im selben Zeitraum laufen: Projektstart, Abgabe und Sprints einmal festlegen und für alle ausgewählten Gruppen übernehmen.</p>
      <div class="personen" style="max-height:320px">${projekte.map(p => `<label><input type="checkbox" data-id="${esc(p.id)}" ${auswahl.has(p.id) ? 'checked' : ''}><span style="flex:1">${esc(p.name)}</span><span class="leise klein-text">${p.zeitraum ? zeitraumText(p.zeitraum) : 'kein Zeitraum'}</span></label>`).join('')}</div>`,
    fuss: '<div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer" id="tm-ok">Weiter</button></div>',
  });
  el.addEventListener('change', e => { const id = e.target.dataset.id; if (id) e.target.checked ? auswahl.add(id) : auswahl.delete(id); });
  $('#tm-ok', el).addEventListener('click', () => { const l = projekte.filter(p => auswahl.has(p.id)); if (!l.length) { toast('Bitte mindestens ein Projekt auswählen.'); return; } zu(); setTimeout(() => sprintPlaner(l), 50); });
}
/* Zeitleiste des Projekts mit Sprints und Restzeit bis zur Abgabe */
function projektLeiste(p) {
  const z = p.zeitraum; if (!z?.start || !z?.ende) return '';
  const a = new Date(z.start).getTime(), b = new Date(z.ende).getTime(), jetzt = Date.now(), spanne = Math.max(1, b - a);
  const pos = t => Math.max(0, Math.min(100, (t - a) / spanne * 100));
  const status = jetzt < a ? `beginnt in ${restText(a - jetzt)}` : jetzt > b ? `<b style="color:var(--rot)">Abgabe war vor ${restText(jetzt - b)}</b>` : `noch <b>${restText(b - jetzt)}</b> bis zur Abgabe`;
  return `<div class="projektleiste ${jetzt > b ? 'vorbei' : ''}"><div class="pl-kopf"><span>📅 <b>Projekt</b> ${zeitraumText(z)}</span><span>${status}</span></div>
    <div class="pl-spur">${(p.sprints || []).map(s => { const x = pos(new Date(s.start)), w = pos(new Date(s.ende)) - x; const art = s.nr < (p.sprintAktuell || 1) ? 'fertig' : s.nr === (p.sprintAktuell || 1) ? 'jetzt' : '';
      return w > 0 ? `<span class="pl-sprint ${art}" style="left:${x}%;width:${w}%" title="Sprint ${s.nr}: ${esc(sprintZeitraum(s))}">S${s.nr}</span>` : ''; }).join('')}
      ${jetzt >= a && jetzt <= b ? `<span class="pl-heute" style="left:${pos(jetzt)}%" title="heute"></span>` : ''}</div></div>`;
}

/* ---------------------------------------------------------------- Erinnern über den Teams-Chat (statt E-Mail) */
function erinnern(p) {
  const nr = p.sprintAktuell || 1, sp = aktuellerSprint(p);
  const offen = P.aufgaben(p.id).filter(a => a.sprint === nr && (a.status === 'todo' || a.status === 'arbeit'));
  if (!offen.length) { toast(`Im Sprint ${nr} ist nichts mehr offen. 🎉`); return; }
  const proPerson = new Map();
  offen.forEach(a => { const k = a.zustaendig?.id || ''; if (!proPerson.has(k)) proPerson.set(k, []); proPerson.get(k).push(a); });
  const zeilen = [...proPerson.entries()].map(([id, l]) => `${id ? l[0].zustaendig.name.split(' ')[0] : 'Noch niemand zuständig'}: ${l.map(a => `${a.titel} (${STATUS_NAME[a.status]})`).join(', ')}`);
  const text = `Erinnerung für „${p.name}“ – Sprint ${nr}${sp ? ` endet ${kurzerSprint(sp) ? 'um ' + fmt.zeit(sp.ende) + ' Uhr' : 'am ' + fmt.datum(sp.ende)}` : ''}.\nNoch offen:\n${zeilen.join('\n')}`;
  const mails = (p.mitglieder || []).filter(m => m.id !== P.nutzer.id && m.mail).map(m => m.mail);
  const { el } = dialog({
    titel: 'Erinnerung an das Team',
    inhalt: `<p class="leise klein-text" style="margin:0 0 8px">Öffnet einen Teams-Gruppenchat mit dem Projektteam und dieser Nachricht. Ihr könnt sie vor dem Senden noch ändern.</p>
      <textarea class="eingabe" id="er-text" rows="7">${esc(text)}</textarea>
      ${P.modus === 'demo' ? '<p class="hinweis" style="margin:10px 0 0">Im Demo-Modus sind die Adressen erfunden – der Chat lässt sich nicht wirklich öffnen.</p>' : ''}`,
    fuss: `<div class="rechts"><button class="knopf geist" data-zu>Schließen</button><button class="knopf" id="er-kopieren">Text kopieren</button><button class="knopf primaer" id="er-chat" ${mails.length ? '' : 'disabled'}>Im Teams-Chat öffnen</button></div>`,
  });
  $('#er-kopieren', el).addEventListener('click', async () => { try { await navigator.clipboard.writeText($('#er-text', el).value); toast('Kopiert'); } catch { $('#er-text', el).select(); } });
  $('#er-chat', el).addEventListener('click', () => P.oeffneExtern(P.chatLink(mails, $('#er-text', el).value)));
}


/* ====================================================================
   SCRUM-ELEMENTE: Sprint Planning, Stand-up, Definition of Done, Planning Poker
   ==================================================================== */
const personAus = (liste, id) => { const m = liste.find(x => x.id === id); return m ? { id: m.id, name: m.name } : null; };

/* Sprint Planning: Zeitraum (falls noch nicht geplant), Sprintziel, Product Owner, Scrum Master, Aufgaben aus dem Backlog */
function sprintPlanning(projekt) {
  const p = kopie(P.projekt(projekt.id)), nr = p.sprintAktuell || 1;
  const mitglieder = p.mitglieder || [];
  let sp = (p.sprints || []).find(s => s.nr === nr);
  const vorher = (p.sprints || []).find(s => s.nr === nr - 1);
  // Scrum Master wechselt: Vorschlag ist die nächste Person nach dem letzten Scrum Master
  const smVorschlag = sp?.sm?.id || (vorher?.sm ? mitglieder[(mitglieder.findIndex(m => m.id === vorher.sm.id) + 1) % mitglieder.length]?.id : mitglieder[0]?.id);
  const poVorschlag = sp?.po?.id || vorher?.po?.id || '';
  const backlog = P.aufgaben(p.id).filter(a => a.status === 'backlog' || (a.sprint === nr && a.status === 'todo'));
  const imSprint = new Set(backlog.filter(a => a.sprint === nr && a.status !== 'backlog').map(a => a.id));
  const retro = (p.retros || []).find(r => r.sprint === nr - 1);
  const beginn = (() => { const d = new Date(); d.setMinutes(0, 0, 0); return d.toISOString(); })();
  const summe = el => [...imSprint].reduce((x, id) => x + (+backlog.find(a => a.id === id)?.punkte || 0), 0);
  const zeichneSumme = el => { $('#pl-summe', el).textContent = `${imSprint.size} Aufgabe(n) · ${summe()} Story Points`; };
  const { el, zu } = dialog({
    titel: `Sprint Planning – Sprint ${nr}`, breit: true,
    inhalt: `
      ${retro?.besser ? `<p class="hinweis" style="margin:0 0 12px">Aus der letzten Retro: <b>${esc(retro.besser)}</b></p>` : ''}
      ${sp ? `<p class="leise klein-text" style="margin:0 0 10px">Zeitraum: ${sprintZeitraum(sp)} ${p.termineFest && !P.darfSteuern(p) ? '🔒' : '<a href="#" id="pl-zeit">ändern</a>'}</p>`
        : p.termineFest && !P.darfSteuern(p) ? `<p class="hinweis" style="margin:0 0 12px">🔒 Für Sprint ${nr} hat die Lehrkraft noch keinen Termin eingetragen. Ihr könnt Ziel, Rollen und Aufgaben schon festlegen – gestartet wird, sobald der Termin steht.</p>`
        : `<div class="feld-reihe"><label class="feld">Beginn<input type="datetime-local" id="pl-start" value="${lokalInput(beginn)}"></label>
          <label class="feld">Dauer<span class="dauer" style="display:flex;gap:6px"><input type="number" id="pl-dauer" min="1" value="7" style="width:80px"><select id="pl-einheit"><option value="tage">Tage</option><option value="std">Stunden</option></select></span></label></div>`}
      <label class="feld">🎯 Sprintziel <small>Was soll am Ende dieses Sprints fertig sein? Ein Satz, den alle verstehen.</small>
        <textarea id="pl-ziel" rows="2" placeholder="z. B. Kund:innen können das Sortiment online ansehen." autofocus>${esc(sp?.ziel || '')}</textarea></label>
      <div class="feld-reihe">
        <label class="feld">Product Owner <small>vertritt die Wünsche des Stakeholders, sortiert das Backlog</small>
          <select id="pl-po"><option value="">– niemand –</option>${mitglieder.map(m => `<option value="${esc(m.id)}" ${poVorschlag === m.id ? 'selected' : ''}>${esc(m.name)}</option>`).join('')}</select></label>
        <label class="feld">Scrum Master <small>achtet auf den Ablauf, moderiert Stand-up und Retro</small>
          <select id="pl-sm"><option value="">– niemand –</option>${mitglieder.map(m => `<option value="${esc(m.id)}" ${smVorschlag === m.id ? 'selected' : ''}>${esc(m.name)}</option>`).join('')}</select></label>
      </div>
      <div class="unterkopf">Aufgaben für diesen Sprint <span class="leise" id="pl-summe" style="font-weight:400"></span></div>
      <div class="personen" id="pl-aufgaben" style="max-height:260px">${backlog.map(a => `<label><input type="checkbox" data-id="${esc(a.id)}" ${imSprint.has(a.id) ? 'checked' : ''}>
        <span style="flex:1">${esc(a.titel)}</span>${a.punkte != null ? `<span class="pille rand">⚡ ${esc(a.punkte)}</span>` : '<span class="pille rand" title="noch nicht geschätzt – Planning Poker im Aufgabenfenster">?</span>'}</label>`).join('') || '<div class="leise klein-text" style="padding:8px">Das Product Backlog ist leer. Legt zuerst Aufgaben an.</div>'}</div>
      <p class="leise klein-text" style="margin:6px 0 0">Ausgewählte Aufgaben wandern ins Sprint Backlog (Spalte „To Do“). Aufgaben ohne Story Points vorher gemeinsam schätzen.</p>`,
    fuss: '<div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer" id="pl-ok">Sprint starten</button></div>',
    beimOeffnen: zeichneSumme,
  });
  $('#pl-zeit', el)?.addEventListener('click', e => { e.preventDefault(); zu(); sprintPlaner(p); });
  $('#pl-aufgaben', el).addEventListener('change', e => { const id = e.target.dataset.id; if (!id) return; e.target.checked ? imSprint.add(id) : imSprint.delete(id); zeichneSumme(el); });
  $('#pl-ok', el).addEventListener('click', async () => {
    const ziel = $('#pl-ziel', el).value.trim();
    if (!ziel) { $('#pl-ziel', el).focus(); toast('Bitte ein Sprintziel formulieren.'); return; }
    if (!sp && p.termineFest && !P.darfSteuern(p)) { toast('Den Termin für diesen Sprint legt die Lehrkraft fest.'); return; }
    if (!sp) {
      const start = ausInput($('#pl-start', el).value); if (!start) { toast('Bitte einen Beginn eintragen.'); return; }
      const dauer = Math.max(1, +$('#pl-dauer', el).value || 1), einheit = $('#pl-einheit', el).value;
      sp = { nr, start, ende: new Date(new Date(start).getTime() + dauer * (einheit === 'std' ? STD : TAG)).toISOString() };
      p.sprints = [...(p.sprints || []).filter(s => s.nr !== nr), sp].sort((a, b) => a.nr - b.nr);
    }
    Object.assign(sp, { ziel, po: personAus(mitglieder, $('#pl-po', el).value), sm: personAus(mitglieder, $('#pl-sm', el).value) });
    p.sprints = p.sprints.map(s => s.nr === nr ? sp : s);
    const aenderungen = backlog.filter(a => imSprint.has(a.id) !== (a.status !== 'backlog')).map(a => {
      const k = kopie(a);
      if (imSprint.has(a.id)) { k.status = 'todo'; k.sprint = nr; } else { k.status = 'backlog'; k.sprint = null; }
      return k;
    });
    $('#pl-ok', el).disabled = true;
    try {
      await P.speichereProjekt(p);
      await P.speichereAufgaben(aenderungen);
      P.ereignis(p.id, `hat Sprint ${nr} geplant: „${ziel}“ (${imSprint.size} Aufgaben)`);
      zu(); toast(`Sprint ${nr} geplant – los geht's!`); route();
    } catch (e) { fehlerMelden(e); $('#pl-ok', el).disabled = false; }
  });
}

/* Stand-up (Daily bzw. Weekly Scrum): drei Fragen, Hindernisse sieht die Lehrkraft */
function standup(p) {
  const nr = p.sprintAktuell || 1;
  const eintraege = P.verlauf(p.id, 'standup').filter(v => v.sprint === nr);
  const sm = aktuellerSprint(p)?.sm;
  const { el, zu } = dialog({
    titel: `Stand-up · Sprint ${nr}`, breit: true,
    inhalt: `<p class="leise klein-text" style="margin:0 0 10px">Jede und jeder beantwortet kurz drei Fragen – am besten gemeinsam${sm ? `, ${esc(sm.name)} moderiert als Scrum Master` : ''}. Hindernisse sieht auch die Lehrkraft.</p>
      <label class="feld">✅ Was habe ich seit dem letzten Stand-up geschafft?<textarea id="su-gemacht" rows="2" autofocus></textarea></label>
      <label class="feld">➡️ Was mache ich als Nächstes?<textarea id="su-naechstes" rows="2"></textarea></label>
      <label class="feld">🚧 Was hindert mich? <small>leer lassen, wenn nichts</small><textarea id="su-hindernis" rows="2"></textarea></label>
      ${eintraege.length ? `<hr class="trenner"><div class="unterkopf">Bisher in diesem Sprint</div><div class="kommentare">${eintraege.map(standupHTML).join('')}</div>` : ''}`,
    fuss: '<div class="rechts"><button class="knopf geist" data-zu>Schließen</button><button class="knopf primaer" id="su-ok">Eintragen</button></div>',
  });
  $('#su-ok', el).addEventListener('click', async () => {
    const f = { sprint: nr, gemacht: $('#su-gemacht', el).value.trim(), naechstes: $('#su-naechstes', el).value.trim(), hindernis: $('#su-hindernis', el).value.trim(), geloest: false };
    if (!f.gemacht && !f.naechstes && !f.hindernis) { toast('Bitte mindestens eine Frage beantworten.'); return; }
    $('#su-ok', el).disabled = true;
    try {
      await P.schreibeVerlauf(p.id, 'standup', f);
      if (f.hindernis && p.betreuung) P.benachrichtige(p.id, [p.betreuung], 'hindernis', `Hindernis: ${f.hindernis}`);
      zu(); toast('Stand-up eingetragen'); route(); } catch (e) { fehlerMelden(e); $('#su-ok', el).disabled = false; }
  });
}
const standupHTML = v => `<div class="kommentar"><div class="wer">${avatar(v.von)}${esc(v.von.name)}<time>${fmt.wann(v.datum)}</time></div>
  ${v.gemacht ? `<p>✅ ${esc(v.gemacht)}</p>` : ''}${v.naechstes ? `<p>➡️ ${esc(v.naechstes)}</p>` : ''}${v.hindernis ? `<p style="color:${v.geloest ? 'var(--text-3)' : 'var(--rot)'}">🚧 ${esc(v.hindernis)}${v.geloest ? ' (gelöst)' : ''}</p>` : ''}</div>`;
const offeneHindernisse = p => P.verlauf(p.id, 'standup').filter(v => v.hindernis && !v.geloest);
function hindernisseHTML(p) {
  const h = offeneHindernisse(p); if (!h.length) return '';
  const darf = P.darfBearbeiten(p);
  return `<div class="hindernisse"><b>🚧 Offene Hindernisse</b>${h.map(v => `<div class="hindernis"><span>${avatar(v.von)} <b>${esc(v.von.name.split(' ')[0])}:</b> ${esc(v.hindernis)} <span class="leise klein-text">· ${fmt.wann(v.datum)}</span></span>
    ${darf ? `<button class="knopf klein" data-geloest="${esc(v.id)}">gelöst ✓</button>` : ''}</div>`).join('')}</div>`;
}
async function hindernisGeloest(p, id) {
  const v = P.verlauf(p.id, 'standup').find(x => x.id === id); if (!v) return;
  try { await P.aendereVerlauf({ ...kopie(v), geloest: true, geloestVon: { id: P.nutzer.id, name: P.nutzer.name } }); P.ereignis(p.id, `hat das Hindernis „${v.hindernis}“ als gelöst markiert`); route(); } catch (e) { fehlerMelden(e); }
}

/* Definition of Done: Checkliste, bevor etwas nach „Erledigt“ geht */
function dodPruefen(p, a) {
  const dod = p.dod ?? [];
  if (!dod.length) return Promise.resolve(true);
  return new Promise(fertig => {
    let ok = false;
    const { el, zu } = dialog({
      titel: 'Definition of Done',
      inhalt: `<p style="margin:0 0 10px">Ist „${esc(a.titel)}“ wirklich fertig? Hakt alles ab, was ihr als Team vereinbart habt:</p>
        <div class="personen" style="max-height:none">${dod.map((d, i) => `<label><input type="checkbox" data-dod="${i}"><span>${esc(d)}</span></label>`).join('')}</div>`,
      fuss: '<div class="rechts"><button class="knopf geist" data-zu>Noch nicht fertig</button><button class="knopf primaer" id="dod-ok" disabled>Erledigt ✓</button></div>',
    });
    $$('[data-dod]', el).forEach(c => c.addEventListener('change', () => { $('#dod-ok', el).disabled = !$$('[data-dod]', el).every(x => x.checked); }));
    $('#dod-ok', el).addEventListener('click', () => { ok = true; zu(); });
    new MutationObserver((_, o) => { if (!document.body.contains(el)) { o.disconnect(); fertig(ok); } }).observe(document.body, { childList: true });
  });
}

/* Planning Poker: alle wählen verdeckt, dann aufdecken und über Ausreißer sprechen */
const POKER = ['0', '1', '2', '3', '5', '8', '13', '20', '?', '☕'];
function pokerDialog(p, aufgabeId, uebernehmen) {
  let timer = null, demoTimer = null;
  const aufg = () => P.aufgaben(p.id).find(a => a.id === aufgabeId);
  const runde = () => aufg()?.poker?.runde || 1;
  const stimmen = () => {
    const r = runde(), letzte = new Map();
    P.verlauf(p.id, 'poker').filter(v => v.aufgabeId === aufgabeId && v.runde === r).sort((a, b) => String(a.datum).localeCompare(String(b.datum))).forEach(v => letzte.set(v.von.id, v));
    return letzte;
  };
  const { el, zu } = dialog({ titel: '🃏 Planning Poker', breit: true, inhalt: '<div id="pk"></div>',
    fuss: '<div class="rechts"><button class="knopf geist" data-zu>Schließen</button></div>' });
  const zeichne = () => {
    const a = aufg(); if (!a || !document.body.contains(el)) return;
    const st = stimmen(), offen = !!a.poker?.aufgedeckt, meine = st.get(P.nutzer.id)?.wert;
    const zahlen = [...st.values()].map(v => +v.wert).filter(x => !isNaN(x));
    const min = Math.min(...zahlen), max = Math.max(...zahlen);
    const haeufig = zahlen.length ? [...zahlen].sort((x, y) => zahlen.filter(z => z === y).length - zahlen.filter(z => z === x).length || x - y)[0] : '';
    $('#pk', el).innerHTML = `<p style="margin:0 0 4px"><b>${esc(a.titel)}</b> <span class="leise klein-text">· Runde ${runde()}</span></p>
      <p class="leise klein-text" style="margin:0 0 12px">Wie aufwendig ist die Aufgabe im Vergleich zu anderen? Jede:r wählt verdeckt eine Karte. ☕ = Pause nötig, ? = keine Ahnung.</p>
      <div class="poker-karten">${POKER.map(w => `<button class="poker-karte ${meine === w ? 'an' : ''}" data-wert="${w}" ${offen ? 'disabled' : ''}>${w}</button>`).join('')}</div>
      <div class="poker-tisch">${(p.mitglieder || []).map(m => { const v = st.get(m.id); const extrem = offen && v && zahlen.length > 1 && min !== max && (+v.wert === min || +v.wert === max);
        return `<div class="poker-platz ${extrem ? 'extrem' : ''}">${avatar(m, true)}<span>${esc(m.name.split(' ')[0])}</span><b class="${v ? (offen ? 'auf' : 'zu') : 'leer'}">${v ? (offen ? esc(v.wert) : '✓') : '…'}</b></div>`; }).join('')}</div>
      ${offen ? `${zahlen.length > 1 && min !== max ? `<p class="hinweis" style="margin:10px 0 0">Die Schätzungen gehen auseinander: Wer am niedrigsten (${min}) und am höchsten (${max}) geschätzt hat, erklärt kurz, warum. Dann neue Runde.</p>` : zahlen.length ? `<p class="hinweis pink" style="margin:10px 0 0">Ihr seid euch einig! 🎉</p>` : ''}
        <div class="knopf-reihe" style="margin-top:12px;justify-content:flex-end"><button class="knopf" id="pk-neu">Neue Runde</button>
          <label class="knopf-reihe klein-text">Story Points <input class="eingabe" id="pk-wert" type="number" min="0" value="${haeufig}" style="width:80px"></label><button class="knopf primaer" id="pk-ok">Übernehmen</button></div>`
        : `<div class="knopf-reihe" style="margin-top:12px;justify-content:flex-end"><span class="leise klein-text">${st.size} von ${(p.mitglieder || []).length} haben gewählt</span><button class="knopf primaer" id="pk-auf" ${st.size ? '' : 'disabled'}>Aufdecken</button></div>`}`;
  };
  const setzePoker = async poker => { const a = kopie(aufg()); a.poker = poker; await P.speichereAufgabe(a); zeichne(); };
  el.addEventListener('click', async e => {
    const w = e.target.closest('[data-wert]')?.dataset.wert;
    try {
      if (w) {
        const alt = stimmen().get(P.nutzer.id);
        if (alt) await P.aendereVerlauf({ ...kopie(alt), wert: w }); else await P.schreibeVerlauf(p.id, 'poker', { aufgabeId, runde: runde(), wert: w });
        zeichne();
        if (P.modus === 'demo') demoMitspielen(w);
      }
      if (e.target.id === 'pk-auf') await setzePoker({ runde: runde(), aufgedeckt: true });
      if (e.target.id === 'pk-neu') await setzePoker({ runde: runde() + 1, aufgedeckt: false });
      if (e.target.id === 'pk-ok') {
        const wert = Math.max(0, Math.round(+$('#pk-wert', el).value || 0));
        const a = kopie(aufg()); a.punkte = wert; await P.speichereAufgabe(a);
        P.ereignis(p.id, `hat „${a.titel}“ per Planning Poker auf ${wert} Story Points geschätzt`, { aufgabeId });
        uebernehmen?.(wert); toast(`${wert} Story Points übernommen`); zu();
      }
    } catch (err) { fehlerMelden(err); }
  });
  // Demo: die anderen im Team wählen nach und nach auch eine Karte
  const demoMitspielen = (w) => {
    clearTimeout(demoTimer);
    const andere = (p.mitglieder || []).filter(m => m.id !== P.nutzer.id && !stimmen().has(m.id));
    const naechste = () => {
      const m = andere.shift(); if (!m || !document.body.contains(el)) return;
      const i = POKER.indexOf(w), j = Math.max(0, Math.min(7, (i < 0 || i > 7 ? 3 : i) + Math.round(Math.random() * 2 - 1)));
      const v = { projektId: p.id, art: 'poker', aufgabeId, runde: runde(), wert: POKER[j] };
      P.schreibeVerlauf(p.id, 'poker', v).then(x => { x.von = { id: m.id, name: m.name }; zeichne(); demoTimer = setTimeout(naechste, 900); });
    };
    demoTimer = setTimeout(naechste, 900);
  };
  zeichne();
  if (P.modus === 'm365') timer = setInterval(async () => { if (!document.body.contains(el)) { clearInterval(timer); return; } try { if (await P.aktualisieren()) zeichne(); } catch { /* weiter */ } }, 4000);
}

/* ====================================================================
   SPRINT REVIEW UND RETROSPEKTIVE
   ==================================================================== */
function burndown(p, nr, aufgaben) {
  const sp = (p.sprints || []).find(s => s.nr === nr);
  if (!sp || !aufgaben.length) return '';
  const s = new Date(sp.start).getTime(), e = new Date(sp.ende).getTime();
  const mitPunkten = aufgaben.some(a => a.punkte);
  const wert = a => mitPunkten ? (+a.punkte || 0) : 1;
  const gesamt = aufgaben.reduce((x, a) => x + wert(a), 0);
  if (!gesamt) return '';
  const B = 600, H = 150, L = 28, U = 18;
  const xv = t => L + (Math.max(s, Math.min(e, t)) - s) / (e - s) * (B - L - 8);
  const yv = v => 8 + (1 - v / gesamt) * (H - U - 8);
  const erledigt = aufgaben.filter(a => a.status === 'erledigt').map(a => ({ t: new Date(a.erledigtAm || sp.start).getTime(), w: wert(a) })).sort((a, b) => a.t - b.t);
  let rest = gesamt, punkte = [`${xv(s)},${yv(rest)}`];
  erledigt.forEach(x => { punkte.push(`${xv(x.t)},${yv(rest)}`); rest -= x.w; punkte.push(`${xv(x.t)},${yv(rest)}`); });
  const jetzt = Math.min(Date.now(), e); punkte.push(`${xv(jetzt)},${yv(rest)}`);
  const einheit = mitPunkten ? 'Story Points' : 'Aufgaben';
  return `<div class="kasten" style="margin-bottom:18px"><h3>Burndown · offene ${einheit}</h3>
    <svg class="burndown" viewBox="0 0 ${B} ${H}" role="img" aria-label="Burndown-Diagramm: von ${gesamt} ${einheit} sind noch ${rest} offen">
      <line x1="${L}" y1="${yv(0)}" x2="${B - 8}" y2="${yv(0)}" stroke="var(--linie)"/>
      <line x1="${L}" y1="${yv(gesamt)}" x2="${L}" y2="${yv(0)}" stroke="var(--linie)"/>
      <line x1="${xv(s)}" y1="${yv(gesamt)}" x2="${xv(e)}" y2="${yv(0)}" stroke="var(--text-3)" stroke-dasharray="4 4"/>
      <polyline points="${punkte.join(' ')}" fill="none" stroke="var(--pink)" stroke-width="2.5" stroke-linejoin="round"/>
      <circle cx="${xv(jetzt)}" cy="${yv(rest)}" r="4" fill="var(--pink)"/>
      <text x="${L - 6}" y="${yv(gesamt) + 4}" text-anchor="end">${gesamt}</text><text x="${L - 6}" y="${yv(0) + 4}" text-anchor="end">0</text>
      <text x="${xv(s)}" y="${H - 3}">${kurzerSprint(sp) ? fmt.zeit(sp.start) : fmt.kurz(sp.start)}</text>
      <text x="${xv(e)}" y="${H - 3}" text-anchor="end">${kurzerSprint(sp) ? fmt.zeit(sp.ende) : fmt.kurz(sp.ende)}</text>
    </svg><div class="leise klein-text">Gestrichelt: idealer Verlauf · Pink: tatsächlich noch offen (${rest} von ${gesamt})</div></div>`;
}
const retroHTML = r => `<div class="retro"><h3>💡 Retrospektive Sprint ${r.sprint}${r.von ? `<span class="leise klein-text" style="font-weight:400">· ${esc(r.von.name)}, ${fmt.datum(r.datum)}</span>` : ''}</h3>
  <div class="drei"><div><b>👍 Das lief gut</b><p>${esc(r.gut || '–')}</p></div><div><b>⚠️ Das war schwierig</b><p>${esc(r.schwierig || '–')}</p></div><div><b>🚀 Das machen wir anders</b><p>${esc(r.besser || '–')}</p></div></div></div>`;

function seiteSprint(id, nrText) {
  const p = P.projekt(id);
  kopf('');
  if (!p) { $('#app').innerHTML = '<div class="leer">Dieses Projekt gibt es nicht (mehr). <a href="#/">Zu den Projekten</a></div>'; return; }
  const akt = p.sprintAktuell || 1, nr = +nrText || akt, darf = P.darfBearbeiten(p);
  const alle = P.aufgaben(p.id);
  const nummern = [...new Set([...(p.sprints || []).map(s => s.nr), ...alle.map(a => a.sprint), ...(p.retros || []).map(r => r.sprint), akt].filter(Boolean))].sort((a, b) => a - b);
  const imSprint = alle.filter(a => a.sprint === nr);
  const fertig = imSprint.filter(a => a.status === 'erledigt'), offen = imSprint.filter(a => a.status !== 'erledigt');
  const pkt = l => l.reduce((x, a) => x + (+a.punkte || 0), 0);
  const sp = (p.sprints || []).find(s => s.nr === nr);
  const retroVorher = (p.retros || []).find(r => r.sprint === nr - 1), retroDieser = (p.retros || []).find(r => r.sprint === nr);
  const karte = a => aufgabenKarte(a).replace('class="karte"', 'class="karte" data-oeffnen="1"');
  $('#app').innerHTML = `
    <div class="board-kopf"><div class="board-titel"><a class="zurueck" href="#/p/${encodeURIComponent(p.id)}" aria-label="Zurück zum Board">←</a>
      <div><h1>Sprint Review</h1><div class="zeile">${esc(p.name)}${sp ? ` · ${sprintZeitraum(sp)}` : ''}</div></div></div>
      <div class="knopf-reihe"><select class="eingabe" id="sr-wahl" style="width:auto" aria-label="Sprint wählen">${nummern.map(n => `<option value="${n}" ${n === nr ? 'selected' : ''}>Sprint ${n}${n === akt ? ' (aktuell)' : n < akt ? ' (abgeschlossen)' : ''}</option>`).join('')}</select>
        ${nr === akt && darf ? '<button class="knopf primaer" id="sr-abschluss">Sprint abschließen →</button>' : ''}</div></div>
    <div class="kennzahlen">
      <div class="kennzahl"><small>Aufgaben erledigt</small><b>${fertig.length} / ${imSprint.length}</b></div>
      <div class="kennzahl"><small>Story Points erledigt</small><b>${pkt(fertig)} / ${pkt(imSprint)}</b></div>
      <div class="kennzahl"><small>Fortschritt</small><b>${imSprint.length ? Math.round(fertig.length / imSprint.length * 100) : 0} %</b></div></div>
    ${burndown(p, nr, imSprint)}
    ${retroVorher && nr === akt ? `<div style="margin-bottom:18px"><p class="leise klein-text" style="margin:0 0 6px">Das hattet ihr euch nach dem letzten Sprint vorgenommen:</p>${retroHTML(retroVorher)}</div>` : ''}
    ${retroDieser ? `<div style="margin-bottom:18px">${retroHTML(retroDieser)}</div>` : ''}
    ${nr === akt && offen.length ? `<div class="hinweis" style="margin-bottom:18px">Noch ${offen.length} Aufgabe(n) nicht erledigt. Beim Abschließen wandern sie in Sprint ${akt + 1}.</div>` : ''}
    <h2 class="abschnitt">✅ Erledigt (${fertig.length})</h2>
    <div class="liste-aufgaben">${fertig.map(karte).join('') || '<div class="leise">Noch nichts erledigt.</div>'}</div>
    <h2 class="abschnitt">⏳ Nicht erledigt (${offen.length})</h2>
    <div class="liste-aufgaben">${offen.map(karte).join('') || '<div class="leise">Alles erledigt! 🎉</div>'}</div>
    ${(p.retros || []).length ? `<h2 class="abschnitt">Alle Retrospektiven</h2><div style="display:flex;flex-direction:column;gap:12px">${[...p.retros].sort((a, b) => b.sprint - a.sprint).map(retroHTML).join('')}</div>` : ''}`;
  $('#sr-wahl').addEventListener('change', e => { location.hash = `#/p/${encodeURIComponent(p.id)}/sprint/${e.target.value}`; });
  $('#sr-abschluss')?.addEventListener('click', () => retroDialog(p, offen));
  $('#app').onclick = e => { const k = e.target.closest('.karte'); if (k) aufgabeDialog(p, alle.find(a => a.id === k.dataset.id)); };
}

function retroDialog(p, offen) {
  const nr = p.sprintAktuell || 1;
  const { el, zu } = dialog({
    titel: `Retrospektive Sprint ${nr}`, breit: true,
    inhalt: `<p class="leise klein-text" style="margin:0 0 12px">${aktuellerSprint(p)?.sm ? `<b>${esc(aktuellerSprint(p).sm.name)}</b> moderiert als Scrum Master` : 'Die Scrum Masterin oder der Scrum Master moderiert'}, alle sagen etwas dazu. Danach beginnt Sprint ${nr + 1}.${offen.length ? ` ${offen.length} offene Aufgabe(n) wandern mit.` : ''}</p>
      <label class="feld">👍 Das lief gut im Sprint …<textarea id="re-gut" rows="3" placeholder="Was ist besonders gut gelaufen?" autofocus></textarea></label>
      <label class="feld">⚠️ Das war schwierig …<textarea id="re-schwer" rows="3" placeholder="Welche Herausforderungen gab es?"></textarea></label>
      <label class="feld">🚀 Das wollen wir im nächsten Sprint anders machen …<textarea id="re-besser" rows="3" placeholder="Was verbessern wir?"></textarea></label>`,
    fuss: '<div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer" id="re-ok">Sprint abschließen →</button></div>',
  });
  $('#re-ok', el).addEventListener('click', async () => {
    $('#re-ok', el).disabled = true;
    try {
      const neu = kopie(P.projekt(p.id));
      neu.retros = [...(neu.retros || []).filter(r => r.sprint !== nr), { sprint: nr, gut: $('#re-gut', el).value.trim(), schwierig: $('#re-schwer', el).value.trim(), besser: $('#re-besser', el).value.trim(), datum: new Date().toISOString(), von: { id: P.nutzer.id, name: P.nutzer.name } }];
      neu.sprintAktuell = nr + 1;
      await P.speichereAufgaben(offen.map(a => ({ ...kopie(a), sprint: nr + 1 })));
      await P.speichereProjekt(neu);
      P.ereignis(p.id, `hat Sprint ${nr} abgeschlossen (Retrospektive eingetragen)`);
      if (p.betreuung) P.benachrichtige(p.id, [p.betreuung], 'sprint', `Sprint ${nr} ist abgeschlossen, die Retrospektive ist eingetragen`);
      zu(); konfetti(); toast(`Sprint ${nr} abgeschlossen – jetzt das Sprint Planning für Sprint ${nr + 1}!`);
      zustand.planningOeffnen = p.id;
      location.hash = `#/p/${encodeURIComponent(p.id)}`;
    } catch (e) { fehlerMelden(e); $('#re-ok', el).disabled = false; }
  });
}

/* ====================================================================
   LEHRKRAFT-ANSICHT
   ==================================================================== */
function seiteLehrkraft() {
  kopf('lehrkraft');
  if (!P.lehrkraft) { $('#app').innerHTML = '<div class="leer">Die Lehrkraft-Ansicht ist für Teambesitzer:innen.</div>'; return; }
  const alle = P.projekte();
  const betreut = alle.filter(p => P.istBetreuung(p));
  if (zustand.lkNurMeine === null) zustand.lkNurMeine = betreut.length > 0;
  const team = P.ansicht === 'team';
  const q = zustand.lkSuche.toLowerCase();
  const gezeigt = (team && !zustand.lkNurMeine ? alle : betreut.length || !team ? (team ? betreut : alle.filter(p => P.istBetreuung(p) || P.istMitglied(p))) : alle)
    .filter(p => !q || [p.name, p.kuerzel, ...(p.mitglieder || []).map(m => m.name)].join(' ').toLowerCase().includes(q));
  const aufg = gezeigt.flatMap(p => P.aufgaben(p.id));
  $('#app').innerHTML = `
    <div class="kopfzeile"><div><h1><b>Lehrkraft</b>-Ansicht</h1><p>${team ? `Alle Scrum-Projekte im Klassenteam <b>${esc(P.ort(0)?.name || '')}</b>` : 'Projekte, die du betreust – aus allen Klassenteams'}</p></div></div>
    <div class="kennzahlen">
      <div class="kennzahl"><small>Projekte</small><b>${gezeigt.length}</b></div>
      <div class="kennzahl"><small>Aufgaben</small><b>${aufg.length}</b></div>
      <div class="kennzahl"><small>erledigt</small><b>${aufg.filter(a => a.status === 'erledigt').length}</b></div>
      <div class="kennzahl"><small>Sprints überfällig</small><b>${gezeigt.filter(p => { const s = aktuellerSprint(p); return s && Date.now() > new Date(s.ende); }).length}</b></div></div>
    <div class="lk-filter">${team ? `<div class="segment" role="radiogroup" aria-label="Auswahl">
        <button role="radio" data-lk="meine" aria-checked="${zustand.lkNurMeine}">Von mir betreut (${betreut.length})</button>
        <button role="radio" data-lk="alle" aria-checked="${!zustand.lkNurMeine}">Alle im Team (${alle.length})</button></div>` : ''}
      <input class="eingabe" id="lk-suche" placeholder="Projekt, Kürzel oder Name …" value="${esc(zustand.lkSuche)}">
      <button class="knopf" id="lk-termine" title="Projektzeitraum und Sprints für mehrere Gruppen festlegen">📅 Termine festlegen</button>
      <div class="segment" role="radiogroup" aria-label="Darstellung" style="margin-left:auto">
        <button role="radio" data-lkansicht="ampel" aria-checked="${zustand.lkAnsicht === 'ampel'}">🚦 Ampel</button>
        <button role="radio" data-lkansicht="details" aria-checked="${zustand.lkAnsicht === 'details'}">Details</button></div></div>
    ${!gezeigt.length ? `<div class="leer">${zustand.lkNurMeine ? 'Du betreust noch kein Projekt. Die Schüler:innen wählen beim Anlegen die betreuende Lehrkraft aus.' : 'Noch keine Projekte.'}</div>`
      : zustand.lkAnsicht === 'ampel' ? ampelTabelle(gezeigt) : gezeigt.map(lkProjekt).join('')}`;
  $$('[data-lk]').forEach(b => b.addEventListener('click', () => { zustand.lkNurMeine = b.dataset.lk === 'meine'; seiteLehrkraft(); }));
  $$('[data-lkansicht]').forEach(b => b.addEventListener('click', () => { zustand.lkAnsicht = b.dataset.lkansicht; seiteLehrkraft(); }));
  $('#lk-termine').addEventListener('click', () => { const l = (team ? alle : gezeigt).filter(p => P.darfSteuern(p)); if (!l.length) { toast('Du betreust noch kein Projekt.'); return; } termineMehrere(l); });
  $('#lk-suche').addEventListener('input', e => { zustand.lkSuche = e.target.value; const pos = e.target.selectionStart; seiteLehrkraft(); const f = $('#lk-suche'); f.focus(); f.setSelectionRange(pos, pos); });
  $('#app').onclick = e => {
    const b = e.target.closest('[data-akt]'); if (b) {
      const p = P.projekt(b.dataset.id);
      if (b.dataset.akt === 'nachricht') nachrichtDialog(p);
      if (b.dataset.akt === 'retros') retrosDialog(p);
      if (b.dataset.akt === 'loeschen') projektLoeschen(p);
      return;
    }
    const k = e.target.closest('.karte'); if (k) { const a = P.projekte().flatMap(p => P.aufgaben(p.id)).find(x => x.id === k.dataset.id); if (a) aufgabeDialog(P.projekt(a.projektId), a); }
  };
}
function lkProjekt(p) {
  const s = stats(p.id), sp = aktuellerSprint(p), auf = P.aufgaben(p.id);
  const spAnzeige = auf.filter(a => a.status !== 'erledigt' && a.status !== 'backlog').slice(0, 6);
  const vorbei = sp && Date.now() > new Date(sp.ende);
  return `<article class="lk-projekt" style="--f:${farbe(p)}">
    <div class="lk-kopf"><div style="flex:1;min-width:240px">
      <h2>${esc(p.name)}${p.kuerzel ? `<span class="pille mono rand">${esc(p.kuerzel)}</span>` : ''}${P.istBetreuung(p) ? '<span class="pille" style="--p:var(--pink)">von dir betreut</span>' : ''}</h2>
      <div class="zeile"><span class="pille">Sprint ${p.sprintAktuell || 1}${sp ? ` · ${sprintZeitraum(sp)}` : ' · ungeplant'}</span>${vorbei ? '<span class="pille" style="--p:var(--rot)">überfällig</span>' : ''}
        ${(p.mitglieder || []).map(m => `<span class="chip">${avatar(m)}${esc(m.name)}</span>`).join('')}
        ${!P.istBetreuung(p) && p.betreuung ? `<span>· betreut von ${esc(p.betreuung.name)}</span>` : ''}${P.ansicht === 'persoenlich' ? `<span>· ${esc(P.ort(p._ort)?.name || '')}</span>` : ''}</div>
      <div class="lk-zahlen" style="margin-top:8px"><span style="color:var(--s-erledigt)">✔ ${s.erledigt} erledigt</span><span style="color:var(--s-arbeit)">◷ ${s.arbeit} in Arbeit/Review</span><span class="leise">${s.offen} offen</span>
        <div class="balken gruen" style="width:120px"><span style="width:${s.gesamt ? s.erledigt / s.gesamt * 100 : 0}%"></span></div></div></div>
      <div class="knopf-reihe">
        ${P.darfSteuern(p) ? `<button class="knopf klein geist gefahr" data-akt="loeschen" data-id="${esc(p.id)}" title="Projekt löschen" aria-label="Projekt löschen">🗑</button>` : ''}
        <button class="knopf klein" data-akt="retros" data-id="${esc(p.id)}">💡 Retros (${(p.retros || []).length})</button>
        <button class="knopf klein" data-akt="nachricht" data-id="${esc(p.id)}">💬 Nachricht</button>
        <a class="knopf klein" href="#/p/${encodeURIComponent(p.id)}/verlauf">🕑 Verlauf</a>
        <a class="knopf klein" href="#/p/${encodeURIComponent(p.id)}/sprint">Review</a>
        <a class="knopf klein dunkel" href="#/p/${encodeURIComponent(p.id)}">Board →</a></div></div>
    <div class="lk-inhalt">${sp?.ziel ? `<p class="klein-text" style="margin:0 0 8px">🎯 <b>Sprintziel:</b> ${esc(sp.ziel)}${sp.sm ? ` · SM ${esc(sp.sm.name)}` : ''}${sp.po ? ` · PO ${esc(sp.po.name)}` : ''}</p>` : ''}
      ${offeneHindernisse(p).map(v => `<p class="klein-text" style="margin:0 0 8px;color:var(--rot)">🚧 <b>${esc(v.von.name)}:</b> ${esc(v.hindernis)}</p>`).join('')}
      ${p.nachricht?.text ? `<p class="klein-text" style="margin:0 0 10px"><b>Eure Nachricht:</b> ${esc(p.nachricht.text)}</p>` : ''}
      ${spAnzeige.length ? `<div class="lk-aufgaben">${spAnzeige.map(aufgabenKarte).join('')}</div>` : `<p class="leise klein-text" style="margin:0">Keine Aufgaben im laufenden Sprint.</p>`}
      ${auf.length > spAnzeige.length ? `<p class="klein-text" style="margin:8px 0 0"><a href="#/p/${encodeURIComponent(p.id)}">Alle ${auf.length} Aufgaben im Board ansehen</a></p>` : ''}</div></article>`;
}
function nachrichtDialog(p) {
  const { el, zu } = dialog({
    titel: 'Nachricht an das Team',
    inhalt: `<p class="leise klein-text" style="margin:0 0 8px">Erscheint als „Nachricht vom Stakeholder“ oben auf dem Board von „${esc(p.name)}“. Leer lassen, um sie zu entfernen.</p>
      <textarea class="eingabe" id="na-text" rows="5" placeholder="z. B. neue Anforderung, Feedback zum letzten Review …" autofocus>${esc(p.nachricht?.text || '')}</textarea>`,
    fuss: '<div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer" id="na-ok">Speichern</button></div>',
  });
  $('#na-ok', el).addEventListener('click', async () => {
    const neu = kopie(p), t = $('#na-text', el).value.trim();
    neu.nachricht = t ? { text: t, von: { id: P.nutzer.id, name: P.nutzer.name }, datum: new Date().toISOString() } : null;
    try {
      await P.speichereProjekt(neu);
      if (t && t !== p.nachricht?.text) P.benachrichtige(p.id, p.mitglieder || [], 'nachricht', `Nachricht vom Stakeholder: ${t}`);
      zu(); toast('Nachricht gespeichert'); route();
    } catch (e) { fehlerMelden(e); }
  });
}
function retrosDialog(p) {
  const r = [...(p.retros || [])].sort((a, b) => b.sprint - a.sprint);
  dialog({ titel: `Retrospektiven – ${p.name}`, breit: true, inhalt: r.length ? `<div style="display:flex;flex-direction:column;gap:12px">${r.map(retroHTML).join('')}</div>` : '<div class="leer">Noch keine Retrospektiven.</div>' });
}
async function projektLoeschen(p) {
  if (!await frage(`Projekt „${p.name}“ mit allen Aufgaben und Kommentaren löschen?`, 'Löschen', true)) return;
  try { await P.loescheProjekt(p.id); toast('Projekt gelöscht'); route(); } catch (e) { fehlerMelden(e); }
}


/* ---------------------------------------------------------------- Ampel: Projektstand auf einen Blick */
function ampel(p) {
  const sp = aktuellerSprint(p), nr = p.sprintAktuell || 1, jetzt = Date.now();
  const rot = [], gelb = [];
  const letzte = P.letzteAktivitaet(p.id), ruhe = letzte ? (jetzt - new Date(letzte)) / TAG : 99;
  const hin = offeneHindernisse(p).length;
  const imSprint = P.aufgaben(p.id).filter(a => a.sprint === nr && a.status !== 'backlog');
  const fertig = imSprint.filter(a => a.status === 'erledigt').length;
  const review = P.aufgaben(p.id).filter(a => a.status === 'review').length;
  if (sp && jetzt > new Date(sp.ende)) rot.push('Sprint überfällig – Review und Retro fehlen');
  if (hin) rot.push(`${hin} offene${hin > 1 ? '' : 's'} Hindernis${hin > 1 ? 'se' : ''}`);
  if (ruhe > 7) rot.push(`seit ${Math.floor(ruhe)} Tagen keine Aktivität`);
  else if (ruhe > 3) gelb.push(`seit ${Math.floor(ruhe)} Tagen keine Aktivität`);
  if (!sp) gelb.push('Sprint nicht geplant'); else if (!sp.ziel) gelb.push('kein Sprintziel');
  const abgabe = p.zeitraum?.ende && new Date(p.zeitraum.ende).getTime(), offenGesamt = P.aufgaben(p.id).filter(a => a.status !== 'erledigt').length;
  if (abgabe && jetzt > abgabe && offenGesamt) rot.push(`Abgabe vorbei, ${offenGesamt} Aufgaben offen`);
  else if (abgabe && abgabe - jetzt < 3 * TAG && abgabe > jetzt && offenGesamt) gelb.push(`Abgabe in ${restText(abgabe - jetzt)}, ${offenGesamt} offen`);
  if (review) gelb.push(`${review} wartet auf Abnahme`);
  if (sp && jetzt < new Date(sp.ende)) {
    const zeit = (jetzt - new Date(sp.start)) / (new Date(sp.ende) - new Date(sp.start));
    if (zeit > .5 && imSprint.length && fertig / imSprint.length < .25) gelb.push('mehr als halbe Zeit um, wenig erledigt');
  }
  return { farbe: rot.length ? 'rot' : gelb.length ? 'gelb' : 'gruen', gruende: [...rot, ...gelb], letzte, imSprint: imSprint.length, fertig, hin, review, sp };
}
const AMPEL = { rot: 0, gelb: 1, gruen: 2 };
function ampelTabelle(projekte) {
  const zeilen = projekte.map(p => ({ p, a: ampel(p) })).sort((x, y) => AMPEL[x.a.farbe] - AMPEL[y.a.farbe] || x.p.name.localeCompare(y.p.name, 'de'));
  const zahl = { rot: 0, gelb: 0, gruen: 0 }; zeilen.forEach(z => zahl[z.a.farbe]++);
  return `<p class="leise klein-text" style="margin:-4px 0 10px">🔴 ${zahl.rot} brauchen Aufmerksamkeit · 🟡 ${zahl.gelb} im Blick behalten · 🟢 ${zahl.gruen} laufen</p>
  <div class="ampel-wrap"><table class="ampel-tabelle"><thead><tr><th></th><th>Projekt</th><th>Sprint</th><th>Fortschritt im Sprint</th><th>Hinweise</th><th>Zuletzt aktiv</th><th></th></tr></thead><tbody>
  ${zeilen.map(({ p, a }) => `<tr>
    <td><span class="ampel ${a.farbe}" title="${a.farbe === 'gruen' ? 'läuft' : esc(a.gruende.join(' · '))}"></span></td>
    <td><a href="#/p/${encodeURIComponent(p.id)}" class="ampel-name">${esc(p.name)}</a>${p.kuerzel ? ` <span class="pille mono rand">${esc(p.kuerzel)}</span>` : ''}
      <div class="leise klein-text">${(p.mitglieder || []).map(m => esc(m.name.split(' ')[0])).join(', ')}${P.ansicht === 'persoenlich' ? ` · ${esc(P.ort(p._ort)?.name || '')}` : ''}</div></td>
    <td><b>${p.sprintAktuell || 1}</b>${p.sprints?.length ? `<span class="leise"> / ${p.sprints.length}</span>` : ''}${p.zeitraum?.ende ? `<div class="klein-text">📅 Abgabe ${fmt.kurz(p.zeitraum.ende)}</div>` : ''}${a.sp ? `<div class="leise klein-text">${Date.now() > new Date(a.sp.ende) ? 'vorbei' : 'noch ' + restText(new Date(a.sp.ende) - Date.now())}</div>` : '<div class="leise klein-text">ungeplant</div>'}
      ${a.sp?.ziel ? `<div class="klein-text ampel-ziel" title="${esc(a.sp.ziel)}">🎯 ${esc(a.sp.ziel)}</div>` : ''}</td>
    <td style="min-width:130px"><div class="balken gruen"><span style="width:${a.imSprint ? a.fertig / a.imSprint * 100 : 0}%"></span></div><div class="leise klein-text">${a.fertig} von ${a.imSprint} erledigt</div></td>
    <td class="klein-text">${a.gruende.map(g => `<div>${esc(g)}</div>`).join('') || '<span class="leise">–</span>'}</td>
    <td class="klein-text">${a.letzte ? fmt.wann(a.letzte) : '–'}</td>
    <td><div class="knopf-reihe" style="flex-wrap:nowrap"><a class="knopf klein geist" href="#/p/${encodeURIComponent(p.id)}/verlauf" title="Verlauf">🕑</a><button class="knopf klein geist" data-akt="nachricht" data-id="${esc(p.id)}" title="Nachricht an das Team">💬</button><a class="knopf klein" href="#/p/${encodeURIComponent(p.id)}">Board</a></div></td>
  </tr>`).join('')}</tbody></table></div>`;
}

/* ====================================================================
   VERLAUF UND BEITRÄGE
   ==================================================================== */
function beitraege(p) {
  const aufg = P.aufgaben(p.id), komm = P.kommentareVon(p.id), verl = P.verlauf(p.id);
  const leute = new Map((p.mitglieder || []).map(m => [m.id, { person: m, erledigt: 0, punkte: 0, offen: 0, kommentare: 0, standups: 0, aktionen: 0 }]));
  const zeile = per => { if (!per?.id) return null; if (!leute.has(per.id)) leute.set(per.id, { person: per, erledigt: 0, punkte: 0, offen: 0, kommentare: 0, standups: 0, aktionen: 0, extern: true }); return leute.get(per.id); };
  aufg.forEach(a => { const z = zeile(a.zustaendig); if (!z) return; if (a.status === 'erledigt') { z.erledigt++; z.punkte += +a.punkte || 0; } else if (a.status !== 'backlog') z.offen++; });
  komm.forEach(k => { const z = zeile(k.von); if (z) z.kommentare++; });
  verl.forEach(v => { const z = zeile(v.von); if (!z) return; if (v.art === 'standup') z.standups++; else if (v.art === 'ereignis') z.aktionen++; });
  return [...leute.values()];
}
function seiteVerlauf(id) {
  const p = P.projekt(id);
  kopf(P.lehrkraft ? 'lehrkraft' : '');
  if (!p) { $('#app').innerHTML = '<div class="leer">Dieses Projekt gibt es nicht (mehr). <a href="#/">Zu den Projekten</a></div>'; return; }
  const wer = zustand.verlaufPerson;
  const eintraege = [
    ...P.verlauf(p.id).filter(v => v.art !== 'poker').map(v => ({ datum: v.datum, von: v.von, art: v.art, v })),
    ...P.kommentareVon(p.id).map(k => ({ datum: k.datum, von: k.von, art: 'kommentar', k })),
    ...(p.retros || []).map(r => ({ datum: r.datum, von: r.von, art: 'retro', r })),
  ].filter(e => !wer || e.von?.id === wer).sort((a, b) => String(b.datum).localeCompare(String(a.datum)));
  const titel = id => P.aufgaben(p.id).find(a => a.id === id)?.titel;
  const zeile = e => {
    const ico = { ereignis: '•', standup: '🗣', kommentar: '💬', retro: '💡' }[e.art];
    let text = '';
    if (e.art === 'ereignis') text = esc(e.v.text);
    if (e.art === 'standup') text = `Stand-up: ${[e.v.gemacht && '✅ ' + esc(e.v.gemacht), e.v.naechstes && '➡️ ' + esc(e.v.naechstes), e.v.hindernis && `<span style="color:${e.v.geloest ? 'inherit' : 'var(--rot)'}">🚧 ${esc(e.v.hindernis)}</span>`].filter(Boolean).join('<br>')}`;
    if (e.art === 'kommentar') text = `zu „${esc(titel(e.k.aufgabeId) || '?')}“: ${esc(e.k.text)}`;
    if (e.art === 'retro') text = `Retrospektive Sprint ${e.r.sprint} eingetragen`;
    return `<li class="zeit-${e.art}"><span class="zeit-ico">${ico}</span><div><div class="zeit-kopf">${avatar(e.von)}<b>${esc(e.von?.name || '?')}</b><time>${fmt.wann(e.datum)}</time></div><div class="zeit-text">${text}</div></div></li>`;
  };
  const tage = new Map(); eintraege.forEach(e => { const t = fmt.datum(e.datum); if (!tage.has(t)) tage.set(t, []); tage.get(t).push(e); });
  const b = beitraege(p);
  $('#app').innerHTML = `
    <div class="board-kopf"><div class="board-titel"><a class="zurueck" href="#/p/${encodeURIComponent(p.id)}" aria-label="Zurück zum Board">←</a>
      <div><h1>Verlauf</h1><div class="zeile">${esc(p.name)}</div></div></div>
      <div class="knopf-reihe"><a class="knopf klein" href="#/p/${encodeURIComponent(p.id)}/bericht">📄 Bericht / Export</a></div></div>
    <div class="kasten" style="margin-bottom:18px;overflow-x:auto"><h3>Beiträge pro Person</h3>
      <table class="tabelle"><thead><tr><th>Person</th><th title="erledigte Aufgaben, bei denen die Person zuständig war">erledigt</th><th>Story Points</th><th>in Arbeit</th><th>Kommentare</th><th>Stand-ups</th><th>Aktionen</th></tr></thead>
      <tbody>${b.map(z => `<tr class="${wer === z.person.id ? 'aktiv' : ''}"><td><a href="#" data-person="${esc(z.person.id)}">${avatar(z.person)} ${esc(z.person.name)}</a>${z.extern ? ' <span class="leise klein-text">(Lehrkraft)</span>' : ''}</td>
        <td>${z.erledigt}</td><td>${z.punkte}</td><td>${z.offen}</td><td>${z.kommentare}</td><td>${z.standups}</td><td>${z.aktionen}</td></tr>`).join('')}</tbody></table>
      <p class="leise klein-text" style="margin:8px 0 0">Die Zahlen sind ein Anhaltspunkt fürs Gespräch, keine Bewertung: Wer viel im Hintergrund hilft, taucht hier nicht unbedingt auf.</p></div>
    <div class="filterzeile">Zeitleiste ${wer ? `· nur <b>${esc(b.find(z => z.person.id === wer)?.person.name || '')}</b> <a href="#" data-person="">alle zeigen</a>` : '· Klick auf einen Namen filtert'}</div>
    ${eintraege.length ? [...tage.entries()].map(([t, l]) => `<h2 class="abschnitt" style="margin-top:18px">${t}</h2><ul class="zeitleiste">${l.map(zeile).join('')}</ul>`).join('') : '<div class="leer">Noch nichts passiert.</div>'}`;
  $('#app').onclick = e => { const a = e.target.closest('[data-person]'); if (a) { e.preventDefault(); zustand.verlaufPerson = a.dataset.person === wer ? '' : a.dataset.person; seiteVerlauf(id); } };
}

/* ---------------------------------------------------------------- Bericht (Drucken / PDF) und CSV */
function berichtInhalt(p) {
  const aufg = P.aufgaben(p.id), b = beitraege(p);
  const pkt = l => l.reduce((x, a) => x + (+a.punkte || 0), 0);
  const sprints = [...new Set([...(p.sprints || []).map(s => s.nr), ...aufg.map(a => a.sprint).filter(Boolean)])].sort((x, y) => x - y);
  return `<h1>${esc(p.name)}${p.kuerzel ? ` <span class="pille mono rand">${esc(p.kuerzel)}</span>` : ''}</h1>
    <p class="leise">${esc(P.ort(p._ort)?.name || '')}${p.zeitraum?.start ? ` · Projektzeitraum ${zeitraumText(p.zeitraum)}` : ''} · Stand ${fmt.wann(new Date().toISOString())} · Team: ${(p.mitglieder || []).map(m => esc(m.name)).join(', ')}${p.betreuung ? ` · Betreuung: ${esc(p.betreuung.name)}` : ''}</p>
    ${p.userStory ? `<h2>User Story</h2><p style="white-space:pre-wrap">${esc(p.userStory)}</p>` : ''}
    ${p.dod?.length ? `<h2>Definition of Done</h2><ul>${p.dod.map(d => `<li>${esc(d)}</li>`).join('')}</ul>` : ''}
    <h2>Sprints</h2><table class="tabelle"><thead><tr><th>Sprint</th><th>Zeitraum</th><th>Sprintziel</th><th>PO / SM</th><th>erledigt</th></tr></thead><tbody>
      ${sprints.map(n => { const s = (p.sprints || []).find(x => x.nr === n) || {}; const l = aufg.filter(a => a.sprint === n), f = l.filter(a => a.status === 'erledigt');
        return `<tr><td>${n}${n === (p.sprintAktuell || 1) ? ' (aktuell)' : ''}</td><td>${s.start ? sprintZeitraum(s) : '–'}</td><td>${esc(s.ziel || '–')}</td><td>${esc([s.po?.name, s.sm?.name].filter(Boolean).join(' / ') || '–')}</td><td>${f.length}/${l.length} Aufgaben · ${pkt(f)}/${pkt(l)} SP</td></tr>`; }).join('')}</tbody></table>
    <h2>Beiträge pro Person</h2><table class="tabelle"><thead><tr><th>Person</th><th>erledigt</th><th>Story Points</th><th>in Arbeit</th><th>Kommentare</th><th>Stand-ups</th></tr></thead><tbody>
      ${b.map(z => `<tr><td>${esc(z.person.name)}</td><td>${z.erledigt}</td><td>${z.punkte}</td><td>${z.offen}</td><td>${z.kommentare}</td><td>${z.standups}</td></tr>`).join('')}</tbody></table>
    ${(p.retros || []).length ? `<h2>Retrospektiven</h2>${[...p.retros].sort((x, y) => x.sprint - y.sprint).map(r => `<h3>Sprint ${r.sprint}</h3><p><b>Lief gut:</b> ${esc(r.gut || '–')}<br><b>War schwierig:</b> ${esc(r.schwierig || '–')}<br><b>Machen wir anders:</b> ${esc(r.besser || '–')}</p>`).join('')}` : ''}
    <h2>Aufgaben</h2><table class="tabelle"><thead><tr><th>Aufgabe</th><th>Status</th><th>Sprint</th><th>SP</th><th>zuständig</th><th>erledigt am</th></tr></thead><tbody>
      ${aufg.map(a => `<tr><td>${esc(a.titel)}${a.abgenommen ? ' ✓' : ''}</td><td>${STATUS_NAME[a.status]}</td><td>${a.sprint || '–'}</td><td>${a.punkte ?? '–'}</td><td>${esc(a.zustaendig?.name || '–')}</td><td>${a.erledigtAm ? fmt.datum(a.erledigtAm) : ''}</td></tr>`).join('')}</tbody></table>
`;
}
function seiteBericht(id) {
  const p = P.projekt(id);
  kopf('');
  if (!p) { $('#app').innerHTML = '<div class="leer">Dieses Projekt gibt es nicht (mehr).</div>'; return; }
  const aufg = P.aufgaben(p.id), b = beitraege(p);
  $('#app').innerHTML = `<div class="bericht">
    <div class="knopf-reihe nicht-drucken" style="justify-content:space-between;margin-bottom:16px"><a class="zurueck" href="#/p/${encodeURIComponent(p.id)}/verlauf">← Verlauf</a>
      <span class="knopf-reihe"><button class="knopf" id="be-csv">⬇︎ CSV (Aufgaben und Beiträge)</button><button class="knopf primaer" id="be-druck">🖨 Drucken / PDF</button></span></div>
    ${berichtInhalt(p)}
  </div>`;
  const imTeams = P.imTeams;
  $('#be-druck').addEventListener('click', () => { if (imTeams) P.oeffneExtern(P.appUrl() + '#/p/' + encodeURIComponent(p.id) + '/bericht'); else print(); });
  $('#be-csv').addEventListener('click', () => {
    if (imTeams) { P.oeffneExtern(P.appUrl() + '#/p/' + encodeURIComponent(p.id) + '/bericht'); toast('Der Bericht öffnet sich im Browser – dort lässt sich die CSV-Datei speichern.'); return; }
    const z = v => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const zeilen = [['Aufgabe', 'Status', 'Sprint', 'Story Points', 'zuständig', 'erledigt am', 'abgenommen'].map(z).join(';'),
      ...aufg.map(a => [a.titel, STATUS_NAME[a.status], a.sprint, a.punkte, a.zustaendig?.name, a.erledigtAm ? fmt.datum(a.erledigtAm) : '', a.abgenommen ? a.abgenommen.von.name : ''].map(z).join(';')),
      '', ['Person', 'erledigt', 'Story Points', 'in Arbeit', 'Kommentare', 'Stand-ups', 'Aktionen'].map(z).join(';'),
      ...b.map(x => [x.person.name, x.erledigt, x.punkte, x.offen, x.kommentare, x.standups, x.aktionen].map(z).join(';'))];
    const blob = new Blob(['﻿' + zeilen.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `ScrumFlow ${p.name}.csv`.replace(/[\\/:*?"<>|]/g, '-');
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  });
}


/* ====================================================================
   VERWALTUNG (Scrum-Admin): Projekte abschließen – Bericht sichern, Daten löschen
   ==================================================================== */
const ARCHIV_CSS = `body{font:14px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif;color:#1d1b22;max-width:900px;margin:32px auto;padding:0 20px}
h1{font-size:26px;margin:0 0 4px}h2{font-size:17px;margin:24px 0 8px}h3{font-size:14px;margin:12px 0 4px}.leise{color:#6b6575}
.pille{display:inline-block;border:1px solid #ccc;border-radius:99px;padding:0 8px;font-size:12px}.mono{font-family:ui-monospace,monospace}
table{width:100%;border-collapse:collapse;font-size:13px}th,td{text-align:left;padding:5px 8px;border-bottom:1px solid #ddd;vertical-align:top}th{color:#6b6575;font-weight:600}
footer{margin-top:32px;font-size:12px;color:#6b6575}`;
const archivDatei = p => `<!DOCTYPE html><html lang="de"><head><meta charset="utf-8"><title>${esc(p.name)} – ScrumFlow-Bericht</title><style>${ARCHIV_CSS}</style></head><body>
${berichtInhalt(p)}
<footer>Gesichert am ${fmt.wann(new Date().toISOString())} von ${esc(P.nutzer.name)} beim Abschluss des Projekts in HeLP ScrumFlow. Die Projektdaten in ScrumFlow wurden danach gelöscht.</footer></body></html>`;
const herunterladen = (name, inhalt, typ) => {
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([inhalt], { type: typ })); a.download = name.replace(/[\\/:*?"<>|]/g, '-');
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
};

function seiteVerwaltung() {
  kopf('verwaltung');
  if (!P.admin) { $('#app').innerHTML = '<div class="leer">Die Verwaltung ist nur für Scrum-Admins (in config.json unter „admins“ eingetragen).</div>'; return; }
  zustand.vwAuswahl ||= new Set();
  const q = (zustand.vwSuche || '').toLowerCase(), ruhe = +zustand.vwRuhe || 0;
  const alle = P.projekte();
  const tage = p => { const l = P.letzteAktivitaet(p.id); return l ? Math.floor((Date.now() - new Date(l)) / TAG) : 999; };
  const gezeigt = alle.filter(p => (!q || [p.name, p.kuerzel, P.ort(p._ort)?.name, p.betreuung?.name, ...(p.mitglieder || []).map(m => m.name)].join(' ').toLowerCase().includes(q)) && tage(p) >= ruhe);
  [...zustand.vwAuswahl].forEach(id => { if (!P.projekt(id)) zustand.vwAuswahl.delete(id); });
  const n = zustand.vwAuswahl.size;
  $('#app').innerHTML = `
    <div class="kopfzeile"><div><h1><b>Verwaltung</b></h1><p>Projekte abschließen: Bericht sichern, dann alle Daten des Projekts löschen – zum Schuljahresende oder wenn ein Projekt fertig ist.</p></div></div>
    <div class="lk-filter">
      <input class="eingabe" id="vw-suche" placeholder="Projekt, Team, Name …" value="${esc(zustand.vwSuche || '')}">
      <label class="knopf-reihe klein-text">ohne Aktivität seit mind. <select class="eingabe" id="vw-ruhe" style="width:auto">${[[0, 'egal'], [14, '2 Wochen'], [30, '1 Monat'], [90, '3 Monaten'], [180, '6 Monaten']].map(([w, t]) => `<option value="${w}" ${ruhe === w ? 'selected' : ''}>${t}</option>`).join('')}</select></label>
      <button class="knopf gefahr" id="vw-los" style="margin-left:auto" ${n ? '' : 'disabled'}>Auswahl abschließen (${n})</button></div>
    ${gezeigt.length ? `<div class="ampel-wrap"><table class="ampel-tabelle"><thead><tr><th><input type="checkbox" id="vw-alle" aria-label="Alle auswählen" ${gezeigt.every(p => zustand.vwAuswahl.has(p.id)) ? 'checked' : ''}></th><th>Projekt</th><th>Klassenteam</th><th>Betreuung</th><th>Aufgaben</th><th>angelegt</th><th>zuletzt aktiv</th></tr></thead><tbody>
      ${gezeigt.map(p => `<tr><td><input type="checkbox" data-wahl="${esc(p.id)}" ${zustand.vwAuswahl.has(p.id) ? 'checked' : ''} aria-label="${esc(p.name)} auswählen"></td>
        <td><a class="ampel-name" href="#/p/${encodeURIComponent(p.id)}">${esc(p.name)}</a><div class="leise klein-text">${(p.mitglieder || []).map(m => esc(m.name)).join(', ')}</div></td>
        <td class="klein-text">${esc(P.ort(p._ort)?.name || '')}</td><td class="klein-text">${esc(p.betreuung?.name || '–')}</td>
        <td class="klein-text">${P.aufgaben(p.id).length}</td><td class="klein-text">${p.angelegt ? fmt.datum(p.angelegt) : '–'}</td>
        <td class="klein-text">${P.letzteAktivitaet(p.id) ? fmt.wann(P.letzteAktivitaet(p.id)) : '–'}</td></tr>`).join('')}</tbody></table></div>`
      : '<div class="leer">Keine Projekte gefunden.</div>'}
    <p class="leise klein-text" style="margin-top:12px">Du siehst die Projekte aus ${P.ansicht === 'team' ? 'diesem Klassenteam' : 'allen Klassenteams, in denen du Mitglied bist'}. Für andere Klassen musst du Mitglied des Teams sein, für Projekte in privaten Kanälen Mitglied des Kanals – sonst bleiben sie auch dir verborgen.</p>`;
  $('#vw-suche').addEventListener('input', e => { zustand.vwSuche = e.target.value; const pos = e.target.selectionStart; seiteVerwaltung(); const f = $('#vw-suche'); f.focus(); f.setSelectionRange(pos, pos); });
  $('#vw-ruhe').addEventListener('change', e => { zustand.vwRuhe = +e.target.value; seiteVerwaltung(); });
  $('#vw-alle')?.addEventListener('change', e => { gezeigt.forEach(p => e.target.checked ? zustand.vwAuswahl.add(p.id) : zustand.vwAuswahl.delete(p.id)); seiteVerwaltung(); });
  $$('[data-wahl]').forEach(c => c.addEventListener('change', () => { c.checked ? zustand.vwAuswahl.add(c.dataset.wahl) : zustand.vwAuswahl.delete(c.dataset.wahl); seiteVerwaltung(); }));
  $('#vw-los').addEventListener('click', () => abschliessenDialog([...zustand.vwAuswahl].map(P.projekt).filter(Boolean)));
}

function abschliessenDialog(projekte) {
  const demo = P.modus === 'demo';
  const { el, zu } = dialog({
    titel: `${projekte.length} Projekt${projekte.length > 1 ? 'e' : ''} abschließen`, breit: true,
    inhalt: `<ul style="margin:0 0 12px;padding-left:20px">${projekte.map(p => `<li><b>${esc(p.name)}</b> <span class="leise klein-text">· ${esc(P.ort(p._ort)?.name || '')}</span></li>`).join('')}</ul>
      <div class="personen" style="max-height:none">
        <label><input type="checkbox" id="ab-bericht" checked><span>Bericht sichern ${demo ? '(wird heruntergeladen)' : '– als HTML-Datei im Dateien-Bereich des Klassenteams, Ordner „ScrumFlow/Archiv“'}</span></label>
        <label><input type="checkbox" id="ab-dateien" checked><span>Hochgeladene Dateien löschen (Ordner „ScrumFlow/&lt;Projekt&gt;“)</span></label>
      </div>
      <p class="hinweis" style="margin:12px 0 0">Danach sind Projekt, Aufgaben, Kommentare, Stand-ups und Verlauf gelöscht. Das lässt sich in ScrumFlow nicht rückgängig machen.</p>
      <label class="feld" style="margin-top:12px">Zur Bestätigung „LÖSCHEN“ eintippen<input id="ab-ok-text" autocomplete="off"></label>`,
    fuss: '<div class="rechts"><button class="knopf geist" data-zu>Abbrechen</button><button class="knopf primaer gefahr" id="ab-ok" disabled>Abschließen</button></div>',
  });
  $('#ab-ok-text', el).addEventListener('input', e => { $('#ab-ok', el).disabled = e.target.value.trim().toUpperCase() !== 'LÖSCHEN'; });
  $('#ab-ok', el).addEventListener('click', async () => {
    const mitBericht = $('#ab-bericht', el).checked, mitDateien = $('#ab-dateien', el).checked;
    $('#ab-ok', el).disabled = true;
    const ergebnisse = [];
    for (const [i, p] of projekte.entries()) {
      $('#ab-ok', el).textContent = `${i + 1} von ${projekte.length} …`;
      const e = { name: p.name };
      try {
        if (mitBericht) {
          const datei = `${p.name} ${new Date().toISOString().slice(0, 10)}.html`;
          const url = await P.sichereDatei(p._ort, 'ScrumFlow/Archiv', datei, archivDatei(p));
          if (url) e.url = url; else herunterladen(datei, archivDatei(p), 'text/html');
        }
        if (mitDateien) await P.loescheProjektDateien(p.id);
        await P.loescheProjekt(p.id);
        zustand.vwAuswahl?.delete(p.id);
        e.ok = true;
      } catch (err) { console.error(err); e.fehler = err.message || String(err); }
      ergebnisse.push(e);
    }
    zu(); route();
    const fehler = ergebnisse.filter(e => !e.ok);
    dialog({ titel: fehler.length ? 'Teilweise abgeschlossen' : 'Abgeschlossen',
      inhalt: `<ul style="margin:0;padding-left:20px">${ergebnisse.map(e => `<li>${e.ok ? '✓' : '⚠️'} <b>${esc(e.name)}</b> ${e.ok ? (e.url ? `– <a href="${esc(e.url)}" target="_blank" rel="noopener">Bericht öffnen</a>` : mitBericht ? '– Bericht heruntergeladen' : '') : `– ${esc(e.fehler)}`}</li>`).join('')}</ul>`,
      fuss: '<div class="rechts"><button class="knopf primaer" data-zu>OK</button></div>' });
  });
}

/* ====================================================================
   SCRUM-ABLAUF
   ==================================================================== */
function seiteScrum() {
  kopf('scrum');
  const schritte = [
    ['Product Backlog', 'Die Lehrkraft (Stakeholder) stellt Lerninhalt und Erwartungen an das Lernprodukt vor. Ihr übersetzt den Auftrag in eine User Story und sammelt alle Aufgaben in der Spalte <b>Backlog</b>.'],
    ['Sprint Planning', 'Ihr formuliert ein <b>Sprintziel</b>, verteilt die Rollen Product Owner und Scrum Master, schätzt den Aufwand per <b>Planning Poker</b> und holt die Aufgaben aus dem Backlog nach <b>To Do</b>.'],
    ['Sprint', 'Ein Sprint dauert ein paar Stunden bis sieben Tage. Im <b>Stand-up</b> sagt jede:r kurz: geschafft, als Nächstes, Hindernisse. Fertig ist eine Aufgabe erst, wenn die <b>Definition of Done</b> erfüllt ist.'],
    ['Sprint Review', 'Im wöchentlichen Treffen zeigt ihr, was wirklich fertig ist. Die Lehrkraft nimmt Aufgaben aus <b>Review</b> ab oder gibt sie mit Hinweis zurück.'],
    ['Retrospektive', 'Die Scrum Masterin oder der Scrum Master (ein Teammitglied) moderiert die Prozessreflexion: Was lief gut, was war schwierig, was machen wir anders?'],
    ['Lernprodukt', 'Das Lernprodukt ist fertig, wird von der Lehrkraft überprüft und akzeptiert – und kann anderen Schüler:innen zur Verfügung gestellt werden.'],
  ];
  $('#app').innerHTML = `<div class="kopfzeile"><div><h1><b>Scrum</b>-Ablauf</h1><p>So arbeitet ihr mit ScrumFlow nach dem HeLP-Scrum-Prozess.</p></div></div>
    <img class="diagramm" src="assets/scrum-prozessdiagramm.jpg" alt="Scrum-Prozessdiagramm: Product Backlog, Sprint Planning Meeting, Sprint Backlog, Sprint von 1 bis 7 Tagen, wöchentliches Sprint Review, Sprint-Retrospektive, Lernprodukt. Rollen: Stakeholder (Lehrkraft), Developer Team (Schüler:innen), Scrum Master (Teammitglied).">
    <div class="ablauf">${schritte.map(([t, x], i) => `<div class="kasten"><h3>${i + 1} · ${t}</h3><p>${x}</p></div>`).join('')}</div>`;
}

/* ====================================================================
   TEAMS: KONFIGURATION DER REGISTERKARTE
   ==================================================================== */
function seiteKonfig(startFehler) {
  kopf('');
  $('.kopf').hidden = true; $('#fuss').hidden = true;
  const T = P.teamsSDK();
  $('#app').innerHTML = `<div class="konfig">
    <h1 style="font-size:26px;font-weight:400;margin:0 0 8px">ScrumFlow für dieses Klassenteam</h1>
    <p style="color:var(--text-2)">Die Schüler:innen legen hier ihre Scrum-Projekte an, wählen ihr Projektteam und die betreuende Lehrkraft. Alle Daten bleiben im SharePoint dieses Teams (Listen „ScrumFlow Projekte“, „… Aufgaben“, „… Kommentare“).</p>
    <ul style="color:var(--text-2);padding-left:18px">
      <li>Alle im Team können die Boards der Klasse ansehen.</li>
      <li>Bearbeiten können die Projektmitglieder, die betreuende Lehrkraft und die Teambesitzer:innen.</li>
      <li>Teambesitzer:innen sehen die Lehrkraft-Ansicht.</li></ul>
    <label class="feld">Name der Registerkarte<input id="k-name" value="ScrumFlow" maxlength="30"></label>
    ${startFehler ? `<p class="hinweis">Hinweis: ${esc(startFehler.message || startFehler)}</p>` : ''}
    ${T ? '' : '<p class="hinweis">Diese Seite öffnet Teams beim Hinzufügen der Registerkarte.</p>'}</div>`;
  if (!T) return;
  T.pages.config.registerOnSaveHandler(async (ereignis) => {
    const ziel = new URL(P.appUrl()); ziel.searchParams.set('teams', '1'); ziel.hash = '#/';
    const web = new URL(P.appUrl()); web.hash = '#/';
    try {
      await T.pages.config.setConfig({ entityId: 'scrumflow', contentUrl: ziel.href, websiteUrl: web.href, suggestedDisplayName: $('#k-name').value.trim() || 'ScrumFlow' });
      ereignis.notifySuccess();
    } catch (e) { ereignis.notifyFailure(String(e.message || e)); }
  });
  T.pages.config.setValidityState(true);
}

/* ====================================================================
   ROUTER
   ==================================================================== */
function route() {
  if (dialog.offen) $$('.dlg-hg').forEach(d => d.remove()), dialog.offen = 0;
  const app = $('#app'); app.onclick = null; app.onkeydown = null; app.classList.remove('breit');
  $('.kopf').hidden = false; $('#fuss').hidden = false;
  const t = (location.hash.replace(/^#\/?/, '') || '').split('/').filter(Boolean).map(decodeURIComponent);
  if (t[0] === 'p' && t[1] && t[2] === 'sprint') seiteSprint(t[1], t[3]);
  else if (t[0] === 'p' && t[1] && t[2] === 'verlauf') seiteVerlauf(t[1]);
  else if (t[0] === 'p' && t[1] && t[2] === 'bericht') seiteBericht(t[1]);
  else if (t[0] === 'p' && t[1] && t[2] === 'a') { seiteBoard(t[1]); const a = P.aufgaben(t[1]).find(x => x.id === t[3]); if (a) aufgabeDialog(P.projekt(t[1]), a); }
  else if (t[0] === 'verwaltung') seiteVerwaltung();
  else if (t[0] === 'p' && t[1]) seiteBoard(t[1]);
  else if (t[0] === 'lehrkraft') seiteLehrkraft();
  else if (t[0] === 'scrum') seiteScrum();
  else if (t[0] === 'konfig') seiteKonfig();
  else seiteProjekte();
}
let gestartet = false;   // die Anmeldung ändert die Adresse – vorher nichts zeichnen
window.addEventListener('hashchange', () => { if (!gestartet) return; route(); scrollTo(0, 0); });

/* Regelmäßig neu laden, damit man sieht, was die anderen im Team ändern */
function aktualisierenEinrichten() {
  if (P.modus !== 'm365') return;
  const los = async () => {
    if (document.hidden || dialog.offen || document.body.classList.contains('zieht-gerade') || location.hash.startsWith('#/konfig')) return;
    try { if (await P.aktualisieren() && !dialog.offen) { const y = scrollY, bx = $('#board')?.scrollLeft; route(); scrollTo(0, y); if (bx != null && $('#board')) $('#board').scrollLeft = bx; } }
    catch (e) { console.warn('Aktualisieren fehlgeschlagen', e); }
  };
  setInterval(los, 30000);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) los(); });
}

/* ---------------------------------------------------------------- Start */
(async () => {
  const app = $('#app');
  if (P.imTeams) document.body.classList.add('teams');
  const meldung = t => { app.innerHTML = `<div class="leer lade"><span class="lade-punkt"></span>${esc(t)}</div>`; };
  meldung('ScrumFlow wird geladen …');
  try {
    await P.start(meldung);
  } catch (e) {
    console.error(e);
    if (location.hash.startsWith('#/konfig')) { seiteKonfig(e); return; }
    app.innerHTML = `<div class="leer" style="max-width:560px;margin:40px auto;text-align:left">
      <h2 style="font-size:22px;margin-bottom:10px">ScrumFlow konnte nicht starten</h2><p>${esc(e.message || String(e))}</p>
      ${P.imTeams ? '<button class="knopf" id="extern">Im Browser öffnen</button>' : '<button class="knopf" onclick="location.reload()">Erneut versuchen</button>'}</div>`;
    $('#extern')?.addEventListener('click', () => P.oeffneExtern(P.appUrl()));
    return;
  }
  gestartet = true;
  const ziel = P.zielAusLink?.(); if (ziel) history.replaceState(null, '', ziel);   // aus einer Teams-Benachrichtigung
  route();
  if (P.hinweise.length) setTimeout(() => toast(P.hinweise[0]), 500);
  aktualisierenEinrichten();
})();
})();
