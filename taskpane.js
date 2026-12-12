'use strict';
// Consigne chauffage : compose le titre d'un événement Outlook pour l'app Optimum Chauffage.
// Aucun appel réseau : seul le titre de l'événement ouvert est lu et modifié.
// La liste des pièces est privée : elle est saisie dans le panneau et enregistrée dans les
// paramètres du complément de la boîte Outlook (roamingSettings), jamais dans ce site public.
(function () {
  const cfg = window.OC_CONFIG;
  const $ = (s) => document.querySelector(s);
  const state = {mode: 'heat', zones: [], temp: cfg.heat.def, useDefault: false};   // zones vides = toutes
  let rooms = [];                                   // [{label, aliases}]
  let item = null;

  const labels = () => rooms.map((r) => r.label);
  const label = (t) => (Number.isInteger(t) ? t + '°' : String(t).replace('.', ',') + '°');
  const norm = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const has = (subject, word) => (' ' + norm(subject) + ' ').includes(' ' + norm(word) + ' ');
  const allSelected = () => state.zones.length === 0 || state.zones.length === rooms.length;

  // Même syntaxe que l'app : « Chauffage Salon 19° », « Clim Chambre 1, Salon 24° », « Chauffage 20° »
  function subject() {
    const m = cfg[state.mode];
    let s;
    if (allSelected()) s = state.mode === 'cool' ? cfg.cool.allWord : cfg.heat.word;
    else s = m.word + ' ' + labels().filter((z) => state.zones.includes(z)).join(', ');
    if (!state.useDefault) s += ' ' + label(state.temp);
    return s;
  }

  // Préremplit depuis un titre existant (anciens noms reconnus via les alias)
  function parse(text) {
    if (!text) return;
    if (has(text, cfg.cool.word) || has(text, cfg.cool.allWord)) state.mode = 'cool';
    else if (has(text, cfg.heat.word)) state.mode = 'heat';
    state.zones = rooms.filter((r) => has(text, r.label) || r.aliases.some((a) => has(text, a))).map((r) => r.label);
    const m = text.match(/(\d+(?:[.,]\d+)?)\s*°/) || (' ' + text + ' ').match(/\s(\d+(?:[.,]\d+)?)(?=\s)/);
    if (m) {
      const v = parseFloat(m[1].replace(',', '.'));
      if (v >= 5 && v <= 30) { state.temp = v; state.useDefault = false; }
    }
  }

  function render() {
    document.body.className = state.mode;
    document.querySelectorAll('#mode button').forEach((b) => b.classList.toggle('on', b.dataset.mode === state.mode));
    document.querySelectorAll('#zones button').forEach((b) => {
      const on = b.dataset.zone === 'all' ? allSelected() : (!allSelected() && state.zones.includes(b.dataset.zone));
      b.classList.toggle('on', on);
      b.setAttribute('aria-pressed', on ? 'true' : 'false');
    });
    $('#zhint').textContent = allSelected() ? 'Toutes les zones sont concernées.'
      : state.zones.length + ' zone' + (state.zones.length > 1 ? 's' : '') + ' sélectionnée' + (state.zones.length > 1 ? 's' : '') + '.';
    const m = cfg[state.mode];
    const r = $('#trange');
    r.min = m.min; r.max = m.max;
    state.temp = Math.min(m.max, Math.max(m.min, state.temp));
    r.value = state.temp; r.disabled = state.useDefault;
    $('#tval').textContent = state.useDefault ? 'défaut' : label(state.temp);
    $('#tdefault').checked = state.useDefault;
    $('#preview').textContent = subject();
  }

  function status(msg, err) { const s = $('#status'); s.textContent = msg; s.className = 'status' + (err ? ' err' : ''); }

  // ------------------------------------------------------------ boutons de zones
  function buildZones() {
    const zbox = $('#zones');
    zbox.replaceChildren();
    if (!rooms.length) {
      const p = document.createElement('div');
      p.className = 'hint';
      p.textContent = 'Aucune pièce : cliquez sur « ⚙ Pièces » pour saisir vos zones (une seule fois). Sans pièce, le titre vise toutes les zones.';
      zbox.append(p);
    }
    [['all', 'Toutes les zones']].concat(labels().map((z) => [z, z])).forEach(([id, txt]) => {
      const b = document.createElement('button');
      b.type = 'button'; b.dataset.zone = id; b.textContent = txt;
      b.addEventListener('click', () => {
        if (id === 'all') state.zones = [];
        else if (allSelected()) state.zones = [id];        // depuis « toutes » : cette pièce seule
        else if (state.zones.includes(id)) state.zones = state.zones.filter((z) => z !== id);
        else state.zones = state.zones.concat(id);
        render();
      });
      zbox.append(b);
    });
  }

  // ------------------------------------------------------------ pièces (privées)
  // Édition : une pièce par ligne ; anciens noms reconnus après « = », séparés par des virgules.
  function parseRooms(text) {
    return String(text || '').split('\n').map((l) => l.trim()).filter(Boolean).map((l) => {
      const i = l.indexOf('=');
      const lab = (i < 0 ? l : l.slice(0, i)).trim();
      const al = i < 0 ? '' : l.slice(i + 1);
      return {label: lab, aliases: al.split(',').map((a) => a.trim()).filter(Boolean)};
    }).filter((r) => r.label);
  }
  const roomsText = () => rooms.map((r) => r.label + (r.aliases.length ? ' = ' + r.aliases.join(', ') : '')).join('\n');
  const hasRoaming = () => !!(window.Office && Office.context && Office.context.roamingSettings);

  function loadRooms() {
    let v = null;
    try {
      v = hasRoaming() ? Office.context.roamingSettings.get('rooms') : JSON.parse(localStorage.getItem('oc_rooms') || 'null');
    } catch (e) { v = null; }
    rooms = Array.isArray(v)
      ? v.filter((r) => r && r.label).map((r) => ({label: String(r.label), aliases: Array.isArray(r.aliases) ? r.aliases.map(String) : []}))
      : [];
  }
  function saveRooms(cb) {
    if (hasRoaming()) {
      Office.context.roamingSettings.set('rooms', rooms);
      Office.context.roamingSettings.saveAsync((r) => cb(r.status === Office.AsyncResultStatus.Succeeded ? null : (r.error && r.error.message)));
    } else { localStorage.setItem('oc_rooms', JSON.stringify(rooms)); cb(null); }
  }

  $('#rooms-edit').addEventListener('click', () => {
    const box = $('#rooms-box');
    box.hidden = !box.hidden;
    if (!box.hidden) $('#rooms-text').value = roomsText();
  });
  $('#rooms-save').addEventListener('click', () => {
    rooms = parseRooms($('#rooms-text').value);
    state.zones = state.zones.filter((z) => labels().includes(z));
    saveRooms((err) => {
      if (err) { status('Enregistrement impossible : ' + err, true); return; }
      $('#rooms-box').hidden = true; buildZones(); render();
      status(rooms.length + ' pièce(s) enregistrée(s) dans votre boîte Outlook.');
    });
  });

  // ------------------------------------------------------------ mode, température, titre
  document.querySelectorAll('#mode button').forEach((b) => b.addEventListener('click', () => {
    if (state.mode !== b.dataset.mode) { state.mode = b.dataset.mode; state.temp = cfg[state.mode].def; }
    render();
  }));
  $('#trange').addEventListener('input', (e) => { state.temp = Number(e.target.value); render(); });
  $('#minus').addEventListener('click', () => { state.useDefault = false; state.temp -= 0.5; render(); });
  $('#plus').addEventListener('click', () => { state.useDefault = false; state.temp += 0.5; render(); });
  $('#tdefault').addEventListener('change', (e) => { state.useDefault = e.target.checked; render(); });

  $('#apply').addEventListener('click', () => {
    const s = subject();
    if (!item) { status('Aperçu uniquement : « ' + s + ' »'); return; }
    item.subject.setAsync(s, (r) => {
      if (r.status === Office.AsyncResultStatus.Succeeded) status('Titre appliqué. Enregistrez l\'événement dans Outlook.');
      else status('Impossible de modifier le titre : ' + (r.error && r.error.message), true);
    });
  });

  // ------------------------------------------------------------ démarrage
  loadRooms(); buildZones(); render();
  if (window.Office && Office.onReady) {
    Office.onReady((info) => {
      if (info.host === Office.HostType.Outlook && Office.context.mailbox && Office.context.mailbox.item) {
        item = Office.context.mailbox.item;
        loadRooms(); buildZones();
        if (item.subject && item.subject.getAsync) {
          item.subject.getAsync((r) => { if (r.status === Office.AsyncResultStatus.Succeeded) parse(r.value); render(); });
        } else render();
      } else {
        $('#offline').hidden = false;
      }
    });
  } else {
    $('#offline').hidden = false;
  }
})();
