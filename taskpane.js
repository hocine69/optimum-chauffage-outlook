'use strict';
// Consigne chauffage : compose le titre d'un événement Outlook pour l'app Optimum Chauffage.
// Aucun appel réseau : seul le titre de l'événement ouvert est lu et modifié.
(function () {
  const cfg = window.OC_CONFIG;
  const $ = (s) => document.querySelector(s);
  const state = {mode: 'heat', zones: [], temp: cfg.heat.def, useDefault: false};   // zones vides = toutes
  let item = null;

  const label = (t) => (Number.isInteger(t) ? t + '°' : String(t).replace('.', ',') + '°');
  const norm = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const has = (subject, word) => (' ' + norm(subject) + ' ').includes(' ' + norm(word) + ' ');

  // Même syntaxe que l'app : « Chauffage RDC Z2 19° », « Clim RDC Z2 24° », « Chauffage 20° », « Climatisation 25° »
  // Plusieurs zones : « Chauffage Étage Z1, RDC Z2 19° » (l'app retient chaque zone nommée).
  const allSelected = () => state.zones.length === 0 || state.zones.length === cfg.zones.length;
  function subject() {
    const m = cfg[state.mode];
    let s;
    if (allSelected()) s = state.mode === 'cool' ? cfg.cool.allWord : cfg.heat.word;
    else s = m.word + ' ' + cfg.zones.filter((z) => state.zones.includes(z)).join(', ');
    if (!state.useDefault) s += ' ' + label(state.temp);
    return s;
  }

  // Préremplit depuis un titre existant
  function parse(text) {
    if (!text) return;
    if (has(text, cfg.cool.word) || has(text, cfg.cool.allWord)) state.mode = 'cool';
    else if (has(text, cfg.heat.word)) state.mode = 'heat';
    state.zones = cfg.zones.filter((z) => has(text, z));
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

  // zones
  const zbox = $('#zones');
  [['all', 'Toutes les zones']].concat(cfg.zones.map((z) => [z, z])).forEach(([id, txt]) => {
    const b = document.createElement('button');
    b.type = 'button'; b.dataset.zone = id; b.textContent = txt;
    b.addEventListener('click', () => {
      if (id === 'all') { state.zones = []; }
      else {
        // depuis « toutes », un clic sélectionne uniquement cette zone ; ensuite on coche / décoche
        if (allSelected()) state.zones = [id];
        else if (state.zones.includes(id)) state.zones = state.zones.filter((z) => z !== id);
        else state.zones = state.zones.concat(id);
      }
      render();
    });
    zbox.append(b);
  });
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

  render();
  const boot = () => {
    if (window.Office && Office.onReady) {
      Office.onReady((info) => {
        if (info.host === Office.HostType.Outlook && Office.context.mailbox && Office.context.mailbox.item) {
          item = Office.context.mailbox.item;
          if (item.subject && item.subject.getAsync) {
            item.subject.getAsync((r) => { if (r.status === Office.AsyncResultStatus.Succeeded) { parse(r.value); render(); } });
          }
        } else {
          $('#offline').hidden = false;
        }
      });
    } else {
      $('#offline').hidden = false;
    }
  };
  boot();
})();
