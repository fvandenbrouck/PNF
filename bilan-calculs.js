/* Calculs du bilan quantitatif du PNF, communs au Journal de bord, au Bilan annuel, au Calendrier des COPIL
   et aux Alertes : une règle ne se corrige qu'ici.
   v1 (14/12/2026)
   Règles :
   - tout se saisit par session (table Dates_sessions) : jauge de départ, inscrits GAIA, présents ;
   - seules les sessions validées comptent ;
   - jours de formation : webinaire ou 1/2 journée = 0,5 ; journée = 1 ; plusieurs journées = NbJours ;
   - taux : somme des présents ÷ somme des inscrits (ou des jauges), sur les seules sessions où les deux sont saisis ;
   - COPIL : dates distinctes des entrées COPIL du Journal de bord, jusqu'à aujourd'hui ;
   - anciens chiffres saisis pour toute l'action (Journal_sessions.Participants_prevus / Inscrits_GAIA) : attribués à la
     session s'il n'y en a qu'une validée ; sinon comptés en bloc dans le total, hors taux, tant que toutes les
     sessions tenues ne sont pas détaillées (et que le total ancien reste supérieur au détail saisi). */
(function () {
  const num = v => {
    if (v === null || v === undefined || v === '') return null;
    const n = typeof v === 'number' ? v : Number(String(v).replace(/\s/g, '').replace(',', '.'));
    return Number.isFinite(n) ? n : null;
  };
  const positif = v => { const n = num(v); return n !== null && n > 0 ? n : null; };
  const norm = s => String(s || '').trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  const vrai = v => v === true || v === 1 || String(v || '').toLowerCase() === 'true';
  const jour = v => {
    if (v === null || v === undefined || v === '') return '';
    if (typeof v !== 'number' && /^\d{4}-\d{2}-\d{2}/.test(String(v))) return String(v).slice(0, 10);
    const d = new Date(typeof v === 'number' && v < 1e12 ? v * 1000 : v);
    return isNaN(d) ? '' : d.toISOString().slice(0, 10);
  };
  const aujourdhui = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };

  function coefficient(modalite, nbJours) {
    const s = norm(modalite);
    if (!s) return 0;
    if (s.includes('plusieurs')) return positif(nbJours) || 0;
    if (s.includes('journee entiere')) return 1;
    if (s.includes('webinaire') || s.includes('1/2') || s.includes('demi')) return 0.5;
    return 1;
  }

  const somme = valeurs => { const x = valeurs.filter(v => v !== null && v !== undefined); return x.length ? x.reduce((a, b) => a + b, 0) : null; };
  const rapport = (a, b) => (b ? a / b : null);

  function copilPasses(journal, auj) {
    const dates = (journal || []).filter(j => String(j.Type_entree || '').trim() === 'COPIL').map(j => jour(j.Date)).filter(d => d && d <= auj);
    return new Set(dates).size;
  }

  /* dates : lignes Dates_sessions de l'action (fetchTable) ; modalite : ligne → libellé de la modalité ;
     journal : lignes Journal_Actions de l'action ; suivi : ligne Journal_sessions (ou undefined). */
  function action({ dates, modalite, journal, suivi, auj }) {
    const jourJ = auj || aujourdhui();
    const ancien = { jauge: positif(suivi && suivi.Participants_prevus), inscrits: positif(suivi && suivi.Inscrits_GAIA) };
    const seances = (dates || []).map(row => {
      const date = jour(row.Date);
      const tenue = !!date && date <= jourJ;
      let presents = num(row.Presents);
      if (presents === 0 && !tenue) presents = null;           // un zéro sur une session à venir n'est pas une saisie
      return { row, id: row.id, date, tenue, validee: vrai(row.Validee) && !!date, coef: coefficient(modalite(row), row.NbJours),
        jauge: positif(row.Jauge), inscrits: positif(row.Inscrits_GAIA), presents, herite: {} };
    }).sort((a, b) => (a.date || '9999').localeCompare(b.date || '9999') || a.id - b.id);
    const v = seances.filter(s => s.validee);
    const bloc = {};
    ['jauge', 'inscrits'].forEach(k => {
      if (ancien[k] === null || !v.length) return;
      const saisies = v.filter(s => s[k] !== null);
      if (v.length === 1) { if (!saisies.length) { v[0][k] = ancien[k]; v[0].herite[k] = true; } return; }
      // Le total de l'action reste affiché tant que toutes les sessions tenues ne sont pas détaillées.
      const incomplet = !saisies.length || v.some(s => s.tenue && s[k] === null);
      if (incomplet && ancien[k] > (somme(saisies.map(s => s[k])) || 0)) bloc[k] = ancien[k];
    });
    seances.forEach(s => {
      s.js = s.presents === null ? null : s.presents * s.coef;
      s.pj = s.presents !== null && s.jauge ? s.presents / s.jauge : null;
      s.pi = s.presents !== null && s.inscrits ? s.presents / s.inscrits : null;
    });
    const paires = k => { const x = v.filter(s => s.presents !== null && s[k]); return { p: somme(x.map(s => s.presents)) || 0, d: somme(x.map(s => s[k])) || 0 }; };
    const pj = paires('jauge'), pi = paires('inscrits');
    const tenues = v.filter(s => s.tenue);
    const total = {
      copil: copilPasses(journal, jourJ),
      sessions: v.length,
      previsionnelles: seances.length - v.length,
      jours: somme(v.map(s => s.coef)) || 0,
      js: somme(v.map(s => s.js)),
      jauge: bloc.jauge ?? somme(v.map(s => s.jauge)),
      inscrits: bloc.inscrits ?? somme(v.map(s => s.inscrits)),
      presents: somme(v.map(s => s.presents)),
      jaugeBloc: bloc.jauge ?? null,
      inscritsBloc: bloc.inscrits ?? null,
      pjP: pj.p, pjD: pj.d, piP: pi.p, piD: pi.d,
      pj: rapport(pj.p, pj.d), pi: rapport(pi.p, pi.d),
      tenues: tenues.length,
      presentsSaisis: tenues.filter(s => s.presents !== null).length
    };
    return { seances, total, ancien };
  }

  function cumul(totaux) {
    const s = k => somme(totaux.map(t => t[k]));
    const t = {};
    ['js', 'jauge', 'inscrits', 'presents', 'jaugeBloc', 'inscritsBloc'].forEach(k => { t[k] = s(k); });
    ['copil', 'sessions', 'previsionnelles', 'jours', 'pjP', 'pjD', 'piP', 'piD', 'tenues', 'presentsSaisis'].forEach(k => { t[k] = s(k) || 0; });
    t.pj = rapport(t.pjP, t.pjD);
    t.pi = rapport(t.piP, t.piD);
    return t;
  }

  // Ce qui manque au bilan d'une action clôturée. Une saisie ancienne au niveau de l'action vaut pour la jauge
  // ou les inscrits : elle n'a pas à être redétaillée.
  function manques(bilan, format) {
    const v = bilan.seances.filter(s => s.validee);
    if (!v.length) return ['Date de session validée'];
    const liste = [];
    v.forEach(s => {
      const quand = format ? format(s.date) : s.date;
      if (s.presents === null) liste.push(`Présents session du ${quand}`);
      if (s.jauge === null && bilan.ancien.jauge === null) liste.push(`Jauge session du ${quand}`);
      if (s.inscrits === null && bilan.ancien.inscrits === null) liste.push(`Inscrits GAIA session du ${quand}`);
    });
    return liste;
  }

  const nombre = (v, d = 1) => v === null || v === undefined ? '—' : new Intl.NumberFormat('fr-FR', { maximumFractionDigits: d }).format(v);
  const taux = v => v === null || v === undefined ? '—' : new Intl.NumberFormat('fr-FR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }).format(v * 100) + ' %';

  window.PNFBilan = { action, cumul, manques, coefficient, copilPasses, jour, aujourdhui, nombre, taux, num, positif };
})();
