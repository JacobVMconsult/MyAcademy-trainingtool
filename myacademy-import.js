/* MyAcademy export parsers – shared by Trajecten Catalogus and Rollen Audit (mirrors build_compliance.py / build_rules.py) */
window.MA = (() => {
  const S = v => (v == null ? '' : String(v).trim());
  const RANK = {'Voltooid':5,'Voltooid (Equivalent)':5,'Voltooid (andere taal)':5,'Vrijgesteld':4,'Goedgekeurd':3,'In behandeling':2,'Ingeschreven':1,'Niet gestart':0,'Gezakt':0,'Deelname geannuleerd':-1,'Geannuleerd':-1};
  const modState = st => { const b = st.split(' / ')[0]; if (['Voltooid','Voltooid (Equivalent)','Voltooid (andere taal)','Vrijgesteld'].includes(b)) return 'done'; if (/Over tijd/.test(st)) return 'late'; if (b === 'Gezakt') return 'failed'; return 'open'; };
  const sc = st => (RANK[st.split(' / ')[0]] ?? 1) - (/Over tijd/.test(st) ? .5 : 0);
  const xlDate = v => { if (v == null || v === '') return ''; if (typeof v === 'number') { const d = XLSX.SSF.parse_date_code(v); return `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`; } return S(v).slice(0, 10); };
  const sheetRows = (ab, name) => { const wb = XLSX.read(ab, {type: 'arraybuffer'}); const sh = name ? wb.Sheets[name] : wb.Sheets[wb.SheetNames[0]]; return {wb, rows: XLSX.utils.sheet_to_json(sh, {header: 1, defval: ''})}; };

  function detect(wb, rows) {
    if (wb.SheetNames.includes('AUDI') && wb.SheetNames.includes('VOLKSWAGEN')) return {kind: 'rolecomm'};
    const hr = rows.findIndex(r => r.some(c => /Gebruikers-ID/.test(S(c))));
    if (hr < 0) return null;
    const hdr = rows[hr].map(S);
    if (hdr.includes('Gebruiker - Gebruikers-ID')) return {kind: hdr.includes('Training - Titel training') ? 'lp' : 'roles', hr, hdr};
    if (hdr.includes('Gebruikers-ID')) return {kind: hdr.some(h => /Certification Status/.test(h)) ? 'tech' : 'nontech', hr, hdr};
    return null;
  }
  function parseRoles(rows, hr, hdr) {
    const col = {}; hdr.forEach((h, i) => { if (!(h in col)) col[h] = i; });
    const out = {};
    for (const r of rows.slice(hr + 1)) {
      const uid = S(r[col['Gebruiker - Gebruikers-ID']]); if (!uid.startsWith('D')) continue;
      const roles = [], seen = new Set();
      for (let i = 1; i < 30; i++) {
        const tk = `Gebruiker - Rol ${i} Titel`; if (!(tk in col)) break;
        const titel = S(r[col[tk]]); if (!titel) continue;
        const mk = (`Gebruiker - Rol ${i} Merk` in col) ? `Gebruiker - Rol ${i} Merk` : `Gebruiker - Rol ${i}`;
        const ro = {merk: mk in col ? S(r[col[mk]]) : '', titel, type: S(r[col[`Gebruiker - Rol ${i} Hoofdfunctie`]]), matricule: S(r[col[`Gebruiker - Rol ${i} Matricule`]])};
        const k = ro.merk + '|' + ro.titel + '|' + ro.type; if (seen.has(k)) continue; seen.add(k); roles.push(ro);
      }
      out[uid] = {id: uid, name: `${S(r[col['Gebruiker - Voornaam gebruiker']])} ${S(r[col['Gebruiker - Achternaam gebruiker']])}`.trim(), divisie: S(r[col['Gebruiker - Divisie']]), manager: S(r[col['Manager']]), tc: 'Training Coordinator' in col ? S(r[col['Training Coordinator']]) : '', roles};
    }
    return out;
  }
  function parseTraining(rows, hr, hdr, ttype) {
    const hasCert = /Certification/.test(hdr[17] || '');
    const out = {}; let uid = '', name = '', prog = '';
    for (const r of rows.slice(hr + 1)) {
      if (S(r[4])) uid = S(r[4]); if (S(r[5])) name = S(r[5]); if (S(r[8])) prog = S(r[8]);
      if (!uid.startsWith('D') || !prog) continue;
      const e = out[uid] ||= {name, programs: {}};
      const p = e.programs[prog] ||= {type: ttype, program_status: '', cert_status: '', end: '', modules: []};
      const mtype = S(r[10]), status = S(r[12]);
      if (mtype === 'Trainingsprogramma') { p.program_status = status; p.end = xlDate(r[15]); if (hasCert) p.cert_status = S(r[17]); }
      else p.modules.push({module: S(r[9]), type: mtype, status, completion: xlDate(r[14]), end: xlDate(r[15])});
    }
    for (const e of Object.values(out)) for (const p of Object.values(e.programs)) {
      const best = {};
      for (const m of p.modules) { const k = m.module + '|' + m.type; if (!best[k] || sc(m.status) > sc(best[k].status)) best[k] = m; }
      p.modules = Object.values(best).map(m => ({...m, state: modState(m.status)})).sort((a, b) => (a.type + a.module).localeCompare(b.type + b.module));
    }
    return out;
  }
  function parseLP(rows, hr) {
    const out = {};
    for (const r of rows.slice(hr + 1)) {
      const uid = S(r[0]); if (!(uid.startsWith('D') || uid.startsWith('STUD'))) continue;
      const e = out[uid] ||= {name: `${S(r[2])} ${S(r[1])}`.trim(), h: {}};
      const t = S(r[8]), y = S(r[10]), s = S(r[9]); if (y === 'Opmerking' || !t) continue;
      const c = xlDate(r[14]), k = t + '|' + y;
      if (!e.h[k] || sc(s) > sc(e.h[k].s)) e.h[k] = {t, y, s, c};
    }
    for (const e of Object.values(out)) { e.history = Object.values(e.h); delete e.h; }
    return out;
  }
  // ---- Role Communication matrix ----
  const BRANDS = {'AUDI': 'Audi', 'VOLKSWAGEN': 'Volkswagen', 'VW COMMERCIAL': 'VW CV', 'ŠKODA': 'ŠKODA', 'SEAT': 'SEAT', 'CUPRA': 'Cupra', 'MyWay': 'My Way', 'Audi Approved+': 'Audi Approved Plus', 'Fleet BU': 'Fleet BU'};
  const norm = n => { n = n.replace(/\((function|functie|competence|competentie)\)/gi, '').toLowerCase().replace('conveniance', 'convenience').replace('connectivy', 'connectivity').replace(' fro ', ' for ').replace(/[^a-z0-9]/g, ''); if (n === 'usedcar') n = 'usedcarfornewcarsales'; if (n === 'fleet') n = 'fleetspecialist'; return n; };
  function classify(c) {
    const c1 = c.toLowerCase();
    if (/verplicht voor elke (sales|service) advisor|elke (sales|service) advisor moet|alle service advisors/.test(c1)) return {kind: 'per_person', base: c1.includes('service advisor') ? 'Service Advisor' : 'Sales Advisor'};
    if (c1.includes('elke medewerker moet')) return {kind: 'per_person', base: '*'};
    if (/^optioneel|^aanbevolen|optioneel\.|mag vrijblijvend|aanbevolen$/.test(c1) && !c1.includes('minimum')) return {kind: 'optional'};
    const m = c1.match(/minimum (\d) personen/); if (m) return {kind: 'site_min', n: +m[1], cond: c1.includes('battery repair center')};
    if (/minimum 1 persoon|minimaal 1|tenminste 1|ten ?minste 1|verplichte deelfunctie|hoofdfunctie vanaf|^verplicht$|minimum 1$|^minimum 1|jaarlijkse doelstelling|1 per|: verplicht/.test(c1)) return {kind: 'site_min', n: 1, cond: c1.includes('nora contract') || c1.includes('indien de site')};
    if (c1.includes('mag dezelfde persoon zijn als bij volkswagen')) return {kind: 'site_min', n: 1, cond: false, shared: 'Volkswagen'};
    if (c1.startsWith('au moins une personne') || c1.includes('toe te wijzen aan de after sales') || c1.includes('gecertificeerde uc sales advisor per partner')) return {kind: 'site_min', n: 1, cond: false};
    if (c1.includes('audi sport') || c1.includes('tot 500 verkopen') || c1.includes('lma niveau') || !c1 || c1.includes('indien deze rol wordt uitgeoefend') || c1.includes('geen opleidingstraject')) return {kind: 'optional'};
    return {kind: 'unknown'};
  }
  function parseRoleComm(wb) {
    const rules = [];
    for (const [sheet, brand] of Object.entries(BRANDS)) {
      if (!wb.Sheets[sheet]) continue;
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheet], {header: 1, defval: ''}); let dept = '';
      for (const r of rows) {
        const [a, b, c, d] = [0, 1, 2, 3].map(i => S(r[i]));
        if (a && !b && !c && !d.includes('Versie') && !a.startsWith('Voor rollen') && !a.startsWith('Voor vaardigheden')) { dept = a; continue; }
        if (a.startsWith('Rollen -') || b === 'Rollen - MyAcademy' || (!b && !c)) continue;
        const tr = c.match(/e-training '([^']+)'/);
        if (!b || b === '-') { if (c) rules.push({brand, dept, audit: a, role: '', key: '', criteria: c, note: d, ...(tr ? {kind: 'training', training: tr[1]} : {kind: 'info'})}); continue; }
        const role = b.replace(/\s*\((function|functie|competence|competentie)\)\s*/gi, '').trim();
        const k = tr ? {kind: 'training', training: tr[1]} : classify(c);
        rules.push({brand, dept, audit: a, role, key: norm(b), criteria: c, note: d, notrack: c.toLowerCase().includes('geen opleidingstraject'), ...k});
      }
    }
    return rules;
  }
  // ---- Audit computation (mirrors build_audit.py) ----
  const BRANDMAP = {'CUPRA': 'Cupra', 'Verellen': 'Garage Verellen'}, SITEMAP = {'Autobedrijf Deckx-Team NV': 'Autobedrijf Deckx-Team', 'Verellen': 'Garage Verellen'};
  function audit(employees, rules, history) {
    const emps = Object.values(employees).filter(e => e.roles.length).map(e => ({...e, site: SITEMAP[e.divisie] || e.divisie || '(onbekend)', roles: e.roles.map(r => ({...r, merk: BRANDMAP[r.merk] || r.merk}))}));
    const pp = rules.filter(r => r.kind === 'per_person'), tr = rules.filter(r => r.kind === 'training'), sm = rules.filter(r => r.kind === 'site_min');
    for (const e of emps) {
      const keys = new Set(e.roles.map(r => r.merk + '|' + norm(r.titel))), bases = new Set(e.roles.map(r => r.merk + '|' + r.titel));
      e.gaps = pp.filter(r => (r.base === '*' || bases.has(r.brand + '|' + r.base)) && !keys.has(r.brand + '|' + r.key)).map(r => ({brand: r.brand, base: r.base, role: r.role}));
      const h = history && history[e.id] ? history[e.id].history : (e.history || null);
      const ts = {};
      for (const r of tr) { if (r.criteria.toLowerCase().includes('elke medewerker') || bases.has(r.brand + '|Service Advisor')) ts[r.training] = {brand: r.brand, training: r.training, ok: h ? h.some(m => m.t.toLowerCase().includes(r.training.toLowerCase()) && /^(Voltooid|Vrijgesteld)/.test(m.s)) : (e.req_trainings || []).find(x => x.training === r.training)?.ok ?? false}; }
      e.req_trainings = Object.values(ts);
    }
    const sites = [...new Set(emps.map(e => e.site))].sort(), site_brands = {};
    for (const e of emps) for (const r of e.roles) (site_brands[e.site] ||= new Set()).add(r.merk);
    const coverage = [];
    for (const site of sites) for (const brand of [...site_brands[site]].sort()) {
      const seen = new Set();
      for (const r of sm) {
        if (r.brand !== brand || !r.key || seen.has(r.key)) continue; seen.add(r.key);
        const hs = {}; for (const e of emps) for (const ro of e.roles) if (e.site === site && ro.merk === brand && norm(ro.titel) === r.key) hs[e.id] = {id: e.id, name: e.name, type: ro.type};
        const holders = Object.values(hs).sort((a, b) => a.name.localeCompare(b.name));
        coverage.push({site, brand, dept: r.dept, role: r.role, need: r.n, have: holders.length, holders, cond: !!r.cond, shared: r.shared || '', notrack: !!r.notrack, criteria: r.criteria});
      }
    }
    return {sites, site_brands: Object.fromEntries(Object.entries(site_brands).map(([s, b]) => [s, [...b].sort()])), coverage, employees: emps.map(e => ({id: e.id, name: e.name, site: e.site, roles: e.roles, gaps: e.gaps, req_trainings: e.req_trainings}))};
  }
  // ---- dropzone helper ----
  function dropzone(el, input, onFile) {
    ['dragenter', 'dragover'].forEach(ev => el.addEventListener(ev, e => { e.preventDefault(); el.classList.add('over'); }));
    ['dragleave', 'drop'].forEach(ev => el.addEventListener(ev, e => { e.preventDefault(); el.classList.remove('over'); }));
    el.addEventListener('drop', e => onFile([...e.dataTransfer.files].filter(f => /\.xlsx?$/i.test(f.name))));
    input.addEventListener('change', e => { onFile([...e.target.files]); e.target.value = ''; });
  }
  return {S, modState, sheetRows, detect, parseRoles, parseTraining, parseLP, parseRoleComm, audit, dropzone, norm};
})();
