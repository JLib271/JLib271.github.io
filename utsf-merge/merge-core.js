/* UTSF roster merge — all processing happens locally; nothing is sent anywhere.
   mergeRosters(XLSX, [{name, workbook}, ...]) -> { workbook, summary, filename } */
(function (root) {
  'use strict';

  // ---------- helpers ----------
  const clean = v => (v === null || v === undefined) ? '' : String(v).trim();
  const lc = v => clean(v).toLowerCase();
  const MSU_RE = /^([^@\s]+)@(?:[a-z0-9-]+\.)*msu\.edu$/;
  const isEmail = v => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(lc(v));
  function netidFromEmail(e) {
    const s = lc(e);
    if (!s) return '';
    if (!s.includes('@')) return /^[a-z0-9._-]+$/.test(s) ? s : '';   // a bare NetID
    const m = s.match(MSU_RE);
    return m ? m[1] : '';
  }
  function normName(s) {
    return clean(s).normalize('NFKD').replace(/[̀-ͯ]/g, '')
      .toLowerCase().replace(/[^a-z]+/g, ' ').trim();
  }
  const tokens = s => normName(s).split(' ').filter(Boolean);
  function lev(a, b) {
    if (a === b) return 0;
    const m = a.length, n = b.length;
    if (!m) return n; if (!n) return m;
    let prev = Array.from({ length: n + 1 }, (_, j) => j), cur = new Array(n + 1);
    for (let i = 1; i <= m; i++) {
      cur[0] = i;
      for (let j = 1; j <= n; j++)
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      [prev, cur] = [cur, prev];
    }
    return prev[n];
  }
  const sim = (a, b) => (!a || !b) ? 0 : 1 - lev(a, b) / Math.max(a.length, b.length);
  const bestSim = (A, B) => { let s = 0; for (const a of A) for (const b of B) s = Math.max(s, sim(a, b)); return s; };

  // ---------- reading & detecting files ----------
  function readTable(XLSX, wb, mustHave) {
    for (const sn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: false, defval: '' });
      for (let h = 0; h < Math.min(rows.length, 20); h++) {
        const hdr = rows[h].map(clean);
        if (mustHave.every(k => hdr.includes(k))) {
          const out = [];
          for (let r = h + 1; r < rows.length; r++) {
            const o = {}; let any = false;
            hdr.forEach((k, i) => { if (k) { o[k] = clean(rows[r][i]); if (o[k]) any = true; } });
            if (any) out.push(o);
          }
          return { headers: hdr.filter(Boolean), rows: out };
        }
      }
    }
    return null;
  }
  const KINDS = {
    pera: { label: 'MSU (PERA)', keys: ['Person ID', 'MSU Email'] },
    nf:   { label: 'MEA NetForum', keys: ['Member Number', 'Member Type'] },
    ab:   { label: 'Action Builder', keys: ['action_builder_id', 'email_1'] },
  };
  function detect(XLSX, files) {
    const found = {};
    const problems = [];
    for (const f of files) {
      let hit = null;
      for (const [kind, def] of Object.entries(KINDS)) {
        const t = readTable(XLSX, f.workbook, def.keys);
        if (t) { hit = kind; if (found[kind]) problems.push(`Two files look like the ${def.label} file: "${found[kind].name}" and "${f.name}".`); found[kind] = { name: f.name, ...t }; break; }
      }
      if (!hit) problems.push(`"${f.name}" doesn't look like any of the three expected files.`);
    }
    for (const [kind, def] of Object.entries(KINDS)) if (!found[kind]) problems.push(`Missing the ${def.label} file.`);
    return { found, problems };
  }

  // ---------- main ----------
  function mergeRosters(XLSX, files) {
    const { found, problems } = detect(XLSX, files);
    if (problems.length) return { error: problems.join('\n'), detected: Object.fromEntries(Object.entries(found).map(([k, v]) => [k, v.name])) };
    const P = found.pera, NF = found.nf, AB = found.ab;
    const questions = [];
    const ask = (issue, person, otherName, file, details) => questions.push({ issue, person, otherName, file, details });

    // ---- 1. PERA: one person per NetID ----
    const REPEATABLE = ['Job Title', 'Employment Percent', 'Annual Salary', 'Action Start Date',
      'Action Type Code', 'Action Type Name', 'Action Reason Name'].filter(c => P.headers.includes(c));
    const people = new Map();   // netid -> person
    for (const r of P.rows) {
      if (!r['Person ID']) continue;
      const nid = netidFromEmail(r['MSU Email']) || ('personid-' + r['Person ID']);
      if (!people.has(nid)) people.set(nid, { nid, rows: [], flags: [], notes: [], emails: new Map(), nf: [], ab: [] });
      people.get(nid).rows.push(r);
    }
    const varies = new Set();
    for (const p of people.values()) {
      const r0 = p.rows[0];
      p.first = r0['Professional First Name']; p.middle = r0['Professional Middle Name']; p.last = r0['Professional Last Name'];
      p.name = [p.first, p.last].filter(Boolean).join(' ');
      p.firstTok = tokens(p.first + ' ' + p.middle); p.lastTok = tokens(p.last);
      p.instEmail = p.nid.startsWith('personid-') ? '' : p.nid + '@msu.edu';
      if (!p.instEmail) { p.flags.push('No MSU email in PERA'); ask('No MSU email in PERA', p, '', 'PERA', 'Cannot determine NetID or institutional email.'); }
      for (const h of P.headers) {
        const vals = [...new Set(p.rows.map(r => r[h]).filter(Boolean))];
        if (vals.length > 1) {
          if (REPEATABLE.includes(h)) varies.add(h);
          else if (h !== 'MSU Email') { p.flags.push(`PERA rows disagree: ${h}`); ask('PERA rows disagree', p, '', 'PERA', `${h}: ${vals.join(' | ')}`); }
        }
      }
      for (const col of ['Home Email', 'Applicant Email', 'MSU Email'])
        for (const r of p.rows) addEmail(p, r[col], 'PERA');
    }
    const maxRows = Math.max(1, ...[...people.values()].map(p => p.rows.length));
    function addEmail(p, e, src) {
      const s = lc(e); if (!isEmail(s)) return;
      if (!p.emails.has(s)) p.emails.set(s, new Set());
      p.emails.get(s).add(src);
    }

    // ---- 2. Email index (email -> netid) ----
    const emailIdx = new Map();
    const indexEmail = (e, nid) => { const s = lc(e); if (isEmail(s) && !emailIdx.has(s)) emailIdx.set(s, nid); };
    for (const p of people.values()) for (const e of p.emails.keys()) indexEmail(e, p.nid);

    // ---- 3. Union records ----
    const abRecs = AB.rows.map(r => {
      const emails = [...new Set(['email_1', 'email_2', 'email_3'].map(c => lc(r[c])).filter(isEmail))];
      return { src: 'Action Builder', r, emails, first: r.first_name, last: r.last_name, nick: r.nickname,
        name: [r.first_name, r.last_name].filter(Boolean).join(' '), nid: null, via: null, blocked: new Set() };
    });
    const nfRecs = NF.rows.filter(r => r['Member Number']).map(r => {
      const emails = [...new Set(['Primary Email', 'Business Email'].map(c => lc(r[c])).filter(isEmail))];
      return { src: 'NetForum', r, emails, first: r['First Name'], last: r['Last Name'], nick: '',
        name: [r['First Name'], r['Last Name']].filter(Boolean).join(' '), nid: null, via: null, blocked: new Set() };
    });
    for (const rec of abRecs) {
      const ids = [...new Set(rec.emails.map(netidFromEmail).filter(Boolean))];
      if (ids.length > 1) rec.multiMsu = ids;
    }
    const all = [...abRecs, ...nfRecs];

    // how well a union record's name fits a PERA person (0-4)
    function nameScore(rec, p) {
      const lt = tokens(rec.last), ft = tokens(rec.first + ' ' + (rec.nick || ''));
      let s = 0;
      if (normName(rec.last) === normName(p.last)) s += 2;
      else if (lt.some(t => p.lastTok.includes(t)) || bestSim(lt, p.lastTok) >= 0.8) s += 1;
      if (normName(rec.first) === normName(p.first) || (rec.nick && normName(rec.nick) === normName(p.first))) s += 2;
      else if (bestSim(ft, p.firstTok) >= 0.6 || (ft[0] && p.firstTok[0] && ft[0][0] === p.firstTok[0][0])) s += 1;
      return s;
    }
    const sharedEmail = [];   // {owner, rec, email}
    // when several records in one file link to the same person, keep the best name fit(s);
    // the others used someone else's email and are re-matched later.
    function resolveConflicts(recs) {
      const by = new Map();
      for (const r of recs) if (r.nid) { if (!by.has(r.nid)) by.set(r.nid, []); by.get(r.nid).push(r); }
      for (const [nid, group] of by) {
        if (group.length < 2) continue;
        const p = people.get(nid);
        const scores = group.map(r => nameScore(r, p));
        const best = Math.max(...scores);
        group.forEach((r, i) => {
          if (scores[i] < best && scores[i] < 3) {
            const email = r.emails.find(e => netidFromEmail(e) === nid || emailIdx.get(e) === nid) || '';
            sharedEmail.push({ owner: p, rec: r, email });
            r.blocked.add(nid); r.nid = null; r.via = null; r.suggested = false;
          }
        });
      }
    }
    function emailPass(recs) {
      const linked = [];
      for (const rec of recs) {
        if (rec.nid) continue;
        const hit = rec.emails.map(netidFromEmail).find(id => id && people.has(id) && !rec.blocked.has(id));
        if (hit) { rec.nid = hit; rec.via = 'MSU email'; }
        else {
          const known = rec.emails.find(e => emailIdx.has(e) && !rec.blocked.has(emailIdx.get(e)));
          if (known) { rec.nid = emailIdx.get(known); rec.via = `email ${known}`; }
        }
        if (rec.nid) linked.push(rec);
      }
      resolveConflicts(recs);
      let n = 0;
      for (const rec of linked) if (rec.nid) { n++; rec.emails.forEach(e => indexEmail(e, rec.nid)); }
      return n;
    }
    // repeat until nothing new links (AB emails help NetForum and vice versa)
    while (emailPass(abRecs) + emailPass(nfRecs) > 0) { /* keep going */ }

    // exact name
    const nameIdx = new Map();
    for (const p of people.values()) {
      const keys = new Set([normName(p.first) + '|' + normName(p.last)]);
      if (p.middle) keys.add(normName(p.first + ' ' + p.middle) + '|' + normName(p.last));
      for (const k of keys) { if (!nameIdx.has(k)) nameIdx.set(k, new Set()); nameIdx.get(k).add(p.nid); }
    }
    for (const rec of all) {
      if (rec.nid) continue;
      const keys = [normName(rec.first) + '|' + normName(rec.last)];
      if (rec.nick) keys.push(normName(rec.nick) + '|' + normName(rec.last));
      const c = new Set(); keys.forEach(k => (nameIdx.get(k) || []).forEach(x => c.add(x)));
      [...c].forEach(x => { if (rec.blocked.has(x)) c.delete(x); });
      if (c.size === 1) { rec.nid = [...c][0]; rec.via = 'exact name'; rec.emails.forEach(e => indexEmail(e, rec.nid)); }
    }
    resolveConflicts(abRecs); resolveConflicts(nfRecs);
    while (emailPass(abRecs) + emailPass(nfRecs) > 0) { /* emails of name-matched records may link more */ }

    // similar name -> suggested match (only against PERA people not yet linked to that file)
    for (const [recs, key] of [[nfRecs, 'nf'], [abRecs, 'ab']]) {
      const linked = new Set(recs.filter(r => r.nid).map(r => r.nid));
      const pool = [...people.values()].filter(p => !linked.has(p.nid));
      for (const rec of recs) {
        if (rec.nid) continue;
        const lt = tokens(rec.last), ft = tokens(rec.first + ' ' + (rec.nick || ''));
        if (!lt.length) continue;
        const cands = pool.filter(p => !rec.blocked.has(p.nid)).filter(p => {
          const lastOk = lt.some(t => p.lastTok.includes(t)) || bestSim(lt, p.lastTok) >= 0.8 || sim(lt.join(''), p.lastTok.join('')) >= 0.8;
          const firstOk = bestSim(ft, p.firstTok) >= 0.6 || (ft[0] && p.firstTok[0] && ft[0][0] === p.firstTok[0][0]);
          return lastOk && firstOk;
        });
        if (cands.length === 1) { rec.nid = cands[0].nid; rec.via = 'similar name'; rec.suggested = true; }
        else if (cands.length > 1) rec.ambiguous = cands;
      }
    }

    // ---- 4. Attach union records to people; flag ----
    const unionOnly = [];
    for (const rec of all) {
      if (!rec.nid) { unionOnly.push(rec); continue; }
      const p = people.get(rec.nid);
      (rec.src === 'NetForum' ? p.nf : p.ab).push(rec);
      rec.emails.forEach(e => addEmail(p, e, rec.src));
      const otherMsu = [...new Set(rec.emails.filter(e => netidFromEmail(e) && netidFromEmail(e) !== p.nid))];
      if (rec.via === 'exact name') { p.flags.push(`${rec.src}: matched by name only`); ask('Matched by exact name only – verify', p, rec.name, rec.src, `No shared email. ${rec.src} emails: ${rec.emails.join(', ') || '(none)'}`); }
      if (rec.suggested) { p.flags.push(`${rec.src}: suggested match – confirm`); ask('Suggested match – confirm', p, rec.name, rec.src, `Similar name, no shared email. ${rec.src} emails: ${rec.emails.join(', ') || '(none)'}`); }
      if (otherMsu.length) { p.flags.push(`${rec.src}: different MSU email`); ask('MSU email differs from PERA', p, rec.name, rec.src, `PERA: ${p.instEmail}; ${rec.src}: ${otherMsu.join(', ')}`); }
      if (normName(rec.last).replace(/ /g, '') !== normName(p.last).replace(/ /g, '')) {
        const lt = tokens(rec.last), partial = lt.some(t => p.lastTok.includes(t));
        const issue = partial ? 'Last name differs – partial (e.g. hyphenated or added name)' : 'Last name differs';
        p.flags.push(`${rec.src}: ${partial ? 'last name partly differs' : 'last name differs'}`);
        ask(issue, p, rec.name, rec.src, `PERA: "${p.last}"; ${rec.src}: "${rec.last}"`);
      }
      if (rec.multiMsu) { p.flags.push('Action Builder: two MSU emails'); ask('Two MSU emails in one Action Builder record', p, rec.name, rec.src, rec.multiMsu.map(x => x + '@msu.edu').join(', ')); }
      if (rec.firstNameDiff = (normName(rec.first) !== normName(p.first))) p.notes.push(`${rec.src} first name: ${rec.first}`);
    }
    for (const p of people.values()) {
      if (p.nf.length > 1) { p.flags.push('Listed more than once in NetForum'); ask('Duplicate in NetForum', p, p.nf.map(r => r.name).join(' / '), 'NetForum', p.nf.map(r => `#${r.r['Member Number']} ${r.r['Member Type']}`).join('; ') + (new Set(p.nf.map(r => r.r['Member Type'])).size > 1 ? ' — member types conflict; status set to Member if any record says Member' : '')); }
      if (p.ab.length > 1) { p.flags.push('Listed more than once in Action Builder'); ask('Duplicate in Action Builder', p, p.ab.map(r => r.name).join(' / '), 'Action Builder', p.ab.map(r => `id ${r.r.id}`).join('; ')); }
      const types = [...new Set(p.nf.map(r => r.r['Member Type']).filter(Boolean))];
      if (!p.nf.length) { p.status = 'Status unknown'; p.flags.push('Not in NetForum'); ask('Status unknown – not in NetForum', p, '', 'NetForum', 'No NetForum record found by email or name.'); }
      else {
        p.status = types.some(t => t.toLowerCase() === 'member') ? 'Member' : 'Non-member';
        if (types.length > 1) p.flags.push(`NetForum member types conflict (${types.join(' vs ')}) — set to ${p.status}`);
      }
    }
    for (const { owner, rec, email } of sharedEmail) {
      owner.flags.push(`${rec.src}: email also on another person`);
      const where = rec.nid ? `re-matched to ${people.get(rec.nid).name} (${rec.nid}) by ${rec.via}` : 'not matched to anyone in PERA';
      ask('Same email on two different people', owner, rec.name, rec.src,
        `${email || 'An email'} belongs to ${owner.name} but is also on ${rec.src} record ${rec.r['Member Number'] ? '#' + rec.r['Member Number'] : 'id ' + rec.r.id} (${rec.name}), which was ${where}.`);
      if (rec.nid) people.get(rec.nid).flags.push(`${rec.src} record has ${owner.name}'s email`);
    }
    for (const rec of unionOnly) {
      const other = unionOnly.find(o => o !== rec && o.src !== rec.src &&
        (o.emails.some(e => rec.emails.includes(e)) || (normName(o.first) === normName(rec.first) && normName(o.last) === normName(rec.last))));
      let d = `Emails: ${rec.emails.join(', ') || '(none)'}`;
      if (rec.src === 'NetForum') d = `Member Type: ${rec.r['Member Type'] || '?'}; ` + d;
      if (rec.ambiguous) d += `; possible PERA matches: ${rec.ambiguous.map(p => p.name + ' (' + p.nid + ')').join(', ')}`;
      if (other) d += `; also in ${other.src}`;
      if (rec.multiMsu) d += `; two MSU emails: ${rec.multiMsu.join(', ')}`;
      ask(`In ${rec.src} but not in PERA`, null, rec.name, rec.src, d);
    }

    // ---- 5. Build Merged sheet ----
    const peraCols = P.headers.filter(h => !['MSU Email', 'Home Email', 'Applicant Email'].includes(h));
    const numbered = REPEATABLE.filter(c => varies.has(c));
    const header = ['NetID', 'MSU Email (institutional)', 'Membership Status', 'Flags', 'Notes'];
    let placedNumbered = false;
    for (const h of peraCols) {
      if (numbered.includes(h)) {
        if (!placedNumbered) { for (let i = 1; i <= maxRows; i++) numbered.forEach(c => header.push(`${c} ${i}`)); placedNumbered = true; }
      } else header.push(h);
    }
    const maxEmails = Math.max(0, ...[...people.values()].map(p => [...p.emails.keys()].filter(e => e !== p.instEmail).length));
    for (let i = 1; i <= maxEmails; i++) header.push(`Other Email ${i}`, `Other Email ${i} Source`);
    const NF_COLS = ['Member Number', 'Member Type', 'In Good Standing', 'Primary Phone', 'Primary Addr 1', 'Primary Addr 2', 'Primary Addr 3', 'Primary City', 'Primary State', 'Primary ZIP']
      .filter(c => NF.headers.includes(c));
    NF_COLS.forEach(c => header.push('NetForum ' + c));
    const AB_COLS = ['id', 'phone_number_1', 'phone_number_type_1', 'phone_number_2', 'phone_number_type_2', 'phone_number_3', 'phone_number_type_3',
      'Field - College', 'Field - Primary Department', 'Field - B. Enrollment Form (office use only)', 'last_assessment'].filter(c => AB.headers.includes(c));
    AB_COLS.forEach(c => header.push('Action Builder ' + c.replace(/^Field - /, '')));

    const merged = [header];
    const sorted = [...people.values()].sort((a, b) => (a.last + a.first).localeCompare(b.last + b.first));
    for (const p of sorted) {
      const row = [p.nid.startsWith('personid-') ? '' : p.nid, p.instEmail, p.status, [...new Set(p.flags)].join('; '), [...new Set(p.notes)].join('; ')];
      const r0 = p.rows[0];
      placedNumbered = false;
      for (const h of peraCols) {
        if (numbered.includes(h)) {
          if (!placedNumbered) { for (let i = 0; i < maxRows; i++) numbered.forEach(c => row.push(p.rows[i] ? p.rows[i][c] : '')); placedNumbered = true; }
        } else row.push(r0[h]);
      }
      const others = [...p.emails.entries()].filter(([e]) => e !== p.instEmail);
      for (let i = 0; i < maxEmails; i++) row.push(others[i] ? others[i][0] : '', others[i] ? [...others[i][1]].join('; ') : '');
      const nf = p.nf.find(r => lc(r.r['Member Type']) === 'member') || p.nf[0];
      NF_COLS.forEach(c => row.push(nf ? nf.r[c] : ''));
      const ab = p.ab[0];
      AB_COLS.forEach(c => row.push(ab ? ab.r[c] : ''));
      merged.push(row);
    }

    // ---- 6. Questions sheet ----
    const ORDER = ['Suggested match – confirm', 'Matched by exact name only – verify', 'Status unknown – not in NetForum',
      'In NetForum but not in PERA', 'In Action Builder but not in PERA', 'Duplicate in NetForum',
      'Duplicate in Action Builder', 'Same email on two different people', 'MSU email differs from PERA', 'Two MSU emails in one Action Builder record',
      'Last name differs', 'Last name differs – partial (e.g. hyphenated or added name)', 'PERA rows disagree', 'No MSU email in PERA'];
    questions.sort((a, b) => (ORDER.indexOf(a.issue) - ORDER.indexOf(b.issue)) || (a.person ? a.person.last : a.otherName).localeCompare(b.person ? b.person.last : b.otherName));
    const qRows = [['Issue', 'NetID', 'Name (PERA)', 'Name in other file', 'File', 'Details', 'Resolution']];
    for (const q of questions) qRows.push([q.issue, q.person ? q.person.nid : '', q.person ? q.person.name : '', q.otherName, q.file, q.details, '']);

    // ---- 7. Workbook ----
    const wb = XLSX.utils.book_new();
    const ws1 = XLSX.utils.aoa_to_sheet(merged);
    ws1['!cols'] = header.map(h => ({ wch: Math.min(40, Math.max(10, h.length + 2)) }));
    ws1['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: merged.length - 1, c: header.length - 1 } }) };
    const ws2 = XLSX.utils.aoa_to_sheet(qRows);
    ws2['!cols'] = [36, 14, 26, 26, 16, 80, 30].map(w => ({ wch: w }));
    ws2['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: qRows.length - 1, c: 6 } }) };
    XLSX.utils.book_append_sheet(wb, ws1, 'Merged');
    XLSX.utils.book_append_sheet(wb, ws2, 'Questions to resolve');

    const counts = {};
    questions.forEach(q => counts[q.issue] = (counts[q.issue] || 0) + 1);
    const status = {};
    for (const p of people.values()) status[p.status] = (status[p.status] || 0) + 1;
    const viaCount = {};
    all.forEach(r => { const k = r.src + ': ' + (r.via ? r.via.replace(/^email .*/, 'personal email') : 'not matched'); viaCount[k] = (viaCount[k] || 0) + 1; });
    const d = new Date();
    return {
      workbook: wb,
      filename: `UTSF_merged_${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}.xlsx`,
      detected: { pera: P.name, nf: NF.name, ab: AB.name },
      summary: { people: people.size, peraRows: P.rows.filter(r => r['Person ID']).length, status, questions: counts, totalQuestions: questions.length, links: viaCount },
    };
  }

  root.mergeRosters = mergeRosters;
  if (typeof module !== 'undefined') module.exports = { mergeRosters };
})(typeof window !== 'undefined' ? window : globalThis);
