/* UTSF roster merge — all processing happens locally; nothing is sent anywhere.
   mergeRosters(XLSX, [{name, workbook}, ...]) -> { workbook, summary, filename } */
(function (root) {
  'use strict';

  // ---------- helpers ----------
  const clean = v => (v === null || v === undefined) ? '' : String(v).trim();
  const lc = v => clean(v).toLowerCase();
  const MSU_RE = /^([^@\s]+)@msu\.edu$/;   // exact @msu.edu only: dept addresses (@egr.msu.edu etc.) are not NetIDs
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
  const RETIRED_RE = /retir/i;
  const stripRetired = s => clean(s).replace(/[\s\-–]*\(?\s*retired\s*\)?\s*$/i, '').trim();
  const anyRetired = r => Object.values(r).some(v => RETIRED_RE.test(v));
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

  // college / department comparison (PERA uses abbreviations and capitals, Action Builder doesn't)
  const ORG_STOP = new Set(['college', 'of', 'and', 'the', 'dept', 'department', 'school', 'msu', 'program', 'in', 'for']);
  const ORG_ABBR = { nat: 'natural', res: 'resources', resour: 'resources', sci: 'science', sciences: 'science', engr: 'engineering', eng: 'engineering',
    med: 'medicine', medical: 'medicine', vet: 'veterinary', comm: 'communication', arts: 'art', studies: 'study', astronomy: 'astronomy', libraries: 'library' };
  const orgTok = s => normName(s).split(' ').filter(t => t && !ORG_STOP.has(t)).map(t => ORG_ABBR[t] || t);
  function orgSim(a, b) {
    const A = orgTok(a), B = orgTok(b);
    if (!A.length || !B.length) return null;
    const [S, L] = A.length <= B.length ? [A, B] : [B, A];
    return S.filter(t => L.some(u => sim(t, u) >= 0.8 || (t.length >= 4 && u.startsWith(t)) || (u.length >= 4 && t.startsWith(u)))).length / S.length;
  }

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
    const ask = (issue, person, otherName, file, details, recs) => questions.push({ issue, person, otherName, file, details, recs: recs || [] });

    // ---- 1. PERA: one person per NetID ----
    const REPEATABLE = ['Job Title', 'Employment Percent', 'Annual Salary', 'Action Start Date',
      'Action Type Code', 'Action Type Name', 'Action Reason Name'].filter(c => P.headers.includes(c));
    const people = new Map();   // netid -> person
    for (const r of P.rows) {
      if (!r['Person ID']) continue;
      const nid = netidFromEmail(r['MSU Email']) || ('personid-' + r['Person ID']);
      if (!people.has(nid)) people.set(nid, { nid, rows: [], flags: [], notes: [], emails: new Map(), nf: [], ab: [] });
      people.get(nid).rows.push(r);
      if (anyRetired(r)) people.get(nid).retired = Object.entries(r).filter(([, v]) => RETIRED_RE.test(v)).map(([k, v]) => `PERA ${k}: ${v}`);
    }
    const varies = new Set();
    for (const p of people.values()) {
      const r0 = p.rows[0];
      p.first = r0['Professional First Name']; p.middle = r0['Professional Middle Name']; p.last = r0['Professional Last Name'];
      p.name = [p.first, p.last].filter(Boolean).join(' ');
      p.firstTok = tokens(p.first + ' ' + p.middle); p.lastTok = tokens(p.last);
      p.college = r0['College'] || ''; p.dept = [r0['Department Name'], r0['Sub-Org Name']].filter(Boolean).join(' / ');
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
      p.peraEmails = new Set(p.emails.keys());
    }
    const maxRows = Math.max(1, ...[...people.values()].map(p => p.rows.length));
    function addEmail(p, e, src) {
      const s = lc(e); if (!isEmail(s)) return;
      if (!p.emails.has(s)) p.emails.set(s, new Set());
      p.emails.get(s).add(src);
    }

    // ---- 2. Email index (email -> netid) ----
    const emailIdx = new Map();
    const ambiguousEmails = new Map();   // email -> Set of netids it was found with; never used for matching
    const indexEmail = (e, nid) => {
      const s = lc(e); if (!isEmail(s)) return;
      if (ambiguousEmails.has(s)) { ambiguousEmails.get(s).add(nid); return; }
      if (!emailIdx.has(s)) emailIdx.set(s, nid);
      else if (emailIdx.get(s) !== nid) { ambiguousEmails.set(s, new Set([emailIdx.get(s), nid])); emailIdx.delete(s); }
    };
    for (const p of people.values()) for (const e of p.emails.keys()) indexEmail(e, p.nid);

    // ---- 3. Union records ----
    const abRecs = AB.rows.map(r => {
      const emails = [...new Set(['email_1', 'email_2', 'email_3'].map(c => lc(r[c])).filter(isEmail))];
      return { src: 'Action Builder', r, emails, first: r.first_name, last: stripRetired(r.last_name), nick: r.nickname,
        retired: anyRetired(r) ? Object.entries(r).filter(([, v]) => RETIRED_RE.test(v)).map(([k, v]) => `Action Builder ${k.replace(/^Field - /, '')}: ${v}`) : null,
        name: [r.first_name, stripRetired(r.last_name)].filter(Boolean).join(' '), nid: null, via: null, blocked: new Set() };
    });
    const nfRecs = NF.rows.filter(r => r['Member Number']).map(r => {
      const emails = [...new Set(['Primary Email', 'Business Email'].map(c => lc(r[c])).filter(isEmail))];
      return { src: 'NetForum', r, emails, first: r['First Name'], last: stripRetired(r['Last Name']), nick: '',
        retired: anyRetired(r) ? Object.entries(r).filter(([, v]) => RETIRED_RE.test(v)).map(([k, v]) => `NetForum ${k}: ${v}`) : null,
        name: [r['First Name'], stripRetired(r['Last Name'])].filter(Boolean).join(' '), nid: null, via: null, blocked: new Set() };
    });
    for (const rec of abRecs) {
      const ids = [...new Set(rec.emails.map(netidFromEmail).filter(Boolean))];
      if (ids.length > 1) rec.multiMsu = ids;
      rec.college = rec.r['Field - College'] || ''; rec.dept = rec.r['Field - Primary Department'] || '';
    }
    const all = [...abRecs, ...nfRecs];
    const recLabel = r => r.r['Member Number'] ? '#' + r.r['Member Number'] : 'id ' + r.r.id;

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
    // college/department a union record can offer: its own (Action Builder) or that of Action Builder records sharing an email (NetForum)
    function orgOf(rec) {
      if (rec.src === 'Action Builder') return rec.college || rec.dept ? [{ college: rec.college, dept: rec.dept }] : [];
      return abRecs.filter(a => a.emails.some(e => rec.emails.includes(e) && !ambiguousEmails.has(e)) && (a.college || a.dept)).map(a => ({ college: a.college, dept: a.dept }));
    }
    // +1 per agreeing field, -1 per clearly different field, null if nothing to compare
    function orgFit(p, orgs) {
      let best = null;
      for (const o of orgs) {
        let sc = 0, n = 0;
        const c = orgSim(o.college, p.college), d = orgSim(o.dept, p.dept);
        if (c !== null) { n++; sc += c >= 0.6 ? 1 : -1; }
        if (d !== null) { n++; sc += d >= 0.6 ? 1 : -1; }
        if (n) best = best === null ? sc : Math.max(best, sc);
      }
      return best;
    }
    const orgText = (rec, p) => {
      const o = orgOf(rec)[0];
      return o ? ` College/dept — ${rec.src === 'NetForum' ? 'Action Builder (same email)' : 'Action Builder'}: ${[o.college, o.dept].filter(Boolean).join(' / ')}; PERA: ${[p.college, p.dept].filter(Boolean).join(' / ')}.` : '';
    };
    // choose among several PERA candidates: NetID, then an Action Builder record already linked, then college/department
    function tiebreak(rec, cands) {
      const ids = rec.emails.map(netidFromEmail).filter(Boolean);
      let hit = cands.filter(p => ids.includes(p.nid));
      if (hit.length === 1) return [hit[0], 'NetID'];
      const abLinked = abRecs.filter(a => a.nid && a !== rec && a.emails.some(e => rec.emails.includes(e) && !ambiguousEmails.has(e))).map(a => a.nid);
      hit = cands.filter(p => abLinked.includes(p.nid));
      if (hit.length === 1) return [hit[0], 'Action Builder record with same email'];
      const orgs = orgOf(rec);
      if (orgs.length) {
        const scored = cands.map(p => [p, orgFit(p, orgs)]).filter(([, f]) => f !== null);
        const top = Math.max(...scored.map(([, f]) => f));
        const best = scored.filter(([, f]) => f === top);
        if (best.length === 1 && top > 0) return [best[0][0], 'college/department'];
      }
      return [null, null];
    }

    // ---- name index ----
    const nameIdx = new Map();
    for (const p of people.values()) {
      const keys = new Set([normName(p.first) + '|' + normName(p.last)]);
      if (p.middle) keys.add(normName(p.first + ' ' + p.middle) + '|' + normName(p.last));
      for (const k of keys) { if (!nameIdx.has(k)) nameIdx.set(k, new Set()); nameIdx.get(k).add(p.nid); }
    }
    const nameCands = rec => {
      const keys = [normName(rec.first) + '|' + normName(rec.last)];
      if (rec.nick) keys.push(normName(rec.nick) + '|' + normName(rec.last));
      const c = new Set(); keys.forEach(k => (nameIdx.get(k) || []).forEach(x => c.add(x)));
      return [...c].filter(x => !rec.blocked.has(x)).map(x => people.get(x));
    };
    function namePass(recs) {
      for (const rec of recs) {
        if (rec.nid) continue;
        const c = nameCands(rec);
        if (c.length === 1) { rec.nid = c[0].nid; rec.via = 'name'; }
        else if (c.length > 1) {
          const [p, how] = tiebreak(rec, c);
          if (p) { rec.nid = p.nid; rec.via = 'name'; rec.tiebreak = how; rec.sameName = c; }
          else rec.ambiguous = c;
        }
      }
    }

    const sharedEmail = [];   // {owner, rec, email}
    // when several records in one file link to the same person, keep the best name fit(s);
    // the others carry someone else's email and are re-matched later.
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
        if (hit) { rec.nid = hit; rec.via = 'NetID'; }
        else {
          const known = rec.emails.find(e => emailIdx.has(e) && !rec.blocked.has(emailIdx.get(e)));
          if (known) { rec.nid = emailIdx.get(known); rec.via = 'email'; rec.viaEmail = known; }
          else {
            // an email found on two people: use it only if the name clearly fits exactly one of them
            for (const e of rec.emails.filter(x => ambiguousEmails.has(x))) {
              const sc = [...ambiguousEmails.get(e)].filter(id => people.has(id) && !rec.blocked.has(id)).map(id => [id, nameScore(rec, people.get(id))]);
              const top = Math.max(-1, ...sc.map(x => x[1])), best = sc.filter(x => x[1] === top);
              if (top >= 3 && best.length === 1) { rec.nid = best[0][0]; rec.via = 'email'; rec.viaEmail = e; break; }
            }
          }
        }
        if (rec.nid) linked.push(rec);
      }
      resolveConflicts(recs);
      let n = 0;
      for (const rec of linked) if (rec.nid) { n++; rec.emails.forEach(e => indexEmail(e, rec.nid)); }
      return n;
    }
    const indexLinked = recs => recs.forEach(r => r.nid && r.emails.forEach(e => indexEmail(e, r.nid)));

    // similar name -> suggested match (only against PERA people not yet linked to that file)
    function fuzzyPass(recs) {
      const linked = new Set(recs.filter(r => r.nid).map(r => r.nid));
      const pool = [...people.values()].filter(p => !linked.has(p.nid));
      for (const rec of recs) {
        if (rec.nid) continue;
        const lt = tokens(rec.last), ft = tokens(rec.first + ' ' + (rec.nick || ''));
        if (!lt.length) continue;
        let cands = pool.filter(p => !rec.blocked.has(p.nid)).filter(p => {
          const lastOk = lt.some(t => p.lastTok.includes(t)) || bestSim(lt, p.lastTok) >= 0.8 || sim(lt.join(''), p.lastTok.join('')) >= 0.8;
          const firstOk = bestSim(ft, p.firstTok) >= 0.6 || (ft[0] && p.firstTok[0] && ft[0][0] === p.firstTok[0][0]);
          return lastOk && firstOk;
        });
        if (cands.length > 1) { const [p] = tiebreak(rec, cands); if (p) cands = [p]; }
        if (cands.length === 1) { rec.nid = cands[0].nid; rec.via = 'similar name'; rec.suggested = true; rec.ambiguous = null; }
        else if (cands.length > 1) rec.ambiguous = cands;
      }
    }

    // ---- Action Builder: MSU email / known email first, then name ----
    while (emailPass(abRecs) > 0) { /* keep going */ }
    namePass(abRecs); resolveConflicts(abRecs); indexLinked(abRecs);
    // two NetForum records with the same name but different PERA NetIDs are two people: let the NetID decide
    function splitNameDuplicates(recs) {
      const by = new Map();
      for (const r of recs) if (r.nid && r.via === 'name') { if (!by.has(r.nid)) by.set(r.nid, []); by.get(r.nid).push(r); }
      const linked = new Set(recs.filter(r => r.nid).map(r => r.nid));
      for (const [nid, group] of by) {
        if (group.length < 2) continue;
        for (const r of group) {
          const other = r.emails.map(netidFromEmail).find(id => id && id !== nid && people.has(id) && !linked.has(id));
          if (other) { r.splitFrom = nid; r.nid = other; r.via = 'NetID'; linked.add(other); }
        }
      }
    }
    // ---- NetForum: name first; then NetID, then email (via PERA or Action Builder) ----
    namePass(nfRecs); splitNameDuplicates(nfRecs); resolveConflicts(nfRecs); indexLinked(nfRecs);
    while (emailPass(nfRecs) + emailPass(abRecs) > 0) { /* keep going */ }
    namePass(nfRecs); namePass(abRecs);   // records unlinked by a conflict get one more try by name
    splitNameDuplicates(nfRecs); splitNameDuplicates(abRecs);
    resolveConflicts(nfRecs); resolveConflicts(abRecs); indexLinked(nfRecs); indexLinked(abRecs);
    fuzzyPass(nfRecs); fuzzyPass(abRecs);

    // ---- 4. Attach union records to people; flag ----
    const reportedEmails = new Set();
    const unionOnly = [];
    for (const rec of all) {
      if (!rec.nid) { unionOnly.push(rec); continue; }
      const p = people.get(rec.nid);
      (rec.src === 'NetForum' ? p.nf : p.ab).push(rec);
      rec.emails.forEach(e => addEmail(p, e, rec.src));
      if (rec.retired) p.retired = [...(p.retired || []), ...rec.retired];
      const msuIds = [...new Set(rec.emails.map(netidFromEmail).filter(Boolean))];
      const otherPeople = msuIds.filter(id => id !== p.nid && people.has(id));
      const aliases = msuIds.filter(id => id !== p.nid && !people.has(id));
      // does anything besides the name tie this record to the person?
      const otherFile = rec.src === 'NetForum' ? abRecs : nfRecs;
      const corroborated = msuIds.includes(p.nid) || rec.emails.some(e => p.peraEmails.has(e))
        || otherFile.some(o => o.nid === p.nid && o.emails.some(e => rec.emails.includes(e)));
      if (rec.via === 'name' && !corroborated && !rec.tiebreak) { p.flags.push(`${rec.src}: matched by name only`); ask('Matched by exact name only – verify', p, rec.name, rec.src, `No NetID or shared email to confirm. ${rec.src} emails: ${rec.emails.join(', ') || '(none)'}.` + orgText(rec, p)); }
      if (rec.tiebreak) { p.flags.push(`${rec.src}: same name as another PERA person`); ask('Same name as another person – check', p, rec.name, rec.src, `PERA has ${rec.sameName.length} people named ${rec.name} (${rec.sameName.map(x => x.nid).join(', ')}). ${rec.src} record ${recLabel(rec)} assigned by ${rec.tiebreak}.` + orgText(rec, p)); }
      if (rec.splitFrom) { p.flags.push(`${rec.src}: record named ${rec.name}, assigned by NetID`); ask('Same name as another person – check', p, rec.name, rec.src, `${rec.src} has more than one "${rec.name}". Record ${recLabel(rec)} has ${p.nid}@msu.edu, so it was assigned to ${p.name} instead of ${people.get(rec.splitFrom).name} (${rec.splitFrom}).`); }
      if (rec.suggested) {
        const same = normName(rec.first) === normName(p.first) && normName(rec.last) === normName(p.last);
        const why = same ? `Same name as more than one PERA person; assigned to the one not otherwise matched in ${rec.src}. Nothing else confirms it.` : 'Similar name, no NetID or shared email.';
        p.flags.push(`${rec.src}: suggested match – confirm`); ask('Suggested match – confirm', p, rec.name, rec.src, `${why} ${rec.src} emails: ${rec.emails.join(', ') || '(none)'}.` + orgText(rec, p)); }
      if (otherPeople.length) { otherPeople.forEach(id => reportedEmails.add(id + '@msu.edu')); p.flags.push(`${rec.src}: has another person's MSU email`); ask("Name matches, but MSU email is another person's", p, rec.name, rec.src, `Matched by ${rec.via}. ${rec.src} record ${recLabel(rec)} also has ${otherPeople.map(id => id + '@msu.edu (' + people.get(id).name + ')').join(', ')}.`); }
      if (aliases.length) { p.flags.push(`${rec.src}: different MSU email`); ask('MSU email differs from PERA', p, rec.name, rec.src, `PERA: ${p.instEmail}; ${rec.src}: ${aliases.map(x => x + '@msu.edu').join(', ')}. Matched by ${rec.via}.`); }
      if (normName(rec.last).replace(/ /g, '') !== normName(p.last).replace(/ /g, '')) {
        const lt = tokens(rec.last), partial = lt.some(t => p.lastTok.includes(t));
        const issue = partial ? 'Last name differs – partial (e.g. hyphenated or added name)' : 'Last name differs';
        p.flags.push(`${rec.src}: ${partial ? 'last name partly differs' : 'last name differs'}`);
        ask(issue, p, rec.name, rec.src, `PERA: "${p.last}"; ${rec.src}: "${rec.last}"`);
      }
      if (rec.multiMsu && !otherPeople.length) { p.flags.push('Action Builder: two MSU emails'); ask('Two MSU emails in one Action Builder record', p, rec.name, rec.src, rec.multiMsu.map(x => x + '@msu.edu').join(', ')); }
      if (normName(rec.first) !== normName(p.first)) p.notes.push(`${rec.src} first name: ${rec.first}`);
    }
    for (const p of people.values()) {
      if (p.nf.length > 1) { p.flags.push('Listed more than once in NetForum'); ask('Duplicate in NetForum', p, p.nf.map(r => r.name).join(' / '), 'NetForum', p.nf.map(r => `#${r.r['Member Number']} ${r.r['Member Type']}`).join('; ') + (new Set(p.nf.map(r => r.r['Member Type'])).size > 1 ? ' — member types conflict; status set to Member if any record says Member' : '')); }
      if (p.ab.length > 1) { p.flags.push('Listed more than once in Action Builder'); ask('Duplicate in Action Builder', p, p.ab.map(r => r.name).join(' / '), 'Action Builder', p.ab.map(r => `id ${r.r.id}` + ((r.college || r.dept) ? ` (${[r.college, r.dept].filter(Boolean).join(' / ')})` : '')).join('; ') + `. PERA: ${[p.college, p.dept].filter(Boolean).join(' / ')}.`); }
      const types = [...new Set(p.nf.map(r => r.r['Member Type']).filter(Boolean))];
      if (!p.nf.length) { p.status = 'Status unknown'; p.flags.push('Not in NetForum'); ask('Status unknown – not in NetForum', p, '', 'NetForum', 'No NetForum record found by name, NetID or email.'); }
      else {
        p.status = types.some(t => t.toLowerCase() === 'member') ? 'Member' : 'Non-member';
        if (types.length > 1) p.flags.push(`NetForum member types conflict (${types.join(' vs ')}) — set to ${p.status}`);
      }
    }
    for (const { owner, rec, email } of sharedEmail) {
      if (email) reportedEmails.add(email);
      owner.flags.push(`${rec.src}: email also on another person`);
      const where = rec.nid ? `re-matched to ${people.get(rec.nid).name} (${rec.nid}) by ${rec.via}` : 'not matched to anyone in PERA';
      ask('Same email on two different people', owner, rec.name, rec.src,
        `${email || 'An email'} belongs to ${owner.name} but is also on ${rec.src} record ${recLabel(rec)} (${rec.name}), which was ${where}.`);
      if (rec.nid) people.get(rec.nid).flags.push(`${rec.src} record has ${owner.name}'s email`);
    }
    for (const [e, ids] of ambiguousEmails) {
      const ps = [...ids].map(id => people.get(id)).filter(Boolean);
      if (ps.length < 2 || reportedEmails.has(e)) continue;
      const files = [...new Set(all.filter(r => r.emails.includes(e)).map(r => r.src))];
      ps.forEach(x => x.flags.push(`${e} is also linked to another person`));
      ask('Same email on two different people', ps[0], ps.slice(1).map(x => x.name).join(' / '), files.join('; ') || 'PERA',
        `${e} appears on records for ${ps.map(x => x.name + ' (' + x.nid + ')').join(' and ')}. Check which person it belongs to.`);
    }
    // group union-only records that are the same person (shared email or same name)
    const clusters = [];
    for (const rec of unionOnly) {
      const c = clusters.find(cl => cl.some(o => o.emails.some(e => rec.emails.includes(e)) ||
        (normName(o.first) === normName(rec.first) && normName(o.last) === normName(rec.last))));
      if (c) c.push(rec); else clusters.push([rec]);
    }
    for (const cl of clusters) {
      const nfr = cl.filter(r => r.src === 'NetForum');
      const emails = [...new Set(cl.flatMap(r => r.emails))];
      const parts = [];
      if (nfr.length) parts.push(`Member Type: ${[...new Set(nfr.map(r => r.r['Member Type']))].join(' / ')}`);
      parts.push(`Emails: ${emails.join(', ') || '(none)'}`);
      const amb = cl.find(r => r.ambiguous);
      if (amb) parts.push(`possible PERA matches: ${amb.ambiguous.map(p => p.name + ' (' + p.nid + ')').join(', ')}`);
      cl.filter(r => r.multiMsu).forEach(r => parts.push(`two MSU emails: ${r.multiMsu.join(', ')}`));
      if (!amb) {
        const srcs = new Set(cl.map(r => r.src)), lts = new Set(cl.flatMap(r => tokens(r.last)));
        const same = [...people.values()].filter(p => p.lastTok.some(t => lts.has(t)) && [...srcs].some(s => !(s === 'NetForum' ? p.nf : p.ab).length));
        if (same.length && same.length <= 4) parts.push(`same last name in PERA, not matched in this file: ${same.map(p => p.name + ' (' + p.nid + ')').join(', ')}`);
      }
      const names = [...new Set(cl.map(r => r.name))];
      ask('In union file(s) but not in PERA', null, names.join(' / '), [...new Set(cl.map(r => r.src))].join('; '), parts.join('; '), cl);
    }
    const unionClusters = clusters;

    // ---- 5. Build Merged sheet ----
    const peraCols = P.headers.filter(h => !['MSU Email', 'Home Email', 'Applicant Email'].includes(h));
    const numbered = REPEATABLE.filter(c => varies.has(c));
    const maxEmailsEarly = Math.max(0, ...[...people.values()].map(p => [...p.emails.keys()].filter(e => e !== p.instEmail).length), ...unionClusters.map(cl => new Set(cl.flatMap(r => r.emails)).size));
    const header = ['NetID', 'MSU Email (institutional)', 'All Emails'];
    for (let i = 1; i <= maxEmailsEarly; i++) header.push(`Other Email ${i}`);
    header.push('Membership Status', 'Flags', 'Notes');
    let placedNumbered = false;
    for (const h of peraCols) {
      if (numbered.includes(h)) {
        if (!placedNumbered) { for (let i = 1; i <= maxRows; i++) numbered.forEach(c => header.push(`${c} ${i}`)); placedNumbered = true; }
      } else header.push(h);
    }
    const maxEmails = maxEmailsEarly;
    header.push('Email Sources');
    const NF_COLS = ['Member Number', 'Member Type', 'In Good Standing', 'Primary Phone', 'Primary Addr 1', 'Primary Addr 2', 'Primary Addr 3', 'Primary City', 'Primary State', 'Primary ZIP']
      .filter(c => NF.headers.includes(c));
    NF_COLS.forEach(c => header.push('NetForum ' + c));
    const AB_COLS = ['id', 'phone_number_1', 'phone_number_type_1', 'phone_number_2', 'phone_number_type_2', 'phone_number_3', 'phone_number_type_3',
      'Field - College', 'Field - Primary Department', 'Field - B. Enrollment Form (office use only)', 'last_assessment'].filter(c => AB.headers.includes(c));
    AB_COLS.forEach(c => header.push('Action Builder ' + c.replace(/^Field - /, '')));

    const H = Object.fromEntries(header.map((h, i) => [h, i]));
    function personRow(p) {
      const row = new Array(header.length).fill('');
      const others = [...p.emails.entries()].filter(([e]) => e !== p.instEmail);
      row[0] = p.nid.startsWith('personid-') ? '' : p.nid; row[1] = p.instEmail;
      row[2] = [p.instEmail, ...others.map(o => o[0])].filter(Boolean).join('; ');
      others.forEach((o, i) => row[H[`Other Email ${i + 1}`]] = o[0]);
      row[H['Membership Status']] = p.status; row[H['Flags']] = [...new Set(p.flags)].join('; '); row[H['Notes']] = [...new Set(p.notes)].join('; ');
      const r0 = p.rows[0];
      for (const h of peraCols) {
        if (numbered.includes(h)) { for (let i = 0; i < maxRows; i++) numbered.forEach(c => row[H[`${c} ${i + 1}`]] = p.rows[i] ? p.rows[i][c] : ''); }
        else row[H[h]] = r0[h];
      }
      row[H['Email Sources']] = others.map(([e, src]) => `${e} (${[...src].join(', ')})`).join('; ');
      const nf = p.nf.find(r => lc(r.r['Member Type']) === 'member') || p.nf[0];
      NF_COLS.forEach(c => row[H['NetForum ' + c]] = nf ? nf.r[c] : '');
      const ab = p.ab[0];
      AB_COLS.forEach(c => row[H['Action Builder ' + c.replace(/^Field - /, '')]] = ab ? ab.r[c] : '');
      return row;
    }
    function unionRow(cl) {
      const row = new Array(header.length).fill('');
      const emails = [...new Set(cl.flatMap(r => r.emails))];
      const nid = emails.map(netidFromEmail).find(Boolean) || '';
      const inst = nid ? nid + '@msu.edu' : '';
      const others = emails.filter(e => e !== inst);
      row[0] = nid; row[1] = inst; row[2] = [inst, ...others].filter(Boolean).join('; ');
      others.forEach((e, i) => row[H[`Other Email ${i + 1}`]] = e);
      const nfr = cl.filter(r => r.src === 'NetForum');
      const types = nfr.map(r => r.r['Member Type']);
      row[H['Membership Status']] = !nfr.length ? 'Status unknown' : types.some(t => lc(t) === 'member') ? 'Member' : 'Non-member';
      row[H['Flags']] = 'Not in PERA (' + [...new Set(cl.map(r => r.src))].join(', ') + ')';
      if (H['Professional First Name'] !== undefined) row[H['Professional First Name']] = cl[0].first;
      if (H['Professional Last Name'] !== undefined) row[H['Professional Last Name']] = cl[0].last;
      row[H['Email Sources']] = others.map(e => `${e} (${[...new Set(cl.filter(r => r.emails.includes(e)).map(r => r.src))].join(', ')})`).join('; ');
      const nf = nfr.find(r => lc(r.r['Member Type']) === 'member') || nfr[0];
      NF_COLS.forEach(c => row[H['NetForum ' + c]] = nf ? nf.r[c] : '');
      const ab = cl.find(r => r.src === 'Action Builder');
      AB_COLS.forEach(c => row[H['Action Builder ' + c.replace(/^Field - /, '')]] = ab ? ab.r[c] : '');
      return row;
    }
    const byName = (a, b) => (a.last + a.first).localeCompare(b.last + b.first);
    const sorted = [...people.values()].sort(byName);
    const merged = [header];
    const retiredRows = [['Retired note', ...header]];
    for (const p of sorted) {
      if (p.retired) retiredRows.push([[...new Set(p.retired)].join('; '), ...personRow(p)]);
      else merged.push(personRow(p));
    }
    for (const cl of unionClusters) {
      const notes = cl.flatMap(r => r.retired || []);
      if (notes.length) retiredRows.push([[...new Set(notes)].join('; '), ...unionRow(cl)]);
    }
    const isRetiredQ = q => (q.person && q.person.retired) || q.recs.some(r => r.retired);

    // ---- 6. Questions: one row per person per issue, one tab per kind of issue ----
    const TABS = [
      ['Suggested matches', ['Suggested match – confirm']],
      ['Name-only matches', ['Matched by exact name only – verify']],
      ['Same-name people', ['Same name as another person – check']],
      ['Status unknown', ['Status unknown – not in NetForum']],
      ['Not in PERA', ['In union file(s) but not in PERA']],
      ['Duplicates', ['Duplicate in NetForum', 'Duplicate in Action Builder']],
      ['Shared emails', ['Same email on two different people', "Name matches, but MSU email is another person's"]],
      ['MSU email issues', ['MSU email differs from PERA', 'Two MSU emails in one Action Builder record', 'No MSU email in PERA']],
      ['Last name differs', ['Last name differs']],
      ['Last name - partial', ['Last name differs – partial (e.g. hyphenated or added name)']],
      ['PERA rows disagree', ['PERA rows disagree']],
    ];
    const grouped = new Map();
    for (const q of questions) {
      if (isRetiredQ(q)) continue;
      const key = [q.issue, q.person ? q.person.nid : '', normName(q.otherName)].join('|');
      const g = grouped.get(key);
      if (!g) { grouped.set(key, { ...q, files: [q.file], detailList: [q.details] }); continue; }
      if (!g.files.includes(q.file)) g.files.push(q.file);
      const d = q.details.split(q.file).join('{file}'), known = g.detailList.map((x, i) => x.split(g.files[Math.min(i, g.files.length - 1)]).join('{file}'));
      if (!known.includes(d)) g.detailList.push(q.details);
    }
    const tabRows = new Map(TABS.map(([t]) => [t, []]));
    for (const g of grouped.values()) {
      const tab = (TABS.find(([, issues]) => issues.includes(g.issue)) || ['Other'])[0];
      if (!tabRows.has(tab)) tabRows.set(tab, []);
      tabRows.get(tab).push(g);
    }
    const sortKey = g => (g.person ? g.person.last + ' ' + g.person.first : g.otherName).toLowerCase();

    // ---- 7. Workbook ----
    const wb = XLSX.utils.book_new();
    const addSheet = (name, aoa, widths) => {
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = widths.map(w => ({ wch: w }));
      if (aoa.length > 1) ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: aoa[0].length - 1 } }) };
      XLSX.utils.book_append_sheet(wb, ws, name);
    };
    const wMerged = header.map(h => Math.min(40, Math.max(10, h.length + 2)));
    wMerged[2] = 60;
    addSheet('Merged', merged, wMerged);
    const counts = {};
    const summary = [['Tab', 'Rows', 'What to check']];
    const HELP = {
      'Suggested matches': 'Linked only by a similar name. Confirm they are the same person.',
      'Name-only matches': 'Linked by exact name, with no NetID or shared email to confirm. Spot-check, especially common names.',
      'Same-name people': 'Two PERA people share this name; the union record was assigned by NetID, email or college/department.',
      'Status unknown': 'In PERA but not found in NetForum, so membership is unknown.',
      'Not in PERA': 'In a union file but not in the MSU PERA list.',
      'Duplicates': 'The same person appears more than once in a union file.',
      'Shared emails': "A union record carries someone else's email or NetID (likely data-entry error).",
      'MSU email issues': 'A union file has a different @msu.edu address than PERA (alias or typo). Department addresses such as @egr.msu.edu are kept as extra emails and not flagged.',
      'Last name differs': 'Last names differ between PERA and a union file.',
      'Last name - partial': 'One last name contains the other (hyphenated, added or dropped name).',
      'PERA rows disagree': "One person's PERA rows disagree on a field other than position or raise.",
      'Retired': 'Anyone with a retired note in any file. Removed from Merged and the issue tabs.',
    };
    const qTabs = [];
    for (const [tab, list] of tabRows) {
      if (!list.length) continue;
      list.sort((a, b) => sortKey(a).localeCompare(sortKey(b)));
      const aoa = [['Issue', 'NetID', 'Name (PERA)', 'Name in other file', 'File(s)', 'Details', 'Resolution']];
      for (const g of list) aoa.push([g.issue, g.person ? g.person.nid : ([...new Set(g.recs.flatMap(r => r.emails).map(netidFromEmail).filter(Boolean))].join(', ')), g.person ? g.person.name : '', g.otherName, g.files.join('; '), g.detailList.join(' | '), '']);
      qTabs.push([tab, aoa]);
      counts[tab] = list.length;
      summary.push([tab, list.length, HELP[tab] || '']);
    }
    summary.push(['Retired', retiredRows.length - 1, HELP['Retired']]);
    addSheet('Summary', summary, [22, 8, 90]);
    for (const [tab, aoa] of qTabs) addSheet(tab, aoa, [34, 12, 26, 30, 24, 90, 30]);
    if (retiredRows.length > 1) addSheet('Retired', retiredRows, [50, ...wMerged]);

    const status = {};
    for (const p of people.values()) if (!p.retired) status[p.status] = (status[p.status] || 0) + 1;
    const viaCount = {};
    all.forEach(r => { const k = r.src + ': ' + (r.via ? r.via.replace(/^email .*/, 'personal email') : 'not matched'); viaCount[k] = (viaCount[k] || 0) + 1; });
    const d = new Date();
    return {
      workbook: wb,
      filename: `UTSF_merged_${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}.xlsx`,
      detected: { pera: P.name, nf: NF.name, ab: AB.name },
      summary: { people: merged.length - 1, retired: retiredRows.length - 1, peraRows: P.rows.filter(r => r['Person ID']).length, status, questions: counts, totalQuestions: Object.values(counts).reduce((a, b) => a + b, 0), links: viaCount },
    };
  }

  root.mergeRosters = mergeRosters;
  if (typeof module !== 'undefined') module.exports = { mergeRosters };
})(typeof window !== 'undefined' ? window : globalThis);
