/* CV Builder v3 — Truly Useful Job-Application Companion
   1. Offline ATS Job Description Keyword Matcher + 1-click skill injection
   2. Matching Cover Letter & Application Email Studio (with Word .docx + PDF export)
   3. Action Verbs & Measurable Impact Bank (cursor-aware insert)
   4. One-Click "Fit to 1 Page" Auto-Tuner
   5. Standalone Web CV (.html) Export
   100% local in the browser — zero servers, zero data uploads. */
(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const toast = (m, ms) => { if (typeof showToast === 'function') showToast(m, ms); };
  const escHtml = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  /* Track last focused text field so Action Verbs insert right where the user was typing */
  let lastEditable = null;
  document.addEventListener('focusin', (e) => {
    const el = e.target;
    if (el && (el.tagName === 'TEXTAREA' || (el.tagName === 'INPUT' && /^(text|search)$/i.test(el.type)))) {
      if (!el.closest('dialog')) lastEditable = el;
    }
  });

  function copyStr(text, okMsg) {
    if (!text) return;
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(() => toast(okMsg)).catch(() => fallbackCopy(text, okMsg));
    } else fallbackCopy(text, okMsg);
  }
  function fallbackCopy(text, okMsg) {
    const ta = document.createElement('textarea');
    ta.value = text; ta.style.cssText = 'position:fixed;opacity:0;pointer-events:none';
    document.body.appendChild(ta); ta.select();
    try { document.execCommand('copy'); toast(okMsg); } catch (_) { toast('Copy failed'); }
    ta.remove();
  }

  /* =========================================================
     1. OFFLINE ATS JOB DESCRIPTION KEYWORD MATCHER
     ========================================================= */
  const STOP = new Set((
    'a an the and or but if then else when while for with without from into onto upon about above below over under between among through during before after since until ' +
    'to of in on at by as is are was were be been being have has had do does did will would shall should can could may might must ' +
    'we you your our their they them he she his her its it this that these those who whom whose which what where why how all any both each few more most other some such no nor not only own same so than too very just also ' +
    'role position job candidate applicant team work working experience years year strong ability skills skill knowledge understanding excellent good great must preferred required requirements responsibilities duties qualifications ' +
    'company organization business environment opportunity looking seeking join ideal strong highly motivated detail oriented fast paced dynamic collaborative ' +
    'degree bachelor master phd graduate student university college full time part remote hybrid onsite salary benefits apply application submit resume cv cover letter ' +
    'using used use based well etc including include includes related relevant strong proven track record demonstrate demonstrated'
  ).split(/\s+/));

  function normalizeText(s) {
    return String(s || '').toLowerCase().replace(/[^a-z0-9+#.\-\/\s]/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function extractJdKeywords(jdRaw) {
    const raw = String(jdRaw || '');
    const freq = new Map();
    const displayMap = new Map();

    // Preserve known multi-word phrases & technical tokens (R, C++, C#, SQL, GIS, ANOVA, RCBD, PCR, Excel, Power BI, etc.)
    const SPECIAL_PHRASES = [
      'data analysis', 'statistical analysis', 'experimental design', 'field trials', 'project management',
      'machine learning', 'deep learning', 'data visualization', 'quality assurance', 'quality control',
      'supply chain', 'plant breeding', 'crop physiology', 'molecular biology', 'soil science', 'plant pathology',
      'greenhouse', 'phenotyping', 'genomics', 'bioinformatics', 'tissue culture', 'agronomy', 'agritech',
      'sustainable agriculture', 'climate smart', 'microsoft excel', 'power bi', 'google sheets',
      'public speaking', 'technical writing', 'scientific writing', 'manuscript preparation', 'literature review',
      'customer service', 'digital marketing', 'graphic design', 'ui ux', 'web development', 'full stack',
      'front end', 'back end', 'rest api', 'version control', 'problem solving', 'time management',
      'critical thinking', 'team leadership', 'cross functional', 'stakeholder management', 'budget management',
      'financial modeling', 'market research', 'business analysis', 'data entry', 'report writing'
    ];
    const low = raw.toLowerCase();
    SPECIAL_PHRASES.forEach((ph) => {
      const re = new RegExp('\\b' + ph.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\b', 'gi');
      const m = low.match(re);
      if (m && m.length) {
        freq.set(ph, (freq.get(ph) || 0) + m.length * 3);
        displayMap.set(ph, ph.replace(/\b\w/g, (c) => c.toUpperCase()));
      }
    });

    // Extract single tokens & technical acronyms (e.g. R, SQL, GIS, SPSS, Python, React, Laravel, AWS, ELISA, PCR)
    const SHORT_TECH = new Set(['r', 'c', 'c++', 'c#', 'go', 'js', 'ts', 'ai', 'ml', 'ui', 'ux', 'qa', 'hr', 'pr', 'bi', 'gis', 'sql', 'css', 'aws', 'gcp', 'api', 'pcr', 'dna', 'rna', 'seo', 'sem', 'erp', 'crm', 'kpi', 'gmp', 'iso', 'phd', 'msc', 'mba']);
    const tokens = raw.match(/[A-Za-z][A-Za-z0-9+#.\-/]{0,28}/g) || [];
    tokens.forEach((tok) => {
      const cleaned = tok.replace(/^[.\-/]+|[.\-/]+$/g, '');
      const lc = cleaned.toLowerCase();
      if (!lc || STOP.has(lc)) return;
      if (lc.length < 3 && !SHORT_TECH.has(lc)) return;
      if (/^\d+$/.test(lc)) return;
      // Give slight boost to capitalized / acronym terms (e.g. SPSS, Python, RCBD, ANOVA, Excel)
      const isAcronym = /^[A-Z]{2,7}$/.test(cleaned) || /[+#]/.test(cleaned);
      const weight = isAcronym ? 2.2 : 1;
      freq.set(lc, (freq.get(lc) || 0) + weight);
      if (!displayMap.has(lc) || isAcronym) {
        displayMap.set(lc, isAcronym ? cleaned : cleaned.charAt(0).toUpperCase() + cleaned.slice(1).toLowerCase());
      }
    });

    // Deduplicate words already covered by matched multi-word phrases
    const sorted = Array.from(freq.entries())
      .sort((a, b) => b[1] - a[1])
      .map(([k]) => k);

    const chosen = [];
    for (const k of sorted) {
      if (chosen.length >= 28) break;
      if (!k.includes(' ') && chosen.some((p) => p.includes(' ') && p.split(' ').includes(k))) continue;
      chosen.push(k);
    }
    return chosen.map((k) => ({ key: k, label: displayMap.get(k) || k }));
  }

  function cvCorpusText() {
    if (typeof collectData !== 'function') return '';
    const d = collectData();
    const parts = [
      d.fullName, d.headline, d.objective, d.targetRole, d.shortBio, d.itSkills,
      ...(d.education || []).map((e) => [e.degree, e.institution, e.result].join(' ')),
      ...(d.training || []).map((t) => t.text),
      ...(d.skills || []).map((s) => s.text),
      ...(d.experience || []).map((x) => [x.position, x.company, x.description].join(' ')),
      ...(d.languages || []).map((l) => l.language),
      ...(d.activities || []).map((a) => a.text),
      ...(d.custom || []).map((c) => [c.title, c.content].join(' '))
    ];
    return ' ' + normalizeText(parts.join(' ')) + ' ';
  }

  function keywordPresent(corpus, key) {
    const escaped = key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp('(^|[\\s,/()\\-])' + escaped + '(s|es|ed|ing)?($|[\\s,/()\\-])', 'i');
    return re.test(corpus);
  }

  const jmDlg = $('jobMatchDialog');
  $('jobMatchBtn')?.addEventListener('click', () => {
    if (!jmDlg) return;
    jmDlg.showModal();
    $('jmInput')?.focus();
  });
  $('jmClose')?.addEventListener('click', () => jmDlg?.close());
  jmDlg?.addEventListener('click', (e) => { if (e.target === jmDlg) jmDlg.close(); });

  function runJobMatch() {
    const raw = ($('jmInput')?.value || '').trim();
    if (raw.length < 25) {
      toast('Paste at least a few lines of a job description first.');
      return;
    }
    const keywords = extractJdKeywords(raw);
    if (!keywords.length) {
      toast('No distinct keywords found — try pasting the Requirements section.');
      return;
    }
    const corpus = cvCorpusText();
    const hits = [], misses = [];
    keywords.forEach((kw) => (keywordPresent(corpus, kw.key) ? hits : misses).push(kw));

    const pct = Math.round((hits.length / keywords.length) * 100);
    const resWrap = $('jmResults');
    if (resWrap) resWrap.hidden = false;
    $('jmPct').textContent = pct + '%';
    $('jmRing').style.setProperty('--pct', String(pct));
    $('jmRing').dataset.level = pct >= 70 ? 'good' : (pct >= 45 ? 'mid' : 'low');
    $('jmVerdict').textContent = pct >= 75
      ? 'Strong ATS alignment — ready to apply'
      : (pct >= 50 ? 'Moderate match — weave in a few missing terms you know' : 'Low match — tailor your Summary, Skills & Experience bullets');
    $('jmMeta').textContent = `${keywords.length} key terms extracted locally`;
    $('jmHitCount').textContent = String(hits.length);
    $('jmMissCount').textContent = String(misses.length);

    $('jmHitChips').innerHTML = hits.length
      ? hits.map((k) => `<span class="jm-chip hit">✓ ${escHtml(k.label)}</span>`).join('')
      : '<span class="hint">None matched yet.</span>';

    $('jmMissChips').innerHTML = misses.length
      ? misses.map((k) => `<button type="button" class="jm-chip miss" data-add-kw="${escHtml(k.label)}" title="Click to add to your Skills section">+ ${escHtml(k.label)}</button>`).join('')
      : '<span class="hint">Every extracted keyword is already in your CV!</span>';
  }

  $('jmAnalyzeBtn')?.addEventListener('click', runJobMatch);
  $('jmClearBtn')?.addEventListener('click', () => {
    if ($('jmInput')) $('jmInput').value = '';
    if ($('jmResults')) $('jmResults').hidden = true;
    if ($('jmMeta')) $('jmMeta').textContent = '';
  });

  // 1-click inject missing keyword into Skills list + re-score live!
  $('jmMissChips')?.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-add-kw]');
    if (!btn || typeof addEntry !== 'function') return;
    const kw = btn.dataset.addKw;
    // Reuse an empty skill slot if one exists, otherwise append a new skill entry
    const existingEmpty = Array.from(document.querySelectorAll('#skillsList .entry')).find((row) => {
      const inp = row.querySelector('[data-k="text"]');
      return inp && !inp.value.trim();
    });
    if (existingEmpty) {
      existingEmpty.querySelector('[data-k="text"]').value = kw;
      if (typeof schedulePreviewUpdate === 'function') schedulePreviewUpdate();
      if (typeof scheduleDraftSave === 'function') scheduleDraftSave();
      if (typeof updateEmptyCollapse === 'function') updateEmptyCollapse();
    } else {
      addEntry('skills', { text: kw, level: '' });
    }
    toast(`Added “${kw}” to Skills`);
    runJobMatch();
  });

  /* =========================================================
     2. COVER LETTER & APPLICATION EMAIL COMPANION (+ .docx EXPORT)
     ========================================================= */
  const clDlg = $('coverLetterDialog');
  $('coverLetterBtn')?.addEventListener('click', () => {
    if (!clDlg) return;
    const d = typeof collectData === 'function' ? collectData() : {};
    if ($('clRole') && !$('clRole').value.trim()) {
      $('clRole').value = d.targetRole || d.headline || '';
    }
    if ($('clBody') && !$('clBody').value.trim()) {
      draftCoverLetter();
    }
    clDlg.showModal();
  });
  $('clClose')?.addEventListener('click', () => clDlg?.close());
  clDlg?.addEventListener('click', (e) => { if (e.target === clDlg) clDlg.close(); });

  function draftCoverLetter() {
    const d = typeof collectData === 'function' ? collectData() : {};
    const name = d.fullName || '[Your Full Name]';
    const role = ($('clRole')?.value || '').trim() || d.targetRole || '[Target Position / Program]';
    const org = ($('clOrg')?.value || '').trim() || '[Organization / University]';
    const recipient = ($('clRecipient')?.value || '').trim() || 'Hiring Committee';
    const tone = $('clTone')?.value || 'professional';
    const hook = ($('clHook')?.value || '').trim();

    const today = new Date().toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' });
    const eduTop = (d.education || []).find((e) => e.degree || e.institution);
    const expTop = (d.experience || []).find((x) => x.position || x.company);
    const skillList = [
      ...(d.skills || []).map((s) => s.text).filter(Boolean),
      ...(d.itSkills || '').split('\n').map((s) => s.trim()).filter(Boolean)
    ].slice(0, 5);

    const eduPhrase = eduTop
      ? `${eduTop.degree || 'my academic training'}${eduTop.institution ? ' at ' + eduTop.institution : ''}${eduTop.result ? ' (' + eduTop.result + ')' : ''}`
      : 'my academic and hands-on training';
    const expPhrase = expTop
      ? `Most recently, as ${expTop.position || 'a team contributor'}${expTop.company ? ' at ' + expTop.company : ''}, I applied structured problem-solving to deliver measurable outcomes.`
      : 'Through hands-on projects and fieldwork, I have built a disciplined approach to execution, documentation, and teamwork.';
    const skillsPhrase = skillList.length
      ? `My core toolkit includes ${skillList.join(', ')}.`
      : 'I bring strong analytical, technical, and communication capabilities aligned with this role.';

    let p1, p2, p3, signOff;
    if (tone === 'academic') {
      p1 = `I am writing to express my strong interest in the ${role} opportunity at ${org}. With a background in ${eduPhrase}, I am eager to contribute rigorous experimentation, clean data analysis, and reliable execution to your group.`;
      p2 = `${expPhrase} ${skillsPhrase}${hook ? ' ' + hook + '.' : ''}`;
      p3 = `I would welcome the opportunity to discuss how my research training and motivation align with your upcoming projects at ${org}. Thank you for your time and consideration; my curriculum vitae is attached for your review.`;
      signOff = 'Sincerely,';
    } else if (tone === 'concise') {
      p1 = `I’m applying for the ${role} role at ${org}. Backed by ${eduPhrase}, I focus on turning complex tasks into clear, dependable results.`;
      p2 = `${expPhrase} ${skillsPhrase}${hook ? ' ' + hook + '.' : ''}`;
      p3 = `I’d love to connect for a brief conversation on how I can add immediate value to ${org}. Thank you for reviewing my attached CV.`;
      signOff = 'Best regards,';
    } else {
      p1 = `I am writing to apply for the position of ${role} at ${org}. Combining ${eduPhrase} with practical execution, I am confident in my ability to make an immediate, dependable contribution to your team.`;
      p2 = `${expPhrase} ${skillsPhrase}${hook ? ' ' + hook + '.' : ''}`;
      p3 = `I have enclosed my CV detailing my qualifications and achievements, and I would appreciate the opportunity to discuss how my skills fit the goals of ${org}. Thank you for your consideration.`;
      signOff = 'Yours sincerely,';
    }

    const letter = [
      today,
      '',
      `To: ${recipient}`,
      org,
      '',
      `Subject: Application for ${role}`,
      '',
      `Dear ${recipient},`,
      '',
      p1,
      '',
      p2,
      '',
      p3,
      '',
      signOff,
      name,
      [d.mobile, d.email].filter(Boolean).join(' · ')
    ].join('\n');

    const email = [
      `Subject: Application for ${role} — ${name}`,
      '',
      `Dear ${recipient},`,
      '',
      `Please find attached my CV and cover letter for the ${role} opportunity at ${org}. ${skillsPhrase} I would welcome the chance to discuss how I can contribute to your team.`,
      '',
      `${signOff}`,
      name,
      [d.mobile, d.email].filter(Boolean).join(' · ')
    ].join('\n');

    if ($('clBody')) $('clBody').value = letter;
    if ($('clEmailBody')) $('clEmailBody').value = email;
  }

  $('clGenerateBtn')?.addEventListener('click', () => {
    draftCoverLetter();
    toast('Cover letter & email drafted from your CV');
  });
  $('clCopyLetterBtn')?.addEventListener('click', () => copyStr($('clBody')?.value.trim(), 'Cover letter copied'));
  $('clCopyEmailBtn')?.addEventListener('click', () => copyStr($('clEmailBody')?.value.trim(), 'Application email copied'));

  $('clPrintBtn')?.addEventListener('click', () => {
    const body = ($('clBody')?.value || '').trim();
    if (!body) { toast('Draft a cover letter first.'); return; }
    const d = typeof collectData === 'function' ? collectData() : {};
    const fmt = d.formatting || {};
    const font = fmt.fontFamily || 'Calibri';
    const color = fmt.accentColor || '#1c4532';
    const win = window.open('', '_blank', 'width=820,height=960');
    if (!win) { toast('Allow pop-ups to print the cover letter, or use Save .docx.'); return; }
    const paras = body.split(/\n{2,}/).map((p) => `<p style="margin:0 0 12px;white-space:pre-line;">${escHtml(p)}</p>`).join('');
    win.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>Cover Letter — ${escHtml(d.fullName || 'CV')}</title>
<style>@page{size:A4;margin:25mm;}body{font-family:'${font}',sans-serif;font-size:11pt;line-height:1.5;color:#111;margin:0;padding:0;}
.hdr{border-bottom:2px solid ${color};padding-bottom:8px;margin-bottom:20px;}.hdr h1{margin:0;font-size:18pt;color:${color};}.hdr div{font-size:9.5pt;color:#444;margin-top:3px;}</style></head>
<body><div class="hdr"><h1>${escHtml(d.fullName || '')}</h1><div>${escHtml([d.headline, d.address, d.mobile, d.email].filter(Boolean).join(' · '))}</div></div>${paras}
${d.includeSignature && d.signature ? `<img src="${d.signature}" style="width:120px;height:46px;object-fit:contain;margin-top:8px;">` : ''}
</body></html>`);
    win.document.close();
    setTimeout(() => { win.focus(); win.print(); }, 180);
  });

  $('clDocxBtn')?.addEventListener('click', async () => {
    const body = ($('clBody')?.value || '').trim();
    if (!body) { toast('Draft a cover letter first.'); return; }
    try {
      if (window.loadDocxLib) await window.loadDocxLib();
      const DX = window.docx;
      if (!DX) throw new Error('Word library unavailable');
      const d = typeof collectData === 'function' ? collectData() : {};
      const fmt = d.formatting || {};
      const font = fmt.fontFamily || 'Calibri';
      const color = (fmt.accentColor || '#1c4532').replace('#', '').toUpperCase();
      const children = [];

      if (d.fullName) {
        children.push(new DX.Paragraph({
          spacing: { after: 40 },
          children: [new DX.TextRun({ text: d.fullName, bold: true, size: 30, color, font })]
        }));
      }
      const contactLine = [d.headline, d.address, d.mobile, d.email].filter(Boolean).join('  ·  ');
      if (contactLine) {
        children.push(new DX.Paragraph({
          spacing: { after: 220 },
          border: { bottom: { style: DX.BorderStyle.SINGLE, size: 6, color, space: 4 } },
          children: [new DX.TextRun({ text: contactLine, size: 19, color: '444444', font })]
        }));
      }

      body.split(/\n{2,}/).forEach((block) => {
        const lines = block.split('\n');
        const runs = [];
        lines.forEach((ln, idx) => {
          if (idx > 0) runs.push(new DX.TextRun({ break: 1 }));
          runs.push(new DX.TextRun({
            text: ln,
            size: 22,
            bold: /^Subject:/i.test(ln),
            font
          }));
        });
        children.push(new DX.Paragraph({ spacing: { after: 140 }, children: runs }));
      });

      const doc = new DX.Document({
        sections: [{
          properties: {
            page: {
              size: { width: 11906, height: 16838 },
              margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 }
            }
          },
          children
        }]
      });
      const blob = await DX.Packer.toBlob(doc);
      const base = (d.fullName || 'Cover_Letter').trim().replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '');
      const fname = (base || 'Cover_Letter') + '_Cover_Letter.docx';
      if (typeof triggerSaveAs === 'function') await triggerSaveAs(blob, fname);
      else {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a'); a.href = url; a.download = fname; a.click();
        setTimeout(() => URL.revokeObjectURL(url), 4000);
      }
      toast('Saved ' + fname);
    } catch (err) {
      console.error(err);
      toast('Could not generate Word cover letter.');
    }
  });

  /* =========================================================
     3. ACTION VERBS & MEASURABLE IMPACT BANK
     ========================================================= */
  const VERB_GROUPS = {
    'Research & Data': ['Analyzed', 'Evaluated', 'Quantified', 'Designed', 'Screened', 'Validated', 'Modeled', 'Synthesized', 'Measured', 'Documented', 'Authored', 'Published'],
    'Leadership & Delivery': ['Led', 'Coordinated', 'Spearheaded', 'Supervised', 'Directed', 'Managed', 'Delivered', 'Established', 'Organized', 'Facilitated', 'Initiated', 'Oversaw'],
    'Technical & Lab': ['Developed', 'Engineered', 'Automated', 'Implemented', 'Optimized', 'Configured', 'Calibrated', 'Tested', 'Built', 'Streamlined', 'Integrated', 'Maintained'],
    'Teaching & Comms': ['Mentored', 'Trained', 'Presented', 'Authored', 'Advised', 'Collaborated', 'Negotiated', 'Prepared', 'Instructed', 'Briefed', 'Consulted', 'Translated']
  };
  const IMPACT_FORMULAS = [
    'Analyzed [N] samples/records using [R/Python/Excel], identifying [key finding] with [X]% accuracy.',
    'Designed and executed [trial/project] across [N] replicates, improving [outcome] by [X]%.',
    'Streamlined [workflow/reporting] for [team/lab], cutting turnaround time from [A] to [B].',
    'Led a [N]-member team to deliver [deliverable] ahead of schedule across [N] milestones.',
    'Authored [report/manuscript/SOP] adopted by [department/group] to standardize [process].'
  ];

  const vbDlg = $('verbsDialog');
  let activeVerbTab = Object.keys(VERB_GROUPS)[0];

  function insertOrCopy(text) {
    if (lastEditable && document.body.contains(lastEditable)) {
      const start = lastEditable.selectionStart ?? lastEditable.value.length;
      const end = lastEditable.selectionEnd ?? lastEditable.value.length;
      const before = lastEditable.value.slice(0, start);
      const pad = before && !/[\s\n]$/.test(before) ? ' ' : '';
      const val = before + pad + text + (text.length < 20 ? ' ' : '') + lastEditable.value.slice(end);
      lastEditable.value = val;
      lastEditable.dispatchEvent(new Event('input', { bubbles: true }));
      vbDlg?.close();
      lastEditable.focus();
      toast('Inserted into your active field');
    } else {
      copyStr(text, 'Copied: ' + text.slice(0, 36));
    }
  }

  function renderVerbs() {
    const tabs = $('vbTabs'), grid = $('vbGrid'), forms = $('vbFormulas');
    if (!tabs || !grid || !forms) return;
    tabs.innerHTML = Object.keys(VERB_GROUPS).map((g) =>
      `<button type="button" class="vb-tab${g === activeVerbTab ? ' is-active' : ''}" data-vg="${escHtml(g)}" role="tab" aria-selected="${g === activeVerbTab}">${escHtml(g)}</button>`
    ).join('');
    grid.innerHTML = (VERB_GROUPS[activeVerbTab] || []).map((v) =>
      `<button type="button" class="vb-chip" data-insert="${escHtml(v)}">${escHtml(v)}</button>`
    ).join('');
    forms.innerHTML = IMPACT_FORMULAS.map((f) =>
      `<button type="button" class="vb-formula" data-insert="${escHtml(f)}">${escHtml(f)}</button>`
    ).join('');
  }

  $('verbsBtn')?.addEventListener('click', () => {
    renderVerbs();
    vbDlg?.showModal();
  });
  $('vbClose')?.addEventListener('click', () => vbDlg?.close());
  vbDlg?.addEventListener('click', (e) => { if (e.target === vbDlg) vbDlg.close(); });
  $('vbTabs')?.addEventListener('click', (e) => {
    const b = e.target.closest('[data-vg]');
    if (!b) return;
    activeVerbTab = b.dataset.vg;
    renderVerbs();
  });
  vbDlg?.addEventListener('click', (e) => {
    const b = e.target.closest('[data-insert]');
    if (b) insertOrCopy(b.dataset.insert);
  });

  /* =========================================================
     4. ONE-CLICK "FIT TO 1 PAGE" AUTO-TUNER
     ========================================================= */
  $('fitOnePageBtn')?.addEventListener('click', () => {
    const page = $('printPage');
    const pSize = $('pageSize')?.value || 'a4';
    const pageH = pSize === 'letter' ? 1056 : 1123;
    const setOpt = (id, val) => {
      const el = $(id);
      if (el && el.value !== val) {
        el.value = val;
        el.dispatchEvent(new Event('change', { bubbles: true }));
      }
    };
    const steps = [
      () => setOpt('headerLayout', 'compact'),
      () => setOpt('pageMargin', 'half'),
      () => setOpt('paraSpace', 'tight'),
      () => setOpt('textSize', 'pt10')
    ];
    let changed = 0;
    for (const step of steps) {
      if (typeof renderPreview === 'function') renderPreview();
      if (page && page.scrollHeight <= pageH + 14) break;
      step();
      changed++;
    }
    if (typeof renderPreview === 'function') renderPreview();
    if (page && page.scrollHeight <= pageH + 20) {
      toast(changed ? 'Tuned spacing to fit cleanly on 1 page (Alt+Z to undo)' : 'Already fits on 1 page!');
    } else {
      toast('Applied compact layout — trim a few lines to finish fitting 1 page.');
    }
  });

  /* =========================================================
     5. STANDALONE WEB CV (.html) EXPORT
     ========================================================= */
  $('exportHtmlBtn')?.addEventListener('click', () => {
    if (typeof collectData !== 'function' || typeof buildPrintHTML !== 'function' || typeof buildTheme !== 'function') return;
    const d = collectData();
    const bodyHtml = buildPrintHTML(d);
    const th = buildTheme(d.formatting);
    const pageW = th.pageSizeKey === 'letter' ? '8.5in' : '210mm';
    const mm = th.marginMm || 25.4;
    const title = escHtml(d.fullName || 'Curriculum Vitae');
    const docHtml = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${title} — CV</title>
<style>
  @page { size: ${th.pageSizeKey === 'letter' ? 'letter' : 'A4'}; margin: ${mm}mm; }
  * { box-sizing: border-box; }
  body { margin: 0; padding: 28px 16px; background: #eef1ee; color: #111; }
  .sheet { max-width: ${pageW}; margin: 0 auto; background: #fff; padding: ${mm}mm; border-radius: 6px; box-shadow: 0 12px 34px rgba(0,0,0,.1); }
  @media (max-width: 720px) { body { padding: 12px 8px; } .sheet { padding: 18px 16px; } }
  @media print { body { background: #fff; padding: 0; } .sheet { box-shadow: none; padding: 0; max-width: none; border-radius: 0; } }
</style>
</head>
<body><main class="sheet">${bodyHtml}</main></body>
</html>`;
    const blob = new Blob([docHtml], { type: 'text/html;charset=utf-8' });
    const base = (d.fullName || 'CV').trim().replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = (base || 'CV') + '.html';
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    toast('Downloaded standalone HTML CV');
  });
})();


/* =========================================================
   CV Builder v4 Pro Additions:
   6. Smart Paste / Import Existing CV or LinkedIn Text (offline parser)
   7. Role-Specific Starter Packs (Research, Tech, Corporate, Fresher)
   8. Live Word Count & Optimal Length Indicator
   ========================================================= */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const toast = (m, ms) => { if (typeof showToast === 'function') showToast(m, ms); };

  /* --- 6. Live Word Count & Recruiter Density Badge --- */
  function updateWordBadge() {
    const badge = $('wordBadge');
    const prev = $('livePreview');
    if (!badge || !prev) return;
    const text = (prev.innerText || '').trim();
    if (!text || /Start filling in the form/i.test(text)) {
      badge.textContent = '0 words';
      delete badge.dataset.tone;
      return;
    }
    const words = text.split(/\s+/).filter(Boolean).length;
    badge.textContent = words + ' words';
    if (words >= 220 && words <= 680) badge.dataset.tone = 'good';
    else if (words > 850 || words < 120) badge.dataset.tone = 'warn';
    else delete badge.dataset.tone;
  }
  const prevNode = $('livePreview');
  if (prevNode && 'MutationObserver' in window) {
    new MutationObserver(() => requestAnimationFrame(updateWordBadge))
      .observe(prevNode, { childList: true, subtree: true, characterData: true });
    setTimeout(updateWordBadge, 150);
  }

  /* --- 7. Smart Paste / Import Existing CV or LinkedIn Text --- */
  const itDlg = $('importTextDialog');
  $('importTextBtn')?.addEventListener('click', () => {
    if (!itDlg) return;
    itDlg.showModal();
    $('itInput')?.focus();
  });
  $('itClose')?.addEventListener('click', () => itDlg?.close());
  itDlg?.addEventListener('click', (e) => { if (e.target === itDlg) itDlg.close(); });
  $('itClearBtn')?.addEventListener('click', () => {
    if ($('itInput')) $('itInput').value = '';
    if ($('itStatus')) $('itStatus').textContent = '';
  });

  function parseRawCvText(raw) {
    const lines = raw.replace(/\r/g, '').split('\n').map((l) => l.trim());
    const nonEmpty = lines.filter(Boolean);
    const out = { skills: [], education: [], experience: [] };

    const emailM = raw.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
    if (emailM) out.email = emailM[0];

    const phoneM = raw.match(/(?:\+?\d{1,3}[\s.-]?)?(?:\(?\d{2,4}\)?[\s.-]?)?\d{3,4}[\s.-]?\d{3,5}/);
    if (phoneM && phoneM[0].replace(/\D/g, '').length >= 8) out.mobile = phoneM[0].trim();

    const liM = raw.match(/(?:https?:\/\/)?(?:www\.)?linkedin\.com\/in\/[A-Za-z0-9\-_%]+/i);
    if (liM) out.linkedin = liM[0].replace(/^https?:\/\//i, '');

    const webM = raw.match(/(?:https?:\/\/)?(?:github\.com\/[A-Za-z0-9\-_]+|orcid\.org\/[0-9\-X]+|[a-z0-9\-]+\.(?:pages\.dev|github\.io|vercel\.app|netlify\.app|com|org|me)(?:\/[^\s,)]*)?)/ig) || [];
    const site = webM.find((u) => !/linkedin\.com|gmail\.com|yahoo\.com|outlook\.com/i.test(u));
    if (site) out.portfolio = site.replace(/^https?:\/\//i, '');

    // Guess name & headline from top lines (before email/section headers)
    if (nonEmpty.length) {
      const first = nonEmpty[0];
      if (first.length <= 52 && !/@|http|curriculum vitae|resume/i.test(first)) out.fullName = first;
      else if (nonEmpty[1] && nonEmpty[1].length <= 52 && !/@|http/i.test(nonEmpty[1])) out.fullName = nonEmpty[1];
      const nameIdx = nonEmpty.indexOf(out.fullName);
      if (nameIdx >= 0 && nonEmpty[nameIdx + 1]) {
        const cand = nonEmpty[nameIdx + 1];
        if (cand.length <= 85 && !/@|\+\d|address:|mobile:|phone:|summary|objective|education|experience/i.test(cand)) {
          out.headline = cand;
        }
      }
    }

    // Split into rough sections by heading lines
    const secMap = {};
    let curSec = 'top';
    const HEAD_PATTERNS = [
      ['summary', /^(summary|profile|about|career objective|objective|personal statement|research interests?)$/i],
      ['experience', /^(experience|work experience|professional experience|employment|academic experience|internships?)$/i],
      ['education', /^(education|academic background|education and training|qualifications?)$/i],
      ['skills', /^(skills|core skills|special skills|technical skills|it skills|key skills|competencies|tools)$/i]
    ];
    for (const ln of lines) {
      if (!ln) continue;
      const cleanH = ln.replace(/[:\-–—•]+$/g, '').trim();
      let matched = null;
      if (cleanH.length <= 36) {
        for (const [k, re] of HEAD_PATTERNS) {
          if (re.test(cleanH)) { matched = k; break; }
        }
      }
      if (matched) { curSec = matched; secMap[curSec] = secMap[curSec] || []; }
      else { secMap[curSec] = secMap[curSec] || []; secMap[curSec].push(ln); }
    }

    if (secMap.summary && secMap.summary.length) {
      out.objective = secMap.summary.join(' ').slice(0, 650);
    }
    if (secMap.skills && secMap.skills.length) {
      const rawSk = secMap.skills.join(', ').replace(/[•▪◦–—|]/g, ',');
      out.skills = rawSk.split(/[,;]+/).map((s) => s.trim()).filter((s) => s.length >= 2 && s.length <= 48).slice(0, 14);
    }
    if (secMap.education && secMap.education.length) {
      secMap.education.forEach((ln) => {
        const yr = (ln.match(/\b(19|20)\d{2}(?:\s*[–\-]\s*(?:(19|20)\d{2}|present))?/i) || [''])[0];
        const gpa = (ln.match(/(?:CGPA|GPA|Grade|Result)[:\s]*[0-9.]+(?:\s*\/\s*[0-9.]+)?/i) || [''])[0];
        if (/(B\.?Sc|M\.?Sc|MS\b|MBA|BBA|Ph\.?D|Bachelor|Master|University|College|Institute|School|Diploma|HSC|SSC)/i.test(ln)) {
          const parts = ln.replace(yr, '').replace(gpa, '').split(/[,\-–—|]+/).map((x) => x.trim()).filter(Boolean);
          out.education.push({
            degree: parts[0] || ln.slice(0, 60),
            institution: parts[1] || '',
            result: gpa,
            year: yr
          });
        }
      });
    }
    if (secMap.experience && secMap.experience.length) {
      let curJob = null;
      secMap.experience.forEach((ln) => {
        const isBullet = /^[•\-–—*▪]/.test(ln);
        const yr = (ln.match(/(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)?\s*(?:19|20)\d{2}\s*[–\-]\s*(?:(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)?\s*(?:19|20)\d{2}|Present|Current)/i) || [''])[0];
        if (!isBullet && (yr || !curJob)) {
          if (curJob) out.experience.push(curJob);
          const cleaned = ln.replace(yr, '').trim().replace(/[,\-–—|]+$/, '').trim();
          const parts = cleaned.split(/\s+at\s+|\s*[|–—]\s*/i).map((x) => x.trim()).filter(Boolean);
          curJob = { position: parts[0] || cleaned, company: parts[1] || '', duration: yr, location: '', description: '' };
        } else if (curJob) {
          const cleanB = ln.replace(/^[•\-–—*▪]\s*/, '').trim();
          curJob.description = curJob.description ? curJob.description + '\n' + cleanB : cleanB;
        }
      });
      if (curJob) out.experience.push(curJob);
    }
    return out;
  }

  $('itApplyBtn')?.addEventListener('click', () => {
    const raw = ($('itInput')?.value || '').trim();
    if (raw.length < 20) { toast('Paste your existing CV or LinkedIn text first.'); return; }
    const onlyEmpty = !!$('itOnlyEmpty')?.checked;
    const p = parseRawCvText(raw);
    let filled = 0;

    const setField = (id, v) => {
      const el = $(id);
      if (!el || !v) return;
      if (onlyEmpty && el.value.trim()) return;
      el.value = v;
      filled++;
    };
    setField('fullName', p.fullName);
    setField('headline', p.headline);
    setField('email', p.email);
    setField('mobile', p.mobile);
    setField('linkedin', p.linkedin);
    setField('portfolio', p.portfolio);
    setField('objective', p.objective);

    if (p.skills.length && typeof addEntry === 'function') {
      const existing = Array.from(document.querySelectorAll('#skillsList [data-k="text"]')).filter((i) => i.value.trim());
      if (!onlyEmpty || existing.length === 0) {
        if (typeof clearList === 'function') clearList('skills');
        p.skills.forEach((s) => addEntry('skills', { text: s, level: '' }));
        filled++;
      }
    }
    if (p.education.length && typeof addEntry === 'function') {
      const existing = Array.from(document.querySelectorAll('#educationList [data-k="degree"]')).filter((i) => i.value.trim());
      if (!onlyEmpty || existing.length === 0) {
        if (typeof clearList === 'function') clearList('education');
        p.education.slice(0, 4).forEach((e) => addEntry('education', e));
        filled++;
      }
    }
    if (p.experience.length && typeof addEntry === 'function') {
      const existing = Array.from(document.querySelectorAll('#experienceList [data-k="position"]')).filter((i) => i.value.trim());
      if (!onlyEmpty || existing.length === 0) {
        if (typeof clearList === 'function') clearList('experience');
        p.experience.slice(0, 4).forEach((x) => addEntry('experience', x));
        filled++;
      }
    }

    if (typeof schedulePreviewUpdate === 'function') schedulePreviewUpdate();
    if (typeof scheduleDraftSave === 'function') scheduleDraftSave();
    if (typeof updateEmptyCollapse === 'function') updateEmptyCollapse();
    if ($('itStatus')) $('itStatus').textContent = filled ? `Imported ${filled} section(s) cleanly.` : 'All matching fields already had content.';
    if (filled) {
      toast(`Imported ${filled} section(s) from text — review and refine!`);
      itDlg?.close();
    }
  });

  /* --- 8. Role-Specific Starter Packs (intercepts #starterPackBtn to show clean picker) --- */
  const stDlg = $('starterDialog');
  const starterBtn = $('starterPackBtn');
  if (starterBtn && stDlg) {
    starterBtn.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopImmediatePropagation();
      stDlg.showModal();
    }, true);
  }
  $('stClose')?.addEventListener('click', () => stDlg?.close());
  stDlg?.addEventListener('click', (e) => { if (e.target === stDlg) stDlg.close(); });

  const PACKS = {
    research: {
      template: 'academic', docStyle: 'harvard', headerLayout: 'centered', skillsLayout: 'inline',
      headline: 'MS Candidate · Genetics & Plant Breeding',
      objective: 'Research-driven agriculture graduate pursuing an **MS in Genetics & Plant Breeding**, combining multi-environment field trials, phenotypic screening, and statistical modeling in **R and Python** to develop climate-resilient crops.',
      skills: ['Experimental Design (RCBD/CRD)', 'Field Phenotyping', 'ANOVA & Path Analysis', 'MGIDI Selection', 'Greenhouse Trials', 'Manuscript Preparation'],
      itSkills: '**Statistical Computing:** R (agricolae, metan, ggplot2), Python (pandas, scipy)\n**Documentation & GIS:** MS Office, LaTeX, QGIS basics, Git/GitHub',
      exp: {
        position: 'Graduate Research Assistant (MS Thesis)',
        duration: '2024 – Present',
        company: 'Sher-e-Bangla Agricultural University',
        location: 'Dhaka, Bangladesh',
        description: 'Evaluated **36 blackgram genotypes** across **14 agronomic traits** using RCBD field trials.\nPerformed variance components, sequential path analysis, Ward clustering, and **MGIDI** multi-trait selection in R.\nPrepared publication-ready figures and co-authored a multi-environment preprint on Research Square.'
      },
      training: 'Hands-on workshop on Statistical Data Analysis in R and Experimental Design.'
    },
    tech: {
      template: 'professional', docStyle: 'executive', headerLayout: 'compact', skillsLayout: 'inline',
      headline: 'Full-Stack Web Developer · JavaScript & Data Tools',
      objective: 'Detail-oriented developer building fast, reliable **web applications and offline-first PWAs**. Focused on clean architecture, measurable performance gains, and intuitive user interfaces.',
      skills: ['JavaScript (ES2023)', 'HTML5 & Modern CSS', 'React / PWA', 'SQL & REST APIs', 'Git & CI/CD', 'Performance Optimization'],
      itSkills: '**Languages:** JavaScript, TypeScript, Python, SQL\n**Tools & Cloud:** GitHub Actions, Cloudflare Pages, Linux, VS Code',
      exp: {
        position: 'Web Application Developer (Project Lead)',
        duration: '2024 – Present',
        company: 'Independent & Academic Projects',
        location: 'Dhaka, Bangladesh',
        description: 'Built browser-based productivity apps with **zero-backend privacy** and offline PWA caching.\nCut initial page load payload by **45%** via responsive WebP pipelines, lazy module loading, and edge caching.\nDelivered responsive layouts verified across mobile, tablet, and desktop viewports.'
      },
      training: 'Full-Stack Web Development & Cloud Deployment Intensive.'
    },
    corporate: {
      template: 'professional', docStyle: 'classic', headerLayout: 'compact', skillsLayout: 'grid',
      headline: 'Operations & Business Analyst · Process & Reporting',
      objective: 'Analytical professional experienced in **project coordination, KPI reporting, and stakeholder communication**, delivering accurate insights and on-time operational execution.',
      skills: ['Project Coordination', 'Data Reporting', 'Stakeholder Management', 'Process Improvement', 'Budget Tracking', 'Client Communication'],
      itSkills: '**Analytics:** Microsoft Excel (PivotTables, XLOOKUP, Power Query), Power BI\n**Productivity:** MS Word, PowerPoint, Google Workspace',
      exp: {
        position: 'Operations & Project Associate',
        duration: '2024 – 2025',
        company: '[Organization Name]',
        location: 'Dhaka, Bangladesh',
        description: 'Coordinated weekly reporting across **4 cross-functional teams**, reducing turnaround time by **30%**.\nStandardized data entry templates and QA checklists, cutting monthly reconciliation errors.\nPrepared executive summaries and client presentations for senior management.'
      },
      training: 'Corporate Excel Modeling, Business Communication & Project Management.'
    }
  };

  stDlg?.addEventListener('click', (e) => {
    const card = e.target.closest('[data-pack]');
    if (!card) return;
    const key = card.dataset.pack;
    if (key === 'fresher') {
      if (typeof applyStarterPack === 'function') applyStarterPack();
      stDlg.close();
      return;
    }
    const pk = PACKS[key];
    if (!pk || typeof collectData !== 'function') return;
    const d = collectData();

    // Apply visual style & layout preset
    const tplR = document.querySelector(`input[name="template"][value="${pk.template}"]`);
    if (tplR) { tplR.checked = true; if (typeof applyTemplate === 'function') applyTemplate(pk.template); }
    const dsR = document.querySelector(`input[name="docStyle"][value="${pk.docStyle}"]`);
    if (dsR) dsR.checked = true;
    if ($('headerLayout')) $('headerLayout').value = pk.headerLayout;
    if ($('skillsLayout')) $('skillsLayout').value = pk.skillsLayout;

    if (!d.headline && $('headline')) $('headline').value = pk.headline;
    if (!d.objective && $('objective')) $('objective').value = pk.objective;
    if (!d.itSkills && $('itSkills')) $('itSkills').value = pk.itSkills;
    if (!d.skills.length && typeof addEntry === 'function') {
      if (typeof clearList === 'function') clearList('skills');
      pk.skills.forEach((s, i) => addEntry('skills', { text: s, level: i < 3 ? 'Advanced' : 'Intermediate' }));
    }
    if (!d.experience.length && typeof addEntry === 'function') {
      if (typeof clearList === 'function') clearList('experience');
      addEntry('experience', pk.exp);
    }
    if (!d.training.length && typeof addEntry === 'function') {
      if (typeof clearList === 'function') clearList('training');
      addEntry('training', { text: pk.training });
    }
    if (!d.languages.length && typeof addEntry === 'function') {
      if (typeof clearList === 'function') clearList('language');
      addEntry('language', { language: 'Bangla', proficiency: 'Native' });
      addEntry('language', { language: 'English', proficiency: 'Professional working proficiency' });
    }
    if (typeof schedulePreviewUpdate === 'function') schedulePreviewUpdate();
    if (typeof scheduleDraftSave === 'function') scheduleDraftSave();
    if (typeof updateEmptyCollapse === 'function') updateEmptyCollapse();
    stDlg.close();
    toast(`Applied ${card.querySelector('strong').textContent} starter pack!`);
  });
})();


/* =========================================================
   CV Builder v4.1 — Live Thumbnail Accent Sync, Quick Section Chips
   & Inline Rich-Formatting Bar (Bold / Italic / Bullet / Action Verbs)
   ========================================================= */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const toast = (m, ms) => { if (typeof showToast === 'function') showToast(m, ms); };

  /* 1. Sync live accent colour to Document Style Thumbnails (--cv-accent) */
  function syncThumbAccent() {
    const inp = $('accentColor');
    if (inp && inp.value) {
      document.documentElement.style.setProperty('--cv-accent', inp.value);
    }
  }
  $('accentColor')?.addEventListener('input', syncThumbAccent);
  $('accentColor')?.addEventListener('change', syncThumbAccent);
  document.querySelectorAll('input[name="template"]').forEach((r) => {
    r.addEventListener('change', () => setTimeout(syncThumbAccent, 10));
  });
  syncThumbAccent();

  /* 2. Quick-Add Common Custom Sections (+ Publications, + Projects, + Awards, + Certifications) */
  const QUICK_CUSTOMS = {
    'Publications': {
      title: 'Publications',
      format: 'bullets',
      content: 'Author, A., & **Your Name** (2025). Title of paper or preprint. *Journal / Repository*. DOI: 10.xxxx/xxxxx'
    },
    'Key Projects': {
      title: 'Key Projects',
      format: 'bullets',
      content: '**Project Name** — Built/designed [solution] using [tools], achieving [measurable outcome].'
    },
    'Awards & Scholarships': {
      title: 'Awards & Scholarships',
      format: 'bullets',
      content: '**Scholarship / Award Name** (2025) — Recognized by [Institution] for academic / technical excellence.'
    },
    'Certifications': {
      title: 'Certifications',
      format: 'bullets',
      content: '**Certification Title** — Issuing Organization (Year).'
    }
  };
  document.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-quick-custom]');
    if (!btn || typeof addEntry !== 'function') return;
    const key = btn.dataset.quickCustom;
    const preset = QUICK_CUSTOMS[key];
    if (!preset) return;
    const el = addEntry('custom', preset);
    if (el) {
      el.classList.add('is-new');
      const ta = el.querySelector('textarea');
      if (ta) { ta.focus(); ta.select(); }
      toast(`Added “${preset.title}” section — edit with your details`);
    }
  });

  /* 3. Inline Mini Formatting Bar (B / I / Bullet / Verb) for CV textareas */
  let bar = null, activeTa = null;
  function ensureBar() {
    if (bar) return bar;
    bar = document.createElement('div');
    bar.className = 'rich-mini-bar';
    bar.setAttribute('role', 'toolbar');
    bar.setAttribute('aria-label', 'Text formatting');
    bar.hidden = true;
    bar.innerHTML =
      '<button type="button" data-fmt="bold" title="Bold selected text (**text**)"><strong>B</strong></button>' +
      '<button type="button" data-fmt="italic" title="Italic selected text (*text*)"><em>I</em></button>' +
      '<button type="button" data-fmt="bullet" title="Add new bullet line">• Line</button>' +
      '<button type="button" data-fmt="verbs" title="Open Action Verbs &amp; Impact Bank">⚡ Verb</button>';
    bar.addEventListener('mousedown', (e) => e.preventDefault());
    bar.addEventListener('click', (e) => {
      const b = e.target.closest('[data-fmt]');
      if (!b || !activeTa) return;
      const act = b.dataset.fmt;
      if (act === 'verbs') {
        $('verbsBtn')?.click();
        return;
      }
      const start = activeTa.selectionStart ?? activeTa.value.length;
      const end = activeTa.selectionEnd ?? activeTa.value.length;
      const val = activeTa.value;
      const sel = val.slice(start, end);
      if (act === 'bold' || act === 'italic') {
        const wrap = act === 'bold' ? '**' : '*';
        const inner = sel || (act === 'bold' ? 'key metric' : 'emphasis');
        activeTa.value = val.slice(0, start) + wrap + inner + wrap + val.slice(end);
        activeTa.focus();
        activeTa.setSelectionRange(start + wrap.length, start + wrap.length + inner.length);
      } else if (act === 'bullet') {
        const prefix = start > 0 && val[start - 1] !== '\n' ? '\n' : '';
        activeTa.value = val.slice(0, start) + prefix + val.slice(end);
        activeTa.focus();
        const pos = start + prefix.length;
        activeTa.setSelectionRange(pos, pos);
      }
      activeTa.dispatchEvent(new Event('input', { bubbles: true }));
    });
    return bar;
  }

  document.addEventListener('focusin', (e) => {
    const el = e.target;
    if (!el || el.tagName !== 'TEXTAREA' || el.closest('dialog')) return;
    const field = el.closest('.field');
    if (!field) return;
    activeTa = el;
    const tb = ensureBar();
    field.appendChild(tb);
    tb.hidden = false;
  });

  document.addEventListener('focusout', () => {
    if (!bar || !activeTa) return;
    setTimeout(() => {
      const ae = document.activeElement;
      if (ae && (ae === activeTa || bar.contains(ae))) return;
      if (ae && ae.tagName === 'TEXTAREA' && !ae.closest('dialog')) return;
      bar.hidden = true;
    }, 120);
  });
})();
