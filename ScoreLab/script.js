// ---------- Shortcuts ----------
const $ = sel => document.querySelector(sel);
const $$ = sel => Array.from(document.querySelectorAll(sel));

// Normalize mapping code to A-B-1 style; accept "A B 1", "A/B/1", "AB1" (if strict A-Z ranges)
const normalizeCode = c => (c || '')
  .toString()
  .trim()
  .toUpperCase()
  .replace(/\s+/g,'')
  .replace(/[_/\\.]+/g,'-')
  .replace(/-+/g,'-')
  .replace(/^([A-E])([A-Z])([1-5])$/, '$1-$2-$3'); // ABC => A-B-C-like pattern when valid

const HEADERS = {
  participants: {
    code: 'mapping code',
    title: 'project title',
    category: 'category',
    type: 'project type',
    school: 'school name',
    team: 'team members',
    coach: 'teacher/coach'
  },
  judges: {
    code: 'mapping code',
    log: 'logbook',
    app: 'application',
    insp: 'inspiration',
    pres: 'presentation',
    post: 'poster',
    chall: 'challenges',
    res: 'research process',
    vars: 'variables'
  }
};

function keyMatch(obj, key){
  const t = key.toLowerCase();
  for(const k of Object.keys(obj || {})){
    if(k.toLowerCase().includes(t)) return k;
  }
  return null;
}

function readWorkbook(file){
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = e => {
      const wb = XLSX.read(new Uint8Array(e.target.result), {type:'array'});
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json(sheet, {defval: ""});
      resolve(json);
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

function escapeHtml(str){
  return String(str || '')
    .replaceAll('&','&amp;')
    .replaceAll('<','&lt;')
    .replaceAll('>','&gt;')
    .replaceAll('"','&quot;')
    .replaceAll("'","&#039;");
}

function csvEscape(s){
  s = (s==null ? '' : String(s));
  if(/[",\n]/.test(s)) return `"${s.replace(/"/g,'""')}"`;
  return s;
}

// ---------- State ----------
let participantsRaw = [];
let judgesRaw = [];
let projects = []; // computed list
let projectsByCode = new Map();
let validationInfo = { invalidJudgeCodes: [], judgeCodesNoMatch: [], participantCodesNoJudge: [] };

// ---------- Bindings ----------
const participantsFile = $('#participantsFile');
const judgesFile = $('#judgesFile');
const participantsName = $('#participantsName');
const judgesName = $('#judgesName');

participantsFile.addEventListener('change', async (e)=>{
  const f = e.target.files?.[0];
  participantsName.textContent = f ? f.name : 'No file selected';
  if(!f) return;
  participantsRaw = await readWorkbook(f);
  compute();
});

judgesFile.addEventListener('change', async (e)=>{
  const f = e.target.files?.[0];
  judgesName.textContent = f ? f.name : 'No file selected';
  if(!f) return;
  judgesRaw = await readWorkbook(f);
  compute();
});

$('#searchInput').addEventListener('input', render);
$('#filterCategory').addEventListener('change', render);
$('#filterType').addEventListener('change', render);
$('#btnExport').addEventListener('click', exportCSV);
$('#btnReset').addEventListener('click', resetAll);

// Modal
const modal = $('#modal');
$('#modalClose').onclick = () => modal.classList.remove('open');
modal.addEventListener('click', e=>{
  if(e.target === modal) modal.classList.remove('open');
});

// Winners + confetti
$('#btnShowWinners').addEventListener('click', ()=> {
  if(!projects.length){ toast("Upload data first."); return; }
  const top = [...projects].filter(p=>!p.awaiting).sort((a,b)=>b.finalScore-a.finalScore).slice(0,3);
  if(!top.length){ toast("No scored projects yet."); return; }
  doConfetti();
  top.forEach(p=>{
    const row = document.querySelector(`tr[data-code="${p.code}"]`);
    if(row){
      row.style.transition = 'box-shadow .2s ease, transform .2s ease';
      row.style.boxShadow = '0 0 0 2px #ffc10766, 0 10px 22px rgba(0,0,0,.35)';
      row.style.transform = 'scale(1.01)';
      setTimeout(()=>{ row.style.boxShadow = ''; row.style.transform=''; }, 1600);
    }
  });
});

// ---------- Compute / Validate ----------
function compute(){
  projects = [];
  projectsByCode.clear();
  validationInfo = { invalidJudgeCodes: [], judgeCodesNoMatch: [], participantCodesNoJudge: [] };

  // Participants
  const pCols = {
    code: keyMatch(participantsRaw[0]||{}, HEADERS.participants.code) || 'Mapping Code',
    title: keyMatch(participantsRaw[0]||{}, HEADERS.participants.title) || 'Project Title',
    category: keyMatch(participantsRaw[0]||{}, HEADERS.participants.category) || 'Category',
    type: keyMatch(participantsRaw[0]||{}, HEADERS.participants.type) || 'Project Type',
    school: keyMatch(participantsRaw[0]||{}, HEADERS.participants.school) || 'School Name',
    team: keyMatch(participantsRaw[0]||{}, HEADERS.participants.team) || 'Team Members',
    coach: keyMatch(participantsRaw[0]||{}, HEADERS.participants.coach) || 'Teacher/Coach'
  };

  for(const row of participantsRaw){
    const code = normalizeCode(row[pCols.code]);
    if(!code) continue;
    const proj = {
      code,
      title: row[pCols.title] || '',
      category: row[pCols.category] || '',
      type: (row[pCols.type] || '').trim(),
      school: row[pCols.school] || '',
      team: row[pCols.team] || '',
      coach: row[pCols.coach] || '',
      judges: [],
      awaiting: true,
      finalScore: 0,
      averages: {}
    };
    projects.push(proj);
    projectsByCode.set(code, proj);
  }

  // Judges
  if(judgesRaw.length){
    const jCols = {
      code: keyMatch(judgesRaw[0]||{}, HEADERS.judges.code) || 'Mapping Code',
      log: keyMatch(judgesRaw[0]||{}, HEADERS.judges.log) || 'Logbook (0-10)',
      app: keyMatch(judgesRaw[0]||{}, HEADERS.judges.app) || 'Application (0-20)',
      insp: keyMatch(judgesRaw[0]||{}, HEADERS.judges.insp) || 'Inspiration (0-15)',
      pres: keyMatch(judgesRaw[0]||{}, HEADERS.judges.pres) || 'Presentation (0-15)',
      post: keyMatch(judgesRaw[0]||{}, HEADERS.judges.post) || 'Poster (0-15)',
      chall: keyMatch(judgesRaw[0]||{}, HEADERS.judges.chall) || 'Challenges (0-25)',
      res: keyMatch(judgesRaw[0]||{}, HEADERS.judges.res) || 'Research Process (0-25)',
      vars: keyMatch(judgesRaw[0]||{}, HEADERS.judges.vars) || 'Variables (0-25)',
    };

    const seenJudgeCodes = new Set();
    for(const row of judgesRaw){
      const rawCode = row[jCols.code];
      const code = normalizeCode(rawCode);
      if(!code){
        validationInfo.invalidJudgeCodes.push(String(rawCode || '(blank)'));
        continue;
      }
      seenJudgeCodes.add(code);
      const proj = projectsByCode.get(code);
      if(!proj){
        validationInfo.judgeCodesNoMatch.push(code);
        continue;
      }

      const toNum = (v)=> Number(String(v||0).toString().replace(/[^\d.]/g,'')) || 0;
      const scores = {
        Logbook: toNum(row[jCols.log]),
        Application: toNum(row[jCols.app]),
        Inspiration: toNum(row[jCols.insp]),
        Presentation: toNum(row[jCols.pres]),
        Poster: toNum(row[jCols.post]),
        Challenges: toNum(row[jCols.chall]),
        'Research Process': toNum(row[jCols.res]),
        Variables: toNum(row[jCols.vars]),
      };

      let total = scores.Logbook + scores.Application + scores.Inspiration + scores.Presentation + scores.Poster;
      if(/innovation/i.test(proj.type)) total += scores.Challenges;
      if(/discovery/i.test(proj.type)) total += scores['Research Process'];
      if(/experiment/i.test(proj.type)) total += scores.Variables;

      proj.judges.push({ total, scores });
    }

    // participants with no judge codes
    const participantCodes = new Set(projects.map(p=>p.code));
    for(const c of participantCodes){
      if(![...seenJudgeCodes].includes(c)) validationInfo.participantCodesNoJudge.push(c);
    }
  }

  // Finalize scores
  for(const p of projects){
    if(p.judges.length){
      p.awaiting = false;
      p.finalScore = +(p.judges.reduce((sum,j)=>sum+j.total,0)/p.judges.length).toFixed(2);

      // average per criterion
      const acc = {};
      for(const j of p.judges){
        for(const [k,v] of Object.entries(j.scores)){
          acc[k] = (acc[k]||0) + v;
        }
      }
      for(const k of Object.keys(acc)){
        p.averages[k] = +(acc[k]/p.judges.length).toFixed(2);
      }
    }
  }

  render();
}

// ---------- Render ----------
function render(){
  const tbody = $('#tbody');
  tbody.innerHTML = '';

  // trackers
  $('#pillProjects').textContent = `Projects: ${projects.length}`;
  $('#pillJudges').textContent = `Judge Rows: ${judgesRaw.length}`;
  $('#pillAwaiting').textContent = `Awaiting Judging: ${projects.filter(p=>p.awaiting).length}`;

  // validation messages
  const v = $('#validation');
  const msgs = [];
  if(validationInfo.invalidJudgeCodes.length){
    msgs.push(`Invalid judge codes: ${[...new Set(validationInfo.invalidJudgeCodes)].slice(0,6).join(', ')}${validationInfo.invalidJudgeCodes.length>6?'...':''}`);
  }
  if(validationInfo.judgeCodesNoMatch.length){
    msgs.push(`Judge codes with no matching participant: ${[...new Set(validationInfo.judgeCodesNoMatch)].slice(0,6).join(', ')}${validationInfo.judgeCodesNoMatch.length>6?'...':''}`);
  }
  if(validationInfo.participantCodesNoJudge.length){
    msgs.push(`Participants awaiting judging: ${[...new Set(validationInfo.participantCodesNoJudge)].slice(0,6).join(', ')}${validationInfo.participantCodesNoJudge.length>6?'...':''}`);
  }
  v.innerHTML = msgs.length ? msgs.map(m=>`<div class="pill">${escapeHtml(m)}</div>`).join(' ') : '';

  const q = $('#searchInput').value.trim().toLowerCase();
  const cat = $('#filterCategory').value;
  const typ = $('#filterType').value;

  let rows = projects.filter(p=>{
    if(cat && p.category !== cat) return false;
    if(typ && p.type !== typ) return false;
    if(q){
      const hay = `${p.code} ${p.title} ${p.school}`.toLowerCase();
      if(!hay.includes(q)) return false;
    }
    return true;
  });

  // Sort: scored desc, awaiting last
  rows.sort((a,b)=>{
    if(a.awaiting && !b.awaiting) return 1;
    if(!a.awaiting && b.awaiting) return -1;
    return b.finalScore - a.finalScore;
  });

  rows.forEach((p, idx)=>{
    const tr = document.createElement('tr');
    tr.dataset.code = p.code;

    const rank = p.awaiting ? '—' : (idx + 1);
    const rankCls = !p.awaiting && idx === 0 ? 'top1'
                  : !p.awaiting && idx === 1 ? 'top2'
                  : !p.awaiting && idx === 2 ? 'top3' : '';

    tr.innerHTML = `
      <td class="rank ${rankCls}">${!p.awaiting && idx<3 ? ['🥇','🥈','🥉'][idx]+' ' : ''}${rank}</td>
      <td><span class="badge">${p.code}</span></td>
      <td title="${escapeHtml(p.title || '')}">${escapeHtml(p.title || '')}</td>
      <td title="${escapeHtml(p.school || '')}">${escapeHtml(p.school || '')}</td>
      <td>${escapeHtml(p.category || '')}</td>
      <td>${escapeHtml(p.type || '')}</td>
      <td class="score ${rankCls}">${p.awaiting ? '—' : p.finalScore.toFixed(2)}</td>
      <td>${p.awaiting ? '<span class="badge await">Awaiting Judging</span>' : '<span class="badge">Scored</span>'}</td>
    `;

    tr.addEventListener('click', ()=> openDetails(p));
    tbody.appendChild(tr);
  });
}

// ---------- Details ----------
function openDetails(p){
  $('#modalTitle').textContent = p.title || p.code;
  $('#modalSub').textContent = `${p.school} • ${p.category} • ${p.type} • Code: ${p.code}`;

  const avgList = $('#avgList');
  avgList.innerHTML = '';

  const ordered = ['Logbook','Application','Inspiration','Presentation','Poster','Challenges','Research Process','Variables'];
  for(const key of ordered){
    if(p.averages[key] !== undefined){
      avgList.appendChild(lineStat(key, p.averages[key]));
    }
  }

  const jt = $('#judgeTotals');
  jt.innerHTML = '';
  if(!p.judges.length){
    jt.innerHTML = `<div class="muted">No judge scores recorded yet.</div>`;
  } else {
    p.judges.forEach((j,i)=>{
      const div = document.createElement('div');
      div.className = 'pill';
      div.textContent = `Judge ${i+1}: ${j.total.toFixed(2)}`;
      jt.appendChild(div);
    });
  }

  $('#modal').classList.add('open');
}

function lineStat(label, val){
  const wrap = document.createElement('div');
  wrap.style.margin = '6px 0 10px';
  const top = document.createElement('div');
  top.style.display = 'flex';
  top.style.justifyContent = 'space-between';
  top.style.fontSize = '13px';
  top.innerHTML = `<span>${label}</span><strong>${val.toFixed(2)}</strong>`;
  const bar = document.createElement('div');
  bar.style.height = '8px';
  bar.style.borderRadius = '999px';
  bar.style.background = '#0a132f';
  bar.style.border = '1px solid #1f2f66';
  const fill = document.createElement('div');
  fill.style.height = '100%';
  fill.style.width = Math.min(100, (val/25)*100) + '%'; // normalize by 25 cap
  fill.style.borderRadius = '999px';
  fill.style.background = 'linear-gradient(90deg, var(--primary), var(--accent))';
  fill.style.boxShadow = '0 0 12px #00e67633 inset';
  bar.appendChild(fill);
  wrap.appendChild(top);
  wrap.appendChild(bar);
  return wrap;
}

// ---------- Export ----------
function exportCSV(){
  if(!projects.length){ toast("Nothing to export yet."); return; }
  const headers = ['Rank','Mapping Code','Project Title','School','Category','Project Type','Final Score','Status'];
  const rows = [];
  const cat = $('#filterCategory').value;
  const typ = $('#filterType').value;
  const q = $('#searchInput').value.trim().toLowerCase();

  let list = projects.filter(p=>{
    if(cat && p.category !== cat) return false;
    if(typ && p.type !== typ) return false;
    if(q){
      const hay = `${p.code} ${p.title} ${p.school}`.toLowerCase();
      if(!hay.includes(q)) return false;
    }
    return true;
  }).sort((a,b)=>{
    if(a.awaiting && !b.awaiting) return 1;
    if(!a.awaiting && b.awaiting) return -1;
    return b.finalScore - a.finalScore;
  });

  list.forEach((p, idx)=>{
    const rank = p.awaiting ? '' : (idx+1);
    rows.push([
      rank,
      p.code,
      p.title,
      p.school,
      p.category,
      p.type,
      p.awaiting ? '' : p.finalScore.toFixed(2),
      p.awaiting ? 'Awaiting Judging' : 'Scored'
    ]);
  });

  const csv = [headers.join(','), ...rows.map(r=>r.map(csvEscape).join(','))].join('\n');
  const blob = new Blob([csv], {type:'text/csv;charset=utf-8;'});
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `ScoreLab_Leaderboard_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
  setTimeout(()=>URL.revokeObjectURL(url), 5000);
  toast('Exported CSV');
}

// ---------- Reset ----------
function resetAll(){
  participantsRaw = [];
  judgesRaw = [];
  projects = [];
  projectsByCode.clear();
  validationInfo = { invalidJudgeCodes: [], judgeCodesNoMatch: [], participantCodesNoJudge: [] };
  $('#participantsFile').value = '';
  $('#judgesFile').value = '';
  $('#participantsName').textContent = 'No file selected';
  $('#judgesName').textContent = 'No file selected';
  render();
}

// ---------- Confetti ----------
function doConfetti(){
  const box = $('#confetti');
  const canvas = $('#confettiCanvas');
  const ctx = canvas.getContext('2d');
  const w = canvas.width = window.innerWidth;
  const h = canvas.height = window.innerHeight;
  box.classList.add('on');

  const pieces = Array.from({length: 180}).map(()=>({
    x: Math.random()*w,
    y: Math.random()*-h,
    r: 4 + Math.random()*6,
    s: 1 + Math.random()*2,
    a: Math.random()*Math.PI*2
  }));

  let t = 0;
  (function tick(){
    t++;
    ctx.clearRect(0,0,w,h);
    for(const p of pieces){
      p.y += p.s + Math.sin((p.a+t/20))*0.4;
      p.x += Math.cos((p.a+t/40))*0.6;
      if(p.y > h) p.y = -10;
      if(p.x < -10) p.x = w+10;
      ctx.beginPath();
      ctx.arc(p.x, p.y, p.r, 0, Math.PI*2);
      ctx.fillStyle = ['#00E676','#2ea0ff','#ffc107','#7ee2ff','#b0c4ff'][pieces.indexOf(p)%5];
      ctx.fill();
    }
    if(t < 260) requestAnimationFrame(tick);
    else box.classList.remove('on');
  })();
}

// ---------- Toast ----------
function toast(msg){
  const el = $('#toast');
  el.textContent = msg;
  el.classList.add('show');
  setTimeout(()=> el.classList.remove('show'), 1800);
}
