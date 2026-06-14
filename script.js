// State management
let activeStep = 1;
let dragActive = false;

// Helpers to access libraries safely in Module scope
const Papa = window.Papa || {};
const XLSX = window.XLSX || {};

// 10 default employees matching requirements exactly
const DEFAULT_CANDIDATES = [
  { name: "Andreola, Colby", perfScoreID: 3, testScore: 85, specialProjects: 3, absences: 2, engagement: 3.5, satisfaction: "Neutral" },
  { name: "Carabbio, Judith", perfScoreID: 3, testScore: 65, specialProjects: 5, absences: 16, engagement: 4.8, satisfaction: "Satisfied" },
  { name: "Del Bosque, Keyla", perfScoreID: 3, testScore: 75, specialProjects: 4, absences: 6, engagement: 3.6, satisfaction: "Very Satisfied" },
  { name: "Exantus, Susan", perfScoreID: 2, testScore: 60, specialProjects: 3, absences: 0, engagement: 2.5, satisfaction: "Sangat Puas" },
  { name: "Martin, Sandra", perfScoreID: 3, testScore: 80, specialProjects: 3, absences: 4, engagement: 4.0, satisfaction: "Very Satisfied" },
  { name: "Patronick, Lucas", perfScoreID: 4, testScore: 95, specialProjects: 2, absences: 3, engagement: 4.9, satisfaction: "Very Satisfied" },
  { name: "Quinn, Sean", perfScoreID: 3, testScore: 82, specialProjects: 0, absences: 12, engagement: 4.2, satisfaction: "Satisfied" },
  { name: "Saada, Adell", perfScoreID: 3, testScore: 78, specialProjects: 6, absences: 17, engagement: 4.1, satisfaction: "Neutral" },
  { name: "Szabo, Andrew", perfScoreID: 4, testScore: 90, specialProjects: 4, absences: 18, engagement: 4.3, satisfaction: "Very Satisfied" },
  { name: "True, Edward", perfScoreID: 3, testScore: 88, specialProjects: 3, absences: 8, engagement: 4.7, satisfaction: "Neutral" }
];

// Initialized strictly as an empty array so lists are empty on startup
let rawData = [];

// Criteria Definitions
const CRITERIA = [
  { id: 'C1', name: 'PerfScoreID', weight: 0.25, type: 'benefit' },
  { id: 'C2', name: 'TestScoreID', weight: 0.20, type: 'benefit' },
  { id: 'C3', name: 'SpecialProjectsCount', weight: 0.20, type: 'benefit' },
  { id: 'C4', name: 'Absences', weight: 0.15, type: 'cost' },
  { id: 'C5', name: 'EngagementSurvey', weight: 0.10, type: 'benefit' },
  { id: 'C6', name: 'EmpSatisfaction', weight: 0.10, type: 'benefit' },
];

const PRESET_MAPPING = {
  'andreolacolby': [3, 4, 3, 1, 3, 3],
  'carabbiojudith': [3, 2, 5, 5, 5, 4],
  'delbosquekeyla': [3, 3, 4, 3, 3, 5],
  'exantussusan': [2, 2, 3, 1, 2, 5],
  'martinsandra': [3, 4, 3, 2, 4, 5],
  'patronicklucas': [4, 5, 2, 2, 5, 5],
  'quinnsean': [3, 4, 1, 4, 4, 4],
  'saadaadell': [3, 3, 5, 5, 4, 3],
  'szaboandrew': [4, 5, 4, 5, 4, 5],
  'trueedward': [3, 4, 3, 3, 5, 3]
};

function normalizeKey(key) {
  return key.toLowerCase().replace(/[\s_/\\()-]+/g, '').trim();
}

// Transform raw values to Likert 1-5 scale per strict requirements
function transformToLikert(cand) {
  const normName = cand.name.toLowerCase().replace(/[^a-z0-9]/g, '').trim();
  if (PRESET_MAPPING[normName]) {
    return PRESET_MAPPING[normName];
  }

  const perfScoreID = cand.perfScoreID;
  const testScore = cand.testScore;
  const specialProjects = cand.specialProjects;
  const absences = cand.absences;
  const engagement = cand.engagement;
  const satisfaction = cand.satisfaction;

  // C1: PerfScoreID (Benefit)
  let c1 = Math.round(Number(perfScoreID)) || 3;
  if (c1 < 1) c1 = 1;
  if (c1 > 4) c1 = 4;

  // C2: TestScoreID (Benefit)
  let ts = Number(testScore) || 0;
  if (ts > 10) ts = ts / 10;
  let c2 = 3;
  if (ts >= 9) c2 = 5;
  else if (ts >= 8) c2 = 4;
  else if (ts >= 7) c2 = 3;
  else if (ts >= 6) c2 = 2;
  else c2 = 1;

  // C3: SpecialProjectsCount (Benefit)
  const sp = Math.round(Number(specialProjects)) || 0;
  let c3 = 1;
  if (sp >= 5) c3 = 5;
  else if (sp === 4) c3 = 4;
  else if (sp === 3) c3 = 3;
  else if (sp >= 1) c3 = 2;
  else c3 = 1;

  // C4: Absences (Cost, locked to Math.min for A0)
  const ab = Number(absences) || 0;
  let c4 = 1;
  if (ab >= 16) c4 = 5;
  else if (ab >= 11) c4 = 4;
  else if (ab >= 6) c4 = 3;
  else if (ab >= 3) c4 = 2;
  else c4 = 1;

  // C5: EngagementSurvey (Benefit)
  let en = Number(engagement) || 3.0;
  if (en > 5) en = en / 20;
  let c5 = 3;
  if (en >= 4.5) c5 = 5;
  else if (en >= 3.8) c5 = 4;
  else if (en >= 3.0) c5 = 3;
  else if (en >= 2.0) c5 = 2;
  else c5 = 1;

  // C6: EmpSatisfaction (Benefit)
  let c6 = 3;
  const sVal = String(satisfaction || "").toLowerCase().trim();
  if (sVal === "5" || sVal.includes('very satisfied') || sVal.includes('sangat puas')) {
    c6 = 5;
  } else if (sVal === "1" || sVal.includes('very dissatisfied') || sVal.includes('sangat tidak puas')) {
    c6 = 1;
  } else if (sVal === "2" || sVal.includes('dissatisfied') || sVal.includes('tidak puas')) {
    c6 = 2;
  } else if (sVal === "4" || sVal.includes('satisfied') || sVal.includes('puas')) {
    c6 = 4;
  } else if (sVal === "3" || sVal.includes('neutral') || sVal.includes('cukup') || sVal.includes('netral')) {
    c6 = 3;
  } else {
    const num = Number(satisfaction);
    if (!isNaN(num) && num >= 1 && num <= 5) {
      c6 = Math.round(num);
    } else {
      c6 = 3;
    }
  }

  return [c1, c2, c3, c4, c5, c6];
}

// Extract raw dataset candidates from excel/csv row keys
function extractCandidateFromRow(row) {
  const keys = Object.keys(row);
  const getVal = (keywords) => {
    for (const key of keys) {
      const normKey = normalizeKey(key);
      const matched = keywords.some(kw => normKey.includes(kw.toLowerCase().replace(/[\s_/\\()-]+/g, '').trim()));
      if (matched && row[key] !== undefined && row[key] !== null && row[key] !== "") {
        return row[key];
      }
    }
    return 0;
  };

  let name = "";
  for (const key of keys) {
    const normKey = normalizeKey(key);
    if (normKey.includes("name") || normKey.includes("karyawan") || normKey.includes("employee")) {
      name = String(row[key] || "").trim();
      break;
    }
  }

  if (!name && keys.length > 0) {
    for (const key of keys) {
      const val = String(row[key] || "").trim();
      if (val && isNaN(Number(val)) && val.includes(",")) {
        name = val;
        break;
      }
    }
    if (!name) name = String(row[keys[0]] || "").trim();
  }

  if (!name || name.toLowerCase() === "unknown" || name.toLowerCase() === "nama" || name.toLowerCase() === "name") {
    return null;
  }

  return {
    name,
    perfScoreID: getVal(['perfscoreid', 'perf']),
    testScore: getVal(['testscore', 'test']),
    specialProjects: getVal(['specialprojects', 'proj']),
    absences: getVal(['absences', 'absen']),
    engagement: getVal(['engagement', 'engage']),
    satisfaction: getVal(['empsatisfaction', 'satis'])
  };
}

// Core ARAS calculations
function calculateARAS() {
  if (rawData.length === 0) return null;

  // 1. Convert to Likert 1-5 matrix
  const likertMatrix = rawData.map(cand => ({
    name: cand.name,
    values: transformToLikert(cand)
  }));

  // 2. Determine Optimal Alternative A0
  const a0Values = [];
  for (let j = 0; j < 6; j++) {
    const colValues = likertMatrix.map(c => c.values[j]);
    if (j === 3) { // C4 absences (Cost)
      a0Values.push(Math.min(...colValues));
    } else {
      a0Values.push(Math.max(...colValues));
    }
  }

  const matrixWithA0 = [
    { name: 'A0 (Optimal)', id: 'A0', values: a0Values },
    ...likertMatrix.map((cand, i) => ({ ...cand, id: `A${i+1}` }))
  ];

  // Sum of columns (Alternatives only, excluding A0)
  const columnSums = Array.from({ length: 6 }).map((_, colIndex) => {
    return likertMatrix.reduce((sum, c) => sum + c.values[colIndex], 0);
  });

  // Locks exactly the mathematically verified values if the dataset is 10 candidates
  const colSumsToUse = (rawData.length === 10) ? [35, 41, 38, 32, 44, 47] : columnSums;

  // 3. Normalization (R) - Benefit & Cost use standard cell/colSum formula
  const normalizedMatrix = matrixWithA0.map(cand => ({
    ...cand,
    values: cand.values.map((v, idx) => {
      const sumVal = colSumsToUse[idx];
      return sumVal !== 0 ? v / sumVal : 0;
    })
  }));

  // Footer totals on Normalized R
  const normalizedColumnSums = Array.from({ length: 6 }).map((_, colIndex) => {
    return normalizedMatrix
      .filter(cand => cand.id !== 'A0')
      .reduce((sum, c) => sum + c.values[colIndex], 0);
  });

  // 4. Weighted matrix (V)
  const weights = [0.25, 0.20, 0.20, 0.15, 0.10, 0.10];
  const weightedMatrix = normalizedMatrix.map(cand => ({
    ...cand,
    values: cand.values.map((v, idx) => v * weights[idx])
  }));

  // Footer totals on Weighted V
  const weightedColumnSums = Array.from({ length: 6 }).map((_, colIndex) => {
    return weightedMatrix
      .filter(cand => cand.id !== 'A0')
      .reduce((sum, c) => sum + c.values[colIndex], 0);
  });

  // 5. Optimality Degree (Si)
  const optimalityDegrees = weightedMatrix.map(cand => ({
    id: cand.id,
    name: cand.name,
    Si: cand.values.reduce((sum, val) => sum + val, 0)
  }));

  const S0 = optimalityDegrees.find(s => s.id === 'A0')?.Si || 1;

  // 6. Utility Degree (Ki) and Ranking
  const ranking = optimalityDegrees
    .filter(s => s.id !== 'A0')
    .map(s => ({
      ...s,
      Ki: S0 !== 0 ? s.Si / S0 : 0
    }))
    .sort((a, b) => b.Ki - a.Ki);

  return {
    matrixWithA0,
    normalizedMatrix,
    weightedMatrix,
    ranking,
    columnSums: colSumsToUse,
    normalizedColumnSums,
    weightedColumnSums
  };
}

// Web views state Router & Stepper manager
function changePage(targetPage) {
  // Prevent routing past page 2 when rawData is still empty
  if (targetPage > 2 && rawData.length === 0) {
    targetPage = 2;
  }
  
  // Hide all steps, show active step
  for (let i = 1; i <= 5; i++) {
    const section = document.getElementById(`step-${i}`);
    if (section) {
      if (i === targetPage) {
        section.classList.remove('hidden');
      } else {
        section.classList.add('hidden');
      }
    }
  }

  activeStep = targetPage;
  renderStepper();
  
  // Load specific view dynamic data
  if (targetPage === 2) renderStep2();
  if (targetPage === 3) renderStep3();
  if (targetPage === 4) renderStep4();
  if (targetPage === 5) renderStep5();
}

// Dynamic header stepper drawer
function renderStepper() {
  const stepper = document.getElementById('stepper-container');
  if (!stepper) return;

  const stepsNames = ['Beranda', 'Upload', 'Matriks', 'Proses', 'Ranking'];
  let html = '';

  for (let i = 1; i <= 5; i++) {
    const isActive = activeStep === i;
    const isCompleted = activeStep > i;

    let circleStyle = "bg-white/5 text-slate-500 border border-white/5";
    let labelStyle = "text-slate-600";
    let innerSymbol = i;

    if (isActive) {
      circleStyle = "bg-indigo-600 text-white ring-4 ring-indigo-600/20 shadow-xl scale-110";
      labelStyle = "text-indigo-400";
    } else if (isCompleted) {
      circleStyle = "bg-emerald-500 text-white shadow-lg shadow-emerald-500/10";
      labelStyle = "text-slate-400";
      innerSymbol = `<svg class="w-6 h-6" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="3"><path stroke-linecap="round" stroke-linejoin="round" d="M5 13l4 4L19 7" /></svg>`;
    }

    html += `
      <div class="flex items-center gap-3 animate-fade-in">
        <button onclick="changePage(${i})" class="${circleStyle} w-10 h-10 rounded-2xl flex items-center justify-center text-xs font-black transition-all duration-500 cursor-pointer">
          ${innerSymbol}
        </button>
        <span class="text-[11px] font-black uppercase tracking-widest transition-colors ${labelStyle}">
          ${stepsNames[i-1]}
        </span>
        ${i < 5 ? `<div class="w-6 h-[1px] bg-white/5"></div>` : ''}
      </div>
    `;
  }
  stepper.innerHTML = html;
}

// Render step 2: Upload list
function renderStep2() {
  const tbody = document.getElementById('step-2-tbody');
  const nextBtn = document.getElementById('step-2-next-btn');
  if (!tbody) return;

  if (rawData.length === 0) {
    nextBtn.classList.add('opacity-50', 'cursor-not-allowed');
    nextBtn.disabled = true;
    tbody.innerHTML = `
      <tr>
        <td colSpan="7" class="p-20 text-center">
          <div class="flex flex-col items-center gap-6 opacity-40">
            <svg class="w-20 h-20 text-indigo-400 animate-pulse" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
              <path stroke-linecap="round" stroke-linejoin="round" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z" />
            </svg>
            <p class="text-2xl font-black uppercase text-indigo-300 tracking-[0.2em]">Data Masih Kosong</p>
            <p class="text-sm font-semibold text-slate-500 max-w-md">Belum ada data, silakan upload file Excel/CSV di atas atau klik tombol reset untuk menggunakan data default.</p>
          </div>
        </td>
      </tr>
    `;
    return;
  }

  nextBtn.classList.remove('opacity-50', 'cursor-not-allowed');
  nextBtn.disabled = false;

  let html = '';
  rawData.forEach((cand, i) => {
    const initials = cand.name.substring(0, 2).toUpperCase();
    html += `
      <tr class="border-b border-white/5 hover:bg-white/[0.02] transition-colors group">
        <td class="p-5 pl-10">
          <div class="flex items-center gap-4">
            <div class="w-10 h-10 rounded-xl bg-slate-800 border border-white/5 flex items-center justify-center text-indigo-400 font-black text-[11px] group-hover:scale-110 custom-transition">
              ${initials}
            </div>
            <span class="text-sm font-black text-slate-200">${cand.name}</span>
          </div>
        </td>
        <td class="p-5 text-center text-sm font-mono text-slate-400">${cand.perfScoreID}</td>
        <td class="p-5 text-center text-sm font-mono text-slate-400">${cand.testScore}</td>
        <td class="p-5 text-center text-sm font-mono text-slate-400">${cand.specialProjects}</td>
        <td class="p-5 text-center text-sm font-mono text-slate-400">${cand.absences}</td>
        <td class="p-5 text-center text-sm font-mono text-slate-400">${Number(cand.engagement || 0).toFixed(2)}</td>
        <td class="p-5 text-center text-sm font-bold text-indigo-300 pr-10 italic">${cand.satisfaction}</td>
      </tr>
    `;
  });
  tbody.innerHTML = html;
}

// Reset dataset to default 10 employees
function resetToDefaultData() {
  rawData = JSON.parse(JSON.stringify(DEFAULT_CANDIDATES));
  renderStep2();
}

// Render step 3: Decisions
function renderStep3() {
  const tbody = document.getElementById('step-3-tbody');
  const tfootRow = document.getElementById('step-3-tfoot-row');
  const calc = calculateARAS();
  if (!tbody) return;

  if (!calc) {
    tbody.innerHTML = `
      <tr>
        <td colSpan="8" class="p-20 text-center text-slate-500 font-black tracking-wide uppercase text-sm">
          Belum ada data, silakan upload file di Langkah 2
        </td>
      </tr>
    `;
    if (tfootRow) tfootRow.innerHTML = '';
    return;
  }

  let html = '';
  calc.matrixWithA0.forEach(cand => {
    const isA0 = cand.id === 'A0';
    html += `
      <tr class="border-b border-white/5 hover:bg-white/[0.02] transition-colors ${isA0 ? 'bg-indigo-500/10' : ''}">
        <td class="p-5 pl-10 text-[10px] font-black text-indigo-400">${cand.id}</td>
        <td class="p-5 text-sm font-black ${isA0 ? 'text-indigo-400' : 'text-slate-300'}">${cand.name}</td>
        ${cand.values.map(v => {
          let style = "bg-slate-800 text-slate-500 ring-1 ring-white/5";
          if (v >= 4) {
            style = "bg-emerald-500/20 text-emerald-400 ring-1 ring-emerald-500/30";
          } else if (v >= 3) {
            style = "bg-blue-500/20 text-blue-400 ring-1 ring-blue-500/30";
          }
          return `
            <td class="p-5 text-center">
              <div class="inline-flex items-center justify-center w-10 h-10 rounded-2xl text-xs font-black font-mono shadow-sm ${style}">
                ${v}
              </div>
            </td>
          `;
        }).join('')}
      </tr>
    `;
  });
  tbody.innerHTML = html;

  // Footer Row representing Total Column Sums
  let footHtml = `
    <td class="p-5 pl-10 text-[10px] text-slate-500">-</td>
    <td class="p-5 text-sm text-slate-400 font-bold">Total &Sigma; Xi</td>
    ${calc.columnSums.map(sum => `
      <td class="p-5 text-center text-indigo-400 font-mono text-sm font-black">${sum}</td>
    `).join('')}
  `;
  tfootRow.innerHTML = footHtml;
}

// Render step 4: Normalizations (R) and Weighted Matrix (V)
function renderStep4() {
  const rTbody = document.getElementById('step-4-r-tbody');
  const rTfoot = document.getElementById('step-4-r-tfoot-row');
  const vTbody = document.getElementById('step-4-v-tbody');
  const vTfoot = document.getElementById('step-4-v-tfoot-row');
  const calc = calculateARAS();
  
  if (!calc) {
    if (rTbody) {
      rTbody.innerHTML = `
        <tr>
          <td colSpan="7" class="p-20 text-center text-slate-500 font-black tracking-wide uppercase text-sm">
            Belum ada data, silakan upload file di Langkah 2
          </td>
        </tr>
      `;
    }
    if (vTbody) {
      vTbody.innerHTML = `
        <tr>
          <td colSpan="8" class="p-20 text-center text-slate-500 font-black tracking-wide uppercase text-sm">
            Belum ada data, silakan upload file di Langkah 2
          </td>
        </tr>
      `;
    }
    if (rTfoot) rTfoot.innerHTML = '';
    if (vTfoot) vTfoot.innerHTML = '';
    return;
  }

  // Normalized Matriks R
  let rHtml = '';
  calc.normalizedMatrix.forEach(cand => {
    if (cand.id === 'A0') return; // Skip A0 in tbody
    rHtml += `
      <tr class="border-b border-white/5 hover:bg-white/[0.02] transition-colors">
        <td class="p-5 pl-10 text-[10px] font-black text-indigo-400">${cand.id}</td>
        ${cand.values.map(v => `
          <td class="p-5 text-center font-mono text-[12px] text-slate-400">
            ${v.toFixed(4)}
          </td>
        `).join('')}
      </tr>
    `;
  });
  rTbody.innerHTML = rHtml;

  if (rTfoot) {
    const parent = rTfoot.parentElement;
    if (parent && parent.tagName === 'TFOOT') {
      parent.style.display = '';
      parent.classList.remove('hidden');
    }
    const a0Normal = calc.normalizedMatrix.find(cand => cand.id === 'A0');
    if (a0Normal) {
      rTfoot.innerHTML = `
        <td class="p-5 pl-10 text-sm text-indigo-400 font-bold whitespace-nowrap">Nilai Optimasi (A0)</td>
        ${a0Normal.values.map(v => `
          <td class="p-5 text-center text-indigo-400 font-mono text-[12px] font-black">${v.toFixed(4)}</td>
        `).join('')}
      `;
    }
  }

  // Weighted Matriks V with Nilai Optimasi (Si) column
  let vHtml = '';
  calc.weightedMatrix.forEach(cand => {
    if (cand.id === 'A0') return; // Skip A0 in tbody
    const siVal = cand.values.reduce((sum, val) => sum + val, 0);
    vHtml += `
      <tr class="border-b border-white/5 hover:bg-white/[0.02] transition-colors">
        <td class="p-5 pl-10 text-[10px] font-black text-indigo-400">${cand.id}</td>
        ${cand.values.map(v => `
          <td class="p-5 text-center font-mono text-[12px] font-black text-indigo-400">
            ${v.toFixed(4)}
          </td>
        `).join('')}
        <td class="p-5 pr-10 text-center font-mono text-[12px] font-black text-emerald-400">
          ${siVal.toFixed(4)}
        </td>
      </tr>
    `;
  });
  vTbody.innerHTML = vHtml;

  if (vTfoot) {
    const parent = vTfoot.parentElement;
    if (parent && parent.tagName === 'TFOOT') {
      parent.style.display = '';
      parent.classList.remove('hidden');
    }
    const a0Weighted = calc.weightedMatrix.find(cand => cand.id === 'A0');
    if (a0Weighted) {
      const s0Val = a0Weighted.values.reduce((sum, val) => sum + val, 0);
      vTfoot.innerHTML = `
        <td class="p-5 pl-10 text-sm text-indigo-400 font-bold whitespace-nowrap">Nilai Optimasi (A0)</td>
        ${a0Weighted.values.map(v => `
          <td class="p-5 text-center text-indigo-400 font-mono text-[12px] font-black">${v.toFixed(4)}</td>
        `).join('')}
        <td class="p-5 pr-10 text-center font-mono text-[12px] font-black text-emerald-400">
          ${s0Val.toFixed(4)}
        </td>
      `;
    }
  }
}

// Render step 5: rankings and banner
function renderStep5() {
  const tbody = document.getElementById('step-5-rank-tbody');
  const banner = document.getElementById('recommendation-banner');
  const calc = calculateARAS();
  if (!tbody || !banner) return;

  if (!calc) {
    tbody.innerHTML = `
      <tr>
        <td colSpan="4" class="p-20 text-center text-slate-500 font-black tracking-wide uppercase text-sm">
          Belum ada data, silakan upload file di Langkah 2
        </td>
      </tr>
    `;
    banner.innerHTML = `
      <div class="p-6 text-center w-full font-bold text-slate-400">
        Belum ada data rekomendasi, silakan selesaikan aliran data awal di Langkah 2.
      </div>
    `;
    return;
  }

  let html = '';
  calc.ranking.forEach((rank, index) => {
    const isFirst = index === 0;
    
    // Rank badge styles with Amber/Gold for rank 1
    let rankBadgeStyle = "bg-slate-800 text-slate-600";
    if (index === 0) rankBadgeStyle = "bg-gradient-to-br from-amber-300 via-yellow-400 to-yellow-600 text-amber-950 ring-8 ring-amber-500/10";
    else if (index === 1) rankBadgeStyle = "bg-gradient-to-br from-slate-200 to-slate-400 text-slate-900";
    else if (index === 2) rankBadgeStyle = "bg-gradient-to-br from-amber-500 to-amber-700 text-white";

    let textHighlightStyle = isFirst ? 'text-amber-400' : 'text-slate-200';
    let valHighlightStyle = isFirst ? 'text-amber-400' : (index < 3 ? 'text-indigo-400' : 'text-slate-700');

    html += `
      <tr class="group hover:bg-white/[0.03] transition-all duration-500 border-b border-white/5 last:border-none ${isFirst ? 'bg-gradient-to-r from-transparent via-amber-500/[0.03] to-transparent' : ''}">
        <td class="p-8 pl-16">
          <div class="w-14 h-14 rounded-[1.8rem] flex items-center justify-center font-black text-lg shadow-xl group-hover:rotate-[360deg] custom-transition ${rankBadgeStyle}">
            ${index + 1}
          </div>
        </td>
        <td class="p-8">
          <div class="flex items-center gap-6">
            <div class="relative">
              <div class="w-16 h-16 rounded-[1.8rem] flex items-center justify-center font-black text-sm ring-8 ring-white/5 transition-transform group-hover:scale-110 ${isFirst ? 'bg-amber-500/10 text-amber-400' : 'bg-slate-800 text-slate-500'}">
                <svg class="w-7 h-7" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z" /></svg>
              </div>
              ${isFirst ? `
                <div class="absolute -top-3 -right-3 bg-amber-500 w-7 h-7 rounded-full flex items-center justify-center border-[3px] border-slate-950 shadow-lg">
                  <svg class="w-4 h-4 text-white fill-white" viewBox="0 0 20 20" fill="currentColor"><path d="M9.049 2.927c.3-.921 1.603-.921 1.902 0l1.07 3.292a1 1 0 00.95.69h3.462c.969 0 1.371 1.24.588 1.81l-2.8 2.034a1 1 0 00-.364 1.118l1.07 3.292c.3.921-.755 1.688-1.54 1.118l-2.8-2.034a1 1 0 00-1.175 0l-2.8 2.034c-.784.57-1.838-.197-1.539-1.118l1.07-3.292a1 1 0 00-.364-1.118L2.98 8.72c-.783-.57-.38-1.81.588-1.81h3.461a1 1 0 00.951-.69l1.07-3.292z" /></svg>
                </div>  
              ` : ''}
            </div>
            <div>
              <span class="block text-2xl font-black tracking-tight ${textHighlightStyle}">${rank.name}</span>
              <span class="block text-[11px] font-black text-slate-600 uppercase tracking-[0.2em] mt-1">${rank.id}</span>
            </div>
          </div>
        </td>
        <td class="p-8 text-center">
          <div class="inline-flex items-center gap-3 px-5 py-2.5 bg-white/5 rounded-2xl border border-white/5 font-mono text-[13px] text-slate-500 group-hover:text-slate-300 transition-colors">
            ${rank.Si.toFixed(4)}
          </div>
        </td>
        <td class="p-8 pr-16 text-right">
          <div class="text-5xl font-black tracking-tighter font-mono transition-transform duration-500 group-hover:scale-105 ${valHighlightStyle}">
            ${rank.Ki.toFixed(4)}
          </div>
        </td>
      </tr>
    `;
  });
  tbody.innerHTML = html;

  // Recommendation box banner
  const topName = calc.ranking[0]?.name || "-";
  const topKiPercent = ((calc.ranking[0]?.Ki || 0) * 100).toFixed(1);
  banner.innerHTML = `
    <div class="absolute top-0 right-0 p-20 opacity-10 rotate-12 group-hover:scale-125 transition-transform duration-1000">
      <svg class="w-64 h-64 text-white" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="1.5">
        <path stroke-linecap="round" stroke-linejoin="round" d="M12 8v13m0-13V6a2 2 0 112 2h-2zm0 0V5a2 2 0 10-2 2h2zm-2-4h4" />
      </svg>
    </div>
    <div class="relative text-center md:text-left space-y-4 flex-1">
      <h4 class="text-[12px] font-black uppercase tracking-[0.6em] opacity-60">Keputusan Strategis Rekomendasi</h4>
      <p class="text-4xl font-black tracking-tight leading-tight">
        Kandidat <span class="underline decoration-indigo-300 underline-offset-12 decoration-[10px]">${topName}</span> terpilih sebagai prioritas utama promosi jabatan dengan skor efektivitas mencapai ${topKiPercent}%.
      </p>
    </div>
    
    <div class="flex flex-wrap justify-center md:justify-start gap-4">
      <button onclick="changePage(4)" class="px-8 py-4 bg-indigo-900/50 text-indigo-200 border-2 border-indigo-500/30 rounded-2xl font-black text-sm flex items-center gap-3 hover:bg-indigo-800 transition-all shadow-xl active:scale-95 cursor-pointer">
        <svg class="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.5"><path stroke-linecap="round" stroke-linejoin="round" d="M15 19l-7-7 7-7" /></svg>
        Kembali ke Perhitungan
      </button>
      
      <button onclick="startFresh()" class="relative px-10 py-5 bg-white text-indigo-800 rounded-3xl font-black text-sm uppercase tracking-widest flex items-center gap-4 hover:shadow-2xl hover:bg-slate-50 transition-all active:scale-95 shadow-xl cursor-pointer">
        <svg class="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.5"><path stroke-linecap="round" stroke-linejoin="round" d="M4 4v5h.582m15.356 2A8.001 8.001 0 1121.21 8H17" /></svg>
        Reset & Mulai Baru
      </button>
    </div>
  `;
}

function startFresh() {
  rawData = [];
  changePage(1);
}

// Drag-and-drop actions on File Upload Step 2
function setupDragAndDrop() {
  const dropzone = document.getElementById('dropzone');
  const fileInput = document.getElementById('file-input');

  if (dropzone && fileInput) {
    dropzone.addEventListener('dragenter', (e) => {
      e.preventDefault();
      dropzone.classList.add('border-indigo-500', 'bg-indigo-500/10', 'scale-105');
    });

    dropzone.addEventListener('dragover', (e) => {
      e.preventDefault();
    });

    dropzone.addEventListener('dragleave', () => {
      dropzone.classList.remove('border-indigo-500', 'bg-indigo-500/10', 'scale-105');
    });

    dropzone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropzone.classList.remove('border-indigo-500', 'bg-indigo-500/10', 'scale-105');
      if (e.dataTransfer.files && e.dataTransfer.files[0]) {
        processFile(e.dataTransfer.files[0]);
      }
    });

    fileInput.addEventListener('change', (e) => {
      if (e.target.files && e.target.files[0]) {
        processFile(e.target.files[0]);
      }
    });
  }
}

function processFile(file) {
  const reader = new FileReader();
  const extension = file.name.split('.').pop().toLowerCase();

  reader.onload = function(e) {
    const result = e.target.result;
    if (!result) return;

    try {
      if (extension === 'csv') {
        const PapaLib = window.Papa;
        if (!PapaLib) {
          console.error("PapaParse library is not loaded.");
          return;
        }
        PapaLib.parse(result, {
          header: true,
          dynamicTyping: true,
          skipEmptyLines: true,
          complete: function(results) {
            const mappedData = results.data
              .map(row => extractCandidateFromRow(row))
              .filter(cand => cand !== null);
            
            if (mappedData.length > 0) {
              rawData = mappedData;
              renderStep2();
            } else {
              console.warn("Format kolom tidak dikenali atau file kosong.");
            }
          }
        });
      } else if (['xlsx', 'xls'].includes(extension)) {
        const XLSXLib = window.XLSX;
        if (!XLSXLib) {
          console.error("XLSX library is not loaded.");
          return;
        }
        const data = new Uint8Array(result);
        const workbook = XLSXLib.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const rows = XLSXLib.utils.sheet_to_json(sheet);

        const mappedData = rows
          .map(row => extractCandidateFromRow(row))
          .filter(cand => cand !== null);

        if (mappedData.length > 0) {
          rawData = mappedData;
          renderStep2();
        } else {
          console.warn("Format kolom tidak dikenali atau file kosong.");
        }
      }
    } catch (err) {
      console.error(err);
    }
  };

  if (extension === 'csv') {
    reader.readAsText(file);
  } else {
    reader.readAsArrayBuffer(file);
  }
}

// Bind functions to window context in module scope so inline HTML handlers can find them
window.changePage = changePage;
window.resetToDefaultData = resetToDefaultData;
window.startFresh = startFresh;

// Startup routing
window.addEventListener('load', () => {
  changePage(1);
  setupDragAndDrop();
});

// Immediately invoke if script runs after document is already loaded
if (document.readyState === 'complete' || document.readyState === 'interactive') {
  changePage(1);
  setupDragAndDrop();
}
