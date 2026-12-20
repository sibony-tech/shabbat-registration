import { initializeApp } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-app.js";
import { getAuth, signInAnonymously } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-auth.js";
import {
  getFirestore, doc, setDoc, updateDoc, deleteDoc,
  collection, onSnapshot, writeBatch
} from "https://www.gstatic.com/firebasejs/11.6.1/firebase-firestore.js";

// =========================================================================
// 1. CONSTANTS & FIREBASE CONFIG
// =========================================================================
const firebaseConfig = {
  apiKey: "AIzaSyCJsSWIYY6PNeNffhG6-91qhuyOS01cGKU",
  authDomain: "shabbat-registration-97caa.firebaseapp.com",
  projectId: "shabbat-registration-97caa",
  storageBucket: "shabbat-registration-97caa.firebasestorage.app",
  messagingSenderId: "PASTE_SENDER_ID",
  appId: "PASTE_APP_ID"
};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

const PINNED_USER_KEY = 'yeshiva_pinned_my_id_v1';
const STUDENT_GATE_KEY = 'yeshiva_gate_verified_v1';
const THEME_KEY = 'yeshiva_theme_v1';
const DEFAULT_SHEET_URL = "https://docs.google.com/spreadsheets/d/1G21qjV4PiWiL-Lc-vfE3X9Bdlo7g0zSP8NMqzEGcz1A/edit?pli=1&gid=311879771#gid=311879771";
const SHIUR_GROUPS = ["שיעור א'", "שיעור ב'", "שיעור ג'", "שיעור ד'", "שיעור ה'+"];

const COUNTER_META = {
  guestsCount: {
    title: 'אורחים',
    tabId: 'אורחים',
    badgeClass: 'bg-amber-500/20 text-amber-400 border border-amber-500/30',
    canPin: false
  },
  shvushimCount: {
    title: 'שבו"שים',
    tabId: 'שבו"שים',
    badgeClass: 'bg-violet-500/20 text-violet-400 border border-violet-500/30',
    canPin: true
  }
};

let settings = {
  parasha: "פרשת השבוע",
  autoParasha: true,
  cycleWeek: 1,
  isClosed: false,
  autoCloseEnabled: true,
  autoCloseDay: 2,
  autoCloseTime: "11:30",
  summaryEmails: [
    { email: "sibony@kiryatmoshe.co.il", label: "מנהל", groupByShiur: true, includePendingNames: true, includeStats: true, includeYesNames: true },
    { email: "yizhak1111@gmail.com", label: "אחראי תורנים", groupByShiur: true, includePendingNames: true, includeStats: false, includeYesNames: true },
    { email: "mitbach1948@gmail.com", label: "מטבח", groupByShiur: false, includePendingNames: false, includeStats: true, includeYesNames: false }
  ],
  excludedFromSummaryIds: [],
  studentGateEnabled: true,
  studentsSheetUrl: DEFAULT_SHEET_URL,
  webhookUrl: "https://script.google.com/macros/s/AKfycbw-84kbSPnVxW95ONBJ1u29ntX0_NEuDYNe7jQJBoHdkUv3k6mqzMGwQAcq24Ri51uk6Q/exec",
  guestsCount: 0,
  shvushimCount: 0
};

let securityCache = { studentCode: "7744", adminPin: "", masterPin: "31200" };
let records = [];
let selectedCategory = "all";
let isAdminAuthenticated = false;
let isMasterAuthenticated = false;
let editingId = null;

const settingsDocRef = () => doc(db, 'config', 'settings');
const securityDocRef = () => doc(db, 'config', 'security');
const recordDocRef = (id) => doc(db, 'records', id);

async function safeFirestoreWrite(action, errorMessage = "שגיאה בשמירה לענן") {
  try {
    return await action();
  } catch (err) {
    console.error(err);
    showToast(errorMessage);
    return null;
  }
}

function getCounterValue(field) {
  return Number(settings[field] || 0);
}

// =========================================================================
// 2. INITIALIZATION & REALTIME LISTENERS
// =========================================================================
async function init() {
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
  await signInAnonymously(auth).catch((err) => console.error(err));

  onSnapshot(securityDocRef(), (snap) => {
    if (snap.exists()) securityCache = { ...securityCache, ...snap.data() };
    checkStudentGate();
    syncSecurityInputsUI();
  });

  onSnapshot(settingsDocRef(), (snap) => {
    if (snap.exists()) {
      settings = { ...settings, ...snap.data() };
    } else {
      setDoc(settingsDocRef(), settings).catch((err) => console.error(err));
    }
    document.getElementById('cloudSyncBadge').classList.remove('hidden');
    checkScheduledAutoClose();
    renderAll();

    if (!document.getElementById('adminModal').classList.contains('hidden') && isAdminAuthenticated) {
      renderCycleButtons();
      renderEmailRecipients();
      const urlInput = document.getElementById('appsScriptUrlInput');
      if (urlInput && document.activeElement !== urlInput) urlInput.value = settings.webhookUrl || '';
      const sheetInput = document.getElementById('studentsSheetUrlInput');
      if (sheetInput && document.activeElement !== sheetInput) sheetInput.value = settings.studentsSheetUrl || DEFAULT_SHEET_URL;
    }
  });

  onSnapshot(collection(db, 'records'), (snapshot) => {
    records = snapshot.docs.map(d => ({ id: d.id, ...d.data() }));
    records.sort((a, b) => (a.order ?? 9999) - (b.order ?? 9999) || a.name.localeCompare(b.name, 'he'));
    renderAll();
  });

  if (settings.autoParasha !== false) updateAutomaticIsraeliParasha();
  setInterval(checkScheduledAutoClose, 30000);
}

// =========================================================================
// 3. EXCEL PASTE & SHIUR NORMALIZATION
// =========================================================================
function normalizeShiurFromExcel(rawShiur) {
  const s = (rawShiur || "").replace(/שיעור/g, "").replace(/['"״׳]/g, "").trim();
  if (!s) return "שיעור א'";
  if (s === "א" || s === "1") return "שיעור א'";
  if (s === "ב" || s === "2") return "שיעור ב'";
  if (s === "ג" || s === "3") return "שיעור ג'";
  if (s === "ד" || s === "4") return "שיעור ד'";
  if (/^[הוזחטי]/.test(s) || s.includes("+") || s.includes("קיבוץ") || Number(s) >= 5) return "שיעור ה'+";
  return "שיעור א'";
}

window.openExcelPasteModal = () => {
  document.getElementById('excelPasteTextarea').value = '';
  document.getElementById('excelPasteModal').classList.remove('hidden');
  setTimeout(() => document.getElementById('excelPasteTextarea').focus(), 100);
};
window.closeExcelPasteModal = () => document.getElementById('excelPasteModal').classList.add('hidden');

window.processExcelPaste = async () => {
  const rawText = document.getElementById('excelPasteTextarea').value.trim();
  const replaceAll = document.getElementById('excelReplaceAllCheckbox').checked;
  if (!rawText) return showToast("לא הודבקו נתונים");

  const parsedStudents = rawText
    .split(/\r?\n/)
    .map(l => l.trim())
    .filter(Boolean)
    .map((line, idx) => {
      const [rawName, rawShiur] = line.includes('\t') ? line.split('\t') : line.split(',');
      const name = (rawName || "").trim();
      if (!name || ["שם", "שם מלא", "תלמיד"].includes(name)) return null;
      return { name, shiur: normalizeShiurFromExcel(rawShiur), order: idx + 1 };
    })
    .filter(Boolean);

  if (!parsedStudents.length) return showToast("לא זוהו שמות תקינים.");

  const ok = await safeFirestoreWrite(async () => {
    const batch = writeBatch(db);
    if (replaceAll) records.forEach(r => batch.delete(recordDocRef(r.id)));
    parsedStudents.forEach((stu, i) => {
      batch.set(recordDocRef(`stu_${Date.now()}_${i + 1}`), {
        name: stu.name, type: 'student', shiur: stu.shiur, status: 'none', note: '', order: stu.order
      });
    });
    await batch.commit();
    return true;
  });

  if (ok) {
    closeExcelPasteModal();
    showToast(`נטענו בהצלחה ${parsedStudents.length} תלמידים לענן! 🎉`);
  }
};

// =========================================================================
// 4. STUDENT GATE & PINNING
// =========================================================================
function checkStudentGate() {
  const overlay = document.getElementById('studentGateOverlay');
  if (!settings.studentGateEnabled || isAdminAuthenticated) return overlay.classList.add('hidden');

  const urlCode = new URLSearchParams(window.location.search).get('code');
  if (urlCode && urlCode === securityCache.studentCode) {
    localStorage.setItem(STUDENT_GATE_KEY, securityCache.studentCode);
    overlay.classList.add('hidden');
    window.history.replaceState({}, document.title, window.location.pathname);
    return;
  }
  overlay.classList.toggle('hidden', localStorage.getItem(STUDENT_GATE_KEY) === securityCache.studentCode);
}

window.submitStudentGateCode = (e) => {
  e.preventDefault();
  const val = document.getElementById('studentGateInput').value.trim();
  if (val === securityCache.studentCode) {
    localStorage.setItem(STUDENT_GATE_KEY, val);
    document.getElementById('studentGateOverlay').classList.add('hidden');
    showToast("הכניסה אושרה!");
  } else {
    document.getElementById('studentGateError').classList.remove('hidden');
  }
};

window.pinAsMe = (id) => {
  localStorage.setItem(PINNED_USER_KEY, id);
  renderAll();
  showToast("הכרטיס שלך הוצמד לראש העמוד!");
};

window.unpinMyCard = () => {
  localStorage.removeItem(PINNED_USER_KEY);
  renderAll();
  showToast("ההצמדה הוסרה");
};

// =========================================================================
// 5. STATUS & COUNTERS
// =========================================================================
const isLocked = () => settings.cycleWeek === 3 || settings.isClosed;

window.setPersonStatus = async (id, newStatus) => {
  if (isLocked() && !isAdminAuthenticated) return showToast("הרישום נעול כעת.");
  const ok = await safeFirestoreWrite(() => updateDoc(recordDocRef(id), { status: newStatus, updatedAt: Date.now() }));
  if (ok) {
    const labels = { yes: 'מגיע ✓', no: 'לא מגיע ✕', pending: 'טרם ענה ?' };
    const person = records.find(r => r.id === id);
    showToast(`${person ? person.name : ''}: עודכן ל-${labels[newStatus]}`);
  }
};

window.adjustCounter = async (field, delta) => {
  if (isLocked() && !isAdminAuthenticated) return showToast("הרישום נעול כעת.");
  const current = getCounterValue(field);
  const next = Math.max(0, current + delta);
  if (next === current) return;
  settings[field] = next;
  renderAll();
  await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { [field]: next }));
};

// =========================================================================
// 6. RENDERING
// =========================================================================
function buildCardHtml(person, isPinnedSection = false) {
  const locked = isLocked() && !isAdminAuthenticated;
  const isMe = localStorage.getItem(PINNED_USER_KEY) === person.id;
  const cardStyle = person.status === 'yes'
    ? 'border-emerald-500/40 bg-emerald-500/5 dark:bg-emerald-950/20'
    : person.status === 'no'
      ? 'border-rose-500/40 bg-rose-500/5 dark:bg-rose-950/20'
      : 'border-slate-200 dark:border-midnight-700 bg-white dark:bg-midnight-800';

  return `
    <div class="rounded-2xl border ${isPinnedSection ? 'border-indigo-500 ring-2 ring-indigo-500/20' : cardStyle} p-4 shadow-sm flex flex-col justify-between gap-3">
      <div class="flex items-start justify-between gap-2">
        <div class="min-w-0">
          <div class="flex items-center gap-2 flex-wrap">
            <h4 class="font-bold text-base truncate">${escapeHtml(person.name)}</h4>
            <span class="text-[11px] font-bold px-2 py-0.5 rounded-md bg-slate-200/80 dark:bg-midnight-700 text-slate-700 dark:text-slate-300">${escapeHtml(person.shiur)}</span>
          </div>
          ${person.note ? `<p class="text-xs text-slate-400 mt-1 truncate">📝 ${escapeHtml(person.note)}</p>` : ''}
        </div>
        <div class="flex items-center gap-1 shrink-0">
          ${!isMe ? `<button onclick="pinAsMe('${person.id}')" title="הצמד ככרטיס שלי" class="text-[11px] font-bold text-slate-400 hover:text-indigo-400 px-2 py-1 rounded-lg bg-slate-100 dark:bg-midnight-700/60">📌 זה אני</button>` : ''}
          ${isAdminAuthenticated ? `<button onclick="openEditModal('${person.id}')" class="text-slate-400 hover:text-indigo-400 p-1.5">✏️</button>` : ''}
        </div>
      </div>
      <div class="grid grid-cols-3 gap-1.5 bg-slate-100 dark:bg-midnight-950/80 p-1 rounded-xl">
        <button onclick="setPersonStatus('${person.id}', 'yes')" ${locked ? 'disabled' : ''} class="py-2 rounded-lg text-xs font-extrabold transition ${person.status === 'yes' ? 'bg-emerald-600 text-white' : 'text-slate-500 hover:bg-white dark:hover:bg-midnight-800 disabled:opacity-40'}">✓ מגיע</button>
        <button onclick="setPersonStatus('${person.id}', 'no')" ${locked ? 'disabled' : ''} class="py-2 rounded-lg text-xs font-extrabold transition ${person.status === 'no' ? 'bg-rose-600 text-white' : 'text-slate-500 hover:bg-white dark:hover:bg-midnight-800 disabled:opacity-40'}">✕ לא מגיע</button>
        <button onclick="setPersonStatus('${person.id}', 'pending')" ${locked ? 'disabled' : ''} class="py-2 rounded-lg text-xs font-extrabold transition ${person.status === 'pending' ? 'bg-amber-500 text-slate-950' : 'text-slate-500 hover:bg-white dark:hover:bg-midnight-800 disabled:opacity-40'}">? טרם</button>
      </div>
    </div>
  `;
}

function buildCounterCardHtml(field, isPinnedSection = false) {
  const meta = COUNTER_META[field];
  const count = getCounterValue(field);
  const locked = isLocked() && !isAdminAuthenticated;
  const isMe = localStorage.getItem(PINNED_USER_KEY) === field;

  return `
    <div class="rounded-2xl border ${isPinnedSection ? 'border-indigo-500 ring-2 ring-indigo-500/20' : 'border-slate-200 dark:border-midnight-700'} bg-white dark:bg-midnight-800 p-4 shadow-sm flex items-center justify-between gap-3">
      <div class="flex items-center gap-2">
        <span class="text-xs font-bold px-2.5 py-1 rounded-lg ${meta.badgeClass}">${meta.title}</span>
        ${meta.canPin && !isMe ? `<button onclick="pinAsMe('${field}')" title="הצמד ככרטיס שלי" class="text-[11px] font-bold text-slate-400 hover:text-indigo-400 px-2 py-1 rounded-lg bg-slate-100 dark:bg-midnight-700/60">📌 זה אני</button>` : ''}
      </div>
      <div class="flex items-center gap-3">
        <button onclick="adjustCounter('${field}', -1)" ${locked || count <= 0 ? 'disabled' : ''} class="w-10 h-10 rounded-xl bg-slate-100 dark:bg-midnight-700 hover:bg-rose-500/20 text-lg font-extrabold disabled:opacity-30 transition">−</button>
        <span class="text-2xl font-extrabold min-w-[2.2rem] text-center">${count}</span>
        <button onclick="adjustCounter('${field}', 1)" ${locked ? 'disabled' : ''} class="w-10 h-10 rounded-xl bg-slate-100 dark:bg-midnight-700 hover:bg-emerald-500/20 text-lg font-extrabold disabled:opacity-30 transition">+</button>
      </div>
    </div>
  `;
}

function renderAll() {
  document.getElementById('parashaBadge').textContent = settings.parasha;
  document.getElementById('cycleBadge').textContent = settings.cycleWeek === 3
    ? "מחזור: שבוע 3 מתוך 3 (שבת חופשית)"
    : `מחזור: שבוע ${settings.cycleWeek} מתוך 3`;

  const dayNames = ["ראשון", "שני", "שלישי", "רביעי", "חמישי", "שישי"];
  const schedLabel = `יום ${dayNames[settings.autoCloseDay] || 'שלישי'} ${settings.autoCloseTime}`;
  const statusText = document.getElementById('registrationStatusText');
  const dot = document.getElementById('statusIndicatorDot');

  if (settings.cycleWeek === 3) {
    dot.className = "w-2 h-2 rounded-full bg-violet-400";
    statusText.textContent = "שבת חופשית (נעול)";
    document.getElementById('week3FreeBanner').classList.remove('hidden');
    document.getElementById('closedBanner').classList.add('hidden');
  } else if (settings.isClosed) {
    dot.className = "w-2 h-2 rounded-full bg-rose-500";
    statusText.textContent = `הרישום נסגר (${schedLabel})`;
    document.getElementById('week3FreeBanner').classList.add('hidden');
    document.getElementById('closedBanner').classList.toggle('hidden', isAdminAuthenticated);
  } else {
    dot.className = "w-2 h-2 rounded-full bg-emerald-400 animate-pulse";
    statusText.textContent = settings.autoCloseEnabled ? `פתוח עד ${schedLabel}` : "הרישום פתוח";
    document.getElementById('week3FreeBanner').classList.add('hidden');
    document.getElementById('closedBanner').classList.add('hidden');
  }

  document.getElementById('adminActiveBanner').classList.toggle('hidden', !isAdminAuthenticated);
  document.getElementById('gabbaiHeaderBtnText').textContent = isAdminAuthenticated ? "ניהול וסיכומים" : "כניסת גבאי";

  const pinnedId = localStorage.getItem(PINNED_USER_KEY);
  const pinnedSection = document.getElementById('pinnedMyCardSection');
  const pinnedPerson = records.find(r => r.id === pinnedId);
  if (pinnedId === 'shvushimCount') {
    pinnedSection.classList.remove('hidden');
    document.getElementById('pinnedMyCardContainer').innerHTML = buildCounterCardHtml('shvushimCount', true);
  } else if (pinnedPerson) {
    pinnedSection.classList.remove('hidden');
    document.getElementById('pinnedMyCardContainer').innerHTML = buildCardHtml(pinnedPerson, true);
  } else {
    pinnedSection.classList.add('hidden');
  }

  const guestsCount = getCounterValue('guestsCount');
  const shvushimCount = getCounterValue('shvushimCount');
  const cats = [
    { id: 'all', label: 'הכל' },
    ...SHIUR_GROUPS.map(g => ({ id: g, label: g })),
    { id: COUNTER_META.guestsCount.tabId, label: `אורחים (${guestsCount})` },
    { id: COUNTER_META.shvushimCount.tabId, label: `שבו"שים (${shvushimCount})` }
  ];

  document.getElementById('categoryTabs').innerHTML = cats.map(c => {
    const safeId = c.id.replace(/'/g, "\\'").replace(/"/g, '&quot;');
    const activeClass = selectedCategory === c.id
      ? 'bg-indigo-600 text-white'
      : 'bg-white dark:bg-midnight-800 border border-slate-200 dark:border-midnight-700';
    return `<button onclick="selectCategory('${safeId}')" class="shrink-0 px-4 py-2 rounded-xl text-xs font-bold transition ${activeClass}">${c.label}</button>`;
  }).join('');

  const q = document.getElementById('searchInput').value.trim().toLowerCase();
  const container = document.getElementById('recordsContainer');
  const empty = document.getElementById('emptyState');

  if (selectedCategory === COUNTER_META.guestsCount.tabId) {
    empty.classList.add('hidden');
    container.innerHTML = buildCounterCardHtml('guestsCount');
  } else if (selectedCategory === COUNTER_META.shvushimCount.tabId) {
    empty.classList.add('hidden');
    container.innerHTML = buildCounterCardHtml('shvushimCount');
  } else {
    const filtered = records.filter(r =>
      (selectedCategory === 'all' || r.shiur === selectedCategory) &&
      (!q || r.name.toLowerCase().includes(q) || (r.note && r.note.toLowerCase().includes(q)))
    );
    const extraCounters = (selectedCategory === 'all' && !q)
      ? buildCounterCardHtml('guestsCount') + buildCounterCardHtml('shvushimCount')
      : '';

    if (!filtered.length && !extraCounters) {
      container.innerHTML = '';
      empty.classList.remove('hidden');
    } else {
      empty.classList.add('hidden');
      container.innerHTML = filtered.map(p => buildCardHtml(p)).join('') + extraCounters;
    }
  }

  if (isAdminAuthenticated) updateAdminStats();
}

// =========================================================================
// 7. ADMIN, STATS & ACTIONS
// =========================================================================
function renderCycleButtons() {
  [1, 2, 3].forEach(w => {
    const btn = document.getElementById(`cycleBtn${w}`);
    if (!btn) return;
    const isActive = Number(settings.cycleWeek || 1) === w;
    btn.className = isActive
      ? `py-2.5 px-3 rounded-xl text-xs font-extrabold border-2 ${w === 3 ? 'border-violet-400 bg-violet-600' : 'border-indigo-400 bg-indigo-600'} text-white shadow-md text-center transition`
      : "py-2.5 px-3 rounded-xl text-xs font-bold border border-slate-300 dark:border-midnight-700 bg-white dark:bg-midnight-900 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-midnight-700 text-center transition";
  });
}

window.togglePinVisibility = (inputId, btn) => {
  const input = document.getElementById(inputId);
  if (!input) return;
  const isHidden = input.type === 'password';
  input.type = isHidden ? 'text' : 'password';
  btn.textContent = isHidden ? '🔒' : '👁️';
};

function syncSecurityInputsUI() {
  const masterInput = document.getElementById('masterNewPinInput');
  const gabbaiInput = document.getElementById('masterInitGabbaiPinInput');
  const statusBadge = document.getElementById('gabbaiPinStatusBadge');

  if (masterInput && document.activeElement !== masterInput) masterInput.value = securityCache.masterPin || '';
  const hasGabbai = Boolean(securityCache.adminPin && securityCache.adminPin.trim());
  if (gabbaiInput && document.activeElement !== gabbaiInput) gabbaiInput.value = hasGabbai ? securityCache.adminPin : '';

  if (statusBadge) {
    statusBadge.textContent = hasGabbai ? "ON (פעיל)" : "OFF (ללא גישה)";
    statusBadge.className = hasGabbai
      ? "text-[10px] font-extrabold px-2 py-0.5 rounded-full bg-emerald-500/20 text-emerald-300 border border-emerald-500/40"
      : "text-[10px] font-extrabold px-2 py-0.5 rounded-full bg-slate-700 text-slate-300";
  }
}

window.handleGabbaiButtonClick = () => {
  if (isAdminAuthenticated) return openAdminModal();
  document.getElementById('adminPinInput').value = '';
  document.getElementById('pinErrorMsg').classList.add('hidden');
  document.getElementById('pinLoginModal').classList.remove('hidden');
  setTimeout(() => document.getElementById('adminPinInput').focus(), 100);
};
window.openAdminFromGate = window.handleGabbaiButtonClick;
window.closePinModal = () => document.getElementById('pinLoginModal').classList.add('hidden');

window.submitAdminPin = (e) => {
  e.preventDefault();
  const entered = document.getElementById('adminPinInput').value.trim();
  const isMaster = entered && entered === securityCache.masterPin;
  const isGabbai = entered && securityCache.adminPin && entered === securityCache.adminPin;

  if (isMaster || isGabbai) {
    isAdminAuthenticated = true;
    isMasterAuthenticated = isMaster;
    closePinModal();
    checkStudentGate();
    renderAll();
    openAdminModal();
    showToast(isMaster ? "התחברת כמנהל-על ✓" : "התחברת כגבאי ✓");
  } else {
    document.getElementById('pinErrorMsg').classList.remove('hidden');
  }
};

window.logoutAdmin = () => {
  isAdminAuthenticated = false;
  isMasterAuthenticated = false;
  closeAdminModal();
  checkStudentGate();
  renderAll();
  showToast("יצאת ממצב ניהול");
};

function updateAdminStats() {
  const excluded = new Set(settings.excludedFromSummaryIds || []);
  const guestsCount = getCounterValue('guestsCount');
  const shvushimCount = getCounterValue('shvushimCount');
  const stuYesBase = records.filter(r => r.status === 'yes' && !excluded.has(r.id)).length;
  const totalArriving = stuYesBase + guestsCount + shvushimCount;

  document.getElementById('summaryCardParashaTitle').textContent = `רישום לשבת ${settings.parasha}`;
  document.getElementById('statTotalArrivingHero').textContent = totalArriving;
  document.getElementById('statRowStuAttending').textContent = totalArriving;
  document.getElementById('statRowNotAttending').textContent = records.filter(r => r.status === 'no').length;
  document.getElementById('statRowExplicitPending').textContent = records.filter(r => r.status === 'pending').length;
  document.getElementById('statRowPending').textContent = records.filter(r => r.status === 'none' || !r.status).length;

  const counterCards = ['guestsCount', 'shvushimCount'].map(field => `
    <div class="bg-white dark:bg-midnight-900 rounded-xl p-2 border border-slate-200 dark:border-midnight-700 text-xs">
      <div class="font-bold mb-1">${COUNTER_META[field].title}</div>
      <div class="flex justify-between font-bold"><span class="text-emerald-400">✓ ${getCounterValue(field)}</span></div>
    </div>
  `);

  const shiurCards = SHIUR_GROUPS.map(g => {
    const list = records.filter(r => r.shiur === g);
    const y = list.filter(r => r.status === 'yes' && !excluded.has(r.id)).length;
    const n = list.filter(r => r.status === 'no').length;
    const p = list.filter(r => r.status === 'pending' || r.status === 'none' || !r.status).length;
    return `
      <div class="bg-white dark:bg-midnight-900 rounded-xl p-2 border border-slate-200 dark:border-midnight-700 text-xs">
        <div class="font-bold mb-1">${g}</div>
        <div class="flex justify-between font-bold"><span class="text-emerald-400">✓ ${y}</span><span class="text-rose-400">✕ ${n}</span><span class="text-amber-400">? ${p}</span></div>
      </div>
    `;
  });

  document.getElementById('shiurBreakdownPanel').innerHTML = [...shiurCards, ...counterCards].join('');
}

window.openAdminModal = () => {
  updateAdminStats();
  renderCycleButtons();
  document.getElementById('adminParashaInput').value = settings.parasha;
  document.getElementById('adminLockSelect').value = settings.isClosed ? 'closed' : 'open';
  document.getElementById('autoCloseCheckbox').checked = !!settings.autoCloseEnabled;
  document.getElementById('autoCloseDaySelect').value = String(settings.autoCloseDay ?? 2);
  document.getElementById('autoCloseTimeInput').value = settings.autoCloseTime || "11:30";
  document.getElementById('studentGateEnabledCheckbox').checked = settings.studentGateEnabled !== false;
  document.getElementById('studentGateCodeInput').value = securityCache.studentCode;
  document.getElementById('appsScriptUrlInput').value = settings.webhookUrl || '';
  document.getElementById('studentsSheetUrlInput').value = settings.studentsSheetUrl || DEFAULT_SHEET_URL;
  updateMagicLinkPreview();
  renderEmailRecipients();

  const masterBox = document.getElementById('masterAdminExclusionSection');
  masterBox.classList.toggle('hidden', !isMasterAuthenticated);
  if (isMasterAuthenticated) syncSecurityInputsUI();
  document.getElementById('adminModal').classList.remove('hidden');
};
window.closeAdminModal = () => document.getElementById('adminModal').classList.add('hidden');

window.executeNewShabbatReset = async () => {
  const ok = await safeFirestoreWrite(async () => {
    const batch = writeBatch(db);
    records.forEach(r => batch.update(recordDocRef(r.id), { status: 'none', note: '' }));
    batch.update(settingsDocRef(), { isClosed: false, excludedFromSummaryIds: [], guestsCount: 0, shvushimCount: 0 });
    await batch.commit();
    return true;
  });
  if (ok) showToast("אופס לקראת שבת חדשה! ✓");
};

window.addNewPerson = async () => {
  const name = document.getElementById('newPersonName').value.trim();
  const shiur = document.getElementById('newPersonShiur').value;
  if (!name) return showToast("הזן שם תלמיד");
  const ok = await safeFirestoreWrite(() => setDoc(recordDocRef(`stu_${Date.now()}`), {
    name, type: 'student', shiur, status: 'none', note: '', order: 500
  }));
  if (ok) {
    document.getElementById('newPersonName').value = '';
    showToast(`${name} נוסף לרשימה! ✓`);
  }
};

window.openEditModal = (id) => {
  const p = records.find(r => r.id === id);
  if (!p) return;
  editingId = id;
  document.getElementById('editPersonName').value = p.name;
  document.getElementById('editPersonShiur').value = p.shiur;
  document.getElementById('editPersonNote').value = p.note || '';
  document.getElementById('editPersonModal').classList.remove('hidden');
};
window.closeEditModal = () => document.getElementById('editPersonModal').classList.add('hidden');

window.savePersonEdit = async () => {
  if (!editingId) return;
  const name = document.getElementById('editPersonName').value.trim();
  const shiur = document.getElementById('editPersonShiur').value;
  const note = document.getElementById('editPersonNote').value.trim();
  if (!name) return;
  const ok = await safeFirestoreWrite(() => updateDoc(recordDocRef(editingId), { name, shiur, type: 'student', note }));
  if (ok) {
    closeEditModal();
    showToast("הפרטים עודכנו! ✓");
  }
};

window.deletePersonFromModal = async () => {
  if (!editingId) return;
  const ok = await safeFirestoreWrite(() => deleteDoc(recordDocRef(editingId)));
  if (ok) {
    closeEditModal();
    showToast("נמחק מהרשימה");
  }
};

window.setCycleWeek = async (w) => {
  settings.cycleWeek = w;
  settings.isClosed = w === 3;
  renderCycleButtons();
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { cycleWeek: w, isClosed: w === 3 }));
  if (ok) showToast(w === 3 ? "עברת לשבוע 3: שבת חופשית (נעול)" : `עברת לשבוע ${w} במחזור ✓`);
};

window.advanceToNextShabbatCycle = async () => {
  const next = settings.cycleWeek >= 3 ? 1 : settings.cycleWeek + 1;
  await executeNewShabbatReset();
  await setCycleWeek(next);
};

window.toggleAutoCloseSchedule = async () => {
  const checked = document.getElementById('autoCloseCheckbox').checked;
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { autoCloseEnabled: checked }));
  if (ok) showToast(checked ? "סגירה אוטומטית הופעלה ✓" : "סגירה אוטומטית כובתה");
};

window.saveAutoCloseSchedule = async () => {
  const day = Number(document.getElementById('autoCloseDaySelect').value);
  const time = document.getElementById('autoCloseTimeInput').value || "11:30";
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { autoCloseDay: day, autoCloseTime: time }));
  if (ok) showToast(`מועד הסגירה עודכן לשעה ${time} ✓`);
};

window.saveAdminSettings = async () => {
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), {
    parasha: document.getElementById('adminParashaInput').value.trim(),
    isClosed: document.getElementById('adminLockSelect').value === 'closed'
  }));
  if (ok) showToast("הגדרות השבת נשמרו ✓");
};

function renderEmailRecipients() {
  const list = settings.summaryEmails || [];
  document.getElementById('emailRecipientsList').innerHTML = list.map((rec, idx) => `
    <div class="bg-white dark:bg-midnight-900 border border-slate-200 dark:border-midnight-700 rounded-xl p-3 space-y-2">
      <div class="flex justify-between items-center">
        <span class="text-xs font-bold">${escapeHtml(rec.label || '')} (<span dir="ltr" class="font-mono">${escapeHtml(rec.email)}</span>)</span>
        <button onclick="removeEmailRecipient(${idx})" class="text-rose-400 text-xs font-bold">✕ הסר</button>
      </div>
      <div class="grid grid-cols-2 sm:grid-cols-4 gap-1 text-[11px]">
        <label class="cursor-pointer"><input type="checkbox" ${rec.includeStats ? 'checked' : ''} onchange="toggleRecPref(${idx},'includeStats',this.checked)"> מספרים</label>
        <label class="cursor-pointer"><input type="checkbox" ${rec.includeYesNames ? 'checked' : ''} onchange="toggleRecPref(${idx},'includeYesNames',this.checked)"> מגיעים (✓)</label>
        <label class="cursor-pointer"><input type="checkbox" ${rec.includePendingNames ? 'checked' : ''} onchange="toggleRecPref(${idx},'includePendingNames',this.checked)"> טרם (?)</label>
        <label class="cursor-pointer"><input type="checkbox" ${rec.groupByShiur ? 'checked' : ''} onchange="toggleRecPref(${idx},'groupByShiur',this.checked)"> לפי שיעור</label>
      </div>
    </div>
  `).join('');
}

window.addEmailRecipient = async () => {
  const email = document.getElementById('newEmailRecipientInput').value.trim();
  const label = document.getElementById('newEmailLabelInput').value.trim();
  if (!email.includes('@')) return showToast("הזן כתובת מייל תקינה");
  const updated = [...(settings.summaryEmails || []), { email, label, includeStats: true, includeYesNames: true, includePendingNames: true, groupByShiur: true }];
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { summaryEmails: updated }));
  if (ok) {
    document.getElementById('newEmailRecipientInput').value = '';
    document.getElementById('newEmailLabelInput').value = '';
    showToast(`הנמען ${email} נוסף ✓`);
  }
};

window.toggleRecPref = async (idx, key, val) => {
  const updated = settings.summaryEmails.map((rec, i) => i === idx ? { ...rec, [key]: val } : rec);
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { summaryEmails: updated }));
  if (ok) showToast("הגדרת הנמען עודכנה ✓");
};

window.removeEmailRecipient = async (idx) => {
  const updated = settings.summaryEmails.filter((_, i) => i !== idx);
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { summaryEmails: updated }));
  if (ok) showToast("המייל הוסר");
};

window.saveWebhookUrl = async () => {
  const url = document.getElementById('appsScriptUrlInput').value.trim();
  settings.webhookUrl = url;
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { webhookUrl: url }));
  if (ok) showToast("כתובת שרת המיילים נשמרה! ✓");
};

window.saveStudentsSheetUrl = async () => {
  const url = document.getElementById('studentsSheetUrlInput').value.trim();
  if (!url.includes('docs.google.com/spreadsheets')) return showToast("הזן כתובת Google Sheets תקינה");
  settings.studentsSheetUrl = url;
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { studentsSheetUrl: url }));
  if (ok) showToast("קישור ה-Google Sheets נשמר בענן ✓");
};

async function postToWebhook(payload, pendingMsg, successMsg, errorMsg) {
  if (!settings.webhookUrl) return showToast("שגיאה: יש להגדיר קודם כתובת שרת Apps Script");
  showToast(pendingMsg);
  try {
    await fetch(settings.webhookUrl, {
      method: 'POST',
      mode: 'no-cors',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    showToast(successMsg);
  } catch (e) {
    console.error(e);
    showToast(errorMsg);
  }
}

window.triggerSheetsSyncNow = async () => {
  const currentInputUrl = document.getElementById('studentsSheetUrlInput').value.trim();
  if (currentInputUrl && currentInputUrl !== settings.studentsSheetUrl) await saveStudentsSheetUrl();
  await postToWebhook({ trigger: 'syncSheets' }, "מסנכרן רשימת תלמידים מגוגל שיטס...", "הסנכרון הושלם! הרשימה תתעדכן תוך שניות ✓", "שגיאה בחיבור לשרת הסנכרון");
};

window.triggerCloudEmailNow = async () => {
  if (!settings.summaryEmails?.length) return showToast("שגיאה: לא הוגדרו כתובות מייל ברשימת הנמענים");
  await postToWebhook({ trigger: 'manual' }, "שולח בקשה לשרת המיילים...", "פקודת שליחת המייל נשלחה לענן! בדוק את המייל תוך מספר שניות ✉️", "שגיאה בחיבור לשרת המיילים");
};

window.saveMasterPin = async () => {
  const input = document.getElementById('masterNewPinInput');
  const pin = input.value.trim();
  if (pin.length < 4) return showToast("הקוד חייב להכיל לפחות 4 תווים");
  const ok = await safeFirestoreWrite(() => updateDoc(securityDocRef(), { masterPin: pin }));
  if (ok) {
    securityCache.masterPin = pin;
    showToast(`קוד מנהל-העל עודכן ל-${pin} ✓`);
  }
};

window.masterSetGabbaiPin = async () => {
  const input = document.getElementById('masterInitGabbaiPinInput');
  const pin = input.value.trim();
  if (pin.length < 4) return showToast("קוד גבאי חייב להכיל לפחות 4 תווים");
  if (pin === securityCache.masterPin) return showToast("בחר קוד שונה מקוד מנהל-העל");
  const ok = await safeFirestoreWrite(() => updateDoc(securityDocRef(), { adminPin: pin }));
  if (ok) {
    securityCache.adminPin = pin;
    syncSecurityInputsUI();
    showToast(`קוד גבאי רגיל הוגדר ל-${pin} (מצב ON) ✓`);
  }
};

window.masterClearGabbaiPin = async () => {
  const ok = await safeFirestoreWrite(() => updateDoc(securityDocRef(), { adminPin: "" }));
  if (ok) {
    securityCache.adminPin = "";
    document.getElementById('masterInitGabbaiPinInput').value = '';
    syncSecurityInputsUI();
    showToast("גישת גבאי רגיל בוטלה (מצב OFF) ✓");
  }
};

window.toggleStudentGateEnabled = async () => {
  const enabled = document.getElementById('studentGateEnabledCheckbox').checked;
  const ok = await safeFirestoreWrite(() => updateDoc(settingsDocRef(), { studentGateEnabled: enabled }));
  if (ok) showToast(enabled ? "קוד כניסה לתלמידים הופעל ✓" : "קוד כניסה לתלמידים כובה");
};

window.updateMagicLinkPreview = () => {
  const code = document.getElementById('studentGateCodeInput').value.trim() || "7744";
  document.getElementById('magicLinkPreviewInput').value = `${window.location.origin}${window.location.pathname}?code=${encodeURIComponent(code)}`;
};

window.copyMagicLink = async () => {
  const code = document.getElementById('studentGateCodeInput').value.trim();
  if (code) await safeFirestoreWrite(() => updateDoc(securityDocRef(), { studentCode: code }));
  navigator.clipboard.writeText(document.getElementById('magicLinkPreviewInput').value);
  showToast("קישור הקסם נשמר והועתק! ✓");
};

function checkScheduledAutoClose() {
  if (!settings.autoCloseEnabled || settings.cycleWeek === 3 || settings.isClosed) return;
  const now = new Date();
  const [h, m] = (settings.autoCloseTime || "11:30").split(":").map(Number);
  if (now.getDay() === Number(settings.autoCloseDay) && (now.getHours() * 60 + now.getMinutes()) >= (h * 60 + m)) {
    updateDoc(settingsDocRef(), { isClosed: true }).catch((err) => console.error(err));
  }
}

async function updateAutomaticIsraeliParasha() {
  try {
    const now = new Date();
    const shabbat = new Date(now.getFullYear(), now.getMonth(), now.getDate() + ((6 - now.getDay() + 7) % 7));
    const res = await fetch(`https://www.hebcal.com/shabbat?cfg=json&geonameid=281184&M=on&lg=he&gy=${shabbat.getFullYear()}&gm=${shabbat.getMonth() + 1}&gd=${shabbat.getDate()}`);
    const data = await res.json();
    const parasha = data.items?.find(i => i.category === 'parashat')?.hebrew;
    if (parasha && parasha !== settings.parasha) {
      await updateDoc(settingsDocRef(), { parasha });
    }
  } catch (e) {
    console.error(e);
  }
}

window.selectCategory = (c) => { selectedCategory = c; renderAll(); };
window.handleSearch = () => {
  document.getElementById('clearSearchBtn').classList.toggle('hidden', !document.getElementById('searchInput').value);
  renderAll();
};
window.clearSearch = () => { document.getElementById('searchInput').value = ''; handleSearch(); };
window.resetFilters = () => { clearSearch(); selectedCategory = 'all'; renderAll(); };
window.toggleTheme = () => {
  const isDark = document.documentElement.classList.toggle('dark');
  localStorage.setItem(THEME_KEY, isDark ? 'dark' : 'light');
};

let toastTimer = null;
function showToast(msg) {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.add('hidden'), 2800);
}
function escapeHtml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

init();
