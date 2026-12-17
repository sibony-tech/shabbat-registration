import { initializeApp } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-app.js";
import { getAuth, signInAnonymously } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-auth.js";
import {
  getFirestore, doc, setDoc, updateDoc, deleteDoc,
  collection, onSnapshot, writeBatch
} from "https://www.gstatic.com/firebasejs/11.6.1/firebase-firestore.js";

// =========================================================================
// 1. הגדרות ה-FIREBASE שלך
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

let settings = {
  parasha: "פרשת השבוע",
  autoParasha: true,
  cycleWeek: 1,
  isClosed: false,
  autoCloseEnabled: true,
  autoCloseDay: 2,
  autoCloseTime: "11:30",
  summaryEmails: [
    {
      email: "sibony@kiryatmoshe.co.il",
      label: "מנהל",
      groupByShiur: true,
      includePendingNames: true,
      includeStats: true,
      includeYesNames: true
    },
    {
      email: "yizhak1111@gmail.com",
      label: "אחראי תורנים",
      groupByShiur: true,
      includePendingNames: true,
      includeStats: true,
      includeYesNames: true
    },
    {
      email: "mitbach1948@gmail.com",
      label: "מטבח",
      groupByShiur: true,
      includePendingNames: true,
      includeStats: true,
      includeYesNames: true
    }
  ],
  excludedFromSummaryIds: [],
  studentGateEnabled: true,
  studentsSheetUrl: "https://docs.google.com/spreadsheets/d/1G21qjV4PiWiL-Lc-vfE3X9Bdlo7g0zSP8NMqzEGcz1A/edit?pli=1&gid=311879771#gid=311879771",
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

// =========================================================================
// 2. INITIALIZATION & REALTIME FIRESTORE LISTENERS
// =========================================================================
async function init() {
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
  await signInAnonymously(auth);

  onSnapshot(doc(db, 'config', 'security'), (snap) => {
    if (snap.exists()) securityCache = { ...securityCache, ...snap.data() };
    checkStudentGate();
    syncSecurityInputsUI();
  });

  onSnapshot(doc(db, 'config', 'settings'), (snap) => {
    if (snap.exists()) {
      settings = { ...settings, ...snap.data() };
    } else {
      setDoc(doc(db, 'config', 'settings'), settings);
    }
    document.getElementById('cloudSyncBadge').classList.remove('hidden');
    checkScheduledAutoClose();
    renderAll();
    if (!document.getElementById('adminModal').classList.contains('hidden') && isAdminAuthenticated) {
      renderCycleButtons();
      renderEmailRecipients();
      const urlInput = document.getElementById('appsScriptUrlInput');
      if (urlInput && document.activeElement !== urlInput) {
        urlInput.value = settings.webhookUrl || '';
      }
      const sheetInput = document.getElementById('studentsSheetUrlInput');
      if (sheetInput && document.activeElement !== sheetInput) {
        sheetInput.value = settings.studentsSheetUrl || "https://docs.google.com/spreadsheets/d/1G21qjV4PiWiL-Lc-vfE3X9Bdlo7g0zSP8NMqzEGcz1A/edit?pli=1&gid=311879771#gid=311879771";
      }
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
// 3. EXCEL ONE-TIME PASTE & SHIUR NORMALIZATION
// =========================================================================
function normalizeShiurFromExcel(rawShiur) {
  const s = (rawShiur || "").replace(/שיעור/g, "").replace(/['"״׳]/g, "").trim();
  if (!s) return "שיעור א'";
  if (s === "א" || s === "1") return "שיעור א'";
  if (s === "ב" || s === "2") return "שיעור ב'";
  if (s === "ג" || s === "3") return "שיעור ג'";
  if (s === "ד" || s === "4") return "שיעור ד'";
  if (s.includes("אורח")) return "אורחים";
  if (/^[הוזחטי]/.test(s) || s.includes("+") || s.includes("קיבוץ") || Number(s) >= 5) {
    return "שיעור ה'+";
  }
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
  if (!rawText) {
    showToast("לא הודבקו נתונים");
    return;
  }

  const lines = rawText.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  const parsedStudents = [];

  lines.forEach((line, idx) => {
    const parts = line.includes('\t') ? line.split('\t') : line.split(',');
    const name = (parts[0] || "").trim();
    const rawShiur = (parts[1] || "").trim();
    if (!name || name === "שם" || name === "שם מלא" || name === "תלמיד") return;

    const shiur = normalizeShiurFromExcel(rawShiur);
    parsedStudents.push({
      name,
      shiur,
      type: shiur === "אורחים" ? "guest" : "student",
      order: idx + 1
    });
  });

  if (parsedStudents.length === 0) {
    showToast("לא זוהו שמות תקינים. ודא שהעתקת עמודת שם ועמודת שיעור.");
    return;
  }

  const batch = writeBatch(db);
  if (replaceAll) {
    records.forEach(r => batch.delete(doc(db, 'records', r.id)));
  }

  parsedStudents.forEach((stu, i) => {
    const newId = 'stu_' + Date.now() + '_' + (i + 1);
    batch.set(doc(db, 'records', newId), {
      name: stu.name,
      type: stu.type,
      shiur: stu.shiur,
      status: 'none',
      note: '',
      order: stu.order
    });
  });

  await batch.commit();
  closeExcelPasteModal();
  showToast(`נטענו בהצלחה ${parsedStudents.length} תלמידים לענן! 🎉`);
};

// =========================================================================
// 4. STUDENT GATE & PINNED "MY CARD"
// =========================================================================
function checkStudentGate() {
  const overlay = document.getElementById('studentGateOverlay');
  if (!settings.studentGateEnabled || isAdminAuthenticated) {
    overlay.classList.add('hidden');
    return;
  }
  const urlCode = new URLSearchParams(window.location.search).get('code');
  if (urlCode && urlCode === securityCache.studentCode) {
    localStorage.setItem(STUDENT_GATE_KEY, securityCache.studentCode);
    overlay.classList.add('hidden');
    window.history.replaceState({}, document.title, window.location.pathname);
    return;
  }
  if (localStorage.getItem(STUDENT_GATE_KEY) === securityCache.studentCode) {
    overlay.classList.add('hidden');
    return;
  }
  overlay.classList.remove('hidden');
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
// 5. ATOMIC STATUS UPDATES & DYNAMIC GUESTS
// =========================================================================
function isLocked() {
  return settings.cycleWeek === 3 || settings.isClosed;
}

window.setPersonStatus = async (id, newStatus) => {
  if (isLocked() && !isAdminAuthenticated) {
    showToast("הרישום נעול כעת.");
    return;
  }
  await updateDoc(doc(db, 'records', id), {
    status: newStatus,
    updatedAt: Date.now()
  });
  const labels = { yes: 'מגיע ✓', no: 'לא מגיע ✕', pending: 'טרם ענה ?' };
  const person = records.find(r => r.id === id);
  showToast(`${person ? person.name : ''}: עודכן ל-${labels[newStatus]}`);
};

window.adjustCounter = async (field, delta) => {
  if (isLocked() && !isAdminAuthenticated) {
    showToast("הרישום נעול כעת.");
    return;
  }
  const current = Number(settings[field] || 0);
  const next = Math.max(0, current + delta);
  if (next === current) return;
  settings[field] = next;
  renderAll();
  await updateDoc(doc(db, 'config', 'settings'), { [field]: next });
};

window.openAddGuestModal = () => {
  if (isLocked() && !isAdminAuthenticated) {
    showToast("הרישום נעול, לא ניתן להוסיף אורחים.");
    return;
  }
  document.getElementById('guestNameInput').value = '';
  document.getElementById('guestNoteInput').value = '';
  document.getElementById('addGuestModal').classList.remove('hidden');
  setTimeout(() => document.getElementById('guestNameInput').focus(), 100);
};

window.closeAddGuestModal = () => document.getElementById('addGuestModal').classList.add('hidden');

window.submitNewGuest = async (e) => {
  e.preventDefault();
  const name = document.getElementById('guestNameInput').value.trim();
  const note = document.getElementById('guestNoteInput').value.trim();
  if (!name) return;

  const guestId = 'guest_' + Date.now();
  await setDoc(doc(db, 'records', guestId), {
    name,
    type: 'guest',
    shiur: 'אורחים',
    status: 'yes',
    note,
    order: 9000,
    createdAt: Date.now()
  });
  closeAddGuestModal();
  showToast(`האורח ${name} נוסף לרשימה!`);
};

// =========================================================================
// 6. RENDERING UI
// =========================================================================
function buildCardHtml(person, isPinnedSection = false) {
  const isGuest = person.type === 'guest';
  const locked = isLocked() && !isAdminAuthenticated;
  const pinnedId = localStorage.getItem(PINNED_USER_KEY);
  const isMe = pinnedId === person.id;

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
            <span class="text-[11px] font-bold px-2 py-0.5 rounded-md ${
              isGuest
                ? 'bg-amber-500/20 text-amber-400 border border-amber-500/30'
                : 'bg-slate-200/80 dark:bg-midnight-700 text-slate-700 dark:text-slate-300'
            }">
              ${isGuest ? 'אורח' : escapeHtml(person.shiur)}
            </span>
          </div>
          ${person.note ? `<p class="text-xs text-slate-400 mt-1 truncate">📝 ${escapeHtml(person.note)}</p>` : ''}
        </div>

        <div class="flex items-center gap-1 shrink-0">
          ${!isMe && !isGuest ? `<button onclick="pinAsMe('${person.id}')" title="הצמד ככרטיס שלי" class="text-[11px] font-bold text-slate-400 hover:text-indigo-400 px-2 py-1 rounded-lg bg-slate-100 dark:bg-midnight-700/60">📌 זה אני</button>` : ''}
          ${(isAdminAuthenticated || isGuest) ? `<button onclick="openEditModal('${person.id}')" class="text-slate-400 hover:text-indigo-400 p-1.5">✏️</button>` : ''}
        </div>
      </div>

      <div class="grid grid-cols-3 gap-1.5 bg-slate-100 dark:bg-midnight-950/80 p-1 rounded-xl">
        <button onclick="setPersonStatus('${person.id}', 'yes')" ${locked ? 'disabled' : ''}
          class="py-2 rounded-lg text-xs font-extrabold transition ${person.status === 'yes' ? 'bg-emerald-600 text-white' : 'text-slate-500 hover:bg-white dark:hover:bg-midnight-800 disabled:opacity-40'}">
          ✓ מגיע
        </button>
        <button onclick="setPersonStatus('${person.id}', 'no')" ${locked ? 'disabled' : ''}
          class="py-2 rounded-lg text-xs font-extrabold transition ${person.status === 'no' ? 'bg-rose-600 text-white' : 'text-slate-500 hover:bg-white dark:hover:bg-midnight-800 disabled:opacity-40'}">
          ✕ לא מגיע
        </button>
        <button onclick="setPersonStatus('${person.id}', 'pending')" ${locked ? 'disabled' : ''}
          class="py-2 rounded-lg text-xs font-extrabold transition ${person.status === 'pending' ? 'bg-amber-500 text-slate-950' : 'text-slate-500 hover:bg-white dark:hover:bg-midnight-800 disabled:opacity-40'}">
          ? טרם
        </button>
      </div>
    </div>
  `;
}

function buildCounterCardHtml(title, field, count, colorClass) {
  const locked = isLocked() && !isAdminAuthenticated;
  return `
    <div class="rounded-2xl border border-slate-200 dark:border-midnight-700 bg-white dark:bg-midnight-800 p-4 shadow-sm flex items-center justify-between gap-3">
      <div class="flex items-center gap-2">
        <span class="text-xs font-bold px-2.5 py-1 rounded-lg ${colorClass}">${title}</span>
      </div>
      <div class="flex items-center gap-3">
        <button onclick="adjustCounter('${field}', -1)" ${locked || count <= 0 ? 'disabled' : ''}
          class="w-10 h-10 rounded-xl bg-slate-100 dark:bg-midnight-700 hover:bg-rose-500/20 text-lg font-extrabold disabled:opacity-30 transition">
          −
        </button>
        <span class="text-2xl font-extrabold min-w-[2.2rem] text-center">${count}</span>
        <button onclick="adjustCounter('${field}', 1)" ${locked ? 'disabled' : ''}
          class="w-10 h-10 rounded-xl bg-slate-100 dark:bg-midnight-700 hover:bg-emerald-500/20 text-lg font-extrabold disabled:opacity-30 transition">
          +
        </button>
      </div>
    </div>
  `;
}

function renderAll() {
  document.getElementById('parashaBadge').textContent = settings.parasha;
  const cycleBadge = document.getElementById('cycleBadge');
  cycleBadge.textContent = settings.cycleWeek === 3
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
  const pinnedPerson = records.find(r => r.id === pinnedId);
  const pinnedSection = document.getElementById('pinnedMyCardSection');
  if (pinnedId === 'shvushimCount') {
    pinnedSection.classList.remove('hidden');
    document.getElementById('pinnedMyCardContainer').innerHTML = buildCounterCardHtml(
      'שבו"שים',
      'shvushimCount',
      Number(settings.shvushimCount || 0),
      'bg-violet-500/20 text-violet-400 border border-violet-500/30',
      true
    );
  } else if (pinnedPerson) {
    pinnedSection.classList.remove('hidden');
    document.getElementById('pinnedMyCardContainer').innerHTML = buildCardHtml(pinnedPerson, true);
  } else {
    pinnedSection.classList.add('hidden');
  }

  const guestsCount = Number(settings.guestsCount || 0);
  const shvushimCount = Number(settings.shvushimCount || 0);

  const cats = [
    { id: 'all', label: 'הכל' },
    { id: "שיעור א'", label: "שיעור א'" },
    { id: "שיעור ב'", label: "שיעור ב'" },
    { id: "שיעור ג'", label: "שיעור ג'" },
    { id: "שיעור ד'", label: "שיעור ד'" },
    { id: "שיעור ה'+", label: "שיעור ה'+" },
    { id: 'אורחים', label: `אורחים (${guestsCount})` },
    { id: 'שבו"שים', label: `שבו"שים (${shvushimCount})` }
  ];
  document.getElementById('categoryTabs').innerHTML = cats.map(c => {
    const safeId = c.id.replace(/'/g, "\\'").replace(/"/g, '&quot;');
    return `
      <button onclick="selectCategory('${safeId}')"
        class="shrink-0 px-4 py-2 rounded-xl text-xs font-bold transition ${
          selectedCategory === c.id ? 'bg-indigo-600 text-white' : 'bg-white dark:bg-midnight-800 border border-slate-200 dark:border-midnight-700'
        }">${c.label}</button>
    `;
  }).join('');

  const q = document.getElementById('searchInput').value.trim().toLowerCase();
  const container = document.getElementById('recordsContainer');
  const empty = document.getElementById('emptyState');

  if (selectedCategory === 'אורחים') {
    empty.classList.add('hidden');
    container.innerHTML = buildCounterCardHtml('אורחים', 'guestsCount', guestsCount, 'bg-amber-500/20 text-amber-400 border border-amber-500/30');
  } else if (selectedCategory === 'שבו"שים') {
    empty.classList.add('hidden');
    container.innerHTML = buildCounterCardHtml('שבו"שים', 'shvushimCount', shvushimCount, 'bg-violet-500/20 text-violet-400 border border-violet-500/30');
  } else {
    const filtered = records.filter(r => {
      if (selectedCategory !== 'all' && r.shiur !== selectedCategory) return false;
      if (q && !r.name.toLowerCase().includes(q) && !(r.note && r.note.toLowerCase().includes(q))) return false;
      return true;
    });

    const extraCounters = (selectedCategory === 'all' && !q)
      ? buildCounterCardHtml('אורחים', 'guestsCount', guestsCount, 'bg-amber-500/20 text-amber-400 border border-amber-500/30') +
        buildCounterCardHtml('שבו"שים', 'shvushimCount', shvushimCount, 'bg-violet-500/20 text-violet-400 border border-violet-500/30')
      : '';

    if (filtered.length === 0 && !extraCounters) {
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
// 7. ADMIN, CYCLE BUTTONS, SECURITY INPUTS & SERVER EMAIL TRIGGER
// =========================================================================
function renderCycleButtons() {
  [1, 2, 3].forEach(w => {
    const btn = document.getElementById(`cycleBtn${w}`);
    if (!btn) return;
    const isActive = Number(settings.cycleWeek || 1) === w;
    if (isActive) {
      btn.className = w === 3
        ? "py-2.5 px-3 rounded-xl text-xs font-extrabold border-2 border-violet-400 bg-violet-600 text-white shadow-md text-center transition"
        : "py-2.5 px-3 rounded-xl text-xs font-extrabold border-2 border-indigo-400 bg-indigo-600 text-white shadow-md text-center transition";
    } else {
      btn.className = "py-2.5 px-3 rounded-xl text-xs font-bold border border-slate-300 dark:border-midnight-700 bg-white dark:bg-midnight-900 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-midnight-700 text-center transition";
    }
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

  if (masterInput && document.activeElement !== masterInput) {
    masterInput.value = securityCache.masterPin || '';
  }

  const hasGabbai = Boolean(securityCache.adminPin && securityCache.adminPin.trim().length > 0);
  if (gabbaiInput && document.activeElement !== gabbaiInput) {
    gabbaiInput.value = hasGabbai ? securityCache.adminPin : '';
  }

  if (statusBadge) {
    if (hasGabbai) {
      statusBadge.textContent = "ON (פעיל)";
      statusBadge.className = "text-[10px] font-extrabold px-2 py-0.5 rounded-full bg-emerald-500/20 text-emerald-300 border border-emerald-500/40";
    } else {
      statusBadge.textContent = "OFF (ללא גישה)";
      statusBadge.className = "text-[10px] font-extrabold px-2 py-0.5 rounded-full bg-slate-700 text-slate-300";
    }
  }
}

window.handleGabbaiButtonClick = () => {
  if (isAdminAuthenticated) openAdminModal();
  else {
    document.getElementById('adminPinInput').value = '';
    document.getElementById('pinErrorMsg').classList.add('hidden');
    document.getElementById('pinLoginModal').classList.remove('hidden');
    setTimeout(() => document.getElementById('adminPinInput').focus(), 100);
  }
};
window.openAdminFromGate = window.handleGabbaiButtonClick;
window.closePinModal = () => document.getElementById('pinLoginModal').classList.add('hidden');

window.submitAdminPin = (e) => {
  e.preventDefault();
  const entered = document.getElementById('adminPinInput').value.trim();
  if (entered && (entered === securityCache.masterPin || (securityCache.adminPin && entered === securityCache.adminPin))) {
    isAdminAuthenticated = true;
    isMasterAuthenticated = (entered === securityCache.masterPin);
    closePinModal();
    checkStudentGate();
    renderAll();
    openAdminModal();
    showToast(isMasterAuthenticated ? "התחברת כמנהל-על ✓" : "התחברת כגבאי ✓");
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
  const guestsCount = Number(settings.guestsCount || 0);
  const shvushimCount = Number(settings.shvushimCount || 0);

  const stuYesBase = records.filter(r => r.type === 'student' && r.status === 'yes' && !excluded.has(r.id)).length;
  const totalArriving = stuYesBase + guestsCount + shvushimCount;
  const stuNo = records.filter(r => r.type === 'student' && r.status === 'no').length;
  const stuPend = records.filter(r => r.type === 'student' && (r.status === 'pending' || r.status === 'none' || !r.status)).length;
  const stuExplicitPend = records.filter(r => r.type === 'student' && r.status === 'pending').length;

  document.getElementById('summaryCardParashaTitle').textContent = `רישום לשבת ${settings.parasha}`;
  document.getElementById('statTotalArrivingHero').textContent = totalArriving;
  document.getElementById('statRowStuAttending').textContent = totalArriving;
  document.getElementById('statRowGuestAttending').textContent = guestsCount + shvushimCount;
  document.getElementById('statRowNotAttending').textContent = stuNo;
  document.getElementById('statRowPending').textContent = stuPend;

  const explicitPendEl = document.getElementById('statRowExplicitPending');
  if (explicitPendEl) explicitPendEl.textContent = stuExplicitPend;

  const groups = ["שיעור א'", "שיעור ב'", "שיעור ג'", "שיעור ד'", "שיעור ה'+", "אורחים", 'שבו"שים'];
  document.getElementById('shiurBreakdownPanel').innerHTML = groups.map(g => {
    if (g === "אורחים") {
      return `<div class="bg-white dark:bg-midnight-900 rounded-xl p-2 border border-slate-200 dark:border-midnight-700 text-xs">
        <div class="font-bold mb-1">${g}</div>
        <div class="flex justify-between font-bold"><span class="text-emerald-400">✓ ${guestsCount}</span></div>
      </div>`;
    }
    if (g === 'שבו"שים') {
      return `<div class="bg-white dark:bg-midnight-900 rounded-xl p-2 border border-slate-200 dark:border-midnight-700 text-xs">
        <div class="font-bold mb-1">${g}</div>
        <div class="flex justify-between font-bold"><span class="text-emerald-400">✓ ${shvushimCount}</span></div>
      </div>`;
    }
    const list = records.filter(r => r.shiur === g);
    const y = list.filter(r => r.status === 'yes' && !excluded.has(r.id)).length;
    const n = list.filter(r => r.status === 'no').length;
    const p = list.filter(r => r.status === 'pending' || r.status === 'none' || !r.status).length;
    return `<div class="bg-white dark:bg-midnight-900 rounded-xl p-2 border border-slate-200 dark:border-midnight-700 text-xs">
      <div class="font-bold mb-1">${g}</div>
      <div class="flex justify-between font-bold"><span class="text-emerald-400">✓ ${y}</span><span class="text-rose-400">✕ ${n}</span><span class="text-amber-400">? ${p}</span></div>
    </div>`;
  }).join('');
}

window.openAdminModal = () => {
  updateAdminStats();
  renderCycleButtons();
  document.getElementById('adminParashaInput').value = settings.parasha;
  document.getElementById('adminLockSelect').value = settings.isClosed ? 'closed' : 'open';
  document.getElementById('autoCloseCheckbox').checked = !!settings.autoCloseEnabled;
  document.getElementById('autoCloseDaySelect').value = String(settings.autoCloseDay ?? 2);
  document.getElementById('autoCloseTimeInput').value = settings.autoCloseTime || "11:00";
  document.getElementById('studentGateEnabledCheckbox').checked = settings.studentGateEnabled !== false;
  document.getElementById('studentGateCodeInput').value = securityCache.studentCode;
  document.getElementById('appsScriptUrlInput').value = settings.webhookUrl || '';
  document.getElementById('studentsSheetUrlInput').value = settings.studentsSheetUrl || "https://docs.google.com/spreadsheets/d/1G21qjV4PiWiL-Lc-vfE3X9Bdlo7g0zSP8NMqzEGcz1A/edit?pli=1&gid=311879771#gid=311879771";
  updateMagicLinkPreview();
  renderEmailRecipients();

  const masterBox = document.getElementById('masterAdminExclusionSection');
  masterBox.classList.toggle('hidden', !isMasterAuthenticated);
  if (isMasterAuthenticated) {
    syncSecurityInputsUI();
  }

  document.getElementById('adminModal').classList.remove('hidden');
};
window.closeAdminModal = () => document.getElementById('adminModal').classList.add('hidden');

window.executeNewShabbatReset = async () => {
  const batch = writeBatch(db);
  records.forEach(r => {
    batch.update(doc(db, 'records', r.id), { status: 'none', note: '' });
  });
  batch.update(doc(db, 'config', 'settings'), {
    isClosed: false,
    excludedFromSummaryIds: [],
    guestsCount: 0,
    shvushimCount: 0
  });
  await batch.commit();
  showToast("אופס לקראת שבת חדשה! ✓");
};

window.addNewPerson = async () => {
  const name = document.getElementById('newPersonName').value.trim();
  const shiur = document.getElementById('newPersonShiur').value;
  if (!name) { showToast("הזן שם תלמיד"); return; }
  await setDoc(doc(db, 'records', 'stu_' + Date.now()), {
    name, type: 'student', shiur, status: 'none', note: '', order: 500
  });
  document.getElementById('newPersonName').value = '';
  showToast(`${name} נוסף לרשימה! ✓`);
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
  await updateDoc(doc(db, 'records', editingId), {
    name, shiur, type: shiur === 'אורחים' ? 'guest' : 'student', note
  });
  closeEditModal();
  showToast("הפרטים עודכנו! ✓");
};

window.deletePersonFromModal = async () => {
  if (!editingId) return;
  await deleteDoc(doc(db, 'records', editingId));
  closeEditModal();
  showToast("נמחק מהרשימה");
};

window.setCycleWeek = async (w) => {
  settings.cycleWeek = w;
  settings.isClosed = (w === 3);
  renderCycleButtons();
  await updateDoc(doc(db, 'config', 'settings'), { cycleWeek: w, isClosed: w === 3 });
  showToast(w === 3 ? "עברת לשבוע 3: שבת חופשית (נעול)" : `עברת לשבוע ${w} במחזור ✓`);
};

window.advanceToNextShabbatCycle = async () => {
  const next = settings.cycleWeek >= 3 ? 1 : settings.cycleWeek + 1;
  await executeNewShabbatReset();
  await setCycleWeek(next);
};

window.toggleAutoCloseSchedule = async () => {
  const checked = document.getElementById('autoCloseCheckbox').checked;
  await updateDoc(doc(db, 'config', 'settings'), { autoCloseEnabled: checked });
  showToast(checked ? "סגירה אוטומטית הופעלה ✓" : "סגירה אוטומטית כובתה");
};

window.saveAutoCloseSchedule = async () => {
  const day = Number(document.getElementById('autoCloseDaySelect').value);
  const time = document.getElementById('autoCloseTimeInput').value || "11:00";
  await updateDoc(doc(db, 'config', 'settings'), { autoCloseDay: day, autoCloseTime: time });
  showToast(`מועד הסגירה עודכן לשעה ${time} ✓`);
};

window.saveAdminSettings = async () => {
  await updateDoc(doc(db, 'config', 'settings'), {
    parasha: document.getElementById('adminParashaInput').value.trim(),
    isClosed: document.getElementById('adminLockSelect').value === 'closed'
  });
  showToast("הגדרות השבת נשמרו ✓");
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
  if (!email.includes('@')) { showToast("הזן כתובת מייל תקינה"); return; }
  const updated = [...(settings.summaryEmails || []), {
    email, label, includeStats: true, includeYesNames: true, includePendingNames: true, groupByShiur: true
  }];
  await updateDoc(doc(db, 'config', 'settings'), { summaryEmails: updated });
  document.getElementById('newEmailRecipientInput').value = '';
  document.getElementById('newEmailLabelInput').value = '';
  showToast(`הנמען ${email} נוסף ✓`);
};

window.toggleRecPref = async (idx, key, val) => {
  const updated = [...settings.summaryEmails];
  updated[idx][key] = val;
  await updateDoc(doc(db, 'config', 'settings'), { summaryEmails: updated });
  showToast("הגדרת הנמען עודכנה ✓");
};

window.removeEmailRecipient = async (idx) => {
  const updated = settings.summaryEmails.filter((_, i) => i !== idx);
  await updateDoc(doc(db, 'config', 'settings'), { summaryEmails: updated });
  showToast("המייל הוסר");
};

window.saveWebhookUrl = async () => {
  const url = document.getElementById('appsScriptUrlInput').value.trim();
  settings.webhookUrl = url;
  await updateDoc(doc(db, 'config', 'settings'), { webhookUrl: url });
  showToast("כתובת שרת המיילים נשמרה! ✓");
};

window.saveStudentsSheetUrl = async () => {
  const url = document.getElementById('studentsSheetUrlInput').value.trim();
  if (!url.includes('docs.google.com/spreadsheets')) {
    showToast("הזן כתובת Google Sheets תקינה");
    return;
  }
  settings.studentsSheetUrl = url;
  await updateDoc(doc(db, 'config', 'settings'), { studentsSheetUrl: url });
  showToast("קישור ה-Google Sheets נשמר בענן ✓");
};

window.triggerSheetsSyncNow = async () => {
  if (!settings.webhookUrl) {
    showToast("שגיאה: יש להגדיר קודם כתובת שרת Apps Script");
    return;
  }
  const currentInputUrl = document.getElementById('studentsSheetUrlInput').value.trim();
  if (currentInputUrl && currentInputUrl !== settings.studentsSheetUrl) {
    await saveStudentsSheetUrl();
  }
  showToast("מסנכרן רשימת תלמידים מגוגל שיטס...");
  try {
    await fetch(settings.webhookUrl, {
      method: 'POST',
      mode: 'no-cors',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ trigger: 'syncSheets' })
    });
    showToast("הסנכרון הושלם! הרשימה תתעדכן תוך שניות ✓");
  } catch (e) {
    showToast("שגיאה בחיבור לשרת הסנכרון");
  }
};

window.triggerCloudEmailNow = async () => {
  if (!settings.webhookUrl) {
    showToast("שגיאה: לא הוגדרה כתובת Google Apps Script Web App למטה");
    return;
  }
  if (!settings.summaryEmails || settings.summaryEmails.length === 0) {
    showToast("שגיאה: לא הוגדרו כתובות מייל ברשימת הנמענים");
    return;
  }
  showToast("שולח בקשה לשרת המיילים...");
  try {
    await fetch(settings.webhookUrl, {
      method: 'POST',
      mode: 'no-cors',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ trigger: 'manual' })
    });
    showToast("פקודת שליחת המייל נשלחה לענן! בדוק את המייל תוך מספר שניות ✉️");
  } catch (e) {
    showToast("שגיאה בחיבור לשרת המיילים");
  }
};

window.saveMasterPin = async () => {
  const input = document.getElementById('masterNewPinInput');
  const pin = input.value.trim();
  if (pin.length < 4) { showToast("הקוד חייב להכיל לפחות 4 תווים"); return; }
  await updateDoc(doc(db, 'config', 'security'), { masterPin: pin });
  securityCache.masterPin = pin;
  input.value = pin;
  const urlInput = document.getElementById('appsScriptUrlInput');
  if (urlInput) urlInput.value = settings.webhookUrl || '';
  showToast(`קוד מנהל-העל עודכן ל-${pin} ✓`);
};

window.masterSetGabbaiPin = async () => {
  const input = document.getElementById('masterInitGabbaiPinInput');
  const pin = input.value.trim();
  if (pin.length < 4) { showToast("קוד גבאי חייב להכיל לפחות 4 תווים"); return; }
  if (pin === securityCache.masterPin) { showToast("בחר קוד שונה מקוד מנהל-העל"); return; }
  await updateDoc(doc(db, 'config', 'security'), { adminPin: pin });
  securityCache.adminPin = pin;
  input.value = pin;
  syncSecurityInputsUI();
  showToast(`קוד גבאי רגיל הוגדר ל-${pin} (מצב ON) ✓`);
};

window.masterClearGabbaiPin = async () => {
  await updateDoc(doc(db, 'config', 'security'), { adminPin: "" });
  securityCache.adminPin = "";
  document.getElementById('masterInitGabbaiPinInput').value = "";
  syncSecurityInputsUI();
  showToast("גישת גבאי רגיל בוטלה (מצב OFF) ✓");
};

window.toggleStudentGateEnabled = async () => {
  const enabled = document.getElementById('studentGateEnabledCheckbox').checked;
  await updateDoc(doc(db, 'config', 'settings'), { studentGateEnabled: enabled });
  showToast(enabled ? "קוד כניסה לתלמידים הופעל ✓" : "קוד כניסה לתלמידים כובה");
};

window.updateMagicLinkPreview = () => {
  const code = document.getElementById('studentGateCodeInput').value.trim() || "7744";
  document.getElementById('magicLinkPreviewInput').value = `${window.location.origin}${window.location.pathname}?code=${encodeURIComponent(code)}`;
};

window.copyMagicLink = async () => {
  const code = document.getElementById('studentGateCodeInput').value.trim();
  if (code) await updateDoc(doc(db, 'config', 'security'), { studentCode: code });
  navigator.clipboard.writeText(document.getElementById('magicLinkPreviewInput').value);
  showToast("קישור הקסם נשמר והועתק! ✓");
};

function checkScheduledAutoClose() {
  if (!settings.autoCloseEnabled || settings.cycleWeek === 3 || settings.isClosed) return;
  const now = new Date();
  const [h, m] = (settings.autoCloseTime || "11:00").split(":").map(Number);
  if ((now.getDay() === settings.autoCloseDay && (now.getHours() * 60 + now.getMinutes()) >= (h * 60 + m)) || (now.getDay() > settings.autoCloseDay && now.getDay() <= 5)) {
    updateDoc(doc(db, 'config', 'settings'), { isClosed: true });
  }
}

async function updateAutomaticIsraeliParasha() {
  try {
    const now = new Date();
    const diff = (6 - now.getDay() + 7) % 7;
    const shabbat = new Date(now.getFullYear(), now.getMonth(), now.getDate() + diff);
    const res = await fetch(`https://www.hebcal.com/shabbat?cfg=json&geonameid=281184&M=on&lg=he&gy=${shabbat.getFullYear()}&gm=${shabbat.getMonth() + 1}&gd=${shabbat.getDate()}`);
    const data = await res.json();
    const p = data.items?.find(i => i.category === 'parashat');
    if (p?.hebrew && p.hebrew !== settings.parasha) {
      await updateDoc(doc(db, 'config', 'settings'), { parasha: p.hebrew });
    }
  } catch (e) {}
}

window.selectCategory = (c) => { selectedCategory = c; renderAll(); };
window.handleSearch = () => {
  document.getElementById('clearSearchBtn').classList.toggle('hidden', !document.getElementById('searchInput').value);
  renderAll();
};
window.clearSearch = () => { document.getElementById('searchInput').value = ''; handleSearch(); };
window.resetFilters = () => { clearSearch(); selectedCategory = 'all'; renderAll(); };
window.toggleTheme = () => document.documentElement.classList.toggle('dark');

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
