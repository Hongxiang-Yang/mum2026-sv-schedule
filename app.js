(() => {
  "use strict";

  const CFG = window.MUM_CONFIG || {};
  const STORAGE_API_KEY = "mum2026_apps_script_url";
  const STORAGE_SHEET_KEY = "mum2026_sheet_url";
  const STORAGE_SV_KEY = "mum2026_selected_sv";
  const STORAGE_THEME_KEY = "mum2026_theme";
  const STORAGE_DRAFT_KEY = "mum2026_local_assignments_v8";
  const SESSION_ADMIN_KEY = "mum2026_admin_unlocked";

  const DAYS_META = [
    { date: "2026-12-01", label: "Tuesday, Dec 1", short: "Tue, Dec 1", venue: "ARC 224 (DC) · ARC 237A/B/C (Workshops)" },
    { date: "2026-12-02", label: "Wednesday, Dec 2", short: "Wed, Dec 2", venue: "ARC 237ABC" },
    { date: "2026-12-03", label: "Thursday, Dec 3", short: "Thu, Dec 3", venue: "ARC 237ABC" },
    { date: "2026-12-04", label: "Friday, Dec 4", short: "Fri, Dec 4", venue: "ARC 237ABC" },
  ];

  const state = {
    data: null,
    serverData: null,
    sourceMode: "draft", // live | draft | error | loading
    lastSyncedAt: null,
    adminSyncingCount: 0,
    pendingOps: [],
    opSeq: 0,
    syncQueuePromise: Promise.resolve(),
    activeView: "schedule", // schedule | my-shifts | fairness | admin
    dayFilter: "2026-12-01",
    searchQuery: "",
    selectedSV: "",
    adminUnlocked: sessionStorage.getItem(SESSION_ADMIN_KEY) === "1",
    toastTimer: null,
    refreshTimer: null,
  };

  function isScheduleLocked() {
    return Boolean(state.data && state.data.conference && state.data.conference.locked);
  }

  function isSyncing() {
    return state.pendingOps.length > 0 || state.adminSyncingCount > 0;
  }

  function isDragAllowed() {
    // Allow instant 0ms consecutive drags once initial live check finishes (never block between drags!)
    return Boolean(state.data && !isScheduleLocked() && state.sourceMode !== "loading");
  }

  function esc(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function showToast(msg) {
    const el = document.getElementById("toast");
    if (!el) return;
    el.textContent = msg;
    el.classList.remove("hidden");
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(() => el.classList.add("hidden"), 2800);
  }

  function getApiUrl() {
    const params = new URLSearchParams(window.location.search);
    const paramApi = params.get("api");
    if (paramApi !== null) {
      const cleaned = paramApi.trim();
      return cleaned.toLowerCase() === "offline" ? "" : cleaned;
    }
    const saved = localStorage.getItem(STORAGE_API_KEY);
    if (saved) return saved.trim();
    return (CFG.APPS_SCRIPT_URL || "").trim();
  }

  function getSheetUrl() {
    const saved = localStorage.getItem(STORAGE_SHEET_KEY);
    if (saved) return saved.trim();
    return (CFG.GOOGLE_SHEET_URL || "").trim();
  }

  function getAdminPasscode() {
    return String(CFG.ADMIN_PASSCODE || "mum2026");
  }

  function getGlasgowDate() {
    const tz = CFG.CONFERENCE_TIMEZONE || "Europe/London";
    const fmt = new Intl.DateTimeFormat("en-GB", {
      timeZone: tz,
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
    });
    const parts = Object.fromEntries(fmt.formatToParts(new Date()).map((p) => [p.type, p.value]));
    return `${parts.year}-${parts.month}-${parts.day}`;
  }

  function formatHours(h) {
    const rounded = Math.round(h * 10) / 10;
    return Number.isInteger(rounded) ? `${rounded}.0h` : `${rounded}h`;
  }

  function getSlotLanes(slot) {
    return Array.isArray(slot.lanes) ? slot.lanes.filter((ln) => ln.req > 0 || (ln.assigned && ln.assigned.length > 0)) : [];
  }

  function getSlotRequiredTotal(slot) {
    return getSlotLanes(slot).reduce((sum, ln) => sum + Number(ln.req || 0), 0);
  }

  function getSlotAllNames(slot) {
    const out = [];
    getSlotLanes(slot).forEach((ln) => {
      (ln.assigned || []).forEach((n) => out.push(n));
    });
    return out;
  }

  function timeToMinutes(hhmm) {
    const m = /^(\d{1,2}):(\d{2})/.exec(String(hhmm || "").trim());
    return m ? Number(m[1]) * 60 + Number(m[2]) : null;
  }

  function slotsOverlap(slotA, slotB) {
    if (!slotA || !slotB || slotA.date !== slotB.date) return false;
    if (slotA.id === slotB.id) return true;
    const sA = timeToMinutes(slotA.start);
    const eA = timeToMinutes(slotA.end);
    const sB = timeToMinutes(slotB.start);
    const eB = timeToMinutes(slotB.end);
    if (sA === null || eA === null || sB === null || eB === null) return false;
    return sA < eB && sB < eA;
  }

  function findOverlappingAssignment(data, name, targetSlot, excludeFromSlotId = "", excludeFromLaneId = "") {
    if (!data || !name || !targetSlot) return null;
    for (const s of data.slots || []) {
      if (!slotsOverlap(s, targetSlot)) continue;
      for (const ln of getSlotLanes(s)) {
        if (s.id === excludeFromSlotId && ln.id === excludeFromLaneId) continue;
        if ((ln.assigned || []).includes(name)) {
          return { slot: s, lane: ln };
        }
      }
    }
    return null;
  }

  function getSlotConflictNames(slot) {
    const counts = {};
    getSlotAllNames(slot).forEach((n) => {
      counts[n] = (counts[n] || 0) + 1;
    });
    const bad = new Set(Object.keys(counts).filter((n) => counts[n] > 1));
    const slots = (state.data && state.data.slots) || [];
    for (const other of slots) {
      if (!other || other.id === slot.id || !slotsOverlap(slot, other)) continue;
      const otherNames = new Set(getSlotAllNames(other));
      getSlotAllNames(slot).forEach((n) => {
        if (otherNames.has(n)) bad.add(n);
      });
    }
    return bad;
  }

  function getDuplicateNames(slot) {
    return getSlotConflictNames(slot);
  }

  function getQuotaBadges() {
    return Number(state.data?.conference?.badgesPerVolunteer || 9);
  }

  function getVolunteerQuota(name) {
    const fallback = getQuotaBadges();
    const v = (state.data?.volunteers || []).find((item) => item.name === name);
    const q = Number(v?.quota || 0);
    return q > 0 ? q : fallback;
  }

  function computeVolunteerStats(data) {
    const names = (data.volunteers || []).map((v) => v.name);
    const map = {};
    names.forEach((n) => {
      map[n] = {
        name: n,
        count: 0,
        total: 0,
        byDay: {
          "2026-12-01": 0,
          "2026-12-02": 0,
          "2026-12-03": 0,
          "2026-12-04": 0,
        },
        shifts: [],
      };
    });

    (data.slots || []).forEach((slot) => {
      const dur = Number(slot.duration || 0);
      getSlotLanes(slot).forEach((ln) => {
        (ln.assigned || []).forEach((name) => {
          if (!map[name]) {
            map[name] = {
              name,
              count: 0,
              total: 0,
              byDay: { "2026-12-01": 0, "2026-12-02": 0, "2026-12-03": 0, "2026-12-04": 0 },
              shifts: [],
            };
          }
          map[name].count += 1;
          map[name].total += dur;
          map[name].byDay[slot.date] = (map[name].byDay[slot.date] || 0) + dur;
          map[name].shifts.push({ slot, lane: ln });
        });
      });
    });

    return Object.values(map);
  }

  // ---------- Persistence (Google Sheets + Local Draft) ----------
  function saveLocalDraft() {
    if (!state.data || getApiUrl()) return;
    const map = {};
    state.data.slots.forEach((s) => {
      const lanesMap = {};
      (s.lanes || []).forEach((ln) => {
        lanesMap[ln.id] = {
          label: ln.label,
          req: ln.req,
          assigned: [...(ln.assigned || [])],
        };
      });
      map[s.id] = lanesMap;
    });
    localStorage.setItem(STORAGE_DRAFT_KEY, JSON.stringify(map));
  }

  function applyLocalDraftIfNoApi(data) {
    if (getApiUrl()) return data;
    try {
      const raw = localStorage.getItem(STORAGE_DRAFT_KEY);
      if (!raw) return data;
      const savedMap = JSON.parse(raw);
      data.slots.forEach((s) => {
        const lanesSaved = savedMap[s.id];
        if (!lanesSaved || !Array.isArray(s.lanes)) return;
        s.lanes.forEach((ln) => {
          const entry = lanesSaved[ln.id];
          if (!entry) return;
          if (typeof entry.label === "string") ln.label = entry.label;
          if (typeof entry.req === "number") ln.req = entry.req;
          if (Array.isArray(entry.assigned)) ln.assigned = entry.assigned;
        });
      });
    } catch (err) {
      console.warn("Could not read local draft:", err);
    }
    return data;
  }

  async function postApiAction(payloadBody) {
    const apiUrl = getApiUrl();
    if (!apiUrl) return null;
    const res = await fetch(apiUrl, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify(payloadBody),
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return await res.json();
  }

  function applyOpToSnapshot(data, op) {
    if (!data || !Array.isArray(data.slots) || !op) return;
    const findIn = (sid, lid) => {
      const slot = data.slots.find((s) => s.id === sid);
      const lane = slot ? (slot.lanes || []).find((ln) => ln.id === lid) : null;
      return { slot, lane };
    };

    if (op.type === "claim") {
      const { slot, lane } = findIn(op.slotId, op.laneId);
      if (!slot || !lane) return;
      lane.assigned = lane.assigned || [];
      if (!lane.assigned.includes(op.name) && lane.assigned.length < lane.req && !findOverlappingAssignment(data, op.name, slot)) {
        lane.assigned.push(op.name);
      }
    } else if (op.type === "release") {
      const { lane } = findIn(op.slotId, op.laneId);
      if (!lane || !Array.isArray(lane.assigned)) return;
      const idx = lane.assigned.indexOf(op.name);
      if (idx !== -1) lane.assigned.splice(idx, 1);
    } else if (op.type === "move") {
      const src = findIn(op.fromSlotId, op.fromLaneId);
      const dst = findIn(op.slotId, op.laneId);
      if (!src.lane || !dst.slot || !dst.lane) return;
      const overlap = findOverlappingAssignment(data, op.name, dst.slot, op.fromSlotId, op.fromLaneId);
      if (Array.isArray(src.lane.assigned)) {
        const idx = src.lane.assigned.indexOf(op.name);
        if (idx !== -1) src.lane.assigned.splice(idx, 1);
      }
      dst.lane.assigned = dst.lane.assigned || [];
      if (!dst.lane.assigned.includes(op.name) && dst.lane.assigned.length < dst.lane.req && !overlap) {
        dst.lane.assigned.push(op.name);
      }
    }
  }

  function applyServerSnapshotWithQueue(serverPayload) {
    state.serverData = serverPayload;
    if (state.pendingOps.length === 0) {
      state.data = serverPayload;
      return;
    }
    const merged = JSON.parse(JSON.stringify(serverPayload));
    for (const item of state.pendingOps) {
      applyOpToSnapshot(merged, item.op);
    }
    state.data = merged;
  }

  async function refreshAuthoritativeState() {
    const apiUrl = getApiUrl();
    if (!apiUrl) return;
    try {
      const sep = apiUrl.includes("?") ? "&" : "?";
      const res = await fetch(`${apiUrl}${sep}_t=${Date.now()}`, { cache: "no-store" });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (json && Array.isArray(json.slots)) {
        state.sourceMode = "live";
        state.lastSyncedAt = new Date();
        applyServerSnapshotWithQueue(json);
      }
    } catch (err) {
      console.warn("Could not refresh authoritative sheet:", err);
    }
  }

  function enqueueMutation(op, actionPayload, laneKey = "", fallbackUpdatePayload = null) {
    saveLocalDraft();
    const apiUrl = getApiUrl();
    if (!apiUrl) {
      renderAll();
      return;
    }

    const opEntry = {
      id: ++state.opSeq,
      op,
      actionPayload,
      fallbackUpdatePayload,
      laneKey,
    };
    state.pendingOps.push(opEntry);
    renderAll();

    state.syncQueuePromise = state.syncQueuePromise.then(async () => {
      const savedScrollY = window.scrollY;
      try {
        let json = await postApiAction(opEntry.actionPayload);

        // Graceful compatibility if user hasn't re-deployed the updated Code.gs yet
        if (json && !json.ok && json.error === "Unsupported action") {
          if (opEntry.fallbackUpdatePayload) {
            json = await postApiAction(opEntry.fallbackUpdatePayload);
          } else {
            showToast("Please update & deploy new Code.gs version in Apps Script to enable this feature.");
            state.pendingOps = state.pendingOps.filter((item) => item.id !== opEntry.id);
            await refreshAuthoritativeState();
            return;
          }
        }

        state.pendingOps = state.pendingOps.filter((item) => item.id !== opEntry.id);

        if (json && Array.isArray(json.slots)) {
          state.sourceMode = "live";
          state.lastSyncedAt = new Date();
          if (!json.ok && json.error) {
            showToast(json.error);
            if (json.locked) {
              state.pendingOps = [];
            }
          }
          applyServerSnapshotWithQueue(json);
        } else {
          if (json && json.error) showToast(`Sync error: ${json.error}`);
          await refreshAuthoritativeState();
        }
      } catch (err) {
        console.warn("Failed to sync mutation to Google Sheets:", err);
        state.pendingOps = state.pendingOps.filter((item) => item.id !== opEntry.id);
        state.sourceMode = "error";
        showToast("Sync interrupted — refreshing live sheet...");
        await refreshAuthoritativeState();
      } finally {
        renderAll({ fromSync: true });
        if (Math.abs(window.scrollY - savedScrollY) > 8) {
          window.scrollTo({ top: savedScrollY, behavior: "instant" });
        }
      }
    });
  }

  async function syncLaneConfigsToServer(laneConfigs) {
    saveLocalDraft();
    const apiUrl = getApiUrl();
    if (!apiUrl) return true;
    state.adminSyncingCount += 1;
    renderSyncStatus();
    try {
      const json = await postApiAction({
        action: "update_lane_configs",
        adminPasscode: getAdminPasscode(),
        laneConfigs,
      });
      if (json && json.ok && Array.isArray(json.slots)) {
        state.sourceMode = "live";
        state.lastSyncedAt = new Date();
        applyServerSnapshotWithQueue(json);
        return true;
      }
      if (json && json.error) showToast(`Sync error: ${json.error}`);
      return false;
    } catch (err) {
      console.warn("Failed to sync lane configs:", err);
      state.sourceMode = "error";
      renderSyncStatus();
      return false;
    } finally {
      state.adminSyncingCount = Math.max(0, state.adminSyncingCount - 1);
      renderAll({ fromSync: true });
    }
  }

  async function syncVolunteerQuotasToServer(quotas) {
    const apiUrl = getApiUrl();
    if (!apiUrl) {
      (state.data?.volunteers || []).forEach((v) => {
        const hit = quotas.find((q) => q.name === v.name);
        if (hit) v.quota = hit.quota;
      });
      renderAll();
      return true;
    }

    state.adminSyncingCount += 1;
    renderSyncStatus();
    try {
      const json = await postApiAction({
        action: "update_volunteer_quotas",
        adminPasscode: getAdminPasscode(),
        quotas,
      });
      if (json && json.ok && Array.isArray(json.slots)) {
        state.sourceMode = "live";
        state.lastSyncedAt = new Date();
        applyServerSnapshotWithQueue(json);
        return true;
      }
      if (json && json.error === "Unsupported action") {
        showToast("Please update & redeploy Code.gs (New version) in Google Apps Script to save custom quotas.");
      } else if (json && json.error) {
        showToast(`Sync error: ${json.error}`);
      }
      return false;
    } catch (err) {
      console.warn("Failed to sync volunteer quotas:", err);
      state.sourceMode = "error";
      renderSyncStatus();
      return false;
    } finally {
      state.adminSyncingCount = Math.max(0, state.adminSyncingCount - 1);
      renderAll({ fromSync: true });
    }
  }

  async function removeVolunteerFromRoster(name) {
    if (!name || !state.data) return false;
    const apiUrl = getApiUrl();
    if (!apiUrl) {
      state.data.volunteers = (state.data.volunteers || []).filter((v) => v.name !== name);
      if (state.selectedSV === name) state.selectedSV = "";
      populateVolunteerSelects();
      renderAll();
      return true;
    }

    state.adminSyncingCount += 1;
    renderSyncStatus();
    try {
      const json = await postApiAction({
        action: "remove_volunteer",
        adminPasscode: getAdminPasscode(),
        name,
      });
      if (json && json.ok && Array.isArray(json.slots)) {
        state.sourceMode = "live";
        state.lastSyncedAt = new Date();
        if (state.selectedSV === name) state.selectedSV = "";
        applyServerSnapshotWithQueue(json);
        populateVolunteerSelects();
        return true;
      }
      if (json && json.error === "Unsupported action") {
        showToast("Please update & redeploy Code.gs (New version) OR delete their row in Google Sheets → Volunteers.");
      } else if (json && json.error) {
        showToast(json.error);
      }
      return false;
    } catch (err) {
      console.warn("Failed to remove volunteer:", err);
      state.sourceMode = "error";
      renderSyncStatus();
      return false;
    } finally {
      state.adminSyncingCount = Math.max(0, state.adminSyncingCount - 1);
      renderAll({ fromSync: true });
    }
  }

  async function setScheduleLock(nextLocked) {
    const apiUrl = getApiUrl();
    if (!apiUrl) {
      if (state.data && state.data.conference) {
        state.data.conference.locked = Boolean(nextLocked);
      }
      renderAll();
      return true;
    }

    state.adminSyncingCount += 1;
    renderSyncStatus();
    try {
      const json = await postApiAction({
        action: "set_schedule_lock",
        locked: Boolean(nextLocked),
        adminPasscode: getAdminPasscode(),
      });
      if (json && json.ok && Array.isArray(json.slots)) {
        state.sourceMode = "live";
        state.lastSyncedAt = new Date();
        applyServerSnapshotWithQueue(json);
        return true;
      }
      if (json && json.error === "Unsupported action") {
        showToast("Please update & redeploy Code.gs (New version) in Google Apps Script to enable Schedule Lock.");
      } else if (json && json.error) {
        showToast(`Lock error: ${json.error}`);
      }
      return false;
    } catch (err) {
      console.warn("Failed to set schedule lock:", err);
      state.sourceMode = "error";
      renderSyncStatus();
      return false;
    } finally {
      state.adminSyncingCount = Math.max(0, state.adminSyncingCount - 1);
      renderAll();
    }
  }

  async function bulkSyncToServer() {
    saveLocalDraft();
    const apiUrl = getApiUrl();
    if (!apiUrl || !state.data) return;
    state.adminSyncingCount += 1;
    renderSyncStatus();
    try {
      const json = await postApiAction({
        action: "bulk_sync",
        adminPasscode: getAdminPasscode(),
        slots: state.data.slots.map((s) => ({
          id: s.id,
          lanes: (s.lanes || []).map((ln) => ({ id: ln.id, assigned: ln.assigned || [] })),
        })),
      });
      if (json && json.ok && Array.isArray(json.slots)) {
        state.sourceMode = "live";
        state.lastSyncedAt = new Date();
        applyServerSnapshotWithQueue(json);
      }
    } catch (err) {
      console.warn("Bulk sync failed:", err);
      state.sourceMode = "error";
      renderSyncStatus();
    } finally {
      state.adminSyncingCount = Math.max(0, state.adminSyncingCount - 1);
      renderAll({ fromSync: true });
    }
  }

  async function loadScheduleData(manual = false) {
    if (!manual && isSyncing()) return;

    const refreshIcon = document.getElementById("refresh-icon");
    if (manual && refreshIcon) refreshIcon.classList.add("spin");

    const apiUrl = getApiUrl();
    const fallbackUrl = CFG.FALLBACK_JSON_URL || "./data/schedule.json";

    // ── Phase 1: render local snapshot ONLY on initial boot before state.data exists ──
    if (!state.data) {
      try {
        const res = await fetch(`${fallbackUrl}?_t=${Date.now()}`, { cache: "no-store" });
        if (res.ok) {
          const json = await res.json();
          if (json && Array.isArray(json.slots)) {
            state.data = apiUrl ? json : applyLocalDraftIfNoApi(json);
            state.sourceMode = apiUrl ? "loading" : "draft";
            state.lastSyncedAt = new Date();
            populateVolunteerSelects();
            renderAll();
          }
        }
      } catch (_) { /* ignore – will try live below */ }
    }

    // ── Phase 2: fetch authoritative live snapshot from Google Sheets ──
    if (apiUrl) {
      try {
        const sep = apiUrl.includes("?") ? "&" : "?";
        const res = await fetch(`${apiUrl}${sep}_t=${Date.now()}`, { cache: "no-store" });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        const json = await res.json();
        if (json && Array.isArray(json.slots)) {
          const savedScrollY = window.scrollY;
          state.sourceMode = "live";
          state.lastSyncedAt = new Date();
          applyServerSnapshotWithQueue(json);
          populateVolunteerSelects();
          renderAll({ fromSync: true });
          if (Math.abs(window.scrollY - savedScrollY) > 8) {
            window.scrollTo({ top: savedScrollY, behavior: "instant" });
          }
        }
      } catch (err) {
        console.warn("Live Apps Script fetch failed, keeping current snapshot:", err);
        if (state.sourceMode === "loading") state.sourceMode = "error";
        renderAll({ fromSync: true });
      }
    }

    if (manual && refreshIcon) {
      setTimeout(() => refreshIcon.classList.remove("spin"), 350);
    }
  }

  // ---------- Drag-and-Drop Mutations ----------
  function findLane(slotId, laneId) {
    const slot = state.data?.slots?.find((s) => s.id === slotId);
    if (!slot) return { slot: null, lane: null };
    const lane = (slot.lanes || []).find((ln) => ln.id === laneId) || null;
    return { slot, lane };
  }

  function assignVolunteerToLane(name, slotId, laneId, fromSlotId = "", fromLaneId = "") {
    if (!state.data || !name) return;
    if (isScheduleLocked()) {
      showToast("Schedule is locked by organizers.");
      return;
    }
    if (state.sourceMode === "loading") {
      showToast("Checking live status — ready in a moment.");
      return;
    }

    const { slot, lane } = findLane(slotId, laneId);
    if (!slot || !lane) return;

    if (fromSlotId === slotId && fromLaneId === laneId) return;

    const isMove = Boolean(fromSlotId && fromLaneId);
    const personQuota = getVolunteerQuota(name);
    if (!isMove) {
      const stats = computeVolunteerStats(state.data);
      const person = stats.find((v) => v.name === name);
      if (person && person.count >= personQuota) {
        showToast(`${name} has already used all ${personQuota} shift badges.`);
        return;
      }
    }

    const targetList = lane.assigned || [];
    if (targetList.length >= lane.req) {
      showToast(`${lane.label} is already full (${targetList.length}/${lane.req}).`);
      return;
    }

    const overlap = findOverlappingAssignment(
      state.data,
      name,
      slot,
      isMove ? fromSlotId : "",
      isMove ? fromLaneId : ""
    );
    if (overlap) {
      const msg = overlap.slot.id === slot.id
        ? `${name} is already assigned to ${slot.start}–${slot.end}.`
        : `${name} has an overlapping shift (${overlap.slot.title} · ${overlap.slot.start}–${overlap.slot.end}).`;
      showToast(msg);
      return;
    }

    if (isMove) {
      const foundSrc = findLane(fromSlotId, fromLaneId);
      if (foundSrc.lane && Array.isArray(foundSrc.lane.assigned)) {
        const idx = foundSrc.lane.assigned.indexOf(name);
        if (idx !== -1) foundSrc.lane.assigned.splice(idx, 1);
      }
    }

    targetList.push(name);
    lane.assigned = targetList;

    const updatedStats = computeVolunteerStats(state.data).find((v) => v.name === name);
    if (updatedStats && updatedStats.count === personQuota && !isMove) {
      showToast(`${name}: all ${personQuota} shifts placed (${formatHours(updatedStats.total)})!`);
    } else {
      showToast(`${name} placed in ${lane.label} (${slot.start}–${slot.end})`);
    }

    const laneKey = `${slot.id}__${lane.id}`;
    if (isMove) {
      enqueueMutation(
        { type: "move", fromSlotId, fromLaneId, slotId, laneId, name },
        { action: "move_lane", fromSlotId, fromLaneId, slotId, laneId, name },
        laneKey
      );
    } else {
      enqueueMutation(
        { type: "claim", slotId, laneId, name },
        { action: "claim_lane", slotId, laneId, name },
        laneKey,
        { action: "update_lane", slotId: slot.id, laneId: lane.id, assigned: [...lane.assigned] }
      );
    }
  }

  function removeVolunteerFromLane(name, slotId, laneId) {
    if (!state.data) return;
    if (isScheduleLocked()) {
      showToast("Schedule is locked by organizers.");
      return;
    }
    if (state.sourceMode === "loading") {
      showToast("Checking live status — ready in a moment.");
      return;
    }
    const { slot, lane } = findLane(slotId, laneId);
    if (!slot || !lane || !Array.isArray(lane.assigned)) return;
    const idx = lane.assigned.indexOf(name);
    if (idx === -1) return;
    lane.assigned.splice(idx, 1);
    enqueueMutation(
      { type: "release", slotId, laneId, name },
      { action: "release_lane", slotId, laneId, name },
      `${slot.id}__${lane.id}`,
      { action: "update_lane", slotId: slot.id, laneId: lane.id, assigned: [...lane.assigned] }
    );
  }

  // Backend-only helpers (no public buttons)
  function autoFillRemainingIntoQuickResponse() {
    if (!state.data) return 0;
    const stats = computeVolunteerStats(state.data);
    const remainingMap = {};
    const hoursMap = {};
    stats.forEach((v) => {
      remainingMap[v.name] = Math.max(0, getVolunteerQuota(v.name) - v.count);
      hoursMap[v.name] = v.total;
    });

    const colorRank = (ln) => (ln.color === "qr" ? 0 : ln.color === "reg" ? 1 : 2);
    const openSeats = [];
    for (const slot of state.data.slots) {
      for (const ln of getSlotLanes(slot)) {
        const cur = (ln.assigned || []).length;
        for (let k = cur; k < ln.req; k++) {
          openSeats.push({ slot, lane: ln });
        }
      }
    }

    openSeats.sort((a, b) => {
      if (b.slot.duration !== a.slot.duration) return b.slot.duration - a.slot.duration;
      return colorRank(a.lane) - colorRank(b.lane);
    });

    let placed = 0;
    const leftoverSeats = [];
    for (const { slot, lane } of openSeats) {
      const candidates = Object.keys(remainingMap)
        .filter((n) => remainingMap[n] > 0 && !getSlotAllNames(slot).includes(n));
      if (!candidates.length) {
        leftoverSeats.push({ slot, lane });
        continue;
      }
      candidates.sort((a, b) => {
        if (slot.duration >= 1.5) {
          if (Math.abs(hoursMap[a] - hoursMap[b]) > 0.01) return hoursMap[a] - hoursMap[b];
        } else {
          if (Math.abs(hoursMap[a] - hoursMap[b]) > 0.01) return hoursMap[b] - hoursMap[a];
        }
        return remainingMap[b] - remainingMap[a];
      });
      const chosen = candidates[0];
      lane.assigned.push(chosen);
      remainingMap[chosen] -= 1;
      hoursMap[chosen] += Number(slot.duration || 0);
      placed += 1;
    }

    for (const { slot, lane } of leftoverSeats) {
      const needVol = Object.keys(remainingMap).find((n) => remainingMap[n] > 0);
      if (!needVol) break;
      const inSlot = new Set(getSlotAllNames(slot));
      let repaired = false;
      const otherSlots = [...state.data.slots].sort((a, b) => (a.duration === slot.duration ? 0 : 1) - (b.duration === slot.duration ? 0 : 1));
      for (const s2 of otherSlots) {
        if (s2.id === slot.id || getSlotAllNames(s2).includes(needVol)) continue;
        for (const ln2 of getSlotLanes(s2)) {
          const list2 = ln2.assigned || [];
          const swapIdx = list2.findIndex((other) => !inSlot.has(other));
          if (swapIdx !== -1) {
            const moved = list2[swapIdx];
            list2[swapIdx] = needVol;
            lane.assigned.push(moved);
            remainingMap[needVol] -= 1;
            hoursMap[needVol] += Number(s2.duration || 0);
            hoursMap[moved] += Number(slot.duration || 0) - Number(s2.duration || 0);
            placed += 1;
            repaired = true;
            break;
          }
        }
        if (repaired) break;
      }
    }

    renderAll();
    bulkSyncToServer();
    return placed;
  }

  function resetAllAssignments() {
    if (!state.data) return;
    state.data.slots.forEach((s) => {
      (s.lanes || []).forEach((ln) => {
        ln.assigned = [];
      });
    });
    renderAll();
    bulkSyncToServer();
  }

  window.MUM_BACKEND = {
    autoFillRemaining: autoFillRemainingIntoQuickResponse,
    resetAll: resetAllAssignments,
  };

  // ---------- Rendering ----------
  function renderSyncStatus() {
    const pill = document.getElementById("sync-status-pill");
    const label = document.getElementById("sync-label");
    const footer = document.getElementById("last-updated-footer");
    const locked = isScheduleLocked();

    pill.classList.remove("live", "error", "loading", "syncing", "locked");
    if (isSyncing()) {
      pill.classList.add("syncing");
      const qLen = state.pendingOps.length;
      label.textContent = qLen > 1 ? `Saving (${qLen})…` : "Saving…";
    } else if (state.sourceMode === "loading") {
      pill.classList.add("loading");
      label.textContent = "Connecting…";
    } else if (state.sourceMode === "error") {
      pill.classList.add("error");
      label.textContent = "Sync Error · Draft";
    } else if (locked) {
      pill.classList.add("locked");
      label.textContent = state.sourceMode === "live" ? "Locked · Google Sheets" : "Locked · Draft";
    } else if (state.sourceMode === "live") {
      pill.classList.add("live");
      label.textContent = "Live · Google Sheets";
    } else {
      label.textContent = "Local Draft";
    }

    if (state.lastSyncedAt) {
      footer.textContent = `Last synced: ${state.lastSyncedAt.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit", second: "2-digit" })}`;
    }
  }

  function renderNavActiveState() {
    document.querySelectorAll("[data-day-tab]").forEach((btn) => {
      const active = state.activeView === "schedule" && btn.dataset.dayTab === state.dayFilter;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", String(active));
    });
    document.querySelectorAll("[data-view-tab]").forEach((btn) => {
      const active = btn.dataset.viewTab === state.activeView;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", String(active));
    });
    document.querySelectorAll(".tab-panel").forEach((panel) => {
      panel.classList.toggle("active", panel.id === `tab-${state.activeView}`);
    });
  }

  function renderVolunteerPool() {
    const poolEl = document.getElementById("volunteer-token-pool");
    const poolCard = document.getElementById("pool-drop-zone");
    const lockPill = document.getElementById("pool-lock-pill");
    const hintEl = document.getElementById("pool-hint");
    const defaultQuota = getQuotaBadges();
    const stats = computeVolunteerStats(state.data);
    const locked = isScheduleLocked();
    const canDrag = isDragAllowed();
    const hasCustomQuotas = stats.some((v) => getVolunteerQuota(v.name) !== defaultQuota);

    if (poolCard) poolCard.classList.toggle("is-locked", locked);
    if (lockPill) lockPill.classList.toggle("hidden", !locked);

    if (locked) {
      hintEl.textContent = "Bidding is currently locked by organizers (view-only mode).";
    } else if (state.sourceMode === "loading") {
      hintEl.textContent = "Checking live shift availability and lock status…";
    } else if (hasCustomQuotas) {
      hintEl.innerHTML = `Drag your name badge from here into any open task slot below. Default limit is <strong>${defaultQuota}</strong> shift badges (extra shifts enabled where approved).`;
    } else {
      hintEl.innerHTML = `Drag your name badge from here into any open task slot below. Everyone starts with <strong>${defaultQuota}</strong> shift badges.`;
    }

    poolEl.innerHTML = stats.map((v) => {
      const personQuota = getVolunteerQuota(v.name);
      const remaining = Math.max(0, personQuota - v.count);
      const isExhausted = remaining === 0;
      const draggable = canDrag && !isExhausted;
      const cls = [
        "token-badge",
        isExhausted ? "exhausted" : "",
      ].filter(Boolean).join(" ");

      let titleText = `Drag ${v.name} onto a shift below (${remaining} left · max ${personQuota})`;
      if (locked) titleText = "Schedule is locked by organizers";
      else if (isExhausted) titleText = `${v.name}: all ${personQuota} badges placed`;
      else if (state.sourceMode === "loading") titleText = "Connecting to Google Sheets…";

      return `
        <div class="${cls}"
             draggable="${draggable}"
             data-pool-sv="${esc(v.name)}"
             title="${esc(titleText)}">
          <span>${esc(v.name)}</span>
          <span class="token-count">${isExhausted ? "Done" : remaining}</span>
          <span class="token-hours">${formatHours(v.total)}</span>
        </div>
      `;
    }).join("");
  }

  function renderScheduleTab() {
    const slots = (state.data && state.data.slots) || [];
    const q = state.searchQuery.trim().toLowerCase();

    const headingEl = document.getElementById("schedule-active-heading");
    if (state.dayFilter === "all") {
      headingEl.textContent = "All 4 Days (Tue Dec 1 – Fri Dec 4)";
    } else {
      const dayMeta = DAYS_META.find((d) => d.date === state.dayFilter);
      headingEl.textContent = dayMeta ? `${dayMeta.label} · ${dayMeta.venue}` : state.dayFilter;
    }

    const container = document.getElementById("schedule-days-container");
    const htmlParts = [];

    for (const dayInfo of DAYS_META) {
      if (state.dayFilter !== "all" && state.dayFilter !== dayInfo.date) continue;

      const daySlots = slots.filter((s) => {
        if (s.date !== dayInfo.date) return false;
        if (!q) return true;
        const allNames = getSlotAllNames(s).join(" ").toLowerCase();
        const detailsText = (s.details || []).map((d) => `${d.track} ${d.room} ${d.title}`).join(" ").toLowerCase();
        const lanesText = getSlotLanes(s).map((ln) => ln.label).join(" ").toLowerCase();
        return (
          s.title.toLowerCase().includes(q) ||
          s.room.toLowerCase().includes(q) ||
          allNames.includes(q) ||
          detailsText.includes(q) ||
          lanesText.includes(q)
        );
      });

      if (!daySlots.length) continue;

      const rowsHtml = daySlots.map((s) => {
        const dups = getDuplicateNames(s);
        const lanes = getSlotLanes(s);
        const reqTot = getSlotRequiredTotal(s);
        const assTot = getSlotAllNames(s).length;
        const isDashRow = lanes.length === 0;

        let rightContentHtml = "";
        if (isDashRow) {
          rightContentHtml = `
            <div class="lanes-grid dash-only">
              <div class="dash-cell">—</div>
              <div class="dash-cell">—</div>
              <div class="dash-cell">—</div>
            </div>
          `;
        } else {
          const locked = isScheduleLocked();
          const canDrag = isDragAllowed();
          const colsClass = lanes.length === 1 ? "cols-1" : (lanes.length === 2 || lanes.length === 4) ? "cols-2" : "cols-3";
          const lanesHtml = lanes.map((lane) => {
            const list = lane.assigned || [];
            const isFull = list.length >= lane.req;
            const colorCls = `lane-${lane.color || "room"}`;
            const laneKey = `${s.id}__${lane.id}`;
            const isSyncingLane = state.pendingOps.some((p) => p.laneKey === laneKey);

            const chips = list.map((n) => {
              const isMatch = q && n.toLowerCase().includes(q);
              const isHi = state.selectedSV && n === state.selectedSV;
              const isDup = dups.has(n);
              const extra = [isMatch || isHi ? "highlighted" : "", isDup ? "duplicate" : ""].filter(Boolean).join(" ");
              const removeBtnHtml = locked
                ? ""
                : `<button type="button"
                           class="chip-remove"
                           data-remove-sv="${esc(n)}"
                           data-slot-id="${esc(s.id)}"
                           data-lane-id="${esc(lane.id)}"
                           aria-label="Remove ${esc(n)} from ${esc(lane.label)}"
                           title="Return badge to pool">&times;</button>`;
              return `
                <span class="sv-chip ${colorCls} ${extra}"
                      draggable="${canDrag}"
                      data-chip-sv="${esc(n)}"
                      data-slot-id="${esc(s.id)}"
                      data-lane-id="${esc(lane.id)}">
                  <span>${esc(n)}</span>
                  ${removeBtnHtml}
                </span>
              `;
            }).join("");

            const hint = !isFull && !locked ? `<span class="drop-hint">Drag name here</span>` : "";
            const zoneClasses = [
              "lane-dropzone",
              isFull ? "is-full" : "",
              locked ? "is-locked" : "",
              isSyncingLane ? "is-syncing" : "",
            ].filter(Boolean).join(" ");

            return `
              <div class="${zoneClasses}"
                   data-drop-slot="${esc(s.id)}"
                   data-drop-lane="${esc(lane.id)}">
                <div class="lane-head">
                  <span>${esc(lane.label)}</span>
                  <span class="num">${list.length}/${lane.req}</span>
                </div>
                <div class="chips-wrap">
                  ${chips}
                  ${hint}
                </div>
              </div>
            `;
          }).join("");

          rightContentHtml = `<div class="lanes-grid ${colsClass}">${lanesHtml}</div>`;
        }

        const isSlotFull = !isDashRow && reqTot > 0 && assTot === reqTot && dups.size === 0;
        const hasSlotGap = !isDashRow && (assTot > reqTot || dups.size > 0);

        let capBadge = "";
        if (!isDashRow) {
          let capClass = "cap-open";
          let capText = `${assTot}/${reqTot}`;
          if (isSlotFull) {
            capClass = "cap-ok";
            capText = `✓ ${assTot}/${reqTot} · Full`;
          } else if (hasSlotGap) {
            capClass = "cap-gap";
          }
          capBadge = `<span class="cap-pill ${capClass}">${capText}</span>`;
        }

        const details = Array.isArray(s.details) ? s.details : [];
        const hasDetails = details.length > 0 || lanes.length > 3;
        const detailsHtml = details.length > 0
          ? `<ul class="subtracks-list">${details.map((d) => `
              <li class="subtrack-item">
                <span class="subtrack-room">${esc(d.room)}</span>
                <span class="subtrack-text"><strong>${esc(d.track)}:</strong> ${esc(d.title)}</span>
              </li>`).join("")}</ul>`
          : "";

        const rowClasses = [
          "slot-row",
          isDashRow ? "is-dash-row" : "",
          s.category === "break" ? "is-break" : "",
          isSlotFull ? "is-slot-full" : "",
          hasSlotGap ? "has-slot-gap" : "",
          hasDetails ? "has-details" : "",
        ].filter(Boolean).join(" ");

        return `
          <div class="${rowClasses}">
            <div class="slot-time-col">
              <span class="slot-time">${esc(s.start)}–${esc(s.end)}</span>
              <span class="slot-dur">${formatHours(s.duration)}</span>
            </div>
            <div class="slot-info-col">
              <div class="slot-title">${esc(s.title)}</div>
              <div class="slot-subline">
                ${capBadge}
                ${s.room && s.room !== "—" ? `<span>${esc(s.room)}</span>` : ""}
              </div>
              ${detailsHtml}
            </div>
            ${rightContentHtml}
          </div>
        `;
      }).join("");

      const dayHeaderHtml = state.dayFilter === "all"
        ? `<div class="day-header"><h2>${esc(dayInfo.label)}</h2><span class="day-meta">${esc(dayInfo.venue)}</span></div>`
        : "";

      htmlParts.push(`
        <section class="card day-section">
          ${dayHeaderHtml}
          <div class="slot-list">${rowsHtml}</div>
        </section>
      `);
    }

    container.innerHTML = htmlParts.length
      ? htmlParts.join("")
      : `<div class="card" style="padding:24px;text-align:center;color:var(--text-muted)">No shifts match your search.</div>`;

    const notesList = document.getElementById("operational-notes-list");
    notesList.innerHTML = (state.data.notes || []).map((n) => `<li>${esc(n)}</li>`).join("");
  }

  function renderMyShiftsTab() {
    const stats = computeVolunteerStats(state.data);
    const chipContainer = document.getElementById("sv-chip-selector");
    const titleEl = document.getElementById("my-shifts-title");
    const subEl = document.getElementById("my-shifts-subtitle");
    const icsBtn = document.getElementById("export-ics-btn");
    const content = document.getElementById("my-shifts-content");

    const person = stats.find((s) => s.name === state.selectedSV);
    if (!person) {
      titleEl.textContent = "Choose Your Name";
      subEl.classList.remove("hidden");
      subEl.textContent = "Select your name to view your assigned shifts and download a calendar file (.ics).";
      chipContainer.classList.remove("hidden");
      chipContainer.innerHTML = stats
        .map((s) => `<button type="button" class="sv-select-btn" data-select-sv="${esc(s.name)}">${esc(s.name)} (${s.count}/${getVolunteerQuota(s.name)} · ${formatHours(s.total)})</button>`)
        .join("");
      icsBtn.disabled = true;
      content.innerHTML = `<div class="card" style="padding:24px;text-align:center;color:var(--text-muted)">Select your name above to see all your shifts across Dec 1–4.</div>`;
      return;
    }

    const quota = getVolunteerQuota(person.name);

    // Selected: display ONLY the volunteer's name and the Download .ics button
    titleEl.textContent = person.name;
    subEl.classList.add("hidden");
    subEl.textContent = "";
    chipContainer.classList.add("hidden");
    chipContainer.innerHTML = "";
    icsBtn.disabled = false;

    const kpiHtml = `
      <div class="kpi-row">
        <div class="kpi-card">
          <div class="kpi-label">Shifts Placed</div>
          <div class="kpi-value">${person.count} / ${quota}</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Remaining Badges</div>
          <div class="kpi-value">${Math.max(0, quota - person.count)}</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Total Hours</div>
          <div class="kpi-value">${formatHours(person.total)}</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Days Active</div>
          <div class="kpi-value">${Object.values(person.byDay).filter((h) => h > 0).length} / 4</div>
        </div>
      </div>
    `;

    const dayCardsHtml = DAYS_META.map((dayInfo) => {
      const dayShifts = person.shifts
        .filter((item) => item.slot.date === dayInfo.date)
        .sort((a, b) => a.slot.start.localeCompare(b.slot.start));
      const dayHours = dayShifts.reduce((sum, item) => sum + Number(item.slot.duration || 0), 0);

      const rowsHtml = dayShifts.length
        ? dayShifts.map(({ slot, lane }) => {
            const teammates = [];
            getSlotLanes(slot).forEach((ln) => {
              (ln.assigned || []).forEach((n) => {
                if (n !== person.name) teammates.push(`${n} (${ln.label})`);
              });
            });
            return `
              <div class="my-shift-row">
                <div class="slot-time-col">
                  <span class="slot-time">${esc(slot.start)}–${esc(slot.end)}</span>
                  <span class="slot-dur">${formatHours(slot.duration)}</span>
                </div>
                <div class="slot-info-col">
                  <div class="slot-title">${esc(slot.title)}</div>
                  <div class="slot-subline">
                    <span class="sv-chip lane-${esc(lane.color || "room")}" style="cursor:default;">${esc(lane.label)}</span>
                    ${slot.room && slot.room !== "—" ? `<span>${esc(slot.room)}</span>` : ""}
                  </div>
                </div>
                <div class="my-shift-teammates">
                  <span class="teammates-label">With you</span>
                  <span class="teammates-list">${teammates.length ? esc(teammates.join(", ")) : "No teammates yet"}</span>
                </div>
              </div>
            `;
          }).join("")
        : `<div class="my-shift-empty">No shifts scheduled on this day.</div>`;

      return `
        <section class="card day-section">
          <div class="day-header">
            <h2>${esc(dayInfo.label)}</h2>
            <span class="day-meta num">${dayShifts.length} ${dayShifts.length === 1 ? "shift" : "shifts"} · ${formatHours(dayHours)}</span>
          </div>
          <div class="slot-list">${rowsHtml}</div>
        </section>
      `;
    }).join("");

    content.innerHTML = `${kpiHtml}<div class="schedule-days-container">${dayCardsHtml}</div>`;
  }

  function computeSlotWarnings() {
    const alerts = [];
    const seenPairs = new Set();
    const slots = (state.data && state.data.slots) || [];
    slots.forEach((s) => {
      const counts = {};
      getSlotAllNames(s).forEach((n) => {
        counts[n] = (counts[n] || 0) + 1;
      });
      const sameSlotDups = Object.keys(counts).filter((n) => counts[n] > 1);
      if (sameSlotDups.length > 0) {
        alerts.push(`Duplicate assignment in ${s.dayLabel} ${s.start}-${s.end} (${s.title}): ${sameSlotDups.join(", ")}`);
      }
      slots.forEach((other) => {
        if (!other || other.id === s.id || !slotsOverlap(s, other)) return;
        const otherNames = new Set(getSlotAllNames(other));
        getSlotAllNames(s).forEach((n) => {
          if (!otherNames.has(n)) return;
          const pairKey = [n, ...[s.id, other.id].sort()].join("|");
          if (seenPairs.has(pairKey)) return;
          seenPairs.add(pairKey);
          alerts.push(`Time overlap on ${s.dayLabel} for ${n}: ${s.start}-${s.end} (${s.title}) vs ${other.start}-${other.end} (${other.title})`);
        });
      });
    });
    return alerts;
  }

  function updateAuditBadge() {
    const badge = document.getElementById("audit-badge");
    if (!badge) return;
    const alerts = computeSlotWarnings();
    if (alerts.length > 0) {
      badge.textContent = String(alerts.length);
      badge.classList.remove("hidden");
    } else {
      badge.classList.add("hidden");
    }
    return alerts;
  }

  function renderFairnessTab() {
    const stats = computeVolunteerStats(state.data);
    const alerts = updateAuditBadge() || [];
    const subEl = document.getElementById("fairness-subtitle");
    if (subEl) {
      subEl.textContent = `Live shift count, remaining badges, and hours across ${stats.length} active student volunteers.`;
    }

    const alertsBox = document.getElementById("audit-alerts-box");
    if (alerts.length > 0) {
      alertsBox.classList.remove("hidden");
      alertsBox.innerHTML = `<strong>Schedule Warnings (${alerts.length}):</strong><ul class="notes-list" style="margin-top:6px;">${alerts.map((a) => `<li>${esc(a)}</li>`).join("")}</ul>`;
    } else {
      alertsBox.classList.add("hidden");
      alertsBox.innerHTML = "";
    }

    const tbody = document.getElementById("fairness-tbody");
    tbody.innerHTML = stats
      .slice()
      .sort((a, b) => b.total - a.total || a.name.localeCompare(b.name))
      .map((s) => {
        const q = getVolunteerQuota(s.name);
        const rem = Math.max(0, q - s.count);
        return `
          <tr>
            <td><strong><button type="button" class="btn-ghost" style="height:auto;padding:0;font-weight:600;color:var(--text);" data-jump-sv="${esc(s.name)}">${esc(s.name)}</button></strong></td>
            <td>${s.count} / ${q}</td>
            <td><span class="cap-pill ${rem === 0 ? "cap-ok" : "cap-open"}">${rem === 0 ? "Done" : `${rem} left`}</span></td>
            <td><strong>${formatHours(s.total)}</strong></td>
            <td>${s.byDay["2026-12-01"]}h</td>
            <td>${s.byDay["2026-12-02"]}h</td>
            <td>${s.byDay["2026-12-03"]}h</td>
            <td>${s.byDay["2026-12-04"]}h</td>
          </tr>
        `;
      }).join("");
  }

  function updateAdminQuotaSummaryFromInputs() {
    const summaryEl = document.getElementById("admin-quota-summary");
    if (!summaryEl || !state.data) return;
    const inputs = document.querySelectorAll('#admin-cap-tbody input[data-field="req"]');
    let totalSeats = 0;
    inputs.forEach((inp) => {
      totalSeats += Number(inp.value || 0);
    });
    const volCount = state.data.volunteers?.length || 11;
    const exact = totalSeats % volCount === 0;
    const perPerson = totalSeats / volCount;
    summaryEl.textContent = exact
      ? `Total Open Seats: ${totalSeats} ÷ ${volCount} volunteers = ${perPerson} badges each (Exact match)`
      : `Total Open Seats: ${totalSeats} ÷ ${volCount} volunteers = ${perPerson.toFixed(2)} each (${totalSeats % volCount} uneven)`;
  }

  function renderAdminLockControl() {
    const pillEl = document.getElementById("admin-lock-status-pill");
    const descEl = document.getElementById("admin-lock-status-desc");
    const btnEl = document.getElementById("admin-toggle-lock-btn");
    if (!pillEl || !btnEl) return;

    const locked = isScheduleLocked();
    pillEl.classList.toggle("is-locked", locked);
    pillEl.classList.toggle("is-open", !locked);
    pillEl.textContent = locked ? "Locked (View-Only)" : "Open for Bidding";

    if (descEl) {
      descEl.textContent = locked
        ? "Students cannot drag, move, or remove shifts right now. Click Unlock Schedule to open bidding."
        : "Students can drag and drop their shifts. Click Lock Schedule before start or after bidding ends to freeze the table.";
    }

    btnEl.classList.remove("btn-primary", "btn-warning", "btn-success");
    btnEl.classList.add(locked ? "btn-success" : "btn-warning");
    btnEl.textContent = locked ? "Unlock Schedule" : "Lock Schedule";
    btnEl.disabled = isSyncing();
  }

  function updateAdminRosterSummaryFromInputs() {
    const sumEl = document.getElementById("admin-roster-summary");
    if (!sumEl || !state.data) return;
    const inputs = document.querySelectorAll('#admin-roster-tbody input[data-vol-quota]');
    let quotaSum = 0;
    inputs.forEach((inp) => {
      quotaSum += Number(inp.value || 0);
    });
    const totalSeats = (state.data.slots || []).reduce((sum, s) => sum + getSlotRequiredTotal(s), 0);
    const openLeft = totalSeats - quotaSum;
    sumEl.textContent = openLeft > 0
      ? `${inputs.length} active volunteers · Total badge limit: ${quotaSum} / ${totalSeats} open seats (${openLeft} seat${openLeft === 1 ? "" : "s"} left unfilled unless raised)`
      : `${inputs.length} active volunteers · Total badge limit: ${quotaSum} / ${totalSeats} open seats`;
  }

  function renderAdminTab(opts = {}) {
    const skipCapTable = typeof opts === "boolean" ? opts : Boolean(opts.skipCapTable);
    const skipRosterTable = typeof opts === "boolean" ? false : Boolean(opts.skipRosterTable);
    const lockCard = document.getElementById("admin-lock-card");
    const consoleEl = document.getElementById("admin-console");
    if (!state.adminUnlocked) {
      lockCard.classList.remove("hidden");
      consoleEl.classList.add("hidden");
      return;
    }

    lockCard.classList.add("hidden");
    consoleEl.classList.remove("hidden");
    renderAdminLockControl();

    if (!skipRosterTable) {
      const rosterTbody = document.getElementById("admin-roster-tbody");
      if (rosterTbody) {
        const stats = computeVolunteerStats(state.data);
        rosterTbody.innerHTML = stats.map((v) => {
          const q = getVolunteerQuota(v.name);
          const canRemove = v.count === 0;
          return `
            <tr data-admin-vol="${esc(v.name)}">
              <td><strong>${esc(v.name)}</strong></td>
              <td class="num">${v.count} shifts · ${formatHours(v.total)}</td>
              <td>
                <input class="lane-req-input" type="number" min="1" max="25" data-vol-quota="${esc(v.name)}" value="${q}" />
              </td>
              <td>
                <button type="button"
                        class="btn btn-ghost btn-sm btn-ghost-danger"
                        data-remove-roster="${esc(v.name)}"
                        ${canRemove ? "" : 'disabled title="Remove their assigned shifts first"'}>
                  Remove
                </button>
              </td>
            </tr>
          `;
        }).join("");
        updateAdminRosterSummaryFromInputs();
      }
    }

    if (!skipCapTable) {
      const tbody = document.getElementById("admin-cap-tbody");
      const slots = state.data?.slots || [];
      const rowsHtml = [];
      slots.forEach((s) => {
        const lanes = s.lanes || [];
        lanes.forEach((ln, idx) => {
          rowsHtml.push(`
            <tr data-admin-slot="${esc(s.id)}" data-admin-lane="${esc(ln.id)}">
              <td>
                ${idx === 0 ? `<div style="font-weight:600;">${esc(s.dayLabel)}</div><div class="num" style="font-size:0.78rem;color:var(--text-muted);">${esc(s.start)}–${esc(s.end)}</div>` : `<span style="color:var(--text-muted);font-size:0.76rem;">↳ ${esc(s.start)}–${esc(s.end)}</span>`}
              </td>
              <td style="min-width:180px;max-width:240px;">${idx === 0 ? esc(s.title) : ""}</td>
              <td>
                <input class="lane-label-input" style="width:100%;min-width:210px;" type="text" data-field="label" value="${esc(ln.label)}" />
              </td>
              <td>
                <input class="lane-req-input" type="number" min="0" max="6" data-field="req" value="${Number(ln.req || 0)}" />
              </td>
            </tr>
          `);
        });
      });
      tbody.innerHTML = rowsHtml.join("");

      updateAdminQuotaSummaryFromInputs();
    }

    document.getElementById("input-apps-script").value = getApiUrl();
    document.getElementById("input-sheet-url").value = getSheetUrl();

    const sheetBtn = document.getElementById("open-sheet-btn");
    sheetBtn.disabled = !getSheetUrl();

    const base = window.location.origin + window.location.pathname;
    const api = getApiUrl();
    const listEl = document.getElementById("share-links-list");
    const vols = (state.data && state.data.volunteers) || [];
    listEl.innerHTML = vols.map((v) => {
      const params = new URLSearchParams();
      params.set("sv", v.name);
      if (api) params.set("api", api);
      const url = `${base}?${params.toString()}`;
      return `
        <div class="share-link-row">
          <span><strong>${esc(v.name)}</strong></span>
          <button type="button" class="btn btn-secondary btn-sm" data-copy-url="${esc(url)}">Copy Link</button>
        </div>
      `;
    }).join("");
  }

  function populateVolunteerSelects() {
    const select = document.getElementById("quick-sv-select");
    const vols = (state.data && state.data.volunteers) || [];
    const current = state.selectedSV;
    select.innerHTML = `<option value="">All Volunteers (${vols.length})</option>` +
      vols.map((v) => `<option value="${esc(v.name)}">${esc(v.name)}</option>`).join("");
    if (current && vols.some((v) => v.name === current)) {
      select.value = current;
    }
  }

  function renderActiveView(opts = {}) {
    if (!state.data) return;
    if (state.activeView === "schedule") {
      renderVolunteerPool();
      renderScheduleTab();
    } else if (state.activeView === "my-shifts") {
      renderMyShiftsTab();
    } else if (state.activeView === "fairness") {
      renderFairnessTab();
    } else if (state.activeView === "admin") {
      const editingCapTable = opts.fromSync && Boolean(document.querySelector("#admin-cap-tbody:focus-within"));
      const editingRosterTable = opts.fromSync && Boolean(document.querySelector("#admin-roster-tbody:focus-within"));
      renderAdminTab({ skipCapTable: editingCapTable, skipRosterTable: editingRosterTable });
    }
  }

  function renderAll(opts = {}) {
    if (!state.data) return;
    renderSyncStatus();
    renderNavActiveState();
    updateAuditBadge();
    renderActiveView(opts);
  }

  // ---------- Calendar Export (.ics) ----------
  function downloadPersonalIcs(name) {
    const stats = computeVolunteerStats(state.data);
    const person = stats.find((s) => s.name === name);
    if (!person || !person.shifts.length) {
      showToast("No shifts assigned yet to export.");
      return;
    }

    const toUtcStamp = (dateStr, timeStr) => {
      return dateStr.replace(/-/g, "") + "T" + timeStr.replace(":", "") + "00Z";
    };

    const lines = [
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//MUM 2026//Student Volunteers Schedule//EN",
      "CALSCALE:GREGORIAN",
      "METHOD:PUBLISH",
    ];

    person.shifts.forEach(({ slot, lane }) => {
      lines.push(
        "BEGIN:VEVENT",
        `UID:${slot.id}-${lane.id}-${name.replace(/\s+/g, "_")}@mum2026.sv`,
        `DTSTAMP:${toUtcStamp(slot.date, slot.start)}`,
        `DTSTART:${toUtcStamp(slot.date, slot.start)}`,
        `DTEND:${toUtcStamp(slot.date, slot.end)}`,
        `SUMMARY:[MUM2026 SV] ${lane.label} - ${slot.title}`,
        `LOCATION:${slot.room}`,
        `DESCRIPTION:Role: ${lane.label}\\nSession: ${slot.title}`,
        "BEGIN:VALARM",
        "TRIGGER:-PT10M",
        "ACTION:DISPLAY",
        "DESCRIPTION:MUM 2026 Volunteer Shift starts in 10 minutes",
        "END:VALARM",
        "END:VEVENT"
      );
    });

    lines.push("END:VCALENDAR");
    const blob = new Blob([lines.join("\r\n")], { type: "text/calendar;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `MUM2026_SV_${name.replace(/\s+/g, "_")}.ics`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(a.href);
  }

  // ---------- Interactions & Drag-and-Drop ----------
  function selectDay(day) {
    state.activeView = "schedule";
    state.dayFilter = day;
    renderNavActiveState();
    if (state.data) {
      renderVolunteerPool();
      renderScheduleTab();
    }
  }

  function selectView(viewName) {
    state.activeView = viewName;
    renderNavActiveState();
    renderActiveView();
  }

  function selectVolunteer(name, openMyShifts = false) {
    state.selectedSV = name;
    if (name) localStorage.setItem(STORAGE_SV_KEY, name);
    else localStorage.removeItem(STORAGE_SV_KEY);

    const select = document.getElementById("quick-sv-select");
    if (select) select.value = name;
    if (openMyShifts) state.activeView = "my-shifts";
    renderNavActiveState();
    renderActiveView();
  }

  function applyTheme(theme) {
    document.documentElement.setAttribute("data-theme", theme);
    localStorage.setItem(STORAGE_THEME_KEY, theme);
    const moon = document.getElementById("theme-icon-moon");
    const sun = document.getElementById("theme-icon-sun");
    if (theme === "dark") {
      moon.classList.add("hidden");
      sun.classList.remove("hidden");
    } else {
      moon.classList.remove("hidden");
      sun.classList.add("hidden");
    }
  }

  function bindEvents() {
    document.getElementById("day-filter-pills").addEventListener("click", (e) => {
      const btn = e.target.closest("[data-day-tab]");
      if (btn) selectDay(btn.dataset.dayTab);
    });

    document.querySelector(".view-tabs").addEventListener("click", (e) => {
      const btn = e.target.closest("[data-view-tab]");
      if (btn) selectView(btn.dataset.viewTab);
    });

    document.getElementById("schedule-search").addEventListener("input", (e) => {
      state.searchQuery = e.target.value;
      renderScheduleTab();
    });

    document.getElementById("quick-sv-select").addEventListener("change", (e) => {
      const val = e.target.value;
      if (val) {
        selectVolunteer(val, true);
      } else {
        selectVolunteer("", false);
        selectView("schedule");
      }
    });

    document.getElementById("refresh-btn").addEventListener("click", () => {
      loadScheduleData(true);
    });

    document.getElementById("theme-toggle").addEventListener("click", () => {
      const current = document.documentElement.getAttribute("data-theme") || "light";
      applyTheme(current === "dark" ? "light" : "dark");
    });

    document.getElementById("open-admin-btn").addEventListener("click", () => {
      selectView("admin");
      window.scrollTo({ top: 0, behavior: "smooth" });
    });

    document.getElementById("admin-back-btn").addEventListener("click", () => {
      selectView("schedule");
    });

    document.getElementById("admin-lock-btn").addEventListener("click", () => {
      state.adminUnlocked = false;
      sessionStorage.removeItem(SESSION_ADMIN_KEY);
      renderAdminTab();
      showToast("Organizer Admin locked.");
    });

    const toggleLockBtn = document.getElementById("admin-toggle-lock-btn");
    if (toggleLockBtn) {
      toggleLockBtn.addEventListener("click", async () => {
        const nextLocked = !isScheduleLocked();
        const fb = document.getElementById("admin-lock-toggle-feedback");
        toggleLockBtn.disabled = true;
        toggleLockBtn.textContent = nextLocked ? "Locking…" : "Unlocking…";
        if (fb) {
          fb.classList.remove("hidden");
          fb.textContent = "Saving lock state to Google Sheets...";
          fb.style.color = "var(--text-muted)";
        }

        const ok = await setScheduleLock(nextLocked);
        if (fb) {
          if (ok) {
            fb.textContent = nextLocked
              ? "Schedule is now LOCKED. Student volunteers see view-only mode."
              : "Schedule is now OPEN. Student volunteers can drag shifts.";
            fb.style.color = "var(--ok-text)";
          } else {
            fb.textContent = "Could not save lock state to Google Sheets. Check Apps Script deployment.";
            fb.style.color = "var(--err-text)";
          }
        }
        if (ok) {
          showToast(nextLocked ? "Schedule locked (view-only for students)." : "Schedule unlocked for bidding.");
        }
      });
    }

    document.getElementById("admin-unlock-form").addEventListener("submit", (e) => {
      e.preventDefault();
      const input = document.getElementById("admin-passcode-input");
      const errEl = document.getElementById("admin-lock-error");
      if (input.value === getAdminPasscode()) {
        state.adminUnlocked = true;
        sessionStorage.setItem(SESSION_ADMIN_KEY, "1");
        input.value = "";
        errEl.textContent = "";
        renderAdminTab();
      } else {
        errEl.textContent = "Incorrect passcode.";
        errEl.style.color = "var(--err-text)";
      }
    });

    const rosterTbody = document.getElementById("admin-roster-tbody");
    if (rosterTbody) {
      rosterTbody.addEventListener("input", () => {
        updateAdminRosterSummaryFromInputs();
      });
    }

    const saveQuotasBtn = document.getElementById("admin-save-quotas-btn");
    if (saveQuotasBtn) {
      saveQuotasBtn.addEventListener("click", async () => {
        const inputs = document.querySelectorAll('#admin-roster-tbody input[data-vol-quota]');
        const quotas = [];
        inputs.forEach((inp) => {
          const name = inp.dataset.volQuota;
          const q = Math.max(1, Math.min(25, Number(inp.value || 9)));
          quotas.push({ name, quota: q });
          const v = (state.data?.volunteers || []).find((item) => item.name === name);
          if (v) v.quota = q;
        });

        saveQuotasBtn.disabled = true;
        const ok = await syncVolunteerQuotasToServer(quotas);
        saveQuotasBtn.disabled = false;
        const fb = document.getElementById("admin-roster-feedback");
        if (fb) {
          fb.textContent = ok
            ? "Volunteer shift limits saved! Extra badges are now draggable on the board."
            : "Could not save quotas to Google Sheets. Check Apps Script deployment.";
          fb.style.color = ok ? "var(--ok-text)" : "var(--err-text)";
        }
        if (ok) showToast("Volunteer badge quotas updated.");
      });
    }

    document.getElementById("admin-cap-tbody").addEventListener("input", () => {
      updateAdminQuotaSummaryFromInputs();
    });

    document.getElementById("admin-save-capacities-btn").addEventListener("click", async () => {
      const rows = document.querySelectorAll("#admin-cap-tbody tr[data-admin-slot]");
      const laneConfigs = [];
      rows.forEach((tr) => {
        const slotId = tr.dataset.adminSlot;
        const laneId = tr.dataset.adminLane;
        const { lane } = findLane(slotId, laneId);
        if (!lane) return;
        const label = tr.querySelector('[data-field="label"]').value.trim();
        const req = Math.max(0, Math.min(6, Number(tr.querySelector('[data-field="req"]').value || 0)));
        lane.label = label || lane.label;
        lane.req = req;
        laneConfigs.push({ slotId, laneId, label: lane.label, req: lane.req });
      });

      const ok = await syncLaneConfigsToServer(laneConfigs);
      renderAll();
      const fb = document.getElementById("admin-cap-feedback");
      fb.textContent = ok
        ? "Headcounts & task names saved!"
        : "Saved locally; check Google Sheets sync settings.";
      fb.style.color = ok ? "var(--ok-text)" : "var(--warn-text)";
      showToast("Slot headcounts updated.");
    });

    // Click handlers (remove chip, My Shifts picker, copy URL — NO tap-to-assign!)
    document.addEventListener("click", (e) => {
      const removeBtn = e.target.closest("[data-remove-sv]");
      if (removeBtn) {
        e.stopPropagation();
        removeVolunteerFromLane(
          removeBtn.dataset.removeSv,
          removeBtn.dataset.slotId,
          removeBtn.dataset.laneId
        );
        return;
      }

      const jumpBtn = e.target.closest("[data-jump-sv]");
      if (jumpBtn) {
        selectVolunteer(jumpBtn.dataset.jumpSv, true);
        return;
      }

      const selBtn = e.target.closest("[data-select-sv]");
      if (selBtn) {
        selectVolunteer(selBtn.dataset.selectSv, false);
        return;
      }

      const copyBtn = e.target.closest("[data-copy-url]");
      if (copyBtn) {
        navigator.clipboard.writeText(copyBtn.dataset.copyUrl).then(() => {
          const orig = copyBtn.textContent;
          copyBtn.textContent = "Copied!";
          setTimeout(() => { copyBtn.textContent = orig; }, 1400);
        });
        return;
      }

      const rosterRemoveBtn = e.target.closest("[data-remove-roster]");
      if (rosterRemoveBtn && !rosterRemoveBtn.disabled) {
        const volName = rosterRemoveBtn.dataset.removeRoster;
        if (!window.confirm(`Remove ${volName} from the volunteer pool?`)) return;
        rosterRemoveBtn.disabled = true;
        removeVolunteerFromRoster(volName).then((ok) => {
          const fb = document.getElementById("admin-roster-feedback");
          if (ok) {
            showToast(`${volName} removed from volunteer pool.`);
            if (fb) {
              fb.textContent = `${volName} removed cleanly.`;
              fb.style.color = "var(--ok-text)";
            }
          }
        });
      }
    });

    // Pure HTML5 Drag & Drop
    document.addEventListener("dragstart", (e) => {
      const poolBadge = e.target.closest("[data-pool-sv]");
      if (poolBadge) {
        if (!isDragAllowed() || poolBadge.getAttribute("draggable") !== "true") {
          e.preventDefault();
          return;
        }
        e.dataTransfer.effectAllowed = "copyMove";
        e.dataTransfer.setData("text/plain", JSON.stringify({
          name: poolBadge.dataset.poolSv,
          fromSlotId: "",
          fromLaneId: "",
        }));
        return;
      }
      const chip = e.target.closest("[data-chip-sv]");
      if (chip) {
        if (!isDragAllowed() || chip.getAttribute("draggable") !== "true") {
          e.preventDefault();
          return;
        }
        e.dataTransfer.effectAllowed = "move";
        e.dataTransfer.setData("text/plain", JSON.stringify({
          name: chip.dataset.chipSv,
          fromSlotId: chip.dataset.slotId,
          fromLaneId: chip.dataset.laneId,
        }));
      }
    });

    document.addEventListener("dragover", (e) => {
      if (!isDragAllowed()) return;
      const zone = e.target.closest("[data-drop-slot]");
      if (zone) {
        e.preventDefault();
        zone.classList.add("drag-over");
        return;
      }
      const poolZone = e.target.closest("#pool-drop-zone");
      if (poolZone) {
        e.preventDefault();
        poolZone.classList.add("drag-over");
      }
    });

    document.addEventListener("dragleave", (e) => {
      const zone = e.target.closest("[data-drop-slot]");
      if (zone && !zone.contains(e.relatedTarget)) {
        zone.classList.remove("drag-over");
      }
      const poolZone = e.target.closest("#pool-drop-zone");
      if (poolZone && !poolZone.contains(e.relatedTarget)) {
        poolZone.classList.remove("drag-over");
      }
    });

    document.addEventListener("drop", (e) => {
      const zone = e.target.closest("[data-drop-slot]");
      if (zone) {
        e.preventDefault();
        zone.classList.remove("drag-over");
        if (!isDragAllowed()) {
          showToast(isScheduleLocked() ? "Schedule is locked by organizers." : "Checking live status — ready in a moment.");
          return;
        }
        try {
          const payload = JSON.parse(e.dataTransfer.getData("text/plain"));
          if (payload && payload.name) {
            assignVolunteerToLane(
              payload.name,
              zone.dataset.dropSlot,
              zone.dataset.dropLane,
              payload.fromSlotId || "",
              payload.fromLaneId || ""
            );
          }
        } catch (err) {
          console.warn("Drop parse error:", err);
        }
        return;
      }

      const poolZone = e.target.closest("#pool-drop-zone");
      if (poolZone) {
        e.preventDefault();
        poolZone.classList.remove("drag-over");
        if (!isDragAllowed()) {
          showToast(isScheduleLocked() ? "Schedule is locked by organizers." : "Checking live status — ready in a moment.");
          return;
        }
        try {
          const payload = JSON.parse(e.dataTransfer.getData("text/plain"));
          if (payload && payload.name && payload.fromSlotId && payload.fromLaneId) {
            removeVolunteerFromLane(payload.name, payload.fromSlotId, payload.fromLaneId);
            showToast(`${payload.name} returned to pool.`);
          }
        } catch (err) {
          console.warn("Pool drop parse error:", err);
        }
      }
    });

    document.getElementById("export-ics-btn").addEventListener("click", () => {
      if (state.selectedSV) downloadPersonalIcs(state.selectedSV);
    });

    document.getElementById("sync-config-form").addEventListener("submit", async (e) => {
      e.preventDefault();
      const apiVal = document.getElementById("input-apps-script").value.trim();
      const sheetVal = document.getElementById("input-sheet-url").value.trim();
      const feedback = document.getElementById("sync-test-feedback");

      if (apiVal) localStorage.setItem(STORAGE_API_KEY, apiVal);
      else localStorage.removeItem(STORAGE_API_KEY);

      if (sheetVal) localStorage.setItem(STORAGE_SHEET_KEY, sheetVal);
      else localStorage.removeItem(STORAGE_SHEET_KEY);

      feedback.textContent = "Testing live connection...";
      await loadScheduleData(true);
      if (state.sourceMode === "live") {
        feedback.textContent = "Connected! Live Google Sheets read & write active.";
        feedback.style.color = "var(--ok-text)";
      } else if (!apiVal) {
        feedback.textContent = "Saved empty URL; using local draft mode.";
        feedback.style.color = "var(--text-muted)";
      } else {
        feedback.textContent = "Could not reach that Apps Script URL. Verify deployment is set to 'Anyone'.";
        feedback.style.color = "var(--err-text)";
      }
    });

    document.getElementById("open-sheet-btn").addEventListener("click", () => {
      const url = getSheetUrl();
      if (url) window.open(url, "_blank", "noopener,noreferrer");
    });

    document.getElementById("copy-sync-url-btn").addEventListener("click", () => {
      const api = getApiUrl();
      const url = api
        ? `${window.location.origin}${window.location.pathname}?api=${encodeURIComponent(api)}`
        : window.location.href;
      navigator.clipboard.writeText(url).then(() => {
        const feedback = document.getElementById("sync-test-feedback");
        feedback.textContent = "Shareable dashboard URL copied to clipboard!";
        feedback.style.color = "var(--ok-text)";
      });
    });

    document.getElementById("reset-sync-btn").addEventListener("click", () => {
      localStorage.removeItem(STORAGE_API_KEY);
      localStorage.removeItem(STORAGE_SHEET_KEY);
      document.getElementById("sync-test-feedback").textContent = "Browser overrides cleared; reverted to config.js.";
      loadScheduleData(true);
    });

    const pinBtn = document.getElementById("pin-pool-btn");
    const poolCard = document.getElementById("pool-drop-zone");
    if (pinBtn && poolCard) {
      pinBtn.addEventListener("click", () => {
        const pinned = poolCard.classList.toggle("is-pinned");
        pinBtn.classList.toggle("active", pinned);
        pinBtn.setAttribute("aria-pressed", String(pinned));
        pinBtn.textContent = pinned ? "Pinned" : "Pin Pool";
        updateStickyPoolState();
      });
    }

    window.addEventListener("scroll", updateStickyPoolState, { passive: true });
    window.addEventListener("resize", updateStickyPoolState, { passive: true });
  }

  function updateStickyPoolState() {
    const topbar = document.querySelector(".topbar");
    const pool = document.getElementById("pool-drop-zone");
    const sentinel = document.getElementById("pool-sentinel");
    const isMobile = window.matchMedia("(max-width: 768px)").matches;
    const topbarH = !isMobile && topbar ? topbar.offsetHeight : 0;
    document.documentElement.style.setProperty("--topbar-h", `${topbar ? topbar.offsetHeight : 61}px`);
    if (pool && sentinel) {
      const isPinned = pool.classList.contains("is-pinned");
      const rect = sentinel.getBoundingClientRect();
      pool.classList.toggle("is-stuck", isPinned && rect.top < topbarH + 8);
    }
  }

  function init() {
    const savedTheme = localStorage.getItem(STORAGE_THEME_KEY) || "light";
    applyTheme(savedTheme);

    const today = getGlasgowDate();
    if (DAYS_META.some((d) => d.date === today)) {
      state.dayFilter = today;
    }

    const params = new URLSearchParams(window.location.search);
    const paramSv = params.get("sv");
    const savedSv = localStorage.getItem(STORAGE_SV_KEY);
    if (params.get("admin") === "1") {
      state.activeView = "admin";
    } else if (paramSv) {
      state.selectedSV = paramSv;
      state.activeView = "my-shifts";
    } else if (savedSv) {
      state.selectedSV = savedSv;
    }

    bindEvents();
    updateStickyPoolState();
    renderNavActiveState();
    loadScheduleData(false);

    const intervalSec = Number(CFG.REFRESH_INTERVAL_SECONDS || 15);
    if (intervalSec > 0) {
      state.refreshTimer = setInterval(() => {
        if (getApiUrl() && document.visibilityState === "visible") loadScheduleData(false);
      }, intervalSec * 1000);
    }

    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible" && getApiUrl() && state.lastSyncedAt) {
        if (Date.now() - state.lastSyncedAt.getTime() > 5000) {
          loadScheduleData(false);
        }
      }
    });
  }

  document.addEventListener("DOMContentLoaded", init);
})();
