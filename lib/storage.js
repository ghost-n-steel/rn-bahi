"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.getLocalTabId = getLocalTabId;
exports.cloneWorkbook = cloneWorkbook;
exports.loadWorkbook = loadWorkbook;
exports.loadWorkbookAsync = loadWorkbookAsync;
exports.saveWorkbook = saveWorkbook;
exports.flushWorkbook = flushWorkbook;
exports.clearWorkbook = clearWorkbook;
exports.broadcastTabPresence = broadcastTabPresence;
exports.subscribeWorkbookSync = subscribeWorkbookSync;
const BROADCAST_CHANNEL_NAME = 'rn-bahi-workbook-sync-v1';
const LOCAL_TAB_ID = `bahi-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 9)}`;
const memoryStore = new Map();
const baseSnapshots = new Map();
const lastKnownRevMap = new Map();
const dirtyKeys = new Set();
const pendingTimers = new Map();
const pendingAdapters = new Map();
const subscribers = new Map();
let sharedChannel = null;
let channelBound = false;
let storageEventBound = false;
function getLocalTabId() {
    return LOCAL_TAB_ID;
}
function deepCloneCellFormat(fmt) {
    return { ...fmt };
}
function deepCloneSheet(sheet) {
    const clonedData = {};
    if (sheet.data) {
        const keys = Object.keys(sheet.data);
        for (let i = 0; i < keys.length; i++) {
            const k = keys[i];
            clonedData[k] = sheet.data[k];
        }
    }
    const clonedFormats = {};
    if (sheet.formats) {
        const keys = Object.keys(sheet.formats);
        for (let i = 0; i < keys.length; i++) {
            const k = keys[i];
            if (sheet.formats[k]) {
                clonedFormats[k] = deepCloneCellFormat(sheet.formats[k]);
            }
        }
    }
    return {
        ...sheet,
        data: clonedData,
        formats: clonedFormats,
        colWidths: sheet.colWidths ? { ...sheet.colWidths } : undefined,
        rowHeights: sheet.rowHeights ? { ...sheet.rowHeights } : undefined,
        mergedCells: sheet.mergedCells ? sheet.mergedCells.map((m) => ({ ...m })) : undefined,
        conditionalFormats: sheet.conditionalFormats
            ? sheet.conditionalFormats.map((r) => ({ ...r }))
            : undefined,
        dataValidations: sheet.dataValidations
            ? Object.fromEntries(Object.entries(sheet.dataValidations).map(([k, v]) => [
                k,
                { ...v, options: v.options ? [...v.options] : undefined },
            ]))
            : undefined,
        filterState: sheet.filterState ? { ...sheet.filterState } : sheet.filterState,
        sheetProtection: sheet.sheetProtection
            ? {
                ...sheet.sheetProtection,
                allowedRanges: sheet.sheetProtection.allowedRanges
                    ? [...sheet.sheetProtection.allowedRanges]
                    : undefined,
            }
            : undefined,
    };
}
function cloneWorkbook(state) {
    return {
        ...state,
        sheets: Array.isArray(state.sheets) ? state.sheets.map(deepCloneSheet) : [],
        namedRanges: state.namedRanges ? { ...state.namedRanges } : undefined,
    };
}
function normalizeWorkbook(raw) {
    if (!raw || typeof raw !== 'object')
        return null;
    const candidate = raw;
    if (!Array.isArray(candidate.sheets) || candidate.sheets.length === 0)
        return null;
    return cloneWorkbook({
        ...candidate,
        activeSheetId: candidate.activeSheetId || candidate.sheets[0].id,
    });
}
function getWebStorage() {
    try {
        const g = globalThis;
        if (g && g.localStorage && typeof g.localStorage.getItem === 'function') {
            return g.localStorage;
        }
    }
    catch {
        // Ignore restricted storage access
    }
    return null;
}
function readRawWebStorage(key) {
    const storage = getWebStorage();
    if (!storage)
        return { exists: false, raw: null };
    try {
        const raw = storage.getItem(key);
        return { exists: true, raw };
    }
    catch {
        return { exists: false, raw: null };
    }
}
function writeRawStorage(key, payload, adapter) {
    const serialized = JSON.stringify(payload);
    if (adapter) {
        try {
            const res = adapter.setItem(key, serialized);
            if (res && typeof res.catch === 'function') {
                res.catch(() => { });
            }
        }
        catch {
            // Ignore adapter write failure
        }
        return;
    }
    const storage = getWebStorage();
    if (storage) {
        try {
            storage.setItem(key, serialized);
        }
        catch {
            // Ignore quota exceeded / private browsing errors
        }
    }
}
function formatsEqual(a, b) {
    if (!a && !b)
        return true;
    if (!a || !b)
        return false;
    return JSON.stringify(a) === JSON.stringify(b);
}
function mergeWorkbooks(base, remote, local) {
    const baseById = new Map();
    if (base) {
        for (const s of base.sheets)
            baseById.set(s.id, s);
    }
    const remoteById = new Map();
    for (const s of remote.sheets)
        remoteById.set(s.id, s);
    const localById = new Map();
    for (const s of local.sheets)
        localById.set(s.id, s);
    const orderedIds = [];
    const seenIds = new Set();
    for (const s of remote.sheets) {
        if (!seenIds.has(s.id)) {
            seenIds.add(s.id);
            orderedIds.push(s.id);
        }
    }
    for (const s of local.sheets) {
        if (!seenIds.has(s.id)) {
            seenIds.add(s.id);
            orderedIds.push(s.id);
        }
    }
    const mergedSheets = [];
    for (const id of orderedIds) {
        const b = baseById.get(id);
        const r = remoteById.get(id);
        const l = localById.get(id);
        if (r && !l) {
            if (!b)
                mergedSheets.push(deepCloneSheet(r));
            continue;
        }
        if (l && !r) {
            if (!b)
                mergedSheets.push(deepCloneSheet(l));
            continue;
        }
        if (!r || !l)
            continue;
        const mergedData = {};
        const allCellKeys = new Set([
            ...Object.keys(b?.data || {}),
            ...Object.keys(r.data || {}),
            ...Object.keys(l.data || {}),
        ]);
        for (const cellId of allCellKeys) {
            const bv = b?.data?.[cellId];
            const rv = r.data?.[cellId];
            const lv = l.data?.[cellId];
            let winner;
            if (lv === rv) {
                winner = lv;
            }
            else if (lv === bv) {
                winner = rv;
            }
            else if (rv === bv) {
                winner = lv;
            }
            else {
                winner = lv;
            }
            if (winner !== undefined && winner !== '') {
                mergedData[cellId] = winner;
            }
        }
        const mergedFormats = {};
        const allFmtKeys = new Set([
            ...Object.keys(b?.formats || {}),
            ...Object.keys(r.formats || {}),
            ...Object.keys(l.formats || {}),
        ]);
        for (const cellId of allFmtKeys) {
            const bf = b?.formats?.[cellId];
            const rf = r.formats?.[cellId];
            const lf = l.formats?.[cellId];
            let winner;
            if (formatsEqual(lf, rf)) {
                winner = lf;
            }
            else if (formatsEqual(lf, bf)) {
                winner = rf;
            }
            else if (formatsEqual(rf, bf)) {
                winner = lf;
            }
            else {
                winner = lf;
            }
            if (winner)
                mergedFormats[cellId] = deepCloneCellFormat(winner);
        }
        const mergedColWidths = { ...(r.colWidths || {}), ...(l.colWidths || {}) };
        const mergedRowHeights = { ...(r.rowHeights || {}), ...(l.rowHeights || {}) };
        const name = l.name !== b?.name ? l.name : r.name;
        const tabColor = l.tabColor !== b?.tabColor ? l.tabColor : r.tabColor;
        mergedSheets.push({
            ...deepCloneSheet(r),
            ...deepCloneSheet(l),
            name,
            tabColor,
            data: mergedData,
            formats: mergedFormats,
            colWidths: Object.keys(mergedColWidths).length > 0 ? mergedColWidths : undefined,
            rowHeights: Object.keys(mergedRowHeights).length > 0 ? mergedRowHeights : undefined,
        });
    }
    const finalSheets = mergedSheets.length > 0 ? mergedSheets : local.sheets.map(deepCloneSheet);
    const validActive = finalSheets.some((s) => s.id === local.activeSheetId)
        ? local.activeSheetId
        : finalSheets.some((s) => s.id === remote.activeSheetId)
            ? remote.activeSheetId
            : finalSheets[0].id;
    return {
        ...remote,
        ...local,
        sheets: finalSheets,
        activeSheetId: validActive,
        namedRanges: local.namedRanges ?? remote.namedRanges,
    };
}
function getChannel() {
    if (sharedChannel)
        return sharedChannel;
    try {
        const g = globalThis;
        if (g && typeof g.BroadcastChannel === 'function') {
            sharedChannel = new g.BroadcastChannel(BROADCAST_CHANNEL_NAME);
            if (!channelBound) {
                channelBound = true;
                sharedChannel.onmessage = (ev) => {
                    handleIncomingSyncMessage(ev?.data);
                };
            }
            return sharedChannel;
        }
    }
    catch {
        // Ignore environments without BroadcastChannel (e.g. Expo Mobile Hermes)
    }
    return null;
}
function ensureGlobalSyncListeners() {
    getChannel();
    if (!storageEventBound) {
        try {
            const g = globalThis;
            if (g && g.window && typeof g.window.addEventListener === 'function') {
                storageEventBound = true;
                g.window.addEventListener('storage', (ev) => {
                    if (!ev || typeof ev.key !== 'string')
                        return;
                    if (!subscribers.has(ev.key) && !memoryStore.has(ev.key))
                        return;
                    if (ev.newValue == null) {
                        memoryStore.delete(ev.key);
                        baseSnapshots.delete(ev.key);
                        lastKnownRevMap.delete(ev.key);
                        dirtyKeys.delete(ev.key);
                        notifyLocalListeners(ev.key, {
                            type: 'clear',
                            key: ev.key,
                            senderId: 'storage-event',
                        });
                        return;
                    }
                    try {
                        const parsed = normalizeWorkbook(JSON.parse(ev.newValue));
                        if (!parsed)
                            return;
                        if (parsed.senderId && parsed.senderId === LOCAL_TAB_ID)
                            return;
                        applyIncomingRemoteWorkbook(ev.key, parsed, parsed.senderId || 'storage-event');
                    }
                    catch {
                        // Ignore non-JSON updates
                    }
                });
            }
        }
        catch {
            // Ignore restricted global window access
        }
    }
}
function notifyLocalListeners(key, event) {
    const listeners = subscribers.get(key);
    if (!listeners || listeners.size === 0)
        return;
    const snapshot = Array.from(listeners);
    for (const fn of snapshot) {
        try {
            fn({
                ...event,
                workbook: event.workbook ? cloneWorkbook(event.workbook) : undefined,
                presence: event.presence
                    ? { ...event.presence, user: { ...event.presence.user } }
                    : event.presence,
            });
        }
        catch {
            // Never break sync bus on subscriber error
        }
    }
}
function applyIncomingRemoteWorkbook(key, parsed, senderId) {
    const cloned = cloneWorkbook(parsed);
    if (typeof cloned.rev === 'number') {
        lastKnownRevMap.set(key, cloned.rev);
    }
    baseSnapshots.set(key, cloneWorkbook(cloned));
    if (!dirtyKeys.has(key)) {
        memoryStore.set(key, cloneWorkbook(cloned));
    }
    notifyLocalListeners(key, {
        type: 'workbook',
        key,
        senderId,
        workbook: cloned,
    });
}
function handleIncomingSyncMessage(msg) {
    if (!msg || typeof msg !== 'object' || !msg.key)
        return;
    if (msg.senderId === LOCAL_TAB_ID)
        return;
    if (msg.type === 'clear') {
        memoryStore.delete(msg.key);
        baseSnapshots.delete(msg.key);
        lastKnownRevMap.delete(msg.key);
        dirtyKeys.delete(msg.key);
        notifyLocalListeners(msg.key, msg);
        return;
    }
    if (msg.type === 'presence') {
        notifyLocalListeners(msg.key, msg);
        return;
    }
    if (msg.type === 'workbook' && msg.workbook) {
        const normalized = normalizeWorkbook(msg.workbook);
        if (!normalized)
            return;
        applyIncomingRemoteWorkbook(msg.key, normalized, msg.senderId || 'remote-tab');
    }
}
function emitBroadcast(event) {
    const channel = getChannel();
    if (channel) {
        try {
            channel.postMessage(event);
        }
        catch {
            // Ignore structured-clone failures
        }
    }
}
function loadWorkbook(key, adapter) {
    if (!key)
        return null;
    if (adapter) {
        const mem = memoryStore.get(key);
        if (dirtyKeys.has(key) && mem) {
            return cloneWorkbook(mem);
        }
        try {
            const maybeRaw = adapter.getItem(key);
            if (typeof maybeRaw === 'string') {
                const parsed = normalizeWorkbook(JSON.parse(maybeRaw));
                if (parsed) {
                    memoryStore.set(key, cloneWorkbook(parsed));
                    baseSnapshots.set(key, cloneWorkbook(parsed));
                    if (typeof parsed.rev === 'number')
                        lastKnownRevMap.set(key, parsed.rev);
                    return parsed;
                }
            }
            else if (maybeRaw === null) {
                memoryStore.delete(key);
                baseSnapshots.delete(key);
                lastKnownRevMap.delete(key);
                return null;
            }
        }
        catch {
            // Fallback to memory cache
        }
        return mem ? cloneWorkbook(mem) : null;
    }
    if (dirtyKeys.has(key)) {
        const mem = memoryStore.get(key);
        if (mem)
            return cloneWorkbook(mem);
    }
    const webRead = readRawWebStorage(key);
    if (webRead.exists) {
        if (webRead.raw === null) {
            memoryStore.delete(key);
            baseSnapshots.delete(key);
            lastKnownRevMap.delete(key);
            return null;
        }
        try {
            const parsed = normalizeWorkbook(JSON.parse(webRead.raw));
            if (parsed) {
                memoryStore.set(key, cloneWorkbook(parsed));
                baseSnapshots.set(key, cloneWorkbook(parsed));
                if (typeof parsed.rev === 'number')
                    lastKnownRevMap.set(key, parsed.rev);
                return parsed;
            }
        }
        catch {
            return null;
        }
        return null;
    }
    const mem = memoryStore.get(key);
    return mem ? cloneWorkbook(mem) : null;
}
async function loadWorkbookAsync(key, adapter) {
    if (!key)
        return null;
    if (!adapter) {
        return loadWorkbook(key);
    }
    if (dirtyKeys.has(key) && memoryStore.has(key)) {
        return cloneWorkbook(memoryStore.get(key));
    }
    try {
        const raw = await adapter.getItem(key);
        if (raw == null) {
            memoryStore.delete(key);
            baseSnapshots.delete(key);
            lastKnownRevMap.delete(key);
            return null;
        }
        const parsed = normalizeWorkbook(JSON.parse(raw));
        if (parsed) {
            memoryStore.set(key, cloneWorkbook(parsed));
            baseSnapshots.set(key, cloneWorkbook(parsed));
            if (typeof parsed.rev === 'number')
                lastKnownRevMap.set(key, parsed.rev);
            return parsed;
        }
    }
    catch {
        // Ignore malformed async storage payload
    }
    const mem = memoryStore.get(key);
    return mem ? cloneWorkbook(mem) : null;
}
function saveWorkbook(key, state, adapter, options) {
    if (!key)
        return;
    ensureGlobalSyncListeners();
    const snapshot = cloneWorkbook(state);
    if (!baseSnapshots.has(key)) {
        const diskCurrent = loadWorkbook(key, adapter);
        if (diskCurrent) {
            baseSnapshots.set(key, cloneWorkbook(diskCurrent));
        }
    }
    dirtyKeys.add(key);
    memoryStore.set(key, snapshot);
    pendingAdapters.set(key, adapter);
    const existing = pendingTimers.get(key);
    if (existing)
        clearTimeout(existing);
    const delay = typeof options?.debounceMs === 'number' ? options.debounceMs : 200;
    if (delay <= 0 || options?.immediateBroadcast) {
        flushWorkbook(key, adapter);
        return;
    }
    const timer = setTimeout(() => {
        pendingTimers.delete(key);
        flushWorkbook(key, pendingAdapters.get(key) ?? adapter);
    }, delay);
    pendingTimers.set(key, timer);
}
function flushWorkbook(key, adapter) {
    if (!key)
        return;
    const existing = pendingTimers.get(key);
    if (existing) {
        clearTimeout(existing);
        pendingTimers.delete(key);
    }
    if (!dirtyKeys.has(key)) {
        return;
    }
    dirtyKeys.delete(key);
    const effectiveAdapter = adapter ?? pendingAdapters.get(key);
    const localLatest = memoryStore.get(key);
    if (!localLatest)
        return;
    let toPersist = cloneWorkbook(localLatest);
    const knownRev = lastKnownRevMap.get(key) ?? 0;
    if (!effectiveAdapter) {
        const webRead = readRawWebStorage(key);
        if (webRead.exists && webRead.raw) {
            try {
                const disk = normalizeWorkbook(JSON.parse(webRead.raw));
                if (disk &&
                    disk.senderId &&
                    disk.senderId !== LOCAL_TAB_ID &&
                    (disk.rev ?? 0) > knownRev) {
                    toPersist = mergeWorkbooks(baseSnapshots.get(key), disk, toPersist);
                    toPersist.rev = Math.max(disk.rev ?? 0, knownRev) + 1;
                }
                else {
                    toPersist.rev = Math.max(disk?.rev ?? 0, knownRev) + 1;
                }
            }
            catch {
                toPersist.rev = knownRev + 1;
            }
        }
        else {
            toPersist.rev = knownRev + 1;
        }
    }
    else {
        toPersist.rev = Math.max(toPersist.rev ?? 0, knownRev) + 1;
    }
    toPersist.updatedAt = Date.now();
    toPersist.senderId = LOCAL_TAB_ID;
    lastKnownRevMap.set(key, toPersist.rev);
    memoryStore.set(key, cloneWorkbook(toPersist));
    baseSnapshots.set(key, cloneWorkbook(toPersist));
    writeRawStorage(key, toPersist, effectiveAdapter);
    const syncEvent = {
        type: 'workbook',
        key,
        senderId: LOCAL_TAB_ID,
        workbook: cloneWorkbook(toPersist),
    };
    emitBroadcast(syncEvent);
    notifyLocalListeners(key, syncEvent);
}
function clearWorkbook(key, adapter) {
    if (!key)
        return;
    const existing = pendingTimers.get(key);
    if (existing) {
        clearTimeout(existing);
        pendingTimers.delete(key);
    }
    dirtyKeys.delete(key);
    pendingAdapters.delete(key);
    memoryStore.delete(key);
    baseSnapshots.delete(key);
    lastKnownRevMap.delete(key);
    if (adapter?.removeItem) {
        try {
            const res = adapter.removeItem(key);
            if (res && typeof res.catch === 'function') {
                res.catch(() => { });
            }
        }
        catch {
            // Ignore adapter errors
        }
    }
    const storage = getWebStorage();
    if (storage) {
        try {
            storage.removeItem(key);
        }
        catch {
            // Ignore restricted storage access
        }
    }
    const event = {
        type: 'clear',
        key,
        senderId: LOCAL_TAB_ID,
    };
    emitBroadcast(event);
    notifyLocalListeners(key, event);
}
function broadcastTabPresence(key, presence) {
    if (!key)
        return;
    ensureGlobalSyncListeners();
    const stamped = presence
        ? {
            ...presence,
            user: { ...presence.user },
            tabId: presence.tabId || LOCAL_TAB_ID,
            updatedAt: presence.updatedAt || Date.now(),
        }
        : null;
    const event = {
        type: 'presence',
        key,
        senderId: LOCAL_TAB_ID,
        presence: stamped,
    };
    emitBroadcast(event);
    notifyLocalListeners(key, event);
}
function subscribeWorkbookSync(key, listener) {
    if (!key)
        return () => { };
    ensureGlobalSyncListeners();
    let set = subscribers.get(key);
    if (!set) {
        set = new Set();
        subscribers.set(key, set);
    }
    set.add(listener);
    return () => {
        const current = subscribers.get(key);
        if (!current)
            return;
        current.delete(listener);
        if (current.size === 0) {
            subscribers.delete(key);
        }
    };
}
