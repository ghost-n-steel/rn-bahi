const memoryStore = new Map();
const pendingTimers = new Map();
function getWebStorage() {
    try {
        const g = globalThis;
        if (g && g.localStorage) {
            return g.localStorage;
        }
    }
    catch {
        // Ignore restricted storage access
    }
    return null;
}
function writeToWebStorage(key, state) {
    const storage = getWebStorage();
    if (storage) {
        try {
            storage.setItem(key, JSON.stringify(state));
        }
        catch {
            // Ignore quota exceeded / private browsing errors
        }
    }
}
export function loadWorkbook(key) {
    if (!key)
        return null;
    const mem = memoryStore.get(key);
    if (mem)
        return mem;
    const storage = getWebStorage();
    if (storage) {
        try {
            const raw = storage.getItem(key);
            if (raw) {
                const parsed = JSON.parse(raw);
                if (parsed && Array.isArray(parsed.sheets) && parsed.sheets.length > 0) {
                    memoryStore.set(key, parsed);
                    return parsed;
                }
            }
        }
        catch {
            // Ignore malformed storage payload
        }
    }
    return null;
}
export function saveWorkbook(key, state) {
    if (!key)
        return;
    memoryStore.set(key, state);
    const existing = pendingTimers.get(key);
    if (existing)
        clearTimeout(existing);
    const timer = setTimeout(() => {
        pendingTimers.delete(key);
        writeToWebStorage(key, state);
    }, 300);
    pendingTimers.set(key, timer);
}
export function flushWorkbook(key) {
    if (!key)
        return;
    const existing = pendingTimers.get(key);
    if (existing) {
        clearTimeout(existing);
        pendingTimers.delete(key);
    }
    const latest = memoryStore.get(key);
    if (latest) {
        writeToWebStorage(key, latest);
    }
}
