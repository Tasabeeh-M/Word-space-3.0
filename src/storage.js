// Durable storage for Word Space.
//
// Where the data lives (first match wins):
//   1. Native phone app (Capacitor)  -> @capacitor/preferences (UserDefaults / SharedPreferences).
//                                       Kept by the OS across app updates and not evicted like WebView localStorage.
//   2. Desktop app (Electron)        -> a JSON file in the app's userData folder (see electron.js).
//   3. Claude artifact               -> window.storage
//   4. Plain browser                 -> localStorage
//
// Data written by older versions (WebView/Chromium localStorage) is found and migrated automatically.
import { Preferences } from '@capacitor/preferences'

const hasWindow = typeof window !== 'undefined'

const nativeBackend = {
  name: 'native',
  async get(key) { return (await Preferences.get({ key })).value ?? null },
  async set(key, value) { await Preferences.set({ key, value }) },
}

// electron.js's preload script exposes window.wsStore (the page has no direct Node access)
const electronStore = () => (hasWindow && window.wsStore?.get && window.wsStore?.set ? window.wsStore : null)
const electronBackend = (store) => ({
  name: 'electron',
  async get(key) { return (await store.get(key)) ?? null },
  async set(key, value) {
    const ok = await store.set(key, value)
    if (!ok) throw new Error('write failed')
  },
})

const artifactBackend = {
  name: 'artifact',
  async get(key) {
    try { return (await window.storage.get(key, false))?.value ?? null } catch { return null }
  },
  async set(key, value) { await window.storage.set(key, value, false) },
}

const localBackend = {
  name: 'local',
  async get(key) { return localStorage.getItem(key) },
  async set(key, value) { localStorage.setItem(key, value) },
}

let cachedPrimary = null
function primaryBackend() {
  if (cachedPrimary) return cachedPrimary
  const store = electronStore()
  if (hasWindow && window.Capacitor?.isNativePlatform?.()) cachedPrimary = nativeBackend
  else if (store) cachedPrimary = electronBackend(store)
  else if (hasWindow && window.storage?.get) cachedPrimary = artifactBackend
  else cachedPrimary = localBackend
  return cachedPrimary
}

// older versions of the app saved to localStorage (and window.storage in artifacts)
function legacyBackends(primary) {
  const list = []
  if (primary !== localBackend) list.push(localBackend)
  if (primary !== artifactBackend && hasWindow && window.storage?.get) list.push(artifactBackend)
  return list
}

/** Read one key. Returns { value, error }: value is null when nothing is saved, error is set when reading failed. */
export async function readKey(key) {
  const primary = primaryBackend()
  let value = null
  let error = null
  try { value = await primary.get(key) } catch (e) { error = e }
  if (value == null) {
    for (const legacy of legacyBackends(primary)) {
      try {
        const v = await legacy.get(key)
        if (v) return { value: v, error: null, migrated: true }
      } catch { /* try the next one */ }
    }
  }
  return { value, error, migrated: false }
}

export async function writeKey(key, value) {
  await primaryBackend().set(key, value)
}

let backedUpThisSession = false
/** Save the main data. The first save of each session keeps the previous copy under `${key}:backup`. */
export async function saveState(key, value) {
  const primary = primaryBackend()
  if (!backedUpThisSession) {
    backedUpThisSession = true
    try {
      const prev = await primary.get(key)
      if (prev && prev !== value) await primary.set(`${key}:backup`, prev)
    } catch { /* a failed backup must never block saving */ }
  }
  await primary.set(key, value)
}
