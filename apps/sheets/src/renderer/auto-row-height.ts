/**
 * User preference for automatic row height after paste/edit. Off by default:
 * wrapped text keeps the row's stored/manual height. When turned on, Univer's
 * normal auto-height measurement is allowed through the load gate.
 */
const STORAGE_KEY = 'genoffice-auto-row-height'

const preference = { enabled: false }

/** The persisted toggle; defaults to off (also headless-safe). */
export function loadAutoRowHeightPreference(): boolean {
  let enabled = false
  try {
    if (typeof window !== 'undefined') {
      enabled = window.localStorage.getItem(STORAGE_KEY) === '1'
    }
  } catch {
    // No localStorage (tests, blocked storage): the safe default is off.
    enabled = false
  }
  preference.enabled = enabled
  return enabled
}

export function storeAutoRowHeightPreference(enabled: boolean): void {
  preference.enabled = enabled
  try {
    if (typeof window !== 'undefined') {
      window.localStorage.setItem(STORAGE_KEY, enabled ? '1' : '0')
    }
  } catch {
    // Preference stays session-only when storage is unavailable.
  }
}

/** Runtime flag read by the auto-height gate on every measurement. */
export function isAutoRowHeightEnabled(): boolean {
  return preference.enabled
}
