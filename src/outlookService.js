import { execFile } from 'child_process';
import { promisify } from 'util';
import { fileURLToPath } from 'url';
import path from 'path';

const execFileAsync = promisify(execFile);

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const HELPER_PATH = path.join(
  __dirname, '..', 'helper', 'bin', 'Release', 'net8.0-windows10.0.19041.0', 'OutlookCalendarHelper.exe'
);

/**
 * Reads the signed-in Outlook desktop profile's default calendar via a
 * compiled C# COM automation helper, caching the result for a configurable
 * TTL so repeated tool calls don't re-launch the helper/Outlook each time.
 */
export class OutlookCalendarService {
  /**
   * @param {number} cacheTtlMinutes How long to reuse a fetched window before re-querying Outlook.
   * @param {{ windowDaysBack?: number, windowDaysForward?: number }} [options]
   *   Width of the single wide window fetched from Outlook and cached; individual
   *   listEvents() calls filter this cached set down to their own requested range.
   */
  constructor(cacheTtlMinutes, { windowDaysBack = 7, windowDaysForward = 180 } = {}) {
    this._cacheTtlMs = cacheTtlMinutes * 60 * 1000;
    this._windowDaysBack = windowDaysBack;
    this._windowDaysForward = windowDaysForward;
    this._cache = null;
    this._cachedAt = 0;
  }

  /**
   * Returns the cached wide-window event list, re-querying Outlook if the
   * cache is missing or stale.
   * @returns {Promise<Array<object>>}
   */
  async _getRawEvents() {
    const isStale = !this._cache || Date.now() - this._cachedAt > this._cacheTtlMs;
    if (isStale) {
      const rangeStart = new Date(Date.now() - this._windowDaysBack * 24 * 60 * 60 * 1000);
      const rangeEnd = new Date(Date.now() + this._windowDaysForward * 24 * 60 * 60 * 1000);
      this._cache = await this._fetchFromOutlook(rangeStart, rangeEnd);
      this._cachedAt = Date.now();
    }
    return this._cache;
  }

  /**
   * Invokes the compiled COM helper and parses its JSON output.
   * @param {Date} rangeStart
   * @param {Date} rangeEnd
   * @returns {Promise<Array<object>>}
   */
  async _fetchFromOutlook(rangeStart, rangeEnd) {
    let stdout;
    try {
      const result = await execFileAsync(
        HELPER_PATH,
        ['--start', rangeStart.toISOString(), '--end', rangeEnd.toISOString()],
        { windowsHide: true, maxBuffer: 20 * 1024 * 1024, timeout: 30000 }
      );
      stdout = result.stdout;
    } catch (err) {
      const detail = err.stderr?.trim() || err.message;
      throw new Error(`Failed to read Outlook calendar via COM automation: ${detail}`);
    }

    const parsed = JSON.parse(stdout || '[]');
    return Array.isArray(parsed) ? parsed : [parsed];
  }

  /**
   * Lists cached events overlapping the given date range.
   * @param {Date} rangeStart
   * @param {Date} rangeEnd
   * @returns {Promise<Array<object>>}
   */
  async listEvents(rangeStart, rangeEnd) {
    const raw = await this._getRawEvents();
    return raw
      .filter(e => new Date(e.start) <= rangeEnd && new Date(e.end) >= rangeStart)
      .sort((a, b) => new Date(a.start) - new Date(b.start));
  }
}
