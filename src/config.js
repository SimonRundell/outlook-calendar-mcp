import { readFileSync } from 'fs';
import { fileURLToPath } from 'url';
import path from 'path';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const CONFIG_PATH = path.join(__dirname, '..', '.config.json');

/**
 * Loads server configuration from .config.json, defaulting cacheTtlMinutes
 * to 5 if the file is missing or doesn't set it.
 * @returns {{ cacheTtlMinutes: number }}
 */
export function loadConfig() {
  let fileConfig = {};
  try {
    fileConfig = JSON.parse(readFileSync(CONFIG_PATH, 'utf-8'));
  } catch {
    // No .config.json yet - fall through to defaults.
  }

  return { cacheTtlMinutes: fileConfig.cacheTtlMinutes ?? 5 };
}
