import { readFileSync, writeFileSync } from 'fs';
import { randomBytes } from 'crypto';
import { fileURLToPath } from 'url';
import path from 'path';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const CONFIG_PATH = path.join(__dirname, '..', '.config.json');

function readConfigFile() {
  try {
    return JSON.parse(readFileSync(CONFIG_PATH, 'utf-8'));
  } catch {
    return {};
  }
}

/**
 * Loads server configuration from .config.json, defaulting cacheTtlMinutes
 * to 5 if the file is missing or doesn't set it.
 * @returns {{ cacheTtlMinutes: number }}
 */
export function loadConfig() {
  const fileConfig = readConfigFile();
  return { cacheTtlMinutes: fileConfig.cacheTtlMinutes ?? 5 };
}

/**
 * Returns the HTTP server's bearer auth token from .config.json, generating
 * and persisting a new random one on first run. Only used by httpServer.js -
 * the stdio server (Claude Code/Desktop) never needs network auth, so this
 * doesn't run (or write to the config file) for that entry point.
 * @returns {string}
 */
export function loadOrCreateAuthToken() {
  const fileConfig = readConfigFile();
  if (fileConfig.authToken) return fileConfig.authToken;

  const authToken = randomBytes(32).toString('hex');
  writeFileSync(CONFIG_PATH, JSON.stringify({ ...fileConfig, authToken }, null, 2));
  return authToken;
}
