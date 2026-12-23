import fs from 'node:fs';
import YAML from 'yaml';
import dotenv from 'dotenv';
import { EnvironmentsFileSchema, type EnvironmentsFile, type ResolvedEnvironment, type EnvUser } from './env-schema.js';
import { ConfigError } from './errors.js';
import { PATHS } from './paths.js';

let dotenvLoaded = false;
/** Load .env once (values go to process.env, never printed). */
export function loadDotenv(file = PATHS.dotenv) {
  if (dotenvLoaded) return;
  if (fs.existsSync(file)) dotenv.config({ path: file, quiet: true } as never);
  if (file === PATHS.dotenv && fs.existsSync(PATHS.savedCredentials)) dotenv.config({ path: PATHS.savedCredentials, quiet: true } as never);
  dotenvLoaded = true;
}

export function loadEnvironmentsFile(file = PATHS.environments): EnvironmentsFile {
  if (!fs.existsSync(file)) throw new ConfigError(`Environment config not found: ${file}`);
  let raw: unknown;
  try {
    raw = YAML.parse(fs.readFileSync(file, 'utf8'));
  } catch (e) {
    throw new ConfigError(`${file} is not valid YAML: ${(e as Error).message}`);
  }
  const parsed = EnvironmentsFileSchema.safeParse(raw);
  if (!parsed.success) {
    throw new ConfigError(
      `Invalid ${file}`,
      parsed.error.issues.map((i) => `${i.path.join('.') || '(root)'}: ${i.message}`),
    );
  }
  const data = parsed.data;
  // Environments saved in the console's admin area, and the ad-hoc one a console run creates,
  // live in their own files next to the main config.
  if (file === PATHS.environments) {
    for (const extraFile of [PATHS.savedEnvironments, PATHS.consoleEnvironments]) {
      if (!fs.existsSync(extraFile)) continue;
      let extraRaw: unknown;
      try {
        extraRaw = (YAML.parse(fs.readFileSync(extraFile, 'utf8')) ?? {}).environments ?? {};
      } catch (e) {
        throw new ConfigError(`${extraFile} is not valid YAML: ${(e as Error).message}`);
      }
      const extra = EnvironmentsFileSchema.shape.environments.safeParse(extraRaw);
      if (!extra.success) throw new ConfigError(`Invalid ${extraFile}`, extra.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`));
      Object.assign(data.environments, extra.data);
    }
  }
  return data;
}

/** Pick an environment: explicit name → UI_ENV env var → defaultEnv. */
export function resolveEnvironment(name?: string, file?: string): ResolvedEnvironment {
  const cfg = loadEnvironmentsFile(file);
  const key = name || process.env.UI_ENV || cfg.defaultEnv;
  const env = cfg.environments[key];
  if (!env) {
    throw new ConfigError(`Unknown environment "${key}". Configured: ${Object.keys(cfg.environments).join(', ')}`);
  }
  return { ...env, key };
}

export function getUser(env: ResolvedEnvironment, role: string): EnvUser {
  const u = env.auth.users[role];
  if (!u) {
    const roles = Object.keys(env.auth.users);
    throw new ConfigError(
      `Unknown role "${role}" for environment "${env.key}". Configured roles: ${roles.length ? roles.join(', ') : '(none)'}`,
    );
  }
  return u;
}

/** Names of env vars an environment needs. */
export function requiredVars(env: ResolvedEnvironment): string[] {
  if (env.auth.type !== 'form') {
    // manual-sso / storage-state / none never need a password in .env
    return [];
  }
  return Object.values(env.auth.users).flatMap((u) => [u.usernameVar, u.passwordVar, ...(u.extraVars ?? [])]);
}

/** Returns missing variable names (never values). */
export function missingVars(env: ResolvedEnvironment): string[] {
  loadDotenv();
  return requiredVars(env).filter((v) => !process.env[v]);
}

/** Read a credential for internal use by the auth script ONLY. Never log the result. */
export function readCredential(env: ResolvedEnvironment, role: string): { username: string; password: string } {
  loadDotenv();
  const u = getUser(env, role);
  const missing = [u.usernameVar, u.passwordVar].filter((v) => !process.env[v]);
  if (missing.length) {
    throw new ConfigError(`Missing in .env for ${env.key}/${role}: ${missing.join(', ')}`);
  }
  return { username: process.env[u.usernameVar]!, password: process.env[u.passwordVar]! };
}
