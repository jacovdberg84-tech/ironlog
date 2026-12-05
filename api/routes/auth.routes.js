import crypto from "node:crypto";
import { db } from "../db/client.js";
import { ensureAuditTable, writeAudit } from "../utils/audit.js";
import { isAuthRequired } from "../auth/hook.js";
import { ensureMicrosoftSignInTables, setUserMicrosoftAccess, setUserMicrosoftEmail } from "../utils/microsoftSignIn.js";
import { checkAllowedLocations, defaultSite, knownSites, unwrapSiteList } from "../utils/sites.js";
import {
  clientOf, createSession, endSession, endUserSessions, ensureSignInTables, listSessions, lockedAccounts, recordFailure, recordSuccess,
  signInAllowed, unlockAccount,
} from "../utils/signInSecurity.js";
import { ensureUserAccessColumns, restoreUserAccess, revokeUserAccess } from "../utils/userAccess.js";

export const VALID_ROLES = [
  "admin",
  "executive",
  "finance",
  "storeman",
  "procurement",
  "hr_manager",
  "quality_manager",
  "site_manager",
  "plant_manager",
  "workshop_admin",
  "plant_clerk",
  "supervisor",
  "artisan",
  "operator",
  // Legacy role retained for backward compatibility.
  "stores",
];

/** Tab keys that can be assigned per user (UI sections). Admin-only "admin" tab is not listed here. */
export const ASSIGNABLE_TAB_KEYS = [
  "dash",
  "daily",
  "assets",
  "workshop",
  "maintenance",
  "fuel",
  "lube",
  "stock",
  "parts-tracking",
  "legal",
  "uploads",
  "reports",
  "approvals",
  "procurement",
  "operations",
  "dispatch",
  "quality",
  "audit",
  "docs",
  "Breakdowns",
  "vehicle",
];

const PERMISSION_KEYS = [
  "procurement.requisition.create",
  "procurement.requisition.request_approval",
  "procurement.requisition.approve",
  "procurement.requisition.receive",
  "workorders.close.request",
  "workorders.delete.request",
  "workorders.reopen",
  "workorders.close.approve",
  "reports.export.read",
  "reports.maintenance_master.manage",
  "reports.executive.read",
  "maintenance.read",
  "maintenance.templates.read",
  "maintenance.templates.manage",
  "maintenance.estimates.create",
  "maintenance.estimates.approve",
  "maintenance.estimates.convert",
  "maintenance.stock.reserve",
  "admin.users.manage",
];

const ROLE_PERMISSION_MAP = {
  admin: [...PERMISSION_KEYS],
  executive: ["reports.executive.read", "reports.export.read", "maintenance.read", "maintenance.templates.read"],
  finance: ["reports.executive.read", "reports.export.read", "maintenance.read", "maintenance.templates.read"],
  procurement: ["procurement.requisition.create", "procurement.requisition.request_approval", "procurement.requisition.receive", "maintenance.read", "maintenance.templates.read"],
  storeman: ["procurement.requisition.create", "procurement.requisition.request_approval", "procurement.requisition.receive", "maintenance.read", "maintenance.templates.read"],
  stores: ["procurement.requisition.create", "procurement.requisition.request_approval", "procurement.requisition.receive", "maintenance.read", "maintenance.templates.read"],
  hr_manager: ["procurement.requisition.approve", "reports.export.read", "maintenance.read", "maintenance.templates.read"],
  quality_manager: ["procurement.requisition.approve", "reports.export.read", "maintenance.read", "maintenance.templates.read"],
  site_manager: ["procurement.requisition.approve", "workorders.close.approve", "workorders.reopen", "reports.export.read", "reports.executive.read", "reports.maintenance_master.manage", "maintenance.read", "maintenance.templates.read", "maintenance.estimates.create", "maintenance.estimates.approve"],
  plant_manager: ["procurement.requisition.approve", "workorders.close.approve", "workorders.reopen", "reports.export.read", "reports.executive.read", "reports.maintenance_master.manage", "maintenance.read", "maintenance.templates.read", "maintenance.estimates.create", "maintenance.estimates.approve"],
  workshop_admin: ["procurement.requisition.create", "procurement.requisition.request_approval", "workorders.close.request", "workorders.delete.request", "workorders.reopen", "workorders.close.approve", "reports.export.read", "reports.maintenance_master.manage", "maintenance.read", "maintenance.templates.read", "maintenance.templates.manage", "maintenance.estimates.create", "maintenance.estimates.approve", "maintenance.estimates.convert", "maintenance.stock.reserve"],
  plant_clerk: ["procurement.requisition.create", "workorders.close.request", "reports.export.read", "maintenance.read", "maintenance.templates.read", "maintenance.estimates.create"],
  supervisor: ["procurement.requisition.approve", "workorders.close.request", "workorders.delete.request", "workorders.reopen", "workorders.close.approve", "reports.export.read", "reports.executive.read", "reports.maintenance_master.manage", "maintenance.read", "maintenance.templates.read", "maintenance.estimates.create", "maintenance.estimates.approve", "maintenance.estimates.convert"],
  artisan: ["workorders.close.request", "reports.export.read", "maintenance.read", "maintenance.templates.read"],
  operator: ["reports.export.read", "maintenance.read", "maintenance.templates.read"],
};

const SESSION_DAYS = Math.min(
  365,
  Math.max(1, Number(process.env.IRONLOG_SESSION_DAYS || 14) || 14)
);

function hasColumn(table, name) {
  const rows = db.prepare(`PRAGMA table_info(${table})`).all();
  return rows.some((r) => r.name === name);
}

function hashPassword(plain) {
  const salt = crypto.randomBytes(16);
  const hash = crypto.scryptSync(String(plain), salt, 64);
  return `scrypt$${salt.toString("base64")}$${hash.toString("base64")}`;
}

function verifyPassword(plain, stored) {
  if (!stored || !plain) return false;
  const parts = String(stored).split("$");
  if (parts[0] !== "scrypt" || parts.length !== 3) return false;
  try {
    const salt = Buffer.from(parts[1], "base64");
    const expected = Buffer.from(parts[2], "base64");
    const hash = crypto.scryptSync(String(plain), salt, 64);
    if (hash.length !== expected.length) return false;
    return crypto.timingSafeEqual(hash, expected);
  } catch {
    return false;
  }
}

function parseAllowedTabs(raw) {
  if (raw == null || raw === "") return null;
  try {
    const v = typeof raw === "string" ? JSON.parse(raw) : raw;
    if (!Array.isArray(v)) return null;
    const set = new Set(ASSIGNABLE_TAB_KEYS);
    const out = v.map((x) => String(x)).filter((k) => set.has(k));
    return out.length ? out : null;
  } catch {
    return null;
  }
}

function parseAllowedLocations(raw) {
  if (raw == null || raw === "") return null;
  // Lists saved as text ('["workshop"]') are opened up (utils/sites.js).
  const out = unwrapSiteList(raw);
  return out.length ? out : null;
}

function issueSetupCode() {
  return crypto.randomBytes(4).toString("hex").toUpperCase();
}

function normalizePin(pin) {
  return String(pin || "").replace(/\D/g, "");
}

function isValidPin(pin) {
  const p = normalizePin(pin);
  return p.length >= 4 && p.length <= 6;
}

function parseRoles(raw, fallbackRole = "operator") {
  let arr = [];
  if (raw != null && raw !== "") {
    try {
      const v = typeof raw === "string" ? JSON.parse(raw) : raw;
      if (Array.isArray(v)) arr = v.map((x) => String(x || "").trim().toLowerCase());
    } catch {}
  }
  if (!arr.length && fallbackRole) arr = [String(fallbackRole || "").trim().toLowerCase()];
  const normalized = arr.map((r) => (r === "stores" ? "storeman" : r));
  const out = Array.from(new Set(normalized.filter((r) => VALID_ROLES.includes(r))));
  return out.length ? out : ["operator"];
}

function pickPrimaryRole(roles) {
  const list = Array.isArray(roles) ? roles : [];
  for (const r of VALID_ROLES) {
    if (list.includes(r)) return r;
  }
  return "operator";
}

// Stores staff sign in with a PIN at the stores counter terminal.
const PIN_STORES_ROLES = ["storeman", "stores", "workshop_admin"];

export default async function authRoutes(app) {
  ensureAuditTable(db);
  db.prepare(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT NOT NULL UNIQUE,
      full_name TEXT,
      role TEXT NOT NULL DEFAULT 'operator',
      active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    )
  `).run();

  db.prepare(`
    CREATE INDEX IF NOT EXISTS idx_users_role
    ON users(role)
  `).run();

  if (!hasColumn("users", "password_hash")) {
    db.prepare(`ALTER TABLE users ADD COLUMN password_hash TEXT`).run();
  }
  if (!hasColumn("users", "department")) {
    db.prepare(`ALTER TABLE users ADD COLUMN department TEXT`).run();
  }
  if (!hasColumn("users", "allowed_tabs")) {
    db.prepare(`ALTER TABLE users ADD COLUMN allowed_tabs TEXT`).run();
  }
  if (!hasColumn("users", "roles_json")) {
    db.prepare(`ALTER TABLE users ADD COLUMN roles_json TEXT`).run();
  }
  if (!hasColumn("users", "allowed_locations")) {
    db.prepare(`ALTER TABLE users ADD COLUMN allowed_locations TEXT`).run();
  }
  if (!hasColumn("users", "setup_code_hash")) {
    db.prepare(`ALTER TABLE users ADD COLUMN setup_code_hash TEXT`).run();
  }
  if (!hasColumn("users", "setup_code_expires_at")) {
    db.prepare(`ALTER TABLE users ADD COLUMN setup_code_expires_at TEXT`).run();
  }
  if (!hasColumn("users", "pin_hash")) {
    db.prepare(`ALTER TABLE users ADD COLUMN pin_hash TEXT`).run();
  }
  // Microsoft sign-in: the invited work email and the linked Microsoft account.
  ensureMicrosoftSignInTables(db);

  db.prepare(`
    CREATE TABLE IF NOT EXISTS auth_sessions (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      token TEXT NOT NULL UNIQUE,
      user_id INTEGER NOT NULL,
      expires_at TEXT NOT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
    )
  `).run();

  db.prepare(`CREATE INDEX IF NOT EXISTS idx_auth_sessions_token ON auth_sessions(token)`).run();
  db.prepare(`CREATE INDEX IF NOT EXISTS idx_auth_sessions_user ON auth_sessions(user_id)`).run();
  // Wrong-password lockout and the signed-in sessions list (utils/signInSecurity.js).
  ensureSignInTables(db);
  ensureUserAccessColumns(db);
  db.prepare(`
    CREATE TABLE IF NOT EXISTS permissions (
      key TEXT PRIMARY KEY,
      description TEXT,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    )
  `).run();
  db.prepare(`
    CREATE TABLE IF NOT EXISTS role_permissions (
      role_key TEXT NOT NULL,
      permission_key TEXT NOT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      PRIMARY KEY (role_key, permission_key),
      FOREIGN KEY (permission_key) REFERENCES permissions(key) ON DELETE CASCADE
    )
  `).run();
  db.prepare(`CREATE INDEX IF NOT EXISTS idx_role_permissions_role ON role_permissions(role_key)`).run();

  const upsertPermission = db.prepare(`
    INSERT INTO permissions (key, description)
    VALUES (?, ?)
    ON CONFLICT(key) DO UPDATE SET description = excluded.description
  `);
  const upsertRolePermission = db.prepare(`
    INSERT OR IGNORE INTO role_permissions (role_key, permission_key)
    VALUES (?, ?)
  `);
  PERMISSION_KEYS.forEach((k) => upsertPermission.run(k, k));
  Object.entries(ROLE_PERMISSION_MAP).forEach(([roleKey, perms]) => {
    perms.forEach((perm) => upsertRolePermission.run(roleKey, perm));
  });

  const ensureAdmin = db.prepare(`
    INSERT INTO users (username, full_name, role, active)
    SELECT 'admin', 'System Admin', 'admin', 1
    WHERE NOT EXISTS (SELECT 1 FROM users WHERE username = 'admin')
  `);
  ensureAdmin.run();

  const getByUsername = db.prepare(`
    SELECT id, username, full_name, role, active, created_at, password_hash, department, allowed_tabs, roles_json,
      allowed_locations, setup_code_hash, setup_code_expires_at, pin_hash, ms_email, ms_oid, ms_only, ms_roles_from_groups
    FROM users
    WHERE username = ?
  `);

  const deleteSession = db.prepare(`DELETE FROM auth_sessions WHERE token = ?`);

  function getRequestRoles(req) {
    const fromMany = String(req.headers["x-user-roles"] || "")
      .split(",")
      .map((x) => String(x || "").trim().toLowerCase())
      .filter(Boolean);
    const fromSingle = String(req.headers["x-user-role"] || "")
      .split(",")
      .map((x) => String(x || "").trim().toLowerCase())
      .filter(Boolean);
    const merged = Array.from(new Set([...fromMany, ...fromSingle].filter((r) => VALID_ROLES.includes(r))));
    return merged.length ? merged : ["admin"];
  }

  function getRequestRole(req) {
    return pickPrimaryRole(getRequestRoles(req));
  }

  function getPermissionsForRoles(rolesIn) {
    const roles = Array.from(
      new Set(
        (Array.isArray(rolesIn) ? rolesIn : [])
          .map((r) => String(r || "").trim().toLowerCase())
          .filter(Boolean)
      )
    );
    if (!roles.length) return [];
    const marks = roles.map(() => "?").join(",");
    const rows = db.prepare(`
      SELECT DISTINCT permission_key
      FROM role_permissions
      WHERE role_key IN (${marks})
      ORDER BY permission_key ASC
    `).all(...roles);
    return rows.map((r) => String(r.permission_key || "").trim()).filter(Boolean);
  }

  function getRequestUsername(req) {
    return String(req.headers["x-user-name"] || "").trim();
  }

  /** Refuses a sign-in attempt while the account or address is locked out. */
  function lockedOut(req, reply, username, kind = "password") {
    const allowed = signInAllowed(db, username, clientOf(req).ip, new Date(), { kind });
    if (allowed.ok) return false;
    reply.code(429).send({ error: "locked", message: allowed.message, minutes: allowed.minutes });
    return true;
  }

  /** Counts a wrong password, PIN or code; a fifth in 15 minutes locks the account (and is audited). */
  function failed(req, username, kind) {
    const r = recordFailure(db, username, clientOf(req).ip, kind);
    if (r.locked) {
      try {
        writeAudit(db, req, { module: "auth", action: "login.locked", entity_type: "user", entity_id: String(username || "").trim().toLowerCase(), payload: { kind, ip: clientOf(req).ip } });
      } catch { /* the lock stands even if the audit write fails */ }
    }
    return r;
  }

  function requireAdmin(req, reply) {
    const roles = getRequestRoles(req);
    if (!roles.includes("admin")) {
      reply.code(403).send({ error: "administrator role required" });
      return false;
    }
    return true;
  }

  function userPayload(row) {
    if (!row) return null;
    const roles = parseRoles(row.roles_json, row.role);
    return {
      id: Number(row.id),
      username: row.username,
      full_name: row.full_name,
      role: pickPrimaryRole(roles),
      roles,
      active: Number(row.active),
      department: row.department || null,
      allowed_tabs: parseAllowedTabs(row.allowed_tabs),
      allowed_locations: parseAllowedLocations(row.allowed_locations),
      has_password: Boolean(row.password_hash && String(row.password_hash).length > 0),
      has_pin: Boolean(row.pin_hash && String(row.pin_hash).length > 0),
      microsoft_email: row.ms_email || null,
      microsoft_linked: Boolean(row.ms_oid),
      microsoft_only: Number(row.ms_only) === 1,
      roles_from_groups: Number(row.ms_roles_from_groups) === 1,
    };
  }

  // GET /api/auth/sites — the company's sites (Allowed Locations pick-list, site switcher)
  app.get("/sites", async () => ({ ok: true, sites: knownSites(db), default_site: defaultSite() }));

  // GET /api/auth/tabs — section keys + roles (for admin UI; not sensitive)
  app.get("/tabs", async () => ({
    ok: true,
    keys: [...ASSIGNABLE_TAB_KEYS],
    roles: [...VALID_ROLES],
    permissions: [...PERMISSION_KEYS],
  }));

  // POST /api/auth/login
  app.post("/login", async (req, reply) => {
    const body = req.body || {};
    const username = String(body.username || "").trim();
    const password = String(body.password || "");

    if (!username || !password) {
      return reply.code(400).send({ error: "username and password are required" });
    }
    if (lockedOut(req, reply, username)) return;

    const row = getByUsername.get(username);
    if (!row || Number(row.active) !== 1) {
      failed(req, username, "password");
      return reply.code(401).send({ error: "invalid username or password" });
    }
    if (Number(row.ms_only) === 1) {
      return reply.code(403).send({
        error: "microsoft_only",
        message: "This account signs in with Microsoft. Use 'Sign in with Microsoft'.",
      });
    }
    if (!row.password_hash) {
      return reply.code(403).send({
        error: "password_not_set",
        message: "Password not set yet. Use your setup code to create your own password.",
      });
    }
    if (!verifyPassword(password, row.password_hash)) {
      failed(req, username, "password");
      return reply.code(401).send({ error: "invalid username or password" });
    }

    recordSuccess(db, username);
    const token = createSession(db, row.id, { kind: "password", lifetime: `+${SESSION_DAYS} days`, req });

    const user = userPayload(row);
    user.permissions = getPermissionsForRoles(user.roles);
    return {
      ok: true,
      token,
      user,
    };
  });

  // GET /api/auth/pin/roster — technicians with PIN enabled (terminal tile picker)
  // ?terminal=stores also lists stores staff for the stores counter terminal.
  app.get("/pin/roster", async (req) => {
    const stores = String(req.query?.terminal || "") === "stores";
    const storesClause = stores
      ? `OR LOWER(TRIM(COALESCE(role, ''))) IN (${PIN_STORES_ROLES.map((r) => `'${r}'`).join(", ")})
          ${PIN_STORES_ROLES.map((r) => `OR LOWER(COALESCE(roles_json, '')) LIKE '%"${r}"%'`).join("\n          ")}`
      : "";
    const rows = db.prepare(`
      SELECT username, full_name, department, role, roles_json
      FROM users
      WHERE COALESCE(active, 1) = 1
        AND pin_hash IS NOT NULL
        AND length(trim(pin_hash)) > 0
        AND (
          LOWER(TRIM(COALESCE(role, ''))) = 'artisan'
          OR LOWER(COALESCE(roles_json, '')) LIKE '%artisan%'
          OR LOWER(TRIM(COALESCE(role, ''))) IN ('admin', 'supervisor')
          OR LOWER(COALESCE(roles_json, '')) LIKE '%admin%'
          OR LOWER(COALESCE(roles_json, '')) LIKE '%supervisor%'
          ${storesClause}
        )
      ORDER BY COALESCE(full_name, username) ASC
    `).all();

    return {
      ok: true,
      technicians: rows.map((r) => ({
        username: r.username,
        label: r.full_name || r.username,
        department: r.department || null,
      })),
    };
  });

  // POST /api/auth/pin/login — quick sign-in for workshop terminal
  app.post("/pin/login", async (req, reply) => {
    const body = req.body || {};
    const username = String(body.username || "").trim();
    const pin = normalizePin(body.pin);

    if (!username || !pin) {
      return reply.code(400).send({ error: "username and pin are required" });
    }
    if (!isValidPin(pin)) {
      return reply.code(400).send({ error: "pin must be 4–6 digits" });
    }

    if (lockedOut(req, reply, username, "pin")) return;
    const row = getByUsername.get(username);
    if (!row || Number(row.active) !== 1) {
      failed(req, username, "pin");
      return reply.code(401).send({ error: "invalid pin" });
    }
    if (!row.pin_hash || !verifyPassword(pin, row.pin_hash)) {
      failed(req, username, "pin");
      return reply.code(401).send({ error: "invalid pin" });
    }

    const roles = parseRoles(row.roles_json, row.role);
    const allowed = roles.some((r) => ["artisan", "admin", "supervisor", ...PIN_STORES_ROLES].includes(r));
    if (!allowed) {
      return reply.code(403).send({ error: "pin login is not enabled for this account" });
    }

    recordSuccess(db, username);
    const token = createSession(db, row.id, { kind: "pin", lifetime: `+${SESSION_DAYS} days`, req });

    const user = userPayload(row);
    user.permissions = getPermissionsForRoles(user.roles);
    writeAudit(db, req, {
      module: "auth",
      action: "pin.login",
      entity_type: "user",
      entity_id: username,
    });
    return { ok: true, token, user };
  });

  // POST /api/auth/logout
  app.post("/logout", async (req) => {
    const auth = String(req.headers.authorization || "");
    const token = auth.startsWith("Bearer ") ? auth.slice(7).trim() : "";
    if (token) deleteSession.run(token);
    return { ok: true };
  });

  // GET /api/auth/config — public UI bootstrap (login required?)
  app.get("/config", async () => ({
    ok: true,
    auth_required: isAuthRequired(),
  }));

  // GET /api/auth/me — identity from Bearer session only (no header spoofing)
  app.get("/me", async (req, reply) => {
    const authRequired = isAuthRequired();
    const auth = String(req.headers.authorization || "");
    const token = auth.startsWith("Bearer ") ? auth.slice(7).trim() : "";

    if (token) {
      const row = db.prepare(`
        SELECT u.id, u.username, u.full_name, u.role, u.active, u.created_at, u.password_hash, u.department,
          u.allowed_tabs, u.roles_json, u.allowed_locations, u.setup_code_hash, u.setup_code_expires_at, u.pin_hash,
          u.ms_email, u.ms_oid, u.ms_only, u.ms_roles_from_groups
        FROM auth_sessions s
        JOIN users u ON u.id = s.user_id
        WHERE s.token = ?
          AND datetime(s.expires_at) > datetime('now')
          AND COALESCE(u.active, 1) = 1
      `).get(token);

      if (row) {
        const user = userPayload(row);
        user.permissions = getPermissionsForRoles(user.roles);
        return {
          ok: true,
          user,
          roles: VALID_ROLES,
          permissions: [...PERMISSION_KEYS],
          auth_required: authRequired,
        };
      }
      return reply.code(401).send({ error: "invalid or expired session" });
    }

    if (authRequired) {
      return reply.code(401).send({ error: "login required" });
    }

    // Legacy dev mode: header-based identity when auth is not enforced server-side
    const username = getRequestUsername(req);
    const roleFromHeader = getRequestRole(req);
    if (username) {
      const user = getByUsername.get(username);
      if (user && Number(user.active) === 1) {
        const payload = userPayload(user);
        payload.permissions = getPermissionsForRoles(payload.roles);
        return {
          ok: true,
          user: payload,
          roles: VALID_ROLES,
          permissions: [...PERMISSION_KEYS],
          auth_required: false,
        };
      }
    }

    return {
      ok: true,
      user: {
        id: null,
        username: username || "session-user",
        full_name: null,
        role: roleFromHeader,
        roles: [roleFromHeader],
        permissions: getPermissionsForRoles([roleFromHeader]),
        active: 1,
        department: null,
        allowed_tabs: null,
        has_password: false,
        has_pin: false,
      },
      roles: VALID_ROLES,
      permissions: [...PERMISSION_KEYS],
      auth_required: false,
    };
  });

  // GET /api/auth/team
  // Lightweight team directory for collaboration UIs.
  app.get("/team", async (req) => {
    const rows = db
      .prepare(
        `
      SELECT username, full_name, role, roles_json
      FROM users
      WHERE active = 1
      ORDER BY username ASC
    `
      )
      .all()
      .map((r) => ({
        username: r.username,
        full_name: r.full_name || null,
        role: pickPrimaryRole(parseRoles(r.roles_json, r.role)),
      }));

    const sessionUser = String(getRequestUsername(req) || "").trim();
    if (sessionUser && !rows.some((r) => r.username === sessionUser)) {
      rows.unshift({
        username: sessionUser,
        full_name: null,
        role: getRequestRole(req),
      });
    }

    return { ok: true, rows };
  });

  // GET /api/auth/users (admin only)
  app.get("/users", async (req, reply) => {
    if (!requireAdmin(req, reply)) return;
    const rows = db
      .prepare(
        `
      SELECT id, username, full_name, role, active, created_at, department, allowed_tabs, roles_json,
        allowed_locations, ms_email, ms_oid, ms_only, ms_roles_from_groups, revoked_at, revoked_by, revoke_reason,
        CASE WHEN password_hash IS NOT NULL AND length(trim(password_hash)) > 0 THEN 1 ELSE 0 END AS has_password,
        CASE WHEN pin_hash IS NOT NULL AND length(trim(pin_hash)) > 0 THEN 1 ELSE 0 END AS has_pin
      FROM users
      ORDER BY username ASC
    `
      )
      .all()
      .map((r) => ({
        id: Number(r.id),
        username: r.username,
        full_name: r.full_name,
        role: pickPrimaryRole(parseRoles(r.roles_json, r.role)),
        roles: parseRoles(r.roles_json, r.role),
        active: Number(r.active),
        created_at: r.created_at,
        department: r.department || null,
        allowed_tabs: parseAllowedTabs(r.allowed_tabs),
        allowed_locations: parseAllowedLocations(r.allowed_locations),
        has_password: Number(r.has_password) === 1,
        has_pin: Number(r.has_pin) === 1,
        microsoft_email: r.ms_email || null,
        microsoft_linked: Boolean(r.ms_oid),
        microsoft_only: Number(r.ms_only) === 1,
        roles_from_groups: Number(r.ms_roles_from_groups) === 1,
        revoked_at: r.revoked_at || null,
        revoked_by: r.revoked_by || null,
        revoke_reason: r.revoke_reason || null,
      }));
    return { ok: true, rows };
  });

  // POST /api/auth/users (admin only)
  // Body: { username, full_name?, role?, roles?: string[], active?, password?, department?, allowed_tabs?: string[], allowed_locations?: string[]|csv, issue_setup_code?: boolean,
  //   microsoft_email?, microsoft_only?: boolean, roles_from_groups?: boolean }
  app.post("/users", async (req, reply) => {
    if (!requireAdmin(req, reply)) return;
    const body = req.body || {};
    const username = String(body.username || "").trim();
    const full_name = String(body.full_name || "").trim() || null;
    const department = String(body.department || "").trim() || null;
    const rolesInput = Array.isArray(body.roles)
      ? body.roles
      : (body.role ? [body.role] : []);
    const roles = parseRoles(JSON.stringify(rolesInput), "operator");
    const role = pickPrimaryRole(roles);
    // The user form does not send "active": an existing user keeps theirs (a removed user stays removed;
    // use Restore access), a new user starts switched on.
    const active = body.active === 0 || body.active === false ? 0
      : body.active === 1 || body.active === true ? 1
      : Number(getByUsername.get(username)?.active ?? 1) === 1 ? 1 : 0;
    const password = String(body.password || "").trim();
    const existingMsOnly = Number(getByUsername.get(username)?.ms_only) === 1;
    const wantMsOnly = body.microsoft_only != null ? Boolean(body.microsoft_only) : existingMsOnly;
    if (wantMsOnly && password) return reply.code(400).send({ error: "A Microsoft-only user has no password. Untick 'Microsoft sign-in only' to give them one." });
    // A switched-off (removed) user gets no setup code; Restore access issues one.
    const issueSetup = active === 1 && !wantMsOnly && (body.issue_setup_code === true || !password);
    // Only real sites; a screen name typed here would hide every site's records from the person.
    const siteCheck = Object.prototype.hasOwnProperty.call(body, "allowed_locations")
      ? checkAllowedLocations(db, body.allowed_locations)
      : { ok: true, sites: null };
    if (!siteCheck.ok) return reply.code(400).send({ error: siteCheck.error });
    const allowedLocParsed = siteCheck.sites;
    const allowedLocStored = allowedLocParsed ? JSON.stringify(allowedLocParsed) : null;

    if (!username) return reply.code(400).send({ error: "username is required" });
    const hasMsEmail = Object.prototype.hasOwnProperty.call(body, "microsoft_email");
    const msEmail = String(body.microsoft_email || "").trim().toLowerCase();
    if (hasMsEmail && msEmail) {
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(msEmail)) return reply.code(400).send({ error: "Microsoft account must be a work email address, like name@company.com." });
      const taken = db.prepare(`SELECT username FROM users WHERE LOWER(TRIM(ms_email)) = ? AND username <> ?`).get(msEmail, username);
      if (taken) return reply.code(400).send({ error: `${msEmail} is already the Microsoft account of ${taken.username}.` });
    }
    if (!roles.length) {
      return reply.code(400).send({ error: `roles must contain at least one of: ${VALID_ROLES.join(", ")}` });
    }

    let tabsStored = null;
    if (Object.prototype.hasOwnProperty.call(body, "allowed_tabs")) {
      const rawTabs = body.allowed_tabs;
      const parsed =
        rawTabs == null || (Array.isArray(rawTabs) && rawTabs.length === 0)
          ? null
          : parseAllowedTabs(Array.isArray(rawTabs) ? JSON.stringify(rawTabs) : String(rawTabs));
      tabsStored = parsed == null ? null : JSON.stringify(parsed);
    } else {
      const ex = getByUsername.get(username);
      tabsStored = ex ? ex.allowed_tabs : null;
    }

    const existingUser = getByUsername.get(username);
    // A refused Microsoft or PIN setting below leaves the user exactly as it was (the transaction rolls back).
    const refuse = (error) => {
      throw Object.assign(new Error(error), { refused: true });
    };
    const saveUser = db.transaction(() => {
      db.prepare(
        `
        INSERT INTO users (username, full_name, role, active, department, allowed_tabs, roles_json, allowed_locations)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(username) DO UPDATE SET
          full_name = COALESCE(excluded.full_name, users.full_name),
          role = excluded.role,
          active = excluded.active,
          department = excluded.department,
          allowed_tabs = excluded.allowed_tabs,
          roles_json = excluded.roles_json,
          allowed_locations = excluded.allowed_locations
      `
      ).run(username, full_name, role, active, department, tabsStored, JSON.stringify(roles), allowedLocStored);

      if (password) {
        const h = hashPassword(password);
        db.prepare(`UPDATE users SET password_hash = ?, setup_code_hash = NULL, setup_code_expires_at = NULL WHERE username = ?`).run(h, username);
      }

      if (hasMsEmail) {
        const ms = setUserMicrosoftEmail(db, username, msEmail);
        if (!ms.ok) refuse(ms.error);
      }
      if (body.microsoft_only != null || body.roles_from_groups != null) {
        const access = setUserMicrosoftAccess(db, username, { ms_only: body.microsoft_only, roles_from_groups: body.roles_from_groups });
        if (!access.ok) refuse(access.error);
      }

      if (Object.prototype.hasOwnProperty.call(body, "pin")) {
        const pinRaw = body.pin;
        if (pinRaw == null || String(pinRaw).trim() === "") {
          db.prepare(`UPDATE users SET pin_hash = NULL WHERE username = ?`).run(username);
        } else if (!isValidPin(pinRaw)) {
          refuse("pin must be 4–6 digits");
        } else {
          db.prepare(`UPDATE users SET pin_hash = ? WHERE username = ?`).run(hashPassword(normalizePin(pinRaw)), username);
        }
      }
    });
    try {
      saveUser();
    } catch (err) {
      if (err.refused) return reply.code(400).send({ error: err.message });
      throw err;
    }

    let setup_code = null;
    if (issueSetup) {
      setup_code = issueSetupCode();
      const codeHash = hashPassword(setup_code);
      db.prepare(`
        UPDATE users
        SET setup_code_hash = ?, setup_code_expires_at = datetime('now', '+7 days')
        WHERE username = ?
      `).run(codeHash, username);
    }

    const user = getByUsername.get(username);
    writeAudit(db, req, {
      module: "auth",
      action: existingUser ? "user.update" : "user.create",
      entity_type: "user",
      entity_id: username,
      before: existingUser ? userPayload(existingUser) : null,
      after: userPayload(user),
    });
    return {
      ok: true,
      user: userPayload(user),
      setup_code,
      setup_code_expires_at: setup_code ? user?.setup_code_expires_at || null : null,
    };
  });

  // POST /api/auth/setup-password (first-time self-service)
  // Body: { username, setup_code, new_password }
  app.post("/setup-password", async (req, reply) => {
    const body = req.body || {};
    const username = String(body.username || "").trim();
    const setupCode = String(body.setup_code || "").trim();
    const newPassword = String(body.new_password || "").trim();

    if (!username || !setupCode || !newPassword) {
      return reply.code(400).send({ error: "username, setup_code and new_password are required" });
    }
    if (newPassword.length < 6) {
      return reply.code(400).send({ error: "new_password must be at least 6 characters" });
    }

    if (lockedOut(req, reply, username)) return;
    const row = getByUsername.get(username);
    if (!row || Number(row.active) !== 1) return reply.code(404).send({ error: "user not found" });
    if (Number(row.ms_only) === 1) return reply.code(403).send({ error: "microsoft_only", message: "This account signs in with Microsoft and has no password." });
    if (row.password_hash) return reply.code(409).send({ error: "password already set" });
    if (!row.setup_code_hash) return reply.code(403).send({ error: "setup code not issued" });

    const exp = String(row.setup_code_expires_at || "").trim();
    const expOk = exp
      ? Number(
          db.prepare(`SELECT CASE WHEN datetime(?) > datetime('now') THEN 1 ELSE 0 END AS ok`).get(exp)?.ok || 0,
        ) === 1
      : false;
    if (!expOk) return reply.code(403).send({ error: "setup code expired" });
    if (!verifyPassword(setupCode, row.setup_code_hash)) {
      failed(req, username, "setup_code");
      return reply.code(403).send({ error: "invalid setup code" });
    }
    recordSuccess(db, username);

    db.prepare(`
      UPDATE users
      SET password_hash = ?, setup_code_hash = NULL, setup_code_expires_at = NULL
      WHERE username = ?
    `).run(hashPassword(newPassword), username);
    writeAudit(db, req, {
      module: "auth",
      action: "password.setup",
      entity_type: "user",
      entity_id: username,
      payload: { via_setup_code: true },
    });

    return { ok: true };
  });

  // POST /api/auth/change-password (logged-in user changes own password)
  app.post("/change-password", async (req, reply) => {
    const username = getRequestUsername(req);
    if (!username) return reply.code(401).send({ error: "not authenticated" });
    const body = req.body || {};
    const oldPassword = String(body.old_password || "");
    const newPassword = String(body.new_password || "").trim();
    if (!newPassword || newPassword.length < 6) {
      return reply.code(400).send({ error: "new_password must be at least 6 characters" });
    }
    const row = getByUsername.get(username);
    if (!row) return reply.code(404).send({ error: "user not found" });
    if (Number(row.ms_only) === 1) return reply.code(403).send({ error: "microsoft_only", message: "This account signs in with Microsoft and has no password. Change your password with Microsoft." });
    if (row.password_hash) {
      if (lockedOut(req, reply, username)) return;
      if (!verifyPassword(oldPassword, row.password_hash)) {
        failed(req, username, "password_change");
        return reply.code(403).send({ error: "current password is incorrect" });
      }
    }
    db.prepare(`UPDATE users SET password_hash = ? WHERE username = ?`).run(hashPassword(newPassword), username);
    // A new password signs this person out on every other device.
    const signedOut = endUserSessions(db, username, { keepToken: bearerToken(req) });
    writeAudit(db, req, {
      module: "auth",
      action: "password.change",
      entity_type: "user",
      entity_id: username,
      payload: { self_service: true, other_sessions_ended: signedOut },
    });
    return { ok: true, other_sessions_ended: signedOut };
  });

  // ---- Signed-in sessions and locked accounts (Admin → Sign-in security).
  function bearerToken(req) {
    const auth = String(req.headers.authorization || "");
    return auth.startsWith("Bearer ") ? auth.slice(7).trim() : "";
  }

  app.get("/sessions", async (req, reply) => {
    if (!requireAdmin(req, reply)) return;
    return { ok: true, sessions: listSessions(db, { currentToken: bearerToken(req) }), locked: lockedAccounts(db) };
  });

  app.delete("/sessions/:id", async (req, reply) => {
    if (!requireAdmin(req, reply)) return;
    if (!endSession(db, req.params.id)) return reply.code(404).send({ error: "That session has already ended." });
    writeAudit(db, req, { module: "auth", action: "session.end", entity_type: "auth_session", entity_id: String(req.params.id) });
    return { ok: true };
  });

  app.post("/users/:username/sign-out", async (req, reply) => {
    if (!requireAdmin(req, reply)) return;
    const username = String(req.params.username || "").trim();
    if (!getByUsername.get(username)) return reply.code(404).send({ error: "user not found" });
    const ended = endUserSessions(db, username);
    writeAudit(db, req, { module: "auth", action: "session.sign_out_everywhere", entity_type: "user", entity_id: username, payload: { ended } });
    return { ok: true, ended };
  });

  // Remove a person's access: switched off, password/PIN/setup code wiped, signed out everywhere, phone alerts stopped.
  app.post("/users/:username/revoke", async (req, reply) => {
    if (!requireAdmin(req, reply)) return;
    const before = getByUsername.get(String(req.params.username || "").trim());
    const r = revokeUserAccess(db, req.params.username, { by: getRequestUsername(req), reason: req.body?.reason });
    if (!r.ok) return reply.code(r.status).send({ error: r.error });
    writeAudit(db, req, {
      module: "auth", action: "user.revoke", entity_type: "user", entity_id: r.username,
      before: userPayload(before), after: userPayload(getByUsername.get(r.username)),
      payload: { reason: String(req.body?.reason || "").slice(0, 300) || null, ended_sessions: r.ended_sessions, removed_devices: r.removed_devices },
    });
    return r;
  });

  // Give access back. They choose a new password with the setup code (Microsoft-only users just sign in).
  app.post("/users/:username/restore", async (req, reply) => {
    if (!requireAdmin(req, reply)) return;
    const r = restoreUserAccess(db, req.params.username);
    if (!r.ok) return reply.code(r.status).send({ error: r.error });
    let setup_code = null;
    if (!r.microsoft_only) {
      setup_code = issueSetupCode();
      db.prepare(`UPDATE users SET setup_code_hash = ?, setup_code_expires_at = datetime('now', '+7 days') WHERE username = ?`).run(hashPassword(setup_code), r.username);
    }
    writeAudit(db, req, { module: "auth", action: "user.restore", entity_type: "user", entity_id: r.username, after: userPayload(getByUsername.get(r.username)) });
    return { ok: true, username: r.username, setup_code };
  });

  app.post("/users/:username/unlock", async (req, reply) => {
    if (!requireAdmin(req, reply)) return;
    const username = String(req.params.username || "").trim();
    const was = unlockAccount(db, username);
    writeAudit(db, req, { module: "auth", action: "login.unlock", entity_type: "user", entity_id: username.toLowerCase(), payload: { was_locked: was } });
    return { ok: true, was_locked: was };
  });

  // Anyone signed in: sign out on every device, this one included.
  app.post("/logout-everywhere", async (req, reply) => {
    const username = getRequestUsername(req);
    if (!username || !bearerToken(req)) return reply.code(401).send({ error: "not authenticated" });
    const ended = endUserSessions(db, username);
    writeAudit(db, req, { module: "auth", action: "session.sign_out_everywhere", entity_type: "user", entity_id: username, payload: { ended, self_service: true } });
    return { ok: true, ended };
  });
}
