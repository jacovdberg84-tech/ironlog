// IRONLOG/api/utils/userAccess.js — removing a person's access to IronLog, and giving it back.
//
// Removing access switches the user off and wipes every way they could get back in: password,
// terminal PIN, an unused setup code, open sessions on every device, phone notifications and
// any sign-in lockout. The user row stays (their name remains on the work orders, issues and
// approvals they made) with who removed them, when and why. Their Microsoft link is kept on
// purpose: Microsoft sign-in then finds the switched-off user and refuses, instead of letting
// "open to the whole company" create them again as a new user.
//
// Restoring switches them on again; they set a new password with a fresh setup code (or sign in
// with Microsoft). An administrator cannot remove themselves, or the last active administrator.
import { endUserSessions, ensureSignInTables, unlockAccount } from "./signInSecurity.js";

export function ensureUserAccessColumns(db) {
  const have = new Set(db.prepare(`PRAGMA table_info(users)`).all().map((c) => c.name));
  for (const col of ["revoked_at", "revoked_by", "revoke_reason"]) {
    if (have.size && !have.has(col)) db.prepare(`ALTER TABLE users ADD COLUMN ${col} TEXT`).run();
  }
}

const rolesOf = (row) => {
  try {
    const r = JSON.parse(row.roles_json || "[]");
    if (Array.isArray(r) && r.length) return r.map((x) => String(x).toLowerCase());
  } catch { /* fall back to the single role */ }
  return [String(row.role || "").toLowerCase()];
};

const hasTable = (db, name) => Boolean(db.prepare(`SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?`).get(name));

/** { ok, ended_sessions, removed_devices } or { ok:false, status, error }. */
export function revokeUserAccess(db, username, { by, reason = "" } = {}) {
  ensureSignInTables(db);
  ensureUserAccessColumns(db);
  const user = db.prepare(`SELECT * FROM users WHERE LOWER(username) = LOWER(?)`).get(String(username || "").trim());
  if (!user) return { ok: false, status: 404, error: "user not found" };
  if (by && String(by).toLowerCase() === String(user.username).toLowerCase()) {
    return { ok: false, status: 400, error: "You cannot remove your own access. Ask another administrator." };
  }
  if (rolesOf(user).includes("admin")) {
    const otherAdmins = db.prepare(`SELECT role, roles_json FROM users WHERE COALESCE(active, 1) = 1 AND id <> ?`).all(user.id).filter((r) => rolesOf(r).includes("admin"));
    if (!otherAdmins.length) return { ok: false, status: 400, error: "This is the last active administrator. Make someone else an administrator first." };
  }
  const run = db.transaction(() => {
    db.prepare(`
      UPDATE users SET active = 0, password_hash = NULL, pin_hash = NULL, setup_code_hash = NULL, setup_code_expires_at = NULL,
        revoked_at = datetime('now'), revoked_by = ?, revoke_reason = ?
      WHERE id = ?
    `).run(by || null, String(reason || "").trim().slice(0, 300) || null, user.id);
    const ended = endUserSessions(db, user.username);
    const devices = hasTable(db, "push_device_tokens")
      ? db.prepare(`DELETE FROM push_device_tokens WHERE LOWER(username) = LOWER(?)`).run(user.username).changes
      : 0;
    unlockAccount(db, user.username);
    return { ended, devices };
  });
  const { ended, devices } = run();
  return { ok: true, username: user.username, ended_sessions: ended, removed_devices: devices };
}

/** Switches the user back on; returns { ok, username, microsoft_only }. The caller issues the setup code. */
export function restoreUserAccess(db, username) {
  ensureUserAccessColumns(db);
  const user = db.prepare(`SELECT * FROM users WHERE LOWER(username) = LOWER(?)`).get(String(username || "").trim());
  if (!user) return { ok: false, status: 404, error: "user not found" };
  if (Number(user.active) === 1) return { ok: false, status: 400, error: "This person already has access." };
  db.prepare(`UPDATE users SET active = 1, revoked_at = NULL, revoked_by = NULL, revoke_reason = NULL WHERE id = ?`).run(user.id);
  return { ok: true, username: user.username, microsoft_only: Number(user.ms_only) === 1 };
}
