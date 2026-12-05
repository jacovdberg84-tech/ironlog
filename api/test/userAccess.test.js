import test from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync, rmSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import Fastify from "fastify";

// Removing a person's access (Admin → Users → Remove access), and giving it back.
const tempDir = mkdtempSync(path.join(os.tmpdir(), "ironlog-access-"));
process.env.DB_PATH = path.join(tempDir, "ironlog.db");
process.env.IRONLOG_DATA_DIR = tempDir;
process.env.IRONLOG_AUTH_REQUIRED = "true";

await import("../db/migrate.js");
(await import("../db/hybridPhase1.js")).runHybridPhase1Migration();
const { db } = await import("../db/client.js");
const { ironlogAuthHook } = await import("../auth/hook.js");
const ms = await import("../utils/microsoftSignIn.js");
const realSetInterval = globalThis.setInterval;
globalThis.setInterval = (...args) => realSetInterval(...args).unref();
const app = Fastify({ logger: false });
app.addHook("onRequest", ironlogAuthHook);
app.decorateRequest("ironlogAllowedSites", null);
await app.register((await import("../routes/auth.routes.js")).default, { prefix: "/api/auth" });
await app.ready();
globalThis.setInterval = realSetInterval;
process.on("exit", () => {
  try { db.close(); } catch { /* closed */ }
  rmSync(tempDir, { recursive: true, force: true });
});

const make = (u, role) => db.prepare(`INSERT INTO users (username, role, roles_json, active) VALUES (?, ?, ?, 1)`).run(u, role, JSON.stringify([role]));
make("boss", "admin");
make("sipho", "artisan");
const session = (u) => {
  const token = crypto.randomBytes(16).toString("hex");
  db.prepare(`INSERT INTO auth_sessions (token, user_id, expires_at) VALUES (?, (SELECT id FROM users WHERE username = ?), datetime('now', '+1 day'))`).run(token, u);
  return { authorization: `Bearer ${token}` };
};
const boss = session("boss");
const call = (method, url, headers, payload) => app.inject({ method, url, headers, payload });

test("removing access shuts every door: password, PIN, open sessions, phone alerts and Microsoft", async () => {
  const siphoTab = session("sipho");
  assert.equal((await call("POST", "/api/auth/change-password", siphoTab, { new_password: "Correct-horse-1" })).statusCode, 200);
  assert.equal((await call("POST", "/api/auth/users", boss, { username: "sipho", roles: ["artisan"], pin: "4321", microsoft_email: "sipho@example.com" })).statusCode, 200);
  assert.equal((await call("POST", "/api/auth/pin/login", {}, { username: "sipho", pin: "4321" })).statusCode, 200);
  db.prepare(`CREATE TABLE IF NOT EXISTS push_device_tokens (id INTEGER PRIMARY KEY, username TEXT NOT NULL, token TEXT NOT NULL UNIQUE)`).run();
  db.prepare(`INSERT INTO push_device_tokens (username, token) VALUES ('sipho', 'phone-1')`).run();

  assert.equal((await call("POST", "/api/auth/users/sipho/revoke", session("sipho"), {})).statusCode, 403, "only an administrator");
  const r = await call("POST", "/api/auth/users/Sipho/revoke", boss, { reason: "Left the company" });
  assert.equal(r.statusCode, 200, r.body);
  assert.ok(r.json().ended_sessions >= 2);
  assert.equal(r.json().removed_devices, 1);

  assert.equal((await call("GET", "/api/auth/me", siphoTab)).statusCode, 401, "the open session is gone");
  assert.notEqual((await call("POST", "/api/auth/login", {}, { username: "sipho", password: "Correct-horse-1" })).statusCode, 200);
  assert.notEqual((await call("POST", "/api/auth/pin/login", {}, { username: "sipho", pin: "4321" })).statusCode, 200);
  const row = (await call("GET", "/api/auth/users", boss)).json().rows.find((u) => u.username === "sipho");
  assert.deepEqual([row.active, row.has_password, row.has_pin, row.revoked_by, row.revoke_reason], [0, false, false, "boss", "Left the company"]);
  assert.ok(row.revoked_at);

  // Microsoft finds the switched-off user (the link is kept) instead of creating a new one.
  ms.saveMsSettings(db, { open_to_company: true }, "boss");
  const err = (() => { try { ms.matchUser(db, { tid: "t1", oid: "o1", email: "sipho@example.com", groups: [] }); } catch (e) { return e.code; } })();
  assert.equal(err, "inactive");

  // Saving the user from the form does not quietly switch them back on.
  const saved = await call("POST", "/api/auth/users", boss, { username: "sipho", roles: ["artisan"], full_name: "Sipho M." });
  assert.equal(saved.statusCode, 200);
  assert.equal(saved.json().setup_code ?? null, null, "no setup code for a removed user");
  assert.equal(db.prepare(`SELECT active FROM users WHERE username = 'sipho'`).get().active, 0);
  const audit = db.prepare(`SELECT action FROM audit_logs WHERE entity_id = 'sipho' AND action = 'user.revoke'`).all();
  assert.equal(audit.length, 1, "it is in the audit log");
});

test("restoring gives a fresh setup code; you cannot remove yourself or the last administrator", async () => {
  const back = await call("POST", "/api/auth/users/sipho/restore", boss, {});
  assert.equal(back.statusCode, 200, back.body);
  assert.match(back.json().setup_code, /^[0-9A-F]{8}$/);
  const set = await call("POST", "/api/auth/setup-password", {}, { username: "sipho", setup_code: back.json().setup_code, new_password: "New-horse-22" });
  assert.equal(set.statusCode, 200, set.body);
  assert.equal((await call("POST", "/api/auth/login", {}, { username: "sipho", password: "New-horse-22" })).statusCode, 200);
  assert.equal((await call("POST", "/api/auth/users/sipho/restore", boss, {})).statusCode, 400, "already has access");

  assert.match((await call("POST", "/api/auth/users/boss/revoke", boss, {})).json().error, /your own access/);
  make("deputy", "admin");
  const deputy = session("deputy");
  assert.equal((await call("POST", "/api/auth/users/boss/revoke", deputy, {})).statusCode, 200, "another admin can");
  db.prepare(`UPDATE users SET active = 1 WHERE username = 'boss'`).run();
  // With deputy (and the built-in admin) switched off, boss is the only active administrator left.
  db.prepare(`UPDATE users SET active = 0 WHERE username = 'admin'`).run();
  const { revokeUserAccess } = await import("../utils/userAccess.js");
  db.prepare(`UPDATE users SET active = 0 WHERE username = 'deputy'`).run();
  assert.match(revokeUserAccess(db, "boss", { by: "someone" }).error, /last active administrator/);
  assert.equal(db.prepare(`SELECT active FROM users WHERE username = 'boss'`).get().active, 1);
  assert.equal((await call("POST", "/api/auth/users/nobody/revoke", session("boss"), {})).statusCode, 404);
});
