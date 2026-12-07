<?php
/* The sign-in and session functions that lived inside the Supabase database,
   rewritten in PHP with the same names, arguments and answers.
   Passwords stay as they are: bcrypt hashes in staff_credentials (made by
   pgcrypto, which PHP reads natively), so nobody has to reset a password. */

/* ── password helpers ── */
function pw_ok(?string $stored, $candidates): bool {
  if ($stored === null || !is_array($candidates)) return false;
  foreach ($candidates as $c) {
    if ($c === null || $c === '') continue;
    $c = (string)$c;
    if (str_starts_with($stored, '$2')) { if (password_verify($c, $stored)) return true; }
    elseif (hash_equals($stored, $c)) return true;
  }
  return false;
}

/* bcrypt, cost 10, "$2a$" form so the hashes also work in Postgres/pgcrypto
   if we ever have to roll back to Supabase. */
function pw_make(string $new): string {
  $alphabet = './ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  $salt = '';
  for ($i = 0; $i < 22; $i++) $salt .= $alphabet[random_int(0, 63)];
  return crypt($new, '$2a$10$' . $salt);
}

function pw_upgrade(string $id, ?string $stored): void {
  if ($stored !== null && !str_starts_with($stored, '$2'))
    q('UPDATE staff_credentials SET password = ?, updated_at = ? WHERE staff_id = ? AND password = ?', [pw_make($stored), now_utc(), $id, $stored]);
}

function set_password(string $id, string $new): void {
  q('INSERT INTO staff_credentials (staff_id, password, updated_at) VALUES (?, ?, ?)
     ON DUPLICATE KEY UPDATE password = VALUES(password), updated_at = VALUES(updated_at)', [$id, pw_make($new), now_utc()]);
}

function log_login(string $id, string $name, string $outcome, string $reason): void {
  try { q('INSERT INTO login_log (id, staff_id, name, outcome, reason, created_at) VALUES (?,?,?,?,?,?)',
          ['LG' . uuid_hex(), $id, $name, $outcome, $reason, now_utc()]); }
  catch (Throwable $e) { /* logging must never block a sign-in */ }
}

function recent_failures(string $id): int {
  return (int)q("SELECT COUNT(*) FROM login_log WHERE staff_id = ? AND outcome = 'failed' AND created_at > ?",
    [$id, gmdate('Y-m-d H:i:s', time() - 600)])->fetchColumn();
}

function new_token(): string { return bin2hex(random_bytes(32)); }

function session_ok(string $table, $id, $token): bool {
  $id = (string)($id ?? ''); $token = (string)($token ?? '');
  if ($id === '' || $token === '') return false;
  return (bool)q('SELECT 1 FROM ' . qi($table) . ' WHERE staff_id = ? AND token = ? AND (expires_at IS NULL OR expires_at > ?) LIMIT 1',
    [$id, $token, now_utc()])->fetchColumn();
}

/* ── Attendance ── */
function user_json(string $id): ?array {
  if ($id === 'ADMIN01') return ['id' => 'ADMIN01', 'name' => 'Administrator', 'role' => 'admin'];
  $s = q('SELECT * FROM staff WHERE id = ?', [$id])->fetch();
  if (!$s) return null;
  return ['id' => $s['id'], 'name' => $s['name'], 'unit' => trim($s['unit'] ?? ''), 'role' => $s['role'] ?? 'staff',
    'color' => $s['avatar_color'] ?? '', 'email' => $s['email'] ?? '', 'gender' => $s['gender'] ?? 'male',
    'supervisor' => $s['supervisor'] ?? '', 'phone' => $s['phone'] ?? '', 'emergencyContact' => $s['emergency_contact'] ?? ''];
}

function fail(string $msg): array { return ['success' => false, 'error' => $msg]; }

function rpc_app_login(array $a) {
  $id = (string)($a['p_id'] ?? ''); $cands = $a['p_candidates'] ?? null;
  if ($id === '' || !is_array($cands) || !$cands) return fail('Missing credentials');
  if (recent_failures($id) >= 5) return fail('Too many failed attempts. Try again in 10 minutes.');
  $name = 'Administrator';
  if ($id !== 'ADMIN01') {
    $s = q('SELECT name, active FROM staff WHERE id = ?', [$id])->fetch();
    if (!$s) { log_login($id, '', 'failed', 'Staff ID not found'); return fail('Staff ID not found'); }
    $name = $s['name'];
    if ($s['active'] !== null && !(int)$s['active']) {
      log_login($id, $name, 'locked', 'Account deactivated');
      return fail('This account has been deactivated. Please contact the Administrator.');
    }
  }
  $cred = q('SELECT password FROM staff_credentials WHERE staff_id = ?', [$id])->fetchColumn();
  if ($cred === false || !pw_ok($cred, $cands)) { log_login($id, $name, 'failed', 'Incorrect password'); return fail('Incorrect password'); }
  pw_upgrade($id, $cred);
  $token = new_token();
  q('INSERT INTO sessions (staff_id, token, created_at, expires_at) VALUES (?,?,?,?)', [$id, $token, now_utc(), gmdate('Y-m-d H:i:s', time() + 12 * 3600)]);
  q('DELETE FROM sessions WHERE staff_id = ? AND token <> ?', [$id, $token]);
  log_login($id, $name, 'success', '');
  return ['success' => true, 'token' => $token, 'user' => user_json($id)];
}

function rpc_app_validate(array $a) {
  $id = (string)($a['p_id'] ?? '');
  if (!session_ok('sessions', $id, $a['p_token'] ?? '')) return fail('Invalid or expired session');
  if ($id !== 'ADMIN01' && q('SELECT 1 FROM staff WHERE id = ? AND active = 0', [$id])->fetchColumn()) return fail('Account deactivated');
  $u = user_json($id);
  if ($u === null) return fail('Staff not found');
  return ['success' => true, 'user' => $u];
}

function rpc_app_logout(array $a) {
  q('DELETE FROM sessions WHERE staff_id = ? AND token = ?', [(string)($a['p_id'] ?? ''), (string)($a['p_token'] ?? '')]);
  return ['success' => true];
}

function is_admin_session(string $table, array $a): bool {
  return ($a['p_admin'] ?? '') === 'ADMIN01' && session_ok($table, 'ADMIN01', $a['p_token'] ?? '');
}

function rpc_app_admin_sessions(array $a) {
  if (!is_admin_session('sessions', $a)) return [];
  $rows = q('SELECT id, staff_id, created_at, expires_at FROM sessions WHERE expires_at IS NULL OR expires_at > ? ORDER BY (expires_at IS NULL) DESC, expires_at DESC', [now_utc()])->fetchAll();
  return array_map(fn($r) => row_out('sessions', $r), $rows);
}

function rpc_app_admin_end_sessions(array $a) {
  if (!is_admin_session('sessions', $a)) return fail('Not authorised');
  $sid = $a['p_session_id'] ?? null;
  if ($sid === null) q('DELETE FROM sessions');
  else q('DELETE FROM sessions WHERE id = ?', [(string)$sid]);
  return ['success' => true];
}

function rpc_app_admin_set_password(array $a) {
  if (!is_admin_session('sessions', $a)) return fail('Not authorised');
  $target = (string)($a['p_target'] ?? ''); $new = (string)($a['p_new'] ?? '');
  if ($target === '' || mb_strlen($new) < 4) return fail('Invalid request');
  set_password($target, $new);
  q('DELETE FROM sessions WHERE staff_id = ?', [$target]);
  q('DELETE FROM trip_sessions WHERE staff_id = ?', [$target]);
  return ['success' => true];
}

function rpc_app_change_password(array $a) {
  $id = (string)($a['p_id'] ?? '');
  if (!session_ok('sessions', $id, $a['p_token'] ?? '')) return fail('Your session has expired — sign in again.');
  $new = (string)($a['p_new'] ?? '');
  if (mb_strlen($new) < 4) return fail('Password too short');
  $cred = q('SELECT password FROM staff_credentials WHERE staff_id = ?', [$id])->fetchColumn();
  if ($cred === false || !pw_ok($cred, $a['p_old'] ?? null)) return fail('Incorrect current password');
  q('UPDATE staff_credentials SET password = ?, updated_at = ? WHERE staff_id = ?', [pw_make($new), now_utc(), $id]);
  return ['success' => true];
}

function rpc_app_audit_write(array $a) {
  $v = rpc_app_validate($a);
  if (empty($v['success'])) return fail('Session not valid');
  $uid = $v['user']['id'] ?? (string)$a['p_id'];
  $name = $v['user']['name'] ?? $uid;
  $op = (string)($a['p_operator'] ?? '');
  if ($op !== '') $name .= ' (' . mb_substr($op, 0, 80) . ')';
  q('INSERT INTO audit_log (id, actor_id, actor_name, action, category, target, detail, created_at, verified) VALUES (?,?,?,?,?,?,?,?,1)', [
    'AU' . uuid_hex(), $uid, $name, mb_substr((string)($a['p_action'] ?? ''), 0, 200),
    mb_substr((string)($a['p_category'] ?? 'General') ?: 'General', 0, 40), mb_substr((string)($a['p_target'] ?? ''), 0, 200),
    mb_substr((string)($a['p_detail'] ?? ''), 0, 4000), now_utc()]);
  return ['success' => true];
}

/* ── TripDesk ── */
function td_user(string $id): ?array {
  if ($id === 'ADMIN01') return ['id' => 'ADMIN01', 'name' => 'Administrator', 'unit' => 'Admin', 'role' => 'admin', 'color' => '#2D3592', 'email' => '', 'phone' => ''];
  if (str_starts_with($id, 'CD/')) {
    $d = q('SELECT * FROM contract_drivers WHERE id = ?', [$id])->fetch();
    return $d ? ['id' => $d['id'], 'name' => $d['name'], 'unit' => 'Contract Driver', 'role' => 'contract_driver', 'color' => '#F5A623',
      'email' => $d['email'] ?? '', 'phone' => $d['phone'] ?? '', 'license' => $d['license_no'] ?? ''] : null;
  }
  $s = q('SELECT * FROM staff WHERE id = ?', [$id])->fetch();
  return $s ? ['id' => $s['id'], 'name' => $s['name'], 'unit' => trim($s['unit'] ?? ''), 'role' => $s['role'] ?? 'staff',
    'color' => $s['avatar_color'] ?? '', 'email' => $s['email'] ?? '', 'phone' => $s['phone'] ?? ''] : null;
}

function rpc_td_login(array $a) {
  $id = strtoupper(trim((string)($a['p_id'] ?? ''))); $cands = $a['p_candidates'] ?? null;
  if ($id === '' || !is_array($cands) || !$cands) return fail('Enter Staff ID and password.');
  if (recent_failures($id) >= 5) return fail('Too many failed attempts. Try again in 10 minutes.');
  if ($id === 'ADMIN01') $name = 'Administrator';
  elseif (str_starts_with($id, 'CD/')) {
    $d = q('SELECT name, status FROM contract_drivers WHERE id = ?', [$id])->fetch();
    if (!$d) { log_login($id, '', 'failed', 'TripDesk: driver ID not found'); return fail('Driver ID not found.'); }
    $name = $d['name'];
    if ($d['status'] !== 'active') return fail('Account inactive. Contact admin.');
  } else {
    $s = q('SELECT name, active FROM staff WHERE id = ?', [$id])->fetch();
    if (!$s) { log_login($id, '', 'failed', 'TripDesk: staff ID not found'); return fail('Staff ID not found.'); }
    $name = $s['name'];
    if ($s['active'] !== null && !(int)$s['active']) { log_login($id, $name, 'locked', 'TripDesk: account deactivated'); return fail('This account has been deactivated. Contact admin.'); }
  }
  $cred = q('SELECT password FROM staff_credentials WHERE staff_id = ?', [$id])->fetchColumn();
  if ($cred === false) { log_login($id, $name, 'failed', 'TripDesk: no password set'); return fail('No password set for this account yet. Ask the admin to set one.'); }
  if (!pw_ok($cred, $cands)) { log_login($id, $name, 'failed', 'TripDesk: incorrect password'); return fail('Incorrect password.'); }
  pw_upgrade($id, $cred);
  $token = new_token();
  q('INSERT INTO trip_sessions (staff_id, token, expires_at, created_at) VALUES (?,?,?,?)', [$id, $token, gmdate('Y-m-d H:i:s', time() + 12 * 3600), now_utc()]);
  q('DELETE FROM trip_sessions WHERE staff_id = ? AND expires_at < ?', [$id, now_utc()]);
  log_login($id, $name, 'success', 'TripDesk');
  return ['success' => true, 'token' => $token, 'user' => td_user($id)];
}

function rpc_td_validate(array $a) {
  $id = (string)($a['p_id'] ?? '');
  if (!session_ok('trip_sessions', $id, $a['p_token'] ?? '')) return fail('Session expired');
  if (str_starts_with($id, 'CD/') && q("SELECT 1 FROM contract_drivers WHERE id = ? AND status <> 'active'", [$id])->fetchColumn()) return fail('Account inactive');
  if (!str_starts_with($id, 'CD/') && $id !== 'ADMIN01' && q('SELECT 1 FROM staff WHERE id = ? AND active = 0', [$id])->fetchColumn()) return fail('Account deactivated');
  $u = td_user($id);
  if ($u === null) return fail('Account not found');
  return ['success' => true, 'user' => $u];
}

function rpc_td_logout(array $a) {
  q('DELETE FROM trip_sessions WHERE staff_id = ? AND token = ?', [(string)($a['p_id'] ?? ''), (string)($a['p_token'] ?? '')]);
  return ['success' => true];
}

function rpc_td_change_password(array $a) {
  $id = (string)($a['p_id'] ?? '');
  if (!session_ok('trip_sessions', $id, $a['p_token'] ?? '')) return fail('Your session has expired — sign in again.');
  $new = (string)($a['p_new'] ?? '');
  if (mb_strlen($new) < 4) return fail('Password too short');
  $cred = q('SELECT password FROM staff_credentials WHERE staff_id = ?', [$id])->fetchColumn();
  if ($cred === false || !pw_ok($cred, $a['p_old'] ?? null)) return fail('Wrong current password.');
  q('UPDATE staff_credentials SET password = ?, updated_at = ? WHERE staff_id = ?', [pw_make($new), now_utc(), $id]);
  return ['success' => true];
}

function rpc_td_admin_set_password(array $a) {
  if (!is_admin_session('trip_sessions', $a)) return fail('Not authorised');
  $target = (string)($a['p_target'] ?? ''); $new = (string)($a['p_new'] ?? '');
  if ($target === '' || mb_strlen($new) < 4) return fail('Invalid request');
  if ($target !== 'ADMIN01' && !q('SELECT 1 FROM staff WHERE id = ?', [$target])->fetchColumn()
      && !q('SELECT 1 FROM contract_drivers WHERE id = ?', [$target])->fetchColumn()) return fail('Account not found');
  set_password($target, $new);
  q('DELETE FROM trip_sessions WHERE staff_id = ? AND staff_id <> ?', [$target, 'ADMIN01']);
  q('DELETE FROM sessions WHERE staff_id = ? AND staff_id <> ?', [$target, 'ADMIN01']);
  return ['success' => true];
}

/* ── Nightly job (was a Supabase cron job): clock out anyone still clocked
   in from an earlier day, at 23:59:59 of that day, with 9 hours. ── */
function rpc_auto_clockout_midnight(array $a = []) {
  $todayStart = gmdate('Y-m-d') . ' 00:00:00';
  $rows = q("SELECT id, clock_in FROM attendance WHERE (clock_out IS NULL OR clock_out = '') AND clock_in IS NOT NULL AND clock_in <> ''")->fetchAll();
  $n = 0;
  foreach ($rows as $r) {
    try { $in = new DateTimeImmutable($r['clock_in'], new DateTimeZone('UTC')); } catch (Exception $e) { continue; }
    $in = $in->setTimezone(new DateTimeZone('UTC'));
    if ($in->format('Y-m-d H:i:s') >= $todayStart) continue;
    q("UPDATE attendance SET clock_out = ?, hours = '9.00', status = 'Auto Clock-Out (Midnight)' WHERE id = ?",
      [$in->format('Y-m-d') . 'T23:59:59.000Z', $r['id']]);
    $n++;
  }
  q('INSERT INTO job_runs (run_at, rows_affected) VALUES (?, ?)', [now_utc(), $n]);
  return $n;
}

const RPC_PUBLIC = ['app_login', 'app_validate', 'app_logout', 'app_admin_sessions', 'app_admin_end_sessions',
  'app_admin_set_password', 'app_change_password', 'app_audit_write',
  'td_login', 'td_validate', 'td_logout', 'td_change_password', 'td_admin_set_password'];
const RPC_SERVICE = ['auto_clockout_midnight'];
