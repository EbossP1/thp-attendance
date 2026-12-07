<?php
/* Shared helpers: settings, database connection, JSON answers, and the
   conversion between MySQL values and the JSON that Supabase used to send. */

final class ApiError extends Exception {
  public int $status; public string $pgCode;
  function __construct(int $status, string $message, string $pgCode = 'PGRST000') {
    parent::__construct($message); $this->status = $status; $this->pgCode = $pgCode;
  }
}

function cfg(?string $key = null) {
  static $c = null;
  if ($c === null) {
    $file = dirname(__DIR__) . '/config.php';
    if (!is_file($file)) throw new ApiError(500, 'Server not configured: api/config.php is missing');
    $c = require $file;
  }
  return $key === null ? $c : ($c[$key] ?? null);
}

function schema(): array { static $s = null; return $s ??= require __DIR__ . '/schema.php'; }

function db(): PDO {
  static $pdo = null;
  if ($pdo) return $pdo;
  $c = cfg();
  $pdo = new PDO('mysql:host=' . ($c['db_host'] ?? 'localhost') . ';dbname=' . $c['db_name'] . ';charset=utf8mb4',
    $c['db_user'], $c['db_pass'], [
      PDO::ATTR_ERRMODE => PDO::ERRMODE_EXCEPTION,
      PDO::ATTR_DEFAULT_FETCH_MODE => PDO::FETCH_ASSOC,
      PDO::ATTR_EMULATE_PREPARES => false,
      PDO::ATTR_STRINGIFY_FETCHES => false,
    ]);
  $pdo->exec("SET time_zone = '+00:00', sql_mode = 'STRICT_ALL_TABLES,NO_ENGINE_SUBSTITUTION'");
  return $pdo;
}

function q(string $sql, array $args = []): PDOStatement {
  $st = db()->prepare($sql); $st->execute($args); return $st;
}

function qi(string $name): string { return '`' . str_replace('`', '', $name) . '`'; }

function now_utc(): string { return gmdate('Y-m-d H:i:s') . '.' . sprintf('%06d', (int)((microtime(true) * 1e6) % 1e6)); }

/* MySQL -> JSON, matching PostgREST output */
function ts_out(?string $v): ?string {
  if ($v === null) return null;
  // "2026-12-07 05:21:44.123400" -> "2026-12-07T05:21:44.1234+00:00"
  [$d, $t] = explode(' ', $v) + [1 => '00:00:00'];
  if (str_contains($t, '.')) { [$t, $f] = explode('.', $t); $f = rtrim($f, '0'); if ($f !== '') $t .= '.' . $f; }
  return $d . 'T' . $t . '+00:00';
}

function value_out(string $type, $v) {
  if ($v === null) return null;
  switch ($type) {
    case 'ts': return ts_out((string)$v);
    case 'int': case 'serial': return (int)$v;
    case 'num': $f = (float)$v; return (floor($f) == $f && abs($f) < 1e15) ? (int)$f : $f;
    case 'bool': return (bool)$v;
    case 'json': return json_decode((string)$v, true);
    default: return (string)$v;
  }
}

function row_out(string $table, array $row): array {
  $cols = schema()[$table]['cols'];
  foreach ($row as $k => $v) if (isset($cols[$k])) $row[$k] = value_out($cols[$k][0], $v);
  return $row;
}

/* JSON -> MySQL */
function value_in(string $table, string $col, $v) {
  $type = schema()[$table]['cols'][$col][0];
  if ($v === null) return null;
  switch ($type) {
    case 'ts':
      if ($v === '') return null;
      try { $d = new DateTimeImmutable(is_numeric($v) ? '@' . $v : (string)$v, new DateTimeZone('UTC')); }
      catch (Exception $e) { throw new ApiError(400, "invalid input syntax for type timestamp with time zone: \"$v\"", '22007'); }
      return $d->setTimezone(new DateTimeZone('UTC'))->format('Y-m-d H:i:s.u');
    case 'date':
      if ($v === '') return null;
      $s = (string)$v;
      if (preg_match('/^\d{4}-\d{2}-\d{2}/', $s)) return substr($s, 0, 10);
      try { return (new DateTimeImmutable($s))->format('Y-m-d'); }
      catch (Exception $e) { throw new ApiError(400, "invalid input syntax for type date: \"$v\"", '22007'); }
    case 'int': case 'serial':
      if ($v === '') return null;
      if (!is_numeric($v)) throw new ApiError(400, "invalid input syntax for type integer: \"$v\"", '22P02');
      return (int)$v;
    case 'num':
      if ($v === '') return null;
      if (!is_numeric($v)) throw new ApiError(400, "invalid input syntax for type numeric: \"$v\"", '22P02');
      return (string)$v;
    case 'bool':
      if (is_bool($v)) return $v ? 1 : 0;
      $s = strtolower((string)$v);
      if (in_array($s, ['true', 't', '1', 'yes', 'on'], true)) return 1;
      if (in_array($s, ['false', 'f', '0', 'no', 'off'], true)) return 0;
      throw new ApiError(400, "invalid input syntax for type boolean: \"$v\"", '22P02');
    case 'json':
      return is_string($v) ? (json_decode($v) === null && $v !== 'null' ? json_encode($v) : $v) : json_encode($v, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES);
    default:
      if (is_array($v)) return json_encode($v, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES);
      if (is_bool($v)) return $v ? 'true' : 'false';
      return (string)$v;
  }
}

function default_for(array $colDef) {
  $d = $colDef[1] ?? null;
  if ($d === 'now()') return now_utc();
  if (is_bool($d)) return $d ? 1 : 0;
  return $d;
}

function json_out($data, int $status = 200, array $headers = []): void {
  http_response_code($status);
  header('Content-Type: application/json; charset=utf-8');
  foreach ($headers as $k => $v) header("$k: $v");
  if ($data !== null) echo json_encode($data, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES | JSON_PRESERVE_ZERO_FRACTION);
}

function uuid_hex(): string { return bin2hex(random_bytes(16)); }
