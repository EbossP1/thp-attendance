<?php
/* A small stand-in for Supabase's /rest/v1 (PostgREST), covering what the
   Attendance app, the job application page, TripDesk, the Fleet sync and the
   Apps Script jobs use: select, filters (eq, neq, gt, gte, lt, lte, like,
   ilike, in, is, and not.<op>), order (asc/desc, nullsfirst/nullslast),
   limit, offset, insert, upsert (merge or ignore duplicates), update, delete. */

const MAX_ROWS = 10000;
const RESERVED_PARAMS = ['select', 'order', 'limit', 'offset', 'on_conflict', 'columns'];

function table_def(string $table): array {
  $s = schema();
  if (!isset($s[$table])) throw new ApiError(404, "Could not find the table 'public.$table' in the schema cache", 'PGRST205');
  return $s[$table];
}

function check_col(string $table, string $col): void {
  if (!isset(schema()[$table]['cols'][$col]))
    throw new ApiError(400, "column $table.$col does not exist", '42703');
}

/* Raw query string, so repeated keys (?a=gte.1&a=lte.5) are all kept. */
function query_pairs(): array {
  $out = [];
  $qs = $_SERVER['QUERY_STRING'] ?? '';
  if ($qs === '') return $out;
  foreach (explode('&', $qs) as $part) {
    if ($part === '') continue;
    [$k, $v] = array_pad(explode('=', $part, 2), 2, '');
    $out[] = [urldecode($k), urldecode($v)];
  }
  return $out;
}

function parse_in_list(string $raw): array {
  $raw = trim($raw);
  if ($raw === '' || $raw[0] !== '(' || substr($raw, -1) !== ')') throw new ApiError(400, 'in. filter needs a list in brackets: in.(a,b)', 'PGRST100');
  $body = substr($raw, 1, -1);
  $vals = []; $cur = ''; $inQ = false; $len = strlen($body);
  for ($i = 0; $i < $len; $i++) {
    $ch = $body[$i];
    if ($ch === '"') { $inQ = !$inQ; continue; }
    if ($ch === '\\' && $i + 1 < $len) { $cur .= $body[++$i]; continue; }
    if ($ch === ',' && !$inQ) { $vals[] = $cur; $cur = ''; continue; }
    $cur .= $ch;
  }
  if ($body !== '') $vals[] = $cur;
  return $vals;
}

/* Builds "WHERE ..." from the filters in the query string. */
function build_where(string $table, array $pairs, array &$args): string {
  $cols = schema()[$table]['cols'];
  $parts = [];
  foreach ($pairs as [$col, $expr]) {
    if (in_array($col, RESERVED_PARAMS, true)) continue;
    if ($col === 'or' || $col === 'and' || $col === 'not.or' || $col === 'not.and')
      throw new ApiError(400, "The '$col' filter is not supported by this server", 'PGRST100');
    check_col($table, $col);
    $neg = false;
    if (str_starts_with($expr, 'not.')) { $neg = true; $expr = substr($expr, 4); }
    $dot = strpos($expr, '.');
    if ($dot === false) throw new ApiError(400, "Invalid filter: $col=$expr", 'PGRST100');
    $op = substr($expr, 0, $dot); $val = substr($expr, $dot + 1);
    $c = qi($col);
    $type = $cols[$col][0];
    $conv = fn($v) => ($type === 'ts' || $type === 'date' || $type === 'bool' || $type === 'int' || $type === 'serial' || $type === 'num')
      ? value_in($table, $col, $v) : $v;
    switch ($op) {
      case 'eq': case 'neq': case 'gt': case 'gte': case 'lt': case 'lte':
        $sqlop = ['eq' => '=', 'neq' => '<>', 'gt' => '>', 'gte' => '>=', 'lt' => '<', 'lte' => '<='][$op];
        $args[] = $conv($val); $sql = "$c $sqlop ?"; break;
      case 'like': case 'ilike':
        $pat = str_replace('*', '%', $val); $args[] = $pat;
        $sql = $op === 'like' ? "$c LIKE ? COLLATE utf8mb4_bin" : "LOWER($c) LIKE LOWER(?)"; break;
      case 'in':
        $list = parse_in_list($val);
        if (!$list) { $sql = '1=0'; break; }
        foreach ($list as $v) $args[] = $conv($v);
        $sql = "$c IN (" . implode(',', array_fill(0, count($list), '?')) . ')'; break;
      case 'is':
        $v = strtolower($val);
        if ($v === 'null') $sql = "$c IS NULL";
        elseif ($v === 'true') $sql = "$c = 1";
        elseif ($v === 'false') $sql = "$c = 0";
        else throw new ApiError(400, "Invalid is. value: $val", 'PGRST100');
        break;
      default:
        throw new ApiError(400, "The '$op' operator is not supported by this server", 'PGRST100');
    }
    // SQL "NOT (x = y)" is unknown for NULL x, same as Postgres, so behaviour matches.
    $parts[] = $neg ? "NOT ($sql)" : $sql;
  }
  return $parts ? ' WHERE ' . implode(' AND ', $parts) : '';
}

function build_order(string $table, ?string $order): string {
  if ($order === null || $order === '') return '';
  $out = [];
  foreach (explode(',', $order) as $term) {
    $bits = explode('.', trim($term));
    $col = array_shift($bits);
    check_col($table, $col);
    $dir = 'ASC'; $nulls = null;
    foreach ($bits as $b) {
      if ($b === 'asc') $dir = 'ASC'; elseif ($b === 'desc') $dir = 'DESC';
      elseif ($b === 'nullsfirst') $nulls = 'first'; elseif ($b === 'nullslast') $nulls = 'last';
      else throw new ApiError(400, "Invalid order: $term", 'PGRST100');
    }
    // Postgres puts NULLs last when ascending and first when descending, unless told otherwise.
    $nulls ??= $dir === 'ASC' ? 'last' : 'first';
    $out[] = '(' . qi($col) . ' IS NULL) ' . ($nulls === 'last' ? 'ASC' : 'DESC');
    $out[] = qi($col) . ' ' . $dir;
  }
  return ' ORDER BY ' . implode(', ', $out);
}

function build_select(string $table, ?string $select): string {
  if ($select === null || $select === '' || $select === '*') return '*';
  $cols = [];
  foreach (explode(',', $select) as $c) {
    $c = trim($c);
    if ($c === '*') return '*';
    check_col($table, $c);
    $cols[] = qi($c);
  }
  return implode(',', $cols);
}

function param(array $pairs, string $name): ?string {
  foreach ($pairs as [$k, $v]) if ($k === $name) return $v;
  return null;
}

function prefer(): array {
  $p = [];
  foreach (explode(',', $_SERVER['HTTP_PREFER'] ?? '') as $bit) {
    $bit = trim($bit); if ($bit === '') continue;
    [$k, $v] = array_pad(explode('=', $bit, 2), 2, '');
    $p[$k] = $v;
  }
  return $p;
}

function rest_select(string $table, array $pairs): array {
  table_def($table);
  $args = [];
  $sql = 'SELECT ' . build_select($table, param($pairs, 'select')) . ' FROM ' . qi($table)
    . build_where($table, $pairs, $args) . build_order($table, param($pairs, 'order'));
  $limit = param($pairs, 'limit'); $offset = param($pairs, 'offset');
  $limit = $limit === null ? MAX_ROWS : max(0, min((int)$limit, MAX_ROWS));
  $sql .= ' LIMIT ' . $limit;
  if ($offset !== null) $sql .= ' OFFSET ' . max(0, (int)$offset);
  $rows = q($sql, $args)->fetchAll();
  return array_map(fn($r) => row_out($table, $r), $rows);
}

function pk_where(string $table, array $row, array &$args): string {
  $pk = table_def($table)['pk'];
  $parts = [];
  foreach ($pk as $c) { $parts[] = qi($c) . ' = ?'; $args[] = $row[$c]; }
  return implode(' AND ', $parts);
}

function fetch_by_pk(string $table, array $row): ?array {
  $args = [];
  $r = q('SELECT * FROM ' . qi($table) . ' WHERE ' . pk_where($table, $row, $args), $args)->fetch();
  return $r ? row_out($table, $r) : null;
}

function rest_insert(string $table, $body, array $pref): array {
  $def = table_def($table);
  if (!is_array($body)) throw new ApiError(400, 'Request body must be JSON', 'PGRST102');
  $rows = array_is_list($body) ? $body : [$body];
  $resolution = $pref['resolution'] ?? '';
  $out = [];
  db()->beginTransaction();
  try {
    foreach ($rows as $row) {
      if (!is_array($row) || ($row && array_is_list($row))) throw new ApiError(400, 'Each row must be a JSON object', 'PGRST102');
      $given = [];
      foreach ($row as $col => $v) { check_col($table, $col); $given[$col] = value_in($table, $col, $v); }
      $vals = $given;
      foreach ($def['cols'] as $col => $cd) {
        if (array_key_exists($col, $vals) || $cd[0] === 'serial') continue;
        $vals[$col] = default_for($cd);
      }
      foreach ($def['cols'] as $col => $cd)
        if (!empty($cd[2]) && $cd[0] !== 'serial' && ($vals[$col] ?? null) === null)
          throw new ApiError(400, "null value in column \"$col\" of relation \"$table\" violates not-null constraint", '23502');
      $names = array_keys($vals);
      $sql = ($resolution === 'ignore-duplicates' ? 'INSERT IGNORE INTO ' : 'INSERT INTO ') . qi($table)
        . ' (' . implode(',', array_map('qi', $names)) . ') VALUES (' . implode(',', array_fill(0, count($names), '?')) . ')';
      if ($resolution === 'merge-duplicates') {
        $upd = array_map(fn($c) => qi($c) . ' = VALUES(' . qi($c) . ')', array_keys($given));
        if (!$upd) $upd = [qi($names[0]) . ' = ' . qi($names[0])];
        $sql .= ' ON DUPLICATE KEY UPDATE ' . implode(', ', $upd);
      }
      try { q($sql, array_values($vals)); }
      catch (PDOException $e) {
        if (($e->errorInfo[1] ?? 0) == 1062)
          throw new ApiError(409, 'duplicate key value violates unique constraint "' . $table . '_pkey"', '23505');
        throw $e;
      }
      if ($def['pk']) {
        $key = $vals;
        foreach ($def['pk'] as $pc) if ($def['cols'][$pc][0] === 'serial' && !isset($key[$pc])) $key[$pc] = (int)db()->lastInsertId();
        $back = fetch_by_pk($table, $key);
        if ($back) $out[] = $back;
      }
    }
    db()->commit();
  } catch (Throwable $e) { db()->rollBack(); throw $e; }
  return $out;
}

function rest_update(string $table, array $pairs, $body): array {
  $def = table_def($table);
  if (!is_array($body) || array_is_list($body)) throw new ApiError(400, 'Request body must be a JSON object', 'PGRST102');
  $args = [];
  $where = build_where($table, $pairs, $args);
  if ($where === '') throw new ApiError(400, 'UPDATE requires a WHERE clause', '21000');
  $set = []; $setArgs = [];
  foreach ($body as $col => $v) { check_col($table, $col); $set[] = qi($col) . ' = ?'; $setArgs[] = value_in($table, $col, $v); }
  if (!$set) return [];
  $pkCols = $def['pk'];
  db()->beginTransaction();
  try {
    $keys = q('SELECT ' . implode(',', array_map('qi', $pkCols)) . ' FROM ' . qi($table) . $where . ' FOR UPDATE', $args)->fetchAll();
    q('UPDATE ' . qi($table) . ' SET ' . implode(', ', $set) . $where, array_merge($setArgs, $args));
    $out = [];
    foreach ($keys as $k) {
      foreach ($pkCols as $pc) if (array_key_exists($pc, $body)) $k[$pc] = value_in($table, $pc, $body[$pc]);
      if ($r = fetch_by_pk($table, $k)) $out[] = $r;
    }
    db()->commit();
  } catch (Throwable $e) { db()->rollBack(); throw $e; }
  return $out;
}

function rest_delete(string $table, array $pairs): array {
  table_def($table);
  $args = [];
  $where = build_where($table, $pairs, $args);
  if ($where === '') throw new ApiError(400, 'DELETE requires a WHERE clause', '21000');
  db()->beginTransaction();
  try {
    $rows = q('SELECT * FROM ' . qi($table) . $where . ' FOR UPDATE', $args)->fetchAll();
    q('DELETE FROM ' . qi($table) . $where, $args);
    db()->commit();
  } catch (Throwable $e) { db()->rollBack(); throw $e; }
  return array_map(fn($r) => row_out($table, $r), $rows);
}
