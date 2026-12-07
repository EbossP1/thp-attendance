<?php
/* Copies every table from Supabase into the Hostinger MySQL database,
   replacing what is in MySQL. Supabase is only read, never changed.
   Run from Hostinger's terminal or a one-off cron job:
     php migrate.php            copy everything
     php migrate.php --check    only compare row counts                     */
if (PHP_SAPI !== 'cli') { http_response_code(404); exit; }
require __DIR__ . '/lib/db.php';
require __DIR__ . '/lib/rest.php';
set_time_limit(0);

$url = rtrim((string)cfg('supabase_url'), '/');
$key = (string)cfg('supabase_service_key');
if ($url === '' || $key === '') { fwrite(STDERR, "Fill in supabase_url and supabase_service_key in config.php first.\n"); exit(1); }
$checkOnly = in_array('--check', $argv, true);

function sb_get(string $url, string $key, string $path, bool $wantCount = false): array {
  $ch = curl_init($url . '/rest/v1/' . $path);
  $hdrs = [];
  curl_setopt_array($ch, [CURLOPT_RETURNTRANSFER => true, CURLOPT_TIMEOUT => 120,
    CURLOPT_HTTPHEADER => array_filter(['apikey: ' . $key, str_starts_with($key, 'eyJ') ? 'Authorization: Bearer ' . $key : null, 'Accept: application/json', $wantCount ? 'Prefer: count=exact' : null]),
    CURLOPT_HEADERFUNCTION => function ($c, $h) use (&$hdrs) { $p = explode(':', $h, 2); if (count($p) === 2) $hdrs[strtolower(trim($p[0]))] = trim($p[1]); return strlen($h); }]);
  $body = curl_exec($ch);
  $code = curl_getinfo($ch, CURLINFO_RESPONSE_CODE);
  if ($body === false || $code >= 300) throw new RuntimeException("Supabase $path answered $code: " . substr((string)$body, 0, 300));
  return [json_decode($body, true), $hdrs];
}

$total = 0; $problems = 0;
foreach (schema() as $table => $def) {
  [, $h] = sb_get($url, $key, $table . '?select=*&limit=1', true);
  $sbCount = (int)preg_replace('#^.*/#', '', $h['content-range'] ?? '0');
  if ($checkOnly) {
    $my = (int)q('SELECT COUNT(*) FROM ' . qi($table))->fetchColumn();
    printf("%-24s Supabase %6d   MySQL %6d  %s\n", $table, $sbCount, $my, $sbCount === $my ? 'OK' : 'DIFFERENT');
    if ($sbCount !== $my) $problems++;
    continue;
  }
  $order = $def['pk'] ? implode(',', $def['pk']) : array_key_first($def['cols']);
  $rows = [];
  for ($off = 0; ; $off += 1000) {
    [$page] = sb_get($url, $key, $table . '?select=*&order=' . $order . '&limit=1000&offset=' . $off);
    $rows = array_merge($rows, $page);
    if (count($page) < 1000) break;
  }
  db()->beginTransaction();
  q('DELETE FROM ' . qi($table));
  foreach ($rows as $r) {
    $vals = [];
    foreach ($def['cols'] as $col => $cd) {
      $v = array_key_exists($col, $r) ? $r[$col] : null;
      $vals[$col] = value_in($table, $col, $v);
    }
    $names = array_keys($vals);
    q('INSERT INTO ' . qi($table) . ' (' . implode(',', array_map('qi', $names)) . ') VALUES (' . implode(',', array_fill(0, count($names), '?')) . ')', array_values($vals));
  }
  db()->commit();
  $my = (int)q('SELECT COUNT(*) FROM ' . qi($table))->fetchColumn();
  $ok = $my === count($rows) && $my === $sbCount;
  if (!$ok) $problems++;
  printf("%-24s %6d rows  %s\n", $table, $my, $ok ? 'OK' : "CHECK (Supabase says $sbCount)");
  $total += $my;
}
echo $checkOnly ? '' : "Copied $total rows.\n";
echo $problems ? "$problems table(s) need a look.\n" : "All tables match.\n";
exit($problems ? 2 : 0);
