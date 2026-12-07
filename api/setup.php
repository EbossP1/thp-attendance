<?php
/* Creates the MySQL tables (safe to run again: existing tables are kept) and
   makes a service key if config.php has none.
   Run from Hostinger's terminal or a one-off cron job:  php setup.php        */
if (PHP_SAPI !== 'cli') { http_response_code(404); exit; }
require __DIR__ . '/lib/db.php';

function col_sql(string $name, array $c, bool $isPk): string {
  [$type] = $c; $default = $c[1] ?? null; $nn = !empty($c[2]) || $isPk;
  $t = match ($type) {
    'key', 'uuid' => 'VARCHAR(255) CHARACTER SET utf8mb4 COLLATE utf8mb4_bin',
    'text' => 'TEXT',
    'ts' => 'DATETIME(6)',
    'date' => 'DATE',
    'num' => 'DECIMAL(20,6)',
    'int' => 'INT',
    'bool' => 'TINYINT(1)',
    'json' => 'LONGTEXT',
    'serial' => 'BIGINT NOT NULL AUTO_INCREMENT',
  };
  if ($type === 'serial') return qi($name) . ' ' . $t;
  return qi($name) . ' ' . $t . ($nn ? ' NOT NULL' : ' NULL');
}

$pdo = db();
$made = 0;
foreach (schema() as $table => $def) {
  $lines = [];
  foreach ($def['cols'] as $name => $c) $lines[] = '  ' . col_sql($name, $c, in_array($name, $def['pk'] ?? [], true));
  if ($def['pk']) $lines[] = '  PRIMARY KEY (' . implode(',', array_map('qi', $def['pk'])) . ')';
  $extra = [
    'attendance' => ['KEY idx_att_staff_date (staff_id, date)', 'KEY idx_att_clock_in (staff_id, clock_in)'],
    'leave_requests' => ['KEY idx_leave_applied (applied_at)', 'KEY idx_leave_staff (staff_id)'],
    'login_log' => ['KEY idx_login_staff (staff_id, outcome, created_at)', 'KEY idx_login_created (created_at)'],
    'sessions' => ['KEY idx_sess (staff_id, token)'],
    'trip_sessions' => ['KEY idx_tsess (staff_id, token)'],
    'audit_log' => ['KEY idx_audit_created (created_at)'],
    'trips' => ['KEY idx_trips_submitted (submitted)'],
  ][$table] ?? [];
  foreach ($extra as $x) $lines[] = '  ' . $x;
  $sql = 'CREATE TABLE IF NOT EXISTS ' . qi($table) . " (\n" . implode(",\n", $lines) . "\n) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci";
  $pdo->exec($sql);
  $made++;
}
echo "Tables ready: $made\n";

$cfgFile = __DIR__ . '/config.php';
if ((string)cfg('service_key') === '') {
  $key = 'thp_svc_' . bin2hex(random_bytes(24));
  $src = file_get_contents($cfgFile);
  $new = preg_replace("/'service_key'\s*=>\s*''/", "'service_key' => '" . $key . "'", $src, 1, $count);
  if ($count === 1 && file_put_contents($cfgFile, $new) !== false) echo "A new service key was written to config.php (for Apps Script and the Fleet server).\n";
  else echo "Could not write the service key into config.php. Add one by hand.\n";
}
$dir = rtrim((string)(cfg('storage_dir') ?: __DIR__ . '/storage'), '/');
if (!is_dir($dir)) mkdir($dir, 0750, true);
echo "Uploads folder: $dir\n";
