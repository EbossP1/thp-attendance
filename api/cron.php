<?php
/* Nightly job. In hPanel > Advanced > Cron Jobs, run every day at 00:05 (server time is UTC/GMT):
     php /home/<user>/domains/thpghana.org/public_html/attendance/api/cron.php            */
if (PHP_SAPI !== 'cli') { http_response_code(404); exit; }
require __DIR__ . '/lib/db.php';
require __DIR__ . '/lib/rpc.php';
$n = rpc_auto_clockout_midnight();
echo gmdate('c') . " auto clock-out: $n record(s)\n";
// Sessions that ran out more than a day ago are no longer needed.
q('DELETE FROM sessions WHERE expires_at < ?', [gmdate('Y-m-d H:i:s', time() - 86400)]);
q('DELETE FROM trip_sessions WHERE expires_at < ?', [gmdate('Y-m-d H:i:s', time() - 86400)]);
