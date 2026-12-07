<?php
/* THP-Ghana data server on Hostinger. Replaces Supabase for the Attendance
   app, the job application page, TripDesk, the Fleet sync and Apps Script.
   It answers at the same paths Supabase used, so each app only needs its
   Supabase URL pointed here:
     /rest/v1/<table>            read and write tables
     /rest/v1/rpc/<function>     sign-in and session functions
     /storage/v1/object/...      sick-note uploads and downloads          */

require __DIR__ . '/lib/db.php';
require __DIR__ . '/lib/rest.php';
require __DIR__ . '/lib/rpc.php';

/* Tables the public app key may not touch (the same ones that were locked in
   Supabase, plus the two session tables, which Supabase left open). Apps
   Script reaches these with the service key. */
const SERVICE_ONLY_TABLES = ['staff_credentials', 'sessions', 'trip_sessions',
  'payroll_runs', 'payroll_settings', 'payroll_staff', 'hr_cases'];
const PUBLIC_BUCKETS = ['sick-notes', 'sick-note'];
const MAX_UPLOAD = 10 * 1024 * 1024;
const UPLOAD_TYPES = ['pdf', 'jpg', 'jpeg', 'png', 'gif', 'webp', 'heic', 'doc', 'docx'];

function cors(): void {
  $origin = $_SERVER['HTTP_ORIGIN'] ?? '';
  $allowed = cfg('allowed_origins') ?? [];
  if ($origin !== '' && in_array($origin, $allowed, true)) {
    header('Access-Control-Allow-Origin: ' . $origin);
    header('Vary: Origin');
    header('Access-Control-Allow-Methods: GET, POST, PATCH, DELETE, OPTIONS');
    header('Access-Control-Allow-Headers: apikey, authorization, content-type, prefer, x-upsert, x-client-info, accept-profile, content-profile, range');
    header('Access-Control-Expose-Headers: Content-Range');
    header('Access-Control-Max-Age: 86400');
  }
}

/* Which key came with the request: 'service', 'anon' or null. */
function caller_role(): ?string {
  $key = $_SERVER['HTTP_APIKEY'] ?? '';
  if ($key === '') {
    $auth = $_SERVER['HTTP_AUTHORIZATION'] ?? $_SERVER['REDIRECT_HTTP_AUTHORIZATION'] ?? '';
    if (stripos($auth, 'Bearer ') === 0) $key = trim(substr($auth, 7));
  }
  if ($key === '') return null;
  $svc = (string)cfg('service_key');
  if ($svc !== '' && hash_equals($svc, $key)) return 'service';
  foreach ((array)cfg('anon_keys') as $k) if ($k !== '' && hash_equals((string)$k, $key)) return 'anon';
  return null;
}

function request_path(): string {
  $uri = parse_url($_SERVER['REQUEST_URI'] ?? '/', PHP_URL_PATH) ?: '/';
  $base = rtrim(str_replace('\\', '/', dirname($_SERVER['SCRIPT_NAME'] ?? '')), '/');
  if ($base !== '' && str_starts_with($uri, $base)) $uri = substr($uri, strlen($base));
  return '/' . ltrim(rawurldecode($uri), '/');
}

function body_json() {
  $raw = file_get_contents('php://input');
  if ($raw === '' || $raw === false) return null;
  $j = json_decode($raw, true);
  if ($j === null && trim($raw) !== 'null') throw new ApiError(400, 'Request body is not valid JSON', 'PGRST102');
  return $j;
}

function storage_path(string $bucket, string $path): string {
  if (!preg_match('/^[a-z0-9_-]+$/', $bucket)) throw new ApiError(400, 'Invalid bucket');
  $parts = array_filter(explode('/', $path), fn($p) => $p !== '');
  foreach ($parts as $p) if ($p === '.' || $p === '..' || !preg_match('/^[A-Za-z0-9._ ()-]+$/', $p)) throw new ApiError(400, 'Invalid file name');
  if (!$parts) throw new ApiError(400, 'Missing file name');
  $root = rtrim((string)(cfg('storage_dir') ?: __DIR__ . '/storage'), '/');
  return $root . '/' . ($bucket === 'sick-note' ? 'sick-notes' : $bucket) . '/' . implode('/', $parts);
}

function handle_storage(string $method, string $rest, ?string $role): void {
  // GET  object/public/<bucket>/<path>   (anyone, like a public Supabase bucket)
  // POST object/<bucket>/<path>          (app key or service key)
  if ($method === 'GET' && preg_match('#^object/(?:public|authenticated)/([^/]+)/(.+)$#', $rest, $m)) {
    if (!in_array($m[1], PUBLIC_BUCKETS, true) && $role !== 'service') throw new ApiError(404, 'Object not found');
    $file = storage_path($m[1], $m[2]);
    if (!is_file($file)) throw new ApiError(404, 'Object not found');
    $mime = (function_exists('mime_content_type') ? mime_content_type($file) : null) ?: 'application/octet-stream';
    header('Content-Type: ' . $mime);
    header('Content-Length: ' . filesize($file));
    header('Content-Disposition: inline; filename="' . basename($file) . '"');
    header('X-Content-Type-Options: nosniff');
    header('Cache-Control: private, max-age=3600');
    readfile($file);
    return;
  }
  if (($method === 'POST' || $method === 'PUT') && preg_match('#^object/([^/]+)/(.+)$#', $rest, $m)) {
    if ($role === null) throw new ApiError(401, 'Invalid API key');
    if ($role !== 'service' && !in_array($m[1], PUBLIC_BUCKETS, true)) throw new ApiError(403, 'Bucket not allowed');
    $ext = strtolower(pathinfo($m[2], PATHINFO_EXTENSION));
    if (!in_array($ext, UPLOAD_TYPES, true)) throw new ApiError(400, 'File type not allowed: ' . $ext);
    $file = storage_path($m[1], $m[2]);
    if (is_file($file) && $method === 'POST' && strtolower($_SERVER['HTTP_X_UPSERT'] ?? '') !== 'true')
      throw new ApiError(409, 'The resource already exists');
    $data = file_get_contents('php://input', false, null, 0, MAX_UPLOAD + 1);
    if ($data === false || $data === '') throw new ApiError(400, 'Empty file');
    if (strlen($data) > MAX_UPLOAD) throw new ApiError(413, 'File is larger than 10 MB');
    if (!is_dir(dirname($file))) mkdir(dirname($file), 0750, true);
    file_put_contents($file, $data, LOCK_EX);
    json_out(['Key' => $m[1] . '/' . $m[2]]);
    return;
  }
  throw new ApiError(404, 'Not found');
}

try {
  cors();
  $method = $_SERVER['REQUEST_METHOD'] ?? 'GET';
  if ($method === 'OPTIONS') { http_response_code(204); exit; }
  $path = request_path();
  $role = caller_role();

  if ($path === '/' || $path === '/health') {
    // Simple check page: is PHP up and can it reach MySQL? (no data shown)
    $ok = (bool)q('SELECT 1')->fetchColumn();
    json_out(['ok' => $ok, 'server' => 'thp-data', 'time' => gmdate('c')]);
    exit;
  }

  if (str_starts_with($path, '/storage/v1/')) { handle_storage($method, substr($path, strlen('/storage/v1/')), $role); exit; }

  if (!str_starts_with($path, '/rest/v1/')) throw new ApiError(404, 'Not found');
  if ($role === null) throw new ApiError(401, 'Invalid API key', '401');
  $rest = substr($path, strlen('/rest/v1/'));

  if (str_starts_with($rest, 'rpc/')) {
    $fn = substr($rest, 4);
    $allowed = $role === 'service' ? array_merge(RPC_PUBLIC, RPC_SERVICE) : RPC_PUBLIC;
    if (!in_array($fn, $allowed, true)) throw new ApiError(404, "Could not find the function public.$fn in the schema cache", 'PGRST202');
    if ($method !== 'POST' && $method !== 'GET') throw new ApiError(405, 'Method not allowed');
    $args = $method === 'POST' ? (body_json() ?? []) : $_GET;
    if (!is_array($args)) throw new ApiError(400, 'Arguments must be a JSON object', 'PGRST102');
    json_out(('rpc_' . $fn)($args));
    exit;
  }

  $table = $rest;
  if (!preg_match('/^[a-z_][a-z0-9_]*$/', $table)) throw new ApiError(404, 'Not found');
  if ($role !== 'service' && in_array($table, SERVICE_ONLY_TABLES, true))
    throw new ApiError(401, "permission denied for table $table", '42501');

  $pairs = query_pairs();
  $pref = prefer();
  $repr = ($pref['return'] ?? '') === 'representation';
  switch ($method) {
    case 'GET': case 'HEAD':
      $rows = rest_select($table, $pairs);
      $off = (int)(param($pairs, 'offset') ?? 0);
      $range = $rows ? $off . '-' . ($off + count($rows) - 1) . '/*' : '*/*';
      if ($method === 'HEAD') { http_response_code(200); header('Content-Range: ' . $range); exit; }
      json_out($rows, 200, ['Content-Range' => $range]);
      break;
    case 'POST':
      $rows = rest_insert($table, body_json(), $pref);
      $repr ? json_out($rows, 201) : http_response_code(201);
      break;
    case 'PATCH':
      $rows = rest_update($table, $pairs, body_json());
      $repr ? json_out($rows, 200) : http_response_code(204);
      break;
    case 'DELETE':
      $rows = rest_delete($table, $pairs);
      $repr ? json_out($rows, 200) : http_response_code(204);
      break;
    default:
      throw new ApiError(405, 'Method not allowed');
  }
} catch (ApiError $e) {
  json_out(['code' => $e->pgCode, 'message' => $e->getMessage(), 'details' => null, 'hint' => null], $e->status);
} catch (PDOException $e) {
  error_log('thp-data DB error: ' . $e->getMessage());
  $info = $e->errorInfo[1] ?? 0;
  $msg = $info == 1406 ? 'value too long for column' : ($info == 1452 || $info == 1451 ? 'foreign key violation' : 'Database error');
  json_out(['code' => 'DB' . $info, 'message' => $msg, 'details' => null, 'hint' => null], 400);
} catch (Throwable $e) {
  error_log('thp-data error: ' . $e->getMessage() . ' @' . $e->getFile() . ':' . $e->getLine());
  json_out(['code' => 'PGRST500', 'message' => 'Server error', 'details' => null, 'hint' => null], 500);
}
