<?php
/* Copy this file to config.php on the server and fill it in.
   config.php is never committed to GitHub and the web cannot read it. */
return [
  // Hostinger MySQL database (hPanel > Databases > MySQL Databases)
  'db_host' => 'localhost',
  'db_name' => 'u000000000_thp',
  'db_user' => 'u000000000_thp',
  'db_pass' => '',

  // Keys that browsers may send. The first is the old Supabase "anon" key, which
  // is already public in the apps, so the apps work without a key change.
  'anon_keys' => [
    'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImpocHF6a3d6eHByc25hY3preWpxIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NzQxOTE4NTMsImV4cCI6MjA4OTc2Nzg1M30.GKJz9EhxGP1wTQBiufLoVLxWOstx-9Z0MPWHxj2c8VM',
  ],

  // Secret key for Apps Script and the Fleet server only (full access).
  // setup.php fills this in with a new random key the first time it runs.
  'service_key' => '',

  // Websites allowed to call this server from a browser
  'allowed_origins' => [
    'https://attendance.thpghana.org',
    'https://tripdesk.thpghana.org',
  ],

  // Where sick notes and other uploads are kept (default: api/storage)
  'storage_dir' => '',

  // Only for copying data across (migrate.php). Supabase > Project Settings > API
  // > service_role key. Remove it again after the switch-over.
  'supabase_url' => 'https://jhpqzkwzxprsnaczkyjq.supabase.co',
  'supabase_service_key' => '',
];
