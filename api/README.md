# THP data server (Hostinger)

Replaces Supabase for the Attendance app, the job application page, TripDesk,
the Fleet server's TripDesk sync and the Apps Script jobs. It answers at the
same paths Supabase used (`/rest/v1/...`, `/rest/v1/rpc/...`, `/storage/v1/...`),
so each app only needs its Supabase address changed to this folder's address.

| File | What it does |
|---|---|
| `index.php` | The server. Tables, sign-in functions, sick-note uploads. |
| `lib/schema.php` | The 33 tables, copied from live Supabase on 7 Dec 2026. |
| `lib/rest.php` | Filters, sorting, insert/upsert/update/delete. |
| `lib/rpc.php` | `app_login`, `td_login` and the other sign-in functions, in PHP. Existing password hashes keep working. |
| `setup.php` | Creates the tables and a service key. Command line only. |
| `migrate.php` | Copies all data from Supabase (read only there). `--check` compares row counts. Command line only. |
| `cron.php` | Nightly auto clock-out (was a Supabase cron job). Command line only. |
| `config.sample.php` | Copy to `config.php` on the server and fill in. `config.php` is never committed. |

Keys: browsers send the old public Supabase app key (accepted as-is, so the
apps need no key change). Apps Script and the Fleet server use the service key
that `setup.php` writes into `config.php`. Payroll, HR cases, passwords and
sessions can only be reached with the service key.

Local test: `php -S 127.0.0.1:8080` with a router that sends `/api/*` to `index.php`, MariaDB 10.11.
