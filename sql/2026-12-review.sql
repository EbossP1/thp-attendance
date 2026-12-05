-- ════════════════════════════════════════════════════════════════════
-- THP-Ghana Attendance — database additions for the December 2026 review
--
-- SAFE TO RUN ON LIVE: this file only ADDS things. It does not change or
-- remove any existing table, column, policy or function, so it cannot lock
-- staff out of Attendance and does not affect TripDesk.
-- (It is NOT TripDesk's v25 security.sql — never run that one on live.)
--
-- Run it once in Supabase → SQL Editor. Running it twice is harmless.
-- The web app works without it; these features switch on once it is in.
-- ════════════════════════════════════════════════════════════════════

-- ── Item 37: audit entries written by the server ──────────────────────
-- New column so the Audit Trail can mark trustworthy rows. Nullable with a
-- default, so existing inserts from Attendance and TripDesk keep working.
alter table public.audit_log add column if not exists verified boolean default false;

-- app_audit_write: checks the caller's session with the existing
-- app_validate() function, then writes the entry with the ID and name
-- taken from the server — never from the browser.
create or replace function public.app_audit_write(
  p_id text, p_token text, p_action text, p_category text,
  p_target text, p_detail text, p_operator text default ''
) returns json
language plpgsql security definer set search_path = public as $$
declare v jsonb; v_name text; v_uid text;
begin
  v := public.app_validate(p_id, p_token)::text::jsonb;
  if coalesce((v->>'success')::boolean, false) is not true then
    return json_build_object('success', false, 'error', 'Session not valid');
  end if;
  v_uid  := coalesce(v->'user'->>'id', p_id);
  v_name := coalesce(v->'user'->>'name', v_uid);
  if coalesce(p_operator,'') <> '' then v_name := v_name || ' (' || left(p_operator, 80) || ')'; end if;
  insert into public.audit_log(id, actor_id, actor_name, action, category, target, detail, created_at, verified)
  values ('AU' || replace(gen_random_uuid()::text, '-', ''), v_uid, v_name,
          left(coalesce(p_action,''), 200), left(coalesce(p_category,'General'), 40),
          left(coalesce(p_target,''), 200), left(coalesce(p_detail,''), 4000), now(), true);
  return json_build_object('success', true);
end $$;
grant execute on function public.app_audit_write(text,text,text,text,text,text,text) to anon, authenticated;

-- ── F2: clock-in correction requests ──────────────────────────────────
create table if not exists public.attendance_corrections (
  id             text primary key,
  staff_id       text not null,
  name           text,
  unit           text,
  work_date      date not null,
  kind           text not null,             -- 'Missed clock-out' | 'Missed clock-in' | 'Wrong time'
  record_in      timestamptz,               -- the existing record, if there is one
  requested_in   timestamptz,
  requested_out  timestamptz,
  reason         text,
  supervisor_id  text,
  status         text not null default 'Pending',   -- Pending | Approved | Rejected
  decided_by     text,
  decided_at     timestamptz,
  decision_note  text,
  created_at     timestamptz not null default now()
);
create index if not exists attendance_corrections_staff_idx on public.attendance_corrections(staff_id);
create index if not exists attendance_corrections_sup_idx   on public.attendance_corrections(supervisor_id, status);
-- Same access as the other Attendance tables today (the public key can read
-- and write). Tighten together with the others during the Hostinger move.
grant select, insert, update on public.attendance_corrections to anon, authenticated;
