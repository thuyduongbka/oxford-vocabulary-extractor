-- A secret link to a user's study report: anyone with the token can view it, read-only.
-- One link per user; making a new one replaces the old, deleting the row turns sharing off.
create table if not exists report_shares (
  token text primary key,
  user_id uuid not null unique references users(id) on delete cascade,
  created_at timestamptz not null default now()
);

alter table report_shares enable row level security;
grant select, insert, update, delete on report_shares to service_role;
