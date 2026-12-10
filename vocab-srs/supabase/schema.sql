-- Run once in Supabase: Dashboard → SQL Editor → New query → paste → Run.

create table if not exists words (
  id uuid primary key,
  phrase text not null,
  analysis jsonb not null,
  context text,
  source_url text,
  created_at timestamptz not null default now()
);

create table if not exists cards (
  id uuid primary key,
  word_id uuid not null references words(id) on delete cascade,
  kind text not null check (kind in ('recognition', 'cloze', 'production')),
  fsrs jsonb not null,
  due timestamptz not null,
  state smallint not null default 0,
  created_at timestamptz not null default now()
);
create index if not exists cards_due_idx on cards (state, due);
create index if not exists cards_word_idx on cards (word_id);

create table if not exists review_logs (
  id bigint generated always as identity primary key,
  card_id uuid not null references cards(id) on delete cascade,
  rating smallint not null,
  prev_state smallint not null,
  reviewed_at timestamptz not null default now()
);
create index if not exists review_logs_time_idx on review_logs (reviewed_at);

create table if not exists settings (
  id int primary key default 1 check (id = 1),
  data jsonb not null default '{}'::jsonb
);

create table if not exists push_subscriptions (
  endpoint text primary key,
  subscription jsonb not null,
  created_at timestamptz not null default now()
);

-- Newer Supabase projects don't auto-grant tables created in the SQL editor,
-- so give the server's service_role key explicit access.
grant usage on schema public to service_role;
grant select, insert, update, delete on all tables in schema public to service_role;
grant usage, select on all sequences in schema public to service_role;

-- Only the server (service-role key) may touch these tables; the public anon key gets nothing.
alter table words enable row level security;
alter table cards enable row level security;
alter table review_logs enable row level security;
alter table settings enable row level security;
alter table push_subscriptions enable row level security;
