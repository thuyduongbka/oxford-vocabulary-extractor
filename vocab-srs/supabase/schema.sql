-- Run once in Supabase: Dashboard → SQL Editor → New query → paste → Run.

create table if not exists users (
  id uuid primary key,
  email text not null unique,
  password_hash text not null,
  created_at timestamptz not null default now()
);

-- One AI analysis per phrase, shared by everyone who saves that phrase.
create table if not exists words (
  id uuid primary key,
  phrase text not null,
  phrase_key text generated always as (lower(btrim(phrase))) stored,
  analysis jsonb not null,
  created_by uuid references users(id) on delete set null,
  created_at timestamptz not null default now()
);
create unique index if not exists words_phrase_key_idx on words (phrase_key);

-- Each user's notebook: a reference to the shared analysis plus the user's own notes.
create table if not exists user_words (
  id uuid primary key,
  user_id uuid not null references users(id) on delete cascade,
  word_id uuid not null references words(id) on delete cascade,
  context text,
  source_url text,
  context_meaning_vi text,
  created_at timestamptz not null default now(),
  unique (user_id, word_id)
);
create index if not exists user_words_word_idx on user_words (word_id);

create table if not exists cards (
  id uuid primary key,
  user_id uuid not null references users(id) on delete cascade,
  word_id uuid not null references words(id) on delete cascade,
  kind text not null check (kind in ('recognition', 'cloze', 'production')),
  fsrs jsonb not null,
  due timestamptz not null,
  state smallint not null default 0,
  created_at timestamptz not null default now()
);
create index if not exists cards_user_due_idx on cards (user_id, state, due);
create index if not exists cards_word_idx on cards (word_id);

create table if not exists review_logs (
  id bigint generated always as identity primary key,
  user_id uuid not null references users(id) on delete cascade,
  card_id uuid not null references cards(id) on delete cascade,
  rating smallint not null,
  prev_state smallint not null,
  reviewed_at timestamptz not null default now()
);
create index if not exists review_logs_user_time_idx on review_logs (user_id, reviewed_at);

create table if not exists user_settings (
  user_id uuid primary key references users(id) on delete cascade,
  data jsonb not null default '{}'::jsonb
);

create table if not exists push_subscriptions (
  endpoint text primary key,
  user_id uuid not null references users(id) on delete cascade,
  subscription jsonb not null,
  created_at timestamptz not null default now()
);

-- Bộ thẻ: a user's named groups of notebook words; a word can be in several.
create table if not exists decks (
  id uuid primary key,
  user_id uuid not null references users(id) on delete cascade,
  name text not null,
  created_at timestamptz not null default now()
);
create unique index if not exists decks_user_name_idx on decks (user_id, lower(name));

create table if not exists deck_words (
  deck_id uuid not null references decks(id) on delete cascade,
  user_id uuid not null,
  word_id uuid not null,
  created_at timestamptz not null default now(),
  primary key (deck_id, word_id),
  -- leaving the notebook also leaves every deck
  foreign key (user_id, word_id) references user_words(user_id, word_id) on delete cascade
);
create index if not exists deck_words_user_idx on deck_words (user_id, word_id);

-- Newer Supabase projects don't auto-grant tables created in the SQL editor,
-- so give the server's service_role key explicit access.
grant usage on schema public to service_role;
grant select, insert, update, delete on all tables in schema public to service_role;
grant usage, select on all sequences in schema public to service_role;

-- Only the server (service-role key) may touch these tables; the public anon key gets nothing.
alter table users enable row level security;
alter table words enable row level security;
alter table user_words enable row level security;
alter table cards enable row level security;
alter table review_logs enable row level security;
alter table user_settings enable row level security;
alter table push_subscriptions enable row level security;
alter table decks enable row level security;
alter table deck_words enable row level security;
