-- Upgrade an existing single-user database to multi-user.
-- Supabase: Dashboard → SQL Editor → New query → paste → Run.
-- Safe to run more than once, and the old app keeps working until the new version is deployed.
--
-- After deploying the new app and creating your account, attach your old words to it:
-- either Settings → "Nhận dữ liệu cũ" in the app (asks for the old APP_PASSWORD), or here:
--   select claim_legacy_data('you@example.com');

create table if not exists users (
  id uuid primary key,
  email text not null unique,
  password_hash text not null,
  created_at timestamptz not null default now()
);

-- words now holds one shared AI analysis per phrase
alter table words add column if not exists phrase_key text generated always as (lower(btrim(phrase))) stored;
alter table words add column if not exists created_by uuid references users(id) on delete set null;
create unique index if not exists words_phrase_key_idx on words (phrase_key);

-- each user's notebook: a reference to the shared analysis plus the user's own notes
create table if not exists user_words (
  id uuid primary key,
  user_id uuid references users(id) on delete cascade,
  word_id uuid not null references words(id) on delete cascade,
  context text,
  source_url text,
  context_meaning_vi text,
  created_at timestamptz not null default now(),
  unique (user_id, word_id)
);
create index if not exists user_words_word_idx on user_words (word_id);

alter table cards add column if not exists user_id uuid references users(id) on delete cascade;
create index if not exists cards_user_due_idx on cards (user_id, state, due);

alter table review_logs add column if not exists user_id uuid references users(id) on delete cascade;
create index if not exists review_logs_user_time_idx on review_logs (user_id, reviewed_at);

alter table push_subscriptions add column if not exists user_id uuid references users(id) on delete cascade;

create table if not exists user_settings (
  user_id uuid primary key references users(id) on delete cascade,
  data jsonb not null default '{}'::jsonb
);

-- Gives everything saved before accounts existed to one account. Returns how many words.
create or replace function claim_legacy_data_for_user(uid uuid) returns int
language plpgsql as $$
declare
  n int;
begin
  if not exists (select 1 from users where id = uid) then
    raise exception 'No account %', uid;
  end if;

  insert into user_words (id, user_id, word_id, context, source_url, context_meaning_vi, created_at)
  select gen_random_uuid(), uid, w.id, w.context, w.source_url,
         nullif(w.analysis->>'context_meaning_vi', ''), w.created_at
  from words w
  where not exists (select 1 from user_words uw where uw.word_id = w.id);
  get diagnostics n = row_count;

  update user_words set user_id = uid where user_id is null;
  update words set created_by = uid where created_by is null;
  update cards set user_id = uid where user_id is null;
  update review_logs set user_id = uid where user_id is null;
  update push_subscriptions set user_id = uid where user_id is null;

  if to_regclass('public.settings') is not null then
    insert into user_settings (user_id, data)
    select uid, data from settings where id = 1
    on conflict (user_id) do nothing;
  end if;

  return n;
end $$;

create or replace function claim_legacy_data(owner_email text) returns text
language plpgsql as $$
declare
  uid uuid;
begin
  select id into uid from users where email = lower(btrim(owner_email));
  if uid is null then
    raise exception 'No account with email %. Create it in the app first.', owner_email;
  end if;
  return format('Attached %s words to %s', claim_legacy_data_for_user(uid), owner_email);
end $$;

-- Never callable with the public key. The server (service_role) may call the by-id version,
-- and only after checking the old APP_PASSWORD.
revoke execute on function claim_legacy_data(text) from public, anon, authenticated, service_role;
revoke execute on function claim_legacy_data_for_user(uuid) from public, anon, authenticated;
grant execute on function claim_legacy_data_for_user(uuid) to service_role;

grant usage on schema public to service_role;
grant select, insert, update, delete on all tables in schema public to service_role;
grant usage, select on all sequences in schema public to service_role;

alter table users enable row level security;
alter table user_words enable row level security;
alter table user_settings enable row level security;
