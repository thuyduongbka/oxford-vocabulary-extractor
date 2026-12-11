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

alter table decks enable row level security;
alter table deck_words enable row level security;
grant select, insert, update, delete on decks, deck_words to service_role;
