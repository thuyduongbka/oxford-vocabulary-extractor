-- Bộ thẻ lồng nhau: a deck can sit inside another deck of the same user.
-- Deleting a deck moves its sub-decks up to the top level; their words stay.
alter table decks add column if not exists parent_id uuid references decks(id) on delete set null;
create index if not exists decks_parent_idx on decks (parent_id);
