-- Card types: three new ones, dictation (hear an example sentence, type it), listen (hear the word
-- and see its IPA, type it) and order (put a sentence's words in order). The Vietnamese -> English
-- translation cards (production) are gone, with their review history (review_logs cascade).
delete from cards where kind = 'production';
alter table cards drop constraint if exists cards_kind_check;
alter table cards add constraint cards_kind_check
  check (kind in ('recognition', 'cloze', 'dictation', 'listen', 'order'));

-- One card per word and type, so adding the new types to older words can never run twice
-- (two requests at once). A duplicate, if any, keeps its oldest copy.
delete from cards a using cards b
  where a.user_id = b.user_id and a.word_id = b.word_id and a.kind = b.kind and (a.created_at, a.id) > (b.created_at, b.id);
create unique index if not exists cards_user_word_kind_idx on cards (user_id, word_id, kind);
