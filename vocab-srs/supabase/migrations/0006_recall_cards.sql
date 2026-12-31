-- "Gõ từ" cards (recall): the Vietnamese meaning is shown, the learner types the English word or phrase.
alter table cards drop constraint if exists cards_kind_check;
alter table cards add constraint cards_kind_check
  check (kind in ('recognition', 'recall', 'cloze', 'dictation', 'listen', 'order'));
