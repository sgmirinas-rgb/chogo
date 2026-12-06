-- 2단계 업데이트: Supabase > SQL Editor 에서 한 번만 Run ('자료' 종류 추가)
alter table public.nodes drop constraint nodes_kind_check;
alter table public.nodes add constraint nodes_kind_check check (kind in ('folder','doc','ref'));
