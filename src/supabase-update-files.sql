-- 4단계 업데이트(파일 첨부): Supabase > SQL Editor 에서 한 번만 Run
alter table public.nodes add column if not exists files jsonb not null default '[]'::jsonb;

insert into storage.buckets (id, name, public) values ('refs', 'refs', false) on conflict (id) do nothing;

create policy "refs read own" on storage.objects for select to authenticated
  using (bucket_id = 'refs' and (storage.foldername(name))[1] = auth.uid()::text);
create policy "refs insert own" on storage.objects for insert to authenticated
  with check (bucket_id = 'refs' and (storage.foldername(name))[1] = auth.uid()::text);
create policy "refs delete own" on storage.objects for delete to authenticated
  using (bucket_id = 'refs' and (storage.foldername(name))[1] = auth.uid()::text);
