-- Supabase > SQL Editor 에 통째로 붙여넣고 Run
create table public.nodes (
  id uuid primary key default gen_random_uuid(),
  user_id uuid not null default auth.uid() references auth.users(id) on delete cascade,
  parent_id uuid references public.nodes(id) on delete cascade,
  kind text not null check (kind in ('folder','doc')),
  title text not null default '제목 없음',
  content jsonb,
  body_text text not null default '',
  synopsis text not null default '',   -- 2단계 코르크보드용
  position int not null default 0,     -- 2단계 순서 바꾸기용
  version int not null default 1,      -- 동시 수정 충돌 감지용
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);
create index on public.nodes (user_id, parent_id);
alter table public.nodes enable row level security;
create policy "own nodes" on public.nodes for all
  using (auth.uid() = user_id) with check (auth.uid() = user_id);
