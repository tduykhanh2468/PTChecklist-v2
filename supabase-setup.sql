-- Chạy 1 lần duy nhất trong Supabase → SQL Editor để bật đồng bộ Cloud riêng tư cho Sổ tập PT Khánh Duy
create table if not exists public.pt_backups (
  user_id uuid primary key references auth.users(id) on delete cascade,
  payload jsonb not null,
  updated_at timestamptz not null default now()
);

alter table public.pt_backups enable row level security;

create policy "Chỉ chủ tài khoản được đọc/ghi dữ liệu của mình"
  on public.pt_backups
  for all
  using (auth.uid() = user_id)
  with check (auth.uid() = user_id);
