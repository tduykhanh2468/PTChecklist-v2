-- 1) Bảng lưu dữ liệu học viên, lịch tập, điểm danh & số đo riêng tư theo từng tài khoản Gmail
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

grant usage on schema public to authenticated;
grant select, insert, update, delete on public.pt_backups to authenticated;

-- 2) Kho lưu ảnh toàn thân riêng tư (Supabase Storage: bucket pt-photos)
insert into storage.buckets (id, name, public)
values ('pt-photos', 'pt-photos', false)
on conflict (id) do nothing;

create policy "Chủ tài khoản đọc/ghi/xóa ảnh của riêng mình"
  on storage.objects
  for all
  to authenticated
  using (bucket_id = 'pt-photos' and (storage.foldername(name))[1] = auth.uid()::text)
  with check (bucket_id = 'pt-photos' and (storage.foldername(name))[1] = auth.uid()::text);
