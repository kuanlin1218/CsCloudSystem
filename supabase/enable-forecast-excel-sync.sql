-- 完工預估專用的 Excel 參考訂單。正式加工紀錄與完整 Excel 備份維持原本資料來源。
begin;

create table if not exists public.forecast_excel_orders (
  user_id uuid not null references auth.users(id) on delete cascade default auth.uid(),
  order_key text not null check (btrim(order_key) <> ''),
  records jsonb check (records is null or jsonb_typeof(records) = 'array'),
  primary key (user_id, order_key)
);

alter table public.forecast_excel_orders enable row level security;
alter table public.forecast_excel_orders force row level security;
revoke all on public.forecast_excel_orders from public, anon, authenticated;
grant select, insert, update on public.forecast_excel_orders to authenticated;

drop policy if exists forecast_excel_owner on public.forecast_excel_orders;
create policy forecast_excel_owner on public.forecast_excel_orders for all to authenticated
  using (user_id = (select auth.uid()) and user_id = '5568706d-caaa-459b-b842-13cdbc3929fc'::uuid);

-- 移除時將 records 設為 NULL，已移除的訂單不會被其他瀏覽器的舊本機資料再次補同步。
commit;
