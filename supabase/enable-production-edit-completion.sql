-- 允許指定管理員在編輯加工紀錄時，同一筆交易內登記訂單完工。
-- 執行前需已套用 enable-production-orders.sql 與 enable-production-stages.sql。
begin;

create or replace function public.edit_completed_production_record(
  p_input jsonb, p_completed_on date, p_expected jsonb
)
returns void
language plpgsql
security definer
set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_input public.production_records := jsonb_populate_record(null::public.production_records, p_input);
  v_expected public.production_records := jsonb_populate_record(null::public.production_records, p_expected);
  v_product text := upper(btrim(coalesce(v_input.product_code, '')));
  v_machine text := upper(btrim(coalesce(v_input.machine, '')));
begin
  if v_expected.id is null or p_completed_on is null or v_input.work_date is null
     or p_completed_on <> v_input.work_date or p_completed_on > (now() at time zone 'Asia/Taipei')::date
     or v_product = '' or v_machine = '' or coalesce(v_input.process_stage, '') not in ('single', 'A')
     or coalesce(v_input.hours, -1) < 0 or coalesce(v_input.minutes, -1) not between 0 and 59
     or v_input.hours::bigint * 60 + v_input.minutes not between 1 and 2147483647
     or coalesce(v_input.quantity, 0) <= 0 then
    raise exception '加工日期、加工類型、工時、數量或完工日期不正確' using errcode = '22023';
  end if;

  -- 與新增完工登記使用相同的更新順序，避免同時操作時交叉鎖定。
  update public.production_options
    set completed_on = p_completed_on
    where user_id = v_user_id and option_type = 'product' and upper(btrim(value)) = v_product;
  if not found then raise exception '找不到要登記完工的訂單' using errcode = 'P0002'; end if;

  -- 以載入時的原值檢查衝突，舊 B 工程保留原代碼供比對。
  update public.production_records as r
    set work_date = v_input.work_date, product_code = v_product, machine = v_machine,
        process_stage = v_input.process_stage, hours = v_input.hours, minutes = v_input.minutes,
        quantity = v_input.quantity, notes = btrim(coalesce(v_input.notes, ''))
    where r.user_id = v_user_id and r.id = v_expected.id
      and r.work_date = v_expected.work_date and r.product_code = v_expected.product_code and r.machine = v_expected.machine
      and r.process_stage = coalesce(v_expected.process_stage, 'single')
      and r.hours = v_expected.hours and r.minutes = v_expected.minutes
      and r.quantity = v_expected.quantity and r.notes is not distinct from v_expected.notes;
  if not found then raise exception '原登記已變更或刪除，請取消後重新送出。' using errcode = 'P0002'; end if;
end;
$$;

revoke all on function public.edit_completed_production_record(jsonb, date, jsonb) from public, anon, authenticated;
grant execute on function public.edit_completed_production_record(jsonb, date, jsonb) to authenticated;

commit;
