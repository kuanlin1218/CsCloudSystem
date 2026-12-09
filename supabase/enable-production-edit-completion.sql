-- 編輯加工紀錄時可登記完工；取消完工可同時編輯、新增紀錄，或只變更訂單狀態。
-- 執行前需已套用 enable-production-orders.sql 與 enable-production-stages.sql。
begin;

create or replace function private.save_edited_production_completion(
  p_input jsonb, p_completed_on date, p_expected jsonb, p_expected_completed_on date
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
  v_reopen_only boolean := p_completed_on is null and p_expected is null and not (p_input ? 'work_date');
begin
  if v_product = ''
     or (p_completed_on is null and p_expected_completed_on is null)
     or (p_completed_on is not null and (v_expected.id is null or p_completed_on <> v_input.work_date
         or p_completed_on > (now() at time zone 'Asia/Taipei')::date))
     or (p_expected is not null and v_expected.id is null)
     or (not v_reopen_only and (
       v_input.work_date is null or v_machine = '' or coalesce(v_input.process_stage, '') not in ('single', 'A')
       or coalesce(v_input.hours, -1) < 0 or coalesce(v_input.minutes, -1) not between 0 and 59
       or v_input.hours::bigint * 60 + v_input.minutes not between 1 and 2147483647
       or coalesce(v_input.quantity, 0) <= 0
     )) then
    raise exception '加工日期、加工類型、工時、數量或完工日期不正確' using errcode = '22023';
  end if;

  -- 與新增完工登記使用相同的更新順序，避免同時操作時交叉鎖定。
  update public.production_options
    set completed_on = p_completed_on
    where user_id = v_user_id and option_type = 'product' and upper(btrim(value)) = v_product
      and (p_completed_on is not null or completed_on = p_expected_completed_on);
  if not found then
    if p_completed_on is null then
      raise exception '訂單完工狀態已變更，請重新開啟登記視窗' using errcode = 'P0002';
    end if;
    raise exception '找不到要登記完工的訂單' using errcode = 'P0002';
  end if;

  if v_reopen_only then return; end if;
  if p_expected is null then
    if exists (select 1 from public.production_records r where r.user_id = v_user_id and r.work_date = v_input.work_date
      and upper(btrim(r.product_code)) = v_product and upper(btrim(r.machine)) = v_machine) then
      raise exception '此機台當天已有這筆訂單的加工紀錄，請重新開啟圖塊帶入後編輯。' using errcode = 'P0002';
    end if;
    insert into public.production_records (user_id, work_date, product_code, machine, process_stage, hours, minutes, quantity, notes)
      values (v_user_id, v_input.work_date, v_product, v_machine, v_input.process_stage, v_input.hours,
        v_input.minutes, v_input.quantity, btrim(coalesce(v_input.notes, '')));
    return;
  end if;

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

create or replace function public.edit_completed_production_record(
  p_input jsonb, p_completed_on date, p_expected jsonb
)
returns void language sql security definer set search_path = ''
as $$
  select private.save_edited_production_completion(p_input, p_completed_on, p_expected, null);
$$;

create or replace function public.reopen_completed_production_record(
  p_input jsonb, p_expected jsonb, p_expected_completed_on date
)
returns void language sql security definer set search_path = ''
as $$
  select private.save_edited_production_completion(p_input, null, p_expected, p_expected_completed_on);
$$;

revoke all on function private.save_edited_production_completion(jsonb, date, jsonb, date),
  public.edit_completed_production_record(jsonb, date, jsonb), public.reopen_completed_production_record(jsonb, jsonb, date)
  from public, anon, authenticated;
grant execute on function public.edit_completed_production_record(jsonb, date, jsonb),
  public.reopen_completed_production_record(jsonb, jsonb, date) to authenticated;

commit;
