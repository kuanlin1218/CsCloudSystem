-- 加工數量登記與查詢的「工程」選單。既有紀錄預設為單工程。
-- 在已安裝訂單管理的資料庫執行，保留原有權限及備份／還原的其他功能。

begin;

alter table public.production_records
  add column if not exists process_stage text not null default 'single'
  check (process_stage in ('single', 'A', 'B'));

grant update (process_stage) on public.production_records to authenticated;

create or replace function public.save_completed_production_record(
  p_input jsonb, p_completed_on date, p_expected jsonb default null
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
  v_stage text := coalesce(v_input.process_stage, 'single');
begin
  if p_completed_on is null or p_completed_on > (now() at time zone 'Asia/Taipei')::date
     or v_input.work_date is null or v_product = '' or v_machine = ''
     or v_stage not in ('single', 'A', 'B')
     or coalesce(v_input.hours, -1) < 0 or coalesce(v_input.minutes, -1) not between 0 and 59
     or v_input.hours::bigint * 60 + v_input.minutes not between 1 and 2147483647
     or coalesce(v_input.quantity, 0) <= 0 then
    raise exception '加工日期、工程、工時、數量或完工日期不正確' using errcode = '22023';
  end if;

  -- 更新訂單與儲存加工登記在同一交易，覆蓋失敗時一併回復。
  update public.production_options set completed_on = p_completed_on
    where user_id = v_user_id and option_type = 'product' and upper(btrim(value)) = v_product;
  if not found then raise exception '找不到要登記完工的訂單' using errcode = 'P0002'; end if;

  if p_expected is null then
    insert into public.production_records (user_id, work_date, product_code, machine, hours, minutes, quantity, notes, process_stage)
    values (v_user_id, v_input.work_date, v_product, v_machine, v_input.hours, v_input.minutes, v_input.quantity, btrim(coalesce(v_input.notes, '')), v_stage);
  else
    update public.production_records as r
      set hours = v_input.hours, minutes = v_input.minutes, quantity = v_input.quantity, notes = btrim(coalesce(v_input.notes, ''))
      where r.user_id = v_user_id and r.id = v_expected.id
        and r.work_date = v_input.work_date and upper(btrim(r.product_code)) = v_product and upper(btrim(r.machine)) = v_machine
        and r.work_date = v_expected.work_date and r.product_code = v_expected.product_code and r.machine = v_expected.machine
        and r.process_stage = v_stage and r.process_stage = coalesce(v_expected.process_stage, 'single')
        and r.hours = v_expected.hours and r.minutes = v_expected.minutes
        and r.quantity = v_expected.quantity and r.notes is not distinct from v_expected.notes;
    if not found then raise exception '原登記已變更或刪除，請取消後重新送出。' using errcode = 'P0002'; end if;
  end if;
end;
$$;

-- 訂單管理將加工紀錄的備份與還原保留在這兩支內部函式。
-- 只改加工紀錄的欄位，後續機台、換刀及操作紀錄的包裝函式仍沿用原本的呼叫流程。
do $$
declare
  v_export text := pg_get_functiondef(to_regprocedure('private.admin_export_all_before_orders()'));
  v_import text := pg_get_functiondef(to_regprocedure('private.admin_import_all_before_orders(jsonb)'));
  v_export_fields text := $fields$'hours', r.hours, 'minutes', r.minutes, 'quantity', r.quantity, 'notes', r.notes$fields$;
  v_import_fields text := '(user_id, work_date, product_code, machine, hours, minutes, quantity, notes)';
  v_import_values text := $fields$(v_item->>'quantity')::integer, btrim(coalesce(v_item->>'notes', '')));$fields$;
begin
  if v_export is null or v_import is null then
    raise exception '找不到既有備份或還原函式，請先確認訂單管理 SQL 的安裝狀態。';
  end if;

  if position($fields$'process_stage', r.process_stage$fields$ in v_export) = 0 then
    if position(v_export_fields in v_export) = 0 then
      raise exception '既有備份函式的加工欄位格式與預期不同。';
    end if;
    execute replace(v_export, v_export_fields, v_export_fields || $fields$, 'process_stage', r.process_stage$fields$);
  end if;

  if position($fields$v_item->>'process_stage'$fields$ in v_import) = 0 then
    if position('insert into public.production_records ' || v_import_fields in v_import) = 0
       or position(v_import_values in v_import) = 0 then
      raise exception '既有還原函式的加工欄位格式與預期不同。';
    end if;
    execute replace(
      replace(v_import, 'insert into public.production_records ' || v_import_fields,
        'insert into public.production_records (user_id, work_date, product_code, machine, hours, minutes, quantity, notes, process_stage)'),
      v_import_values, $fields$(v_item->>'quantity')::integer, btrim(coalesce(v_item->>'notes', '')), coalesce(nullif(btrim(v_item->>'process_stage'), ''), 'single'));$fields$);
  end if;
end;
$$;

commit;
