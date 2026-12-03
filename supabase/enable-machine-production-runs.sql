-- 機台報工圖塊。先執行 enable-production-stages.sql，再套用此檔。
begin;

alter table public.production_options
  add column if not exists active_production_run_id uuid,
  add column if not exists active_production_order_id uuid references public.production_options(id) on delete set null,
  add column if not exists active_production_stage text check (active_production_stage in ('single', 'A', 'B'));
alter table public.production_records add column if not exists production_run_id uuid;

create unique index if not exists production_active_run_id_idx
  on public.production_options (active_production_run_id) where active_production_run_id is not null;
create index if not exists production_records_run_date_idx
  on public.production_records (production_run_id, work_date, created_at desc) where production_run_id is not null;

grant update (production_run_id) on public.production_records to authenticated;

create or replace function public.start_machine_production_run(p_machine_id uuid, p_order_id uuid, p_stage text)
returns void language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
begin
  if p_stage is null or p_stage not in ('single', 'A', 'B') then
    raise exception '請選擇有效的加工工程';
  end if;
  perform 1 from public.production_options
    where id = p_machine_id and user_id = v_user_id and option_type = 'machine' and machine_active is distinct from false for update;
  if not found then raise exception '機台目前無法使用'; end if;
  perform 1 from public.production_options
    where id = p_order_id and user_id = v_user_id and option_type = 'product' and order_locked is distinct from true for share;
  if not found then raise exception '產品訂單目前無法登記'; end if;

  update public.production_options
    set active_production_run_id = gen_random_uuid(), active_production_order_id = p_order_id, active_production_stage = p_stage
    where id = p_machine_id and user_id = v_user_id;
end;
$$;

create or replace function public.save_machine_production_report(
  p_machine_id uuid, p_input jsonb, p_completed boolean default false, p_expected jsonb default null
)
returns void language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_machine public.production_options;
  v_order public.production_options;
  v_input public.production_records := jsonb_populate_record(null::public.production_records, p_input);
  v_expected public.production_records := jsonb_populate_record(null::public.production_records, p_expected);
begin
  select * into v_machine from public.production_options
    where id = p_machine_id and user_id = v_user_id and option_type = 'machine' and machine_active is distinct from false for share;
  if not found or v_input.production_run_id is null or v_machine.active_production_run_id is distinct from v_input.production_run_id
    or v_machine.value is distinct from v_input.machine or v_machine.active_production_stage is distinct from v_input.process_stage then
    raise exception '機台設定已變更，請重新開啟圖塊';
  end if;
  select * into v_order from public.production_options
    where id = v_machine.active_production_order_id and user_id = v_user_id and option_type = 'product' and order_locked is distinct from true for update;
  if not found or v_order.value is distinct from v_input.product_code then
    raise exception '產品訂單已變更或鎖定，請重新開啟圖塊';
  end if;
  if v_input.work_date is null or coalesce(v_input.hours, -1) < 0 or coalesce(v_input.minutes, -1) not between 0 and 59
    or v_input.hours::bigint * 60 + v_input.minutes not between 1 and 2147483647
    or coalesce(v_input.quantity, 0) <= 0
    or (p_completed and v_input.work_date > (now() at time zone 'Asia/Taipei')::date) then
    raise exception '日期、工時、數量或完工日期不正確';
  end if;

  if p_expected is null then
    insert into public.production_records (user_id, work_date, product_code, machine, hours, minutes, quantity, notes, process_stage, production_run_id)
      values (v_user_id, v_input.work_date, v_order.value, v_machine.value, v_input.hours, v_input.minutes,
        v_input.quantity, btrim(coalesce(v_input.notes, '')), v_input.process_stage, v_input.production_run_id);
  else
    update public.production_records r
      set hours = v_input.hours, minutes = v_input.minutes, quantity = v_input.quantity, notes = btrim(coalesce(v_input.notes, ''))
      where r.user_id = v_user_id and r.id = v_expected.id
        and r.production_run_id = v_input.production_run_id and r.production_run_id = v_expected.production_run_id
        and r.work_date = v_input.work_date and r.work_date = v_expected.work_date
        and r.product_code = v_order.value and r.machine = v_machine.value and r.process_stage = v_input.process_stage
        and r.hours = v_expected.hours and r.minutes = v_expected.minutes
        and r.quantity = v_expected.quantity and r.notes is not distinct from v_expected.notes;
    if not found then raise exception '原登記已變更或刪除，請重新送出'; end if;
  end if;
  if p_completed then
    update public.production_options set completed_on = v_input.work_date where id = v_order.id and user_id = v_user_id;
  end if;
end;
$$;

-- 保留目前各模組的備份流程，僅延伸基底的加工紀錄欄位與最外層的機台設定。
do $$
declare
  v_export text := pg_get_functiondef(to_regprocedure('private.admin_export_all_before_orders()'));
  v_import text := pg_get_functiondef(to_regprocedure('private.admin_import_all_before_orders(jsonb)'));
  v_insert text := 'insert into public.production_records (user_id, work_date, product_code, machine, hours, minutes, quantity, notes, process_stage)';
  v_stage text := $src$coalesce(nullif(btrim(v_item->>'process_stage'), ''), 'single'));$src$;
begin
  if v_export is null or v_import is null
    or position($src$'process_stage', r.process_stage$src$ in v_export) = 0
    or position($src$v_item->>'process_stage'$src$ in v_import) = 0 then
    raise exception '請先確認 enable-production-stages.sql 已套用';
  end if;
  if position($src$'production_run_id', r.production_run_id$src$ in v_export) = 0 then
    execute replace(v_export, $src$'process_stage', r.process_stage$src$,
      $src$'process_stage', r.process_stage, 'production_run_id', r.production_run_id$src$);
  end if;
  if position($src$v_item->>'production_run_id'$src$ in v_import) = 0 then
    if position(v_insert in v_import) = 0 or position(v_stage in v_import) = 0 then
      raise exception '既有還原函式的加工欄位格式與預期不同';
    end if;
    execute replace(replace(v_import, v_insert, left(v_insert, -1) || ', production_run_id)'),
      v_stage, $src$coalesce(nullif(btrim(v_item->>'process_stage'), ''), 'single'), nullif(v_item->>'production_run_id', '')::uuid);$src$);
  end if;
  if to_regprocedure('private.admin_export_all_before_machine_runs()') is null then
    alter function public.admin_export_all() set schema private;
    alter function private.admin_export_all() rename to admin_export_all_before_machine_runs;
  end if;
  if to_regprocedure('private.admin_import_all_before_machine_runs(jsonb)') is null then
    alter function public.admin_import_all(jsonb) set schema private;
    alter function private.admin_import_all(jsonb) rename to admin_import_all_before_machine_runs;
  end if;
end;
$$;

create or replace function public.admin_export_all()
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_result jsonb := private.admin_export_all_before_machine_runs();
  v_options jsonb;
begin
  select coalesce(jsonb_agg(item.value ||
    case when o.id is not null and m.active_production_run_id is not null and m.active_production_stage is not null then jsonb_build_object(
      'active_production_run_id', m.active_production_run_id, 'active_production_product_code', o.value, 'active_production_stage', m.active_production_stage
    ) else '{}'::jsonb end order by item.position), '[]'::jsonb)
    into v_options
    from jsonb_array_elements(v_result #> '{data,production_options}') with ordinality as item(value, position)
    left join public.production_options m on item.value->>'option_type' = 'machine'
      and m.user_id = v_user_id and m.option_type = 'machine' and m.value = item.value->>'value'
    left join public.production_options o on o.id = m.active_production_order_id and o.user_id = v_user_id and o.option_type = 'product';
  return jsonb_set(v_result, '{data,production_options}', v_options);
end;
$$;

create or replace function public.admin_import_all(p_payload jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_result jsonb := private.admin_import_all_before_machine_runs(p_payload);
  v_item jsonb;
  v_order_id uuid;
  v_stage text;
begin
  for v_item in select value from jsonb_array_elements(p_payload->'production_options')
    where value->>'option_type' = 'machine' and nullif(value->>'active_production_run_id', '') is not null
  loop
    v_stage := v_item->>'active_production_stage';
    select id into v_order_id from public.production_options where user_id = v_user_id and option_type = 'product'
      and value = upper(btrim(v_item->>'active_production_product_code'));
    if not found or v_stage is null or v_stage not in ('single', 'A', 'B') then raise exception '機台加工設定的產品或工程不正確'; end if;
    update public.production_options
      set active_production_run_id = (v_item->>'active_production_run_id')::uuid, active_production_order_id = v_order_id, active_production_stage = v_stage
      where user_id = v_user_id and option_type = 'machine' and value = upper(btrim(v_item->>'value'));
    if not found then raise exception '機台加工設定找不到對應機台'; end if;
  end loop;
  return v_result;
end;
$$;

revoke all on function private.admin_export_all_before_machine_runs(), private.admin_import_all_before_machine_runs(jsonb)
  from public, anon, authenticated;
revoke all on function public.start_machine_production_run(uuid, uuid, text),
  public.save_machine_production_report(uuid, jsonb, boolean, jsonb), public.admin_export_all(), public.admin_import_all(jsonb) from public, anon, authenticated;
grant execute on function public.start_machine_production_run(uuid, uuid, text),
  public.save_machine_production_report(uuid, jsonb, boolean, jsonb), public.admin_export_all(), public.admin_import_all(jsonb) to authenticated;

commit;
