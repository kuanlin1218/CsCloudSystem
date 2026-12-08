-- 加工總覽的雲端派工。先完成單一使用者安全設定、機台管理與加工類型的既有 SQL。
begin;

-- 類型尚未設定時沿用最近紀錄；類型已有值但訂單為空時顯示「目前無派工」。
alter table public.production_options
  add column if not exists dispatch_order_id uuid references public.production_options(id) on delete set null,
  add column if not exists dispatch_stage text check (dispatch_stage in ('single', 'A'));

create index if not exists production_options_dispatch_order_idx
  on public.production_options (dispatch_order_id) where dispatch_order_id is not null;

create or replace function public.save_machine_dispatch(p_machine_id uuid, p_order_id uuid, p_stage text)
returns void language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
begin
  if p_order_id is not null then
    if p_stage is null or p_stage not in ('single', 'A') then
      raise exception '請選擇有效的加工類型';
    end if;
    perform 1 from public.production_options where id = p_order_id and user_id = v_user_id
      and option_type = 'product' and order_locked is distinct from true for share;
    if not found then raise exception '產品訂單已刪除或鎖定，請重新選擇'; end if;
  end if;
  update public.production_options
    set dispatch_order_id = p_order_id, dispatch_stage = case when p_order_id is null then 'single' else p_stage end
    where id = p_machine_id and user_id = v_user_id and option_type = 'machine' and machine_active is distinct from false;
  if not found then raise exception '機台目前無法使用'; end if;
end;
$$;

-- 編輯同產品、同機台的加工類型時，同一筆交易更新仍符合原設定的派工。
create or replace function private.sync_dispatch_stage_after_record_edit()
returns trigger language plpgsql security definer set search_path = ''
as $$
begin
  update public.production_options m set dispatch_stage = case when new.process_stage = 'A' then 'A' else 'single' end
    from public.production_options o
    where m.user_id = new.user_id and m.option_type = 'machine' and upper(m.value) = upper(new.machine)
      and m.dispatch_order_id = o.id and o.user_id = new.user_id and o.option_type = 'product'
      and upper(o.value) = upper(new.product_code)
      and m.dispatch_stage = case when old.process_stage = 'A' then 'A' else 'single' end;
  return null;
end;
$$;

drop trigger if exists sync_dispatch_stage_after_record_edit on public.production_records;
create trigger sync_dispatch_stage_after_record_edit after update of process_stage on public.production_records
  for each row when (old.process_stage is distinct from new.process_stage and new.process_stage is not null
    and old.machine = new.machine and old.product_code = new.product_code)
  execute function private.sync_dispatch_stage_after_record_edit();

-- 永久刪單時，把仍靠最近加工紀錄顯示該訂單的機台一併清空。
-- 已明確設定該訂單的機台由外鍵清空，其他訂單的派工保留。
create or replace function public.delete_production_product_data(p_product_code text)
returns integer language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_product_code text := upper(btrim(coalesce(p_product_code, '')));
  v_machines uuid[];
  v_deleted_count integer;
begin
  if v_product_code = '' then raise exception '產品編號不能空白'; end if;
  perform 1 from public.production_options where user_id = v_user_id and option_type = 'product'
    and upper(value) = v_product_code for update;
  select array_agg(m.id) into v_machines from public.production_options m
    where m.user_id = v_user_id and m.option_type = 'machine' and m.dispatch_stage is null
      and v_product_code = (
        select upper(r.product_code) from public.production_records r
        where r.user_id = v_user_id and upper(r.machine) = upper(m.value)
        order by r.work_date desc, r.created_at desc, r.id desc limit 1
      );
  delete from public.production_records where user_id = v_user_id and upper(product_code) = v_product_code;
  get diagnostics v_deleted_count = row_count;
  update public.production_options set dispatch_stage = 'single'
    where id = any(v_machines) and user_id = v_user_id and dispatch_stage is null;
  delete from public.production_options where user_id = v_user_id and option_type = 'product' and upper(value) = v_product_code;
  return v_deleted_count;
end;
$$;

-- Excel 備份以產品編號還原關聯，因為完整還原會重建訂單 ID。
do $$
begin
  if to_regprocedure('private.admin_export_all_before_dispatch()') is null then
    alter function public.admin_export_all() set schema private;
    alter function private.admin_export_all() rename to admin_export_all_before_dispatch;
  end if;
  if to_regprocedure('private.admin_import_all_before_dispatch(jsonb)') is null then
    alter function public.admin_import_all(jsonb) set schema private;
    alter function private.admin_import_all(jsonb) rename to admin_import_all_before_dispatch;
  end if;
end;
$$;

create or replace function public.admin_export_all()
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_result jsonb := private.admin_export_all_before_dispatch();
  v_options jsonb;
begin
  select coalesce(jsonb_agg(item.value ||
    case when m.dispatch_stage is not null then jsonb_build_object(
      'dispatch_product_code', o.value, 'dispatch_stage', case when o.id is null then 'single' else m.dispatch_stage end
    ) else '{}'::jsonb end order by item.position), '[]'::jsonb)
    into v_options
    from jsonb_array_elements(v_result #> '{data,production_options}') with ordinality as item(value, position)
    left join public.production_options m on item.value->>'option_type' = 'machine'
      and m.user_id = v_user_id and m.option_type = 'machine' and m.value = item.value->>'value'
    left join public.production_options o on o.id = m.dispatch_order_id and o.user_id = v_user_id and o.option_type = 'product';
  return jsonb_set(v_result, '{data,production_options}', v_options);
end;
$$;

create or replace function public.admin_import_all(p_payload jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_result jsonb := private.admin_import_all_before_dispatch(p_payload);
  v_item jsonb;
  v_product text;
  v_order_id uuid;
  v_stage text;
begin
  for v_item in select value from jsonb_array_elements(p_payload->'production_options')
    where value->>'option_type' = 'machine'
      and (value->>'dispatch_stage' is not null or value->>'dispatch_product_code' is not null)
  loop
    v_stage := v_item->>'dispatch_stage';
    v_product := nullif(upper(btrim(v_item->>'dispatch_product_code')), '');
    if v_stage is null or v_stage not in ('single', 'A') then raise exception '派工類型不正確'; end if;
    v_order_id := null;
    if v_product is not null then
      select id into v_order_id from public.production_options where user_id = v_user_id and option_type = 'product'
        and upper(value) = v_product;
      if not found then raise exception '派工找不到對應產品訂單'; end if;
    end if;
    update public.production_options set dispatch_order_id = v_order_id,
      dispatch_stage = case when v_order_id is null then 'single' else v_stage end
      where user_id = v_user_id and option_type = 'machine' and upper(value) = upper(btrim(v_item->>'value'));
    if not found then raise exception '派工找不到對應機台'; end if;
  end loop;
  return v_result;
end;
$$;

revoke all on function private.sync_dispatch_stage_after_record_edit(),
  private.admin_export_all_before_dispatch(), private.admin_import_all_before_dispatch(jsonb),
  public.delete_production_product_data(text), public.save_machine_dispatch(uuid, uuid, text),
  public.admin_export_all(), public.admin_import_all(jsonb) from public, anon, authenticated;
grant execute on function public.save_machine_dispatch(uuid, uuid, text),
  public.admin_export_all(), public.admin_import_all(jsonb) to authenticated;

commit;
