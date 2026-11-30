-- 在現有訂單管理及其他已啟用的完整備份／還原更新之後套用。
begin;

alter table public.production_options
  add column if not exists order_locked boolean not null default false
    constraint production_options_order_lock_check check (option_type = 'product' or not order_locked);

create or replace function public.set_production_order_locked(p_order_id uuid, p_locked boolean)
returns void language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
begin
  if p_locked is null then raise exception '請指定訂單鎖定狀態' using errcode = '22023'; end if;
  update public.production_options
    set order_locked = p_locked
    where id = p_order_id and user_id = v_user_id and option_type = 'product';
  if not found then raise exception '找不到要更新的訂單' using errcode = 'P0002'; end if;
end;
$$;

-- 保留既有備份與還原流程，讓機台資料及操作紀錄仍沿用原本的入口。
do $$
begin
  if to_regprocedure('public.update_production_order(text,text,integer,date)') is null then
    raise exception '請先套用 enable-production-orders.sql';
  end if;
  if to_regprocedure('private.admin_export_all_before_order_lock()') is null then
    alter function public.admin_export_all() set schema private;
    alter function private.admin_export_all() rename to admin_export_all_before_order_lock;
  end if;
  if to_regprocedure('private.admin_import_all_before_order_lock(jsonb)') is null then
    alter function public.admin_import_all(jsonb) set schema private;
    alter function private.admin_import_all(jsonb) rename to admin_import_all_before_order_lock;
  end if;
end;
$$;

create or replace function public.admin_export_all()
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_export jsonb := private.admin_export_all_before_order_lock();
  v_options jsonb;
begin
  if not coalesce((v_export->>'ok')::boolean, false) then return v_export; end if;
  select coalesce(jsonb_agg(
    case when o.id is null then entry.item else entry.item || jsonb_build_object('order_locked', o.order_locked) end
    order by entry.position
  ), '[]'::jsonb) into v_options
  from jsonb_array_elements(v_export#>'{data,production_options}') with ordinality as entry(item, position)
  left join public.production_options o on o.user_id = v_user_id and o.option_type = 'product'
    and entry.item->>'option_type' = 'product' and o.value = entry.item->>'value';
  return jsonb_set(v_export, '{data,production_options}', v_options);
end;
$$;

create or replace function public.admin_import_all(p_payload jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_result jsonb := private.admin_import_all_before_order_lock(p_payload);
begin
  if not coalesce((v_result->>'ok')::boolean, false) then return v_result; end if;
  -- 舊備份沒有鎖定欄位時，新還原的訂單沿用預設的未鎖定狀態。
  update public.production_options o set order_locked = true
  where o.user_id = v_user_id and o.option_type = 'product' and exists (
    select 1 from jsonb_to_recordset(p_payload->'production_options') as restored(option_type text, value text, order_locked boolean)
    where restored.option_type = 'product' and restored.order_locked and o.value = upper(btrim(restored.value))
  );
  return v_result;
end;
$$;

revoke all on function private.admin_export_all_before_order_lock(), private.admin_import_all_before_order_lock(jsonb)
  from public, anon, authenticated;
revoke all on function public.set_production_order_locked(uuid, boolean), public.admin_export_all(), public.admin_import_all(jsonb)
  from public, anon, authenticated;
grant execute on function public.set_production_order_locked(uuid, boolean), public.admin_export_all(), public.admin_import_all(jsonb)
  to authenticated;

commit;
