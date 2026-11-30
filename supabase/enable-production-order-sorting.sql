-- 在訂單管理及已啟用的完整備份／還原更新之後套用。
begin;

alter table public.production_options
  add column if not exists order_position integer
    constraint production_options_order_position_check
    check (order_position is null or (option_type = 'product' and order_position > 0));

create or replace function public.save_production_order_sequence(p_order_ids uuid[])
returns void language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_current_ids uuid[];
  v_requested_ids uuid[];
begin
  -- 按固定順序鎖定現有訂單，讓同時送出的排序逐筆完成。
  perform 1 from public.production_options
    where user_id = v_user_id and option_type = 'product' order by id for update;
  select array_agg(id order by id) into v_current_ids
    from public.production_options where user_id = v_user_id and option_type = 'product';
  select array_agg(id order by id) into v_requested_ids from unnest(p_order_ids) as requested(id);
  if v_current_ids is distinct from v_requested_ids then
    raise exception '訂單清單已變更，請重新開啟後再排序' using errcode = '22023';
  end if;

  update public.production_options o set order_position = requested.sort_position::integer
    from unnest(p_order_ids) with ordinality as requested(id, sort_position)
    where o.user_id = v_user_id and o.option_type = 'product' and o.id = requested.id
      and o.order_position is distinct from requested.sort_position::integer;
end;
$$;

do $$
begin
  if to_regprocedure('public.update_production_order(text,text,integer,date)') is null then
    raise exception '請先套用 enable-production-orders.sql';
  end if;
  if to_regprocedure('private.admin_export_all_before_order_sorting()') is null then
    alter function public.admin_export_all() set schema private;
    alter function private.admin_export_all() rename to admin_export_all_before_order_sorting;
  end if;
  if to_regprocedure('private.admin_import_all_before_order_sorting(jsonb)') is null then
    alter function public.admin_import_all(jsonb) set schema private;
    alter function private.admin_import_all(jsonb) rename to admin_import_all_before_order_sorting;
  end if;
end;
$$;

create or replace function public.admin_export_all()
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_export jsonb := private.admin_export_all_before_order_sorting();
  v_options jsonb;
begin
  if not coalesce((v_export->>'ok')::boolean, false) then return v_export; end if;
  -- 有自訂排序時也保存後來新增的訂單在清單末端的順序。
  with orders as (
    select value,
      row_number() over (order by order_position nulls last, created_at, value) as sort_position,
      count(order_position) over () as ranked_count
    from public.production_options where user_id = v_user_id and option_type = 'product'
  )
  select coalesce(jsonb_agg(
    case when o.ranked_count > 0 then entry.item || jsonb_build_object('order_position', o.sort_position) else entry.item end
    order by entry.entry_number
  ), '[]'::jsonb) into v_options
  from jsonb_array_elements(v_export#>'{data,production_options}') with ordinality as entry(item, entry_number)
  left join orders o on entry.item->>'option_type' = 'product' and o.value = entry.item->>'value';
  return jsonb_set(v_export, '{data,production_options}', v_options);
end;
$$;

create or replace function public.admin_import_all(p_payload jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_result jsonb := private.admin_import_all_before_order_sorting(p_payload);
begin
  if not coalesce((v_result->>'ok')::boolean, false) then return v_result; end if;
  update public.production_options o set order_position = restored.order_position
    from jsonb_to_recordset(p_payload->'production_options') as restored(option_type text, value text, order_position integer)
    where o.user_id = v_user_id and o.option_type = 'product' and restored.option_type = 'product'
      and o.value = upper(btrim(restored.value)) and restored.order_position is not null;
  return v_result;
end;
$$;

revoke all on function private.admin_export_all_before_order_sorting(), private.admin_import_all_before_order_sorting(jsonb)
  from public, anon, authenticated;
revoke all on function public.save_production_order_sequence(uuid[]), public.admin_export_all(), public.admin_import_all(jsonb)
  from public, anon, authenticated;
grant execute on function public.save_production_order_sequence(uuid[]), public.admin_export_all(), public.admin_import_all(jsonb)
  to authenticated;

commit;
