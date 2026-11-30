-- 在 enable-tool-changes.sql 及已使用的完整備份／還原更新之後套用。
begin;

create table if not exists public.tool_change_products (
  user_id uuid not null,
  product_code text not null check (product_code <> '' and product_code = upper(btrim(product_code))),
  primary key (user_id, product_code)
);

alter table public.tool_change_products enable row level security;
alter table public.tool_change_products add column if not exists is_deleted boolean not null default false;
revoke all on table public.tool_change_products from public, anon, authenticated;

create or replace function public.read_tool_changes()
returns jsonb language plpgsql stable security definer set search_path = ''
as $$
declare v_user_id uuid := private.require_app_user();
begin
  return jsonb_build_object(
    'positions', coalesce((select jsonb_agg(to_jsonb(p) - 'user_id' order by p.product_code, p.machine, p.tool_number)
      from public.tool_positions p where p.user_id = v_user_id), '[]'::jsonb),
    'records', coalesce((select jsonb_agg(to_jsonb(r) - 'user_id' order by r.changed_on desc, r.changed_time desc, r.id)
      from public.tool_change_records r where r.user_id = v_user_id), '[]'::jsonb),
    'product_codes', coalesce((select jsonb_agg(p.product_code order by p.product_code)
      from public.tool_change_products p where p.user_id = v_user_id and not p.is_deleted), '[]'::jsonb),
    'deleted_product_codes', coalesce((select jsonb_agg(p.product_code order by p.product_code)
      from public.tool_change_products p where p.user_id = v_user_id and p.is_deleted), '[]'::jsonb)
  );
end;
$$;

create or replace function public.create_tool_change_product(p_code text)
returns text language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_code text := upper(btrim(p_code));
begin
  if coalesce(v_code, '') = '' then raise exception '請輸入產品編號' using errcode = '22023'; end if;
  perform pg_advisory_xact_lock(hashtextextended(jsonb_build_array(v_user_id, v_code)::text, 0));
  insert into public.tool_change_products as p (user_id, product_code) values (v_user_id, v_code)
    on conflict (user_id, product_code) do update set is_deleted = false where p.is_deleted;
  if not found then raise exception '這個產品編號已存在' using errcode = '23505'; end if;
  return v_code;
end;
$$;

create or replace function public.delete_tool_change_product(p_code text)
returns void language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_code text := upper(btrim(p_code));
begin
  if coalesce(v_code, '') = '' then raise exception '請輸入產品編號' using errcode = '22023'; end if;
  perform pg_advisory_xact_lock(hashtextextended(jsonb_build_array(v_user_id, v_code)::text, 0));
  -- 舊換刀卡可能只有刀位或紀錄，仍需記住這個產品已從選單移除。
  insert into public.tool_change_products as p (user_id, product_code, is_deleted) values (v_user_id, v_code, true)
    on conflict (user_id, product_code) do update set is_deleted = true where not p.is_deleted;
end;
$$;

-- 新版確認視窗會說明歷史永久刪除，舊版仍使用原本只移除產品選項的 RPC。
create or replace function public.delete_tool_change_product_with_history(p_code text)
returns void language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_code text := upper(btrim(p_code));
begin
  perform public.delete_tool_change_product(v_code);
  delete from public.tool_change_records where user_id = v_user_id and product_code = v_code;
end;
$$;

do $$
begin
  if to_regprocedure('private.save_tool_change_before_product_archive(uuid,jsonb,jsonb)') is null then
    alter function public.save_tool_change(uuid, jsonb, jsonb) set schema private;
    alter function private.save_tool_change(uuid, jsonb, jsonb) rename to save_tool_change_before_product_archive;
  end if;
  if to_regprocedure('private.admin_export_all_before_tool_change_products()') is null then
    alter function public.admin_export_all() set schema private;
    alter function private.admin_export_all() rename to admin_export_all_before_tool_change_products;
  end if;
  if to_regprocedure('private.admin_import_all_before_tool_change_products(jsonb)') is null then
    alter function public.admin_import_all(jsonb) set schema private;
    alter function private.admin_import_all(jsonb) rename to admin_import_all_before_tool_change_products;
  end if;
  if to_regprocedure('private.record_operation_log()') is not null then
    drop trigger if exists record_operation_log on public.tool_change_products;
    create trigger record_operation_log after insert or update or delete on public.tool_change_products
      for each row execute function private.record_operation_log();
  end if;
end;
$$;

create or replace function public.save_tool_change(p_id uuid, p_position jsonb, p_change jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_code text := upper(btrim(p_position->>'product_code'));
begin
  -- 舊分頁的送出與刪除使用同一產品鎖，避免刪除完成後再從舊分頁補入紀錄。
  perform pg_advisory_xact_lock(hashtextextended(jsonb_build_array(v_user_id, v_code)::text, 0));
  if exists (select 1 from public.tool_change_products where user_id = v_user_id and product_code = v_code and is_deleted) then
    raise exception '這個換刀產品編號已刪除，請重新載入' using errcode = '22023';
  end if;
  return private.save_tool_change_before_product_archive(p_id, p_position, p_change);
end;
$$;

create or replace function public.admin_export_all()
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_export jsonb := private.admin_export_all_before_tool_change_products();
  v_products jsonb;
  v_deleted jsonb;
begin
  if not coalesce((v_export->>'ok')::boolean, false) then return v_export; end if;
  select coalesce(jsonb_agg(product_code order by product_code) filter (where not is_deleted), '[]'::jsonb),
    coalesce(jsonb_agg(product_code order by product_code) filter (where is_deleted), '[]'::jsonb)
    into v_products, v_deleted from public.tool_change_products where user_id = v_user_id;
  return jsonb_set(v_export, '{data}', (v_export->'data') || jsonb_build_object(
    'tool_change_product_codes', v_products, 'deleted_tool_change_product_codes', v_deleted));
end;
$$;

create or replace function public.admin_import_all(p_payload jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_products jsonb := p_payload->'tool_change_product_codes';
  v_deleted jsonb := p_payload->'deleted_tool_change_product_codes';
  v_list jsonb;
  v_result jsonb;
begin
  foreach v_list in array array[v_products, v_deleted] loop
    if v_list is null then continue; end if;
    if jsonb_typeof(v_list) is distinct from 'array' then
      raise exception '換刀產品編號必須是清單' using errcode = '22023';
    end if;
    if exists (select 1 from jsonb_array_elements(v_list) as item(code)
        where jsonb_typeof(item.code) <> 'string' or btrim(item.code #>> '{}') = '') then
      raise exception '換刀產品編號格式不正確' using errcode = '22023';
    end if;
  end loop;

  v_result := private.admin_import_all_before_tool_change_products(p_payload);
  if not coalesce((v_result->>'ok')::boolean, false) or (v_products is null and v_deleted is null) then return v_result; end if;

  if v_products is not null then
    delete from public.tool_change_products where user_id = v_user_id and not is_deleted;
  end if;
  if v_deleted is not null then
    delete from public.tool_change_products where user_id = v_user_id and is_deleted;
  end if;
  insert into public.tool_change_products (user_id, product_code, is_deleted)
    select v_user_id, product_code, bool_or(is_deleted)
    from (
      select upper(btrim(code)) as product_code, false as is_deleted
      from jsonb_array_elements_text(v_products) as item(code)
      union all
      select upper(btrim(code)), true from jsonb_array_elements_text(v_deleted) as item(code)
    ) restored
    group by product_code
    on conflict (user_id, product_code) do update set is_deleted = true where excluded.is_deleted;
  return jsonb_set(v_result, '{counts,tool_change_product_codes}', to_jsonb((
    select count(*) from public.tool_change_products where user_id = v_user_id and not is_deleted
  )));
end;
$$;

revoke all on function private.admin_export_all_before_tool_change_products(), private.admin_import_all_before_tool_change_products(jsonb)
  from public, anon, authenticated;
revoke all on function private.save_tool_change_before_product_archive(uuid, jsonb, jsonb) from public, anon, authenticated;
revoke all on function public.read_tool_changes(), public.create_tool_change_product(text), public.delete_tool_change_product(text),
  public.delete_tool_change_product_with_history(text), public.save_tool_change(uuid, jsonb, jsonb),
  public.admin_export_all(), public.admin_import_all(jsonb) from public, anon, authenticated;
grant execute on function public.read_tool_changes(), public.create_tool_change_product(text), public.delete_tool_change_product(text),
  public.delete_tool_change_product_with_history(text), public.save_tool_change(uuid, jsonb, jsonb),
  public.admin_export_all(), public.admin_import_all(jsonb) to authenticated;

commit;
