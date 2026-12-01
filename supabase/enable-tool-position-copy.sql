-- 在換刀產品編號與刀位預設壽命 SQL 之後套用。
begin;

create or replace function public.copy_tool_positions(
  p_product text, p_source_machine text, p_target_machine text, p_overwrite boolean default false
)
returns jsonb language plpgsql security definer set search_path = ''
as $copy_positions$
declare
  v_user_id uuid := private.require_app_user();
  v_product text := upper(btrim(coalesce(p_product, '')));
  v_source text := upper(btrim(coalesce(p_source_machine, '')));
  v_target text := upper(btrim(coalesce(p_target_machine, '')));
  v_source_count integer;
  v_changed integer;
  v_positions jsonb;
begin
  if v_product = '' or v_source = '' or v_target = '' or v_source = v_target then
    raise exception '請選擇不同的來源與目的機台' using errcode = '22023';
  end if;

  -- 與產品刪除使用同一把鎖，避免舊畫面在產品刪除後寫入配置。
  perform pg_advisory_xact_lock(hashtextextended(jsonb_build_array(v_user_id, v_product)::text, 0));
  if exists (
    select 1 from public.tool_change_products
    where user_id = v_user_id and product_code = v_product and is_deleted
  ) then
    raise exception '這個換刀產品編號已刪除，請重新載入' using errcode = '22023';
  end if;
  perform 1 from public.production_options
    where user_id = v_user_id and option_type = 'machine' and upper(btrim(value)) = v_target for key share;
  if not found then raise exception '找不到目的機台' using errcode = 'P0002'; end if;

  with source as materialized (
    select p.tool_number, p.insert_spec, p.holder_spec, p.default_life
    from public.tool_positions p
    where p.user_id = v_user_id and p.product_code = v_product and p.machine = v_source
  ), changed as (
    insert into public.tool_positions as target
      (user_id, product_code, machine, tool_number, insert_spec, holder_spec, default_life)
    select v_user_id, v_product, v_target, tool_number, insert_spec, holder_spec, default_life
    from source order by tool_number
    on conflict (user_id, product_code, machine, tool_number) do update
      set insert_spec = excluded.insert_spec, holder_spec = excluded.holder_spec, default_life = excluded.default_life
      where p_overwrite
        and (target.insert_spec, target.holder_spec, target.default_life)
          is distinct from (excluded.insert_spec, excluded.holder_spec, excluded.default_life)
    returning 1
  )
  select (select count(*) from source), (select count(*) from changed) into v_source_count, v_changed;
  if v_source_count = 0 then
    raise exception '來源機台沒有這個產品的刀具配置' using errcode = 'P0002';
  end if;

  select coalesce(jsonb_agg(to_jsonb(p) - 'user_id' order by p.tool_number), '[]'::jsonb)
    into v_positions from public.tool_positions p
    where p.user_id = v_user_id and p.product_code = v_product and p.machine = v_target;
  return jsonb_build_object('positions', v_positions, 'changed', v_changed);
end;
$copy_positions$;

revoke all on function public.copy_tool_positions(text, text, text, boolean) from public, anon, authenticated;
grant execute on function public.copy_tool_positions(text, text, text, boolean) to authenticated;

commit;
