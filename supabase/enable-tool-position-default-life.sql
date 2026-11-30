-- 在換刀資料表與所有完整備份／還原更新之後套用。
begin;

alter table public.tool_positions
  add column if not exists default_life integer check (default_life > 0);

create or replace function public.save_tool_position_with_default_life(p_position jsonb, p_editing boolean)
returns jsonb language plpgsql security definer set search_path = ''
as $position$
declare
  v_user_id uuid := private.require_app_user();
  v_position public.tool_positions := jsonb_populate_record(null::public.tool_positions, p_position);
begin
  v_position.machine := upper(btrim(v_position.machine));
  perform 1 from public.production_options
    where user_id = v_user_id and option_type = 'machine' and upper(btrim(value)) = v_position.machine for key share;
  if not found then raise exception '找不到這台機台' using errcode = 'P0002'; end if;

  if p_editing then
    update public.tool_positions p
      set insert_spec = btrim(v_position.insert_spec), holder_spec = btrim(v_position.holder_spec),
        default_life = v_position.default_life
      where p.user_id = v_user_id and p.product_code = upper(btrim(v_position.product_code))
        and p.machine = v_position.machine and p.tool_number = upper(btrim(v_position.tool_number))
      returning * into v_position;
    if not found then raise exception '刀位已不存在，請重新載入' using errcode = 'P0002'; end if;
  else
    insert into public.tool_positions (user_id, product_code, machine, tool_number, insert_spec, holder_spec, default_life)
      values (v_user_id, upper(btrim(v_position.product_code)), v_position.machine, upper(btrim(v_position.tool_number)),
        btrim(v_position.insert_spec), btrim(v_position.holder_spec), v_position.default_life)
      returning * into v_position;
  end if;
  return to_jsonb(v_position) - 'user_id';
end;
$position$;

-- 新版備份以此檢查還原支援，避免舊版只還原規格而略過預設壽命。
create or replace function public.check_tool_position_default_life()
returns boolean language sql stable security definer set search_path = ''
as $check$
  select private.require_app_user() is not null;
$check$;

do $migration$
begin
  if to_regprocedure('private.admin_import_all_before_tool_position_default_life(jsonb)') is null then
    alter function public.admin_import_all(jsonb) set schema private;
    alter function private.admin_import_all(jsonb) rename to admin_import_all_before_tool_position_default_life;
  end if;
end;
$migration$;

create or replace function public.admin_import_all(p_payload jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $restore$
declare
  v_user_id uuid := private.require_app_user();
  v_previous jsonb;
  v_result jsonb;
begin
  if p_payload ? 'tool_positions' then
    select jsonb_object_agg(jsonb_build_array(product_code, machine, tool_number)::text, default_life)
      into v_previous from public.tool_positions where user_id = v_user_id and default_life is not null;
  end if;

  v_result := private.admin_import_all_before_tool_position_default_life(p_payload);
  if coalesce((v_result->>'ok')::boolean, false) and p_payload ? 'tool_positions' then
    -- 舊備份無此欄位時，保留相同產品、機台及刀號的既有設定；新版空白則清除。
    update public.tool_positions p
      set default_life = case when source.item ? 'default_life' then restored.default_life
        else (v_previous->>(jsonb_build_array(p.product_code, p.machine, p.tool_number)::text))::integer end
      from jsonb_array_elements(p_payload->'tool_positions') as source(item)
      cross join lateral jsonb_populate_record(null::public.tool_positions, source.item) as restored
      where p.user_id = v_user_id and p.product_code = upper(btrim(restored.product_code))
        and p.machine = upper(btrim(restored.machine)) and p.tool_number = upper(btrim(restored.tool_number))
        and (restored.default_life is not null or (not (source.item ? 'default_life')
          and v_previous ? (jsonb_build_array(p.product_code, p.machine, p.tool_number)::text)));
  end if;
  return v_result;
end;
$restore$;

revoke all on function private.admin_import_all_before_tool_position_default_life(jsonb) from public, anon, authenticated;
revoke all on function public.save_tool_position_with_default_life(jsonb, boolean), public.check_tool_position_default_life(), public.admin_import_all(jsonb)
  from public, anon, authenticated;
grant execute on function public.save_tool_position_with_default_life(jsonb, boolean), public.check_tool_position_default_life(), public.admin_import_all(jsonb)
  to authenticated;

commit;
