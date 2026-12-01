-- 在 enable-tool-changes.sql 之後套用，新增刀位清單的單筆刪除。
begin;

create or replace function public.delete_tool_position(p_position jsonb)
returns void language plpgsql security definer set search_path = ''
as $delete_position$
declare
  v_user_id uuid := private.require_app_user();
  v_product text := upper(btrim(p_position->>'product_code'));
  v_machine text := upper(btrim(p_position->>'machine'));
  v_tool text := upper(btrim(p_position->>'tool_number'));
  v_position jsonb;
begin
  select to_jsonb(p) into v_position
    from public.tool_positions p
    where p.user_id = v_user_id and p.product_code = v_product and p.machine = v_machine
      and p.tool_number = v_tool
    for update;
  if not found then return; end if;

  -- 舊畫面仍開著時，避免刪除其他分頁已更新的配置。
  if (v_position->>'insert_spec') is distinct from btrim(p_position->>'insert_spec')
    or (v_position->>'holder_spec') is distinct from btrim(p_position->>'holder_spec')
    or (p_position ? 'default_life'
      and coalesce(v_position->'default_life', 'null'::jsonb) is distinct from (p_position->'default_life')) then
    raise exception '刀位設定已變更，請重新載入後再操作' using errcode = '22023';
  end if;

  delete from public.tool_positions p
    where p.user_id = v_user_id and p.product_code = v_product and p.machine = v_machine
      and p.tool_number = v_tool;
end;
$delete_position$;

revoke all on function public.delete_tool_position(jsonb) from public, anon, authenticated;
grant execute on function public.delete_tool_position(jsonb) to authenticated;

commit;
