-- 在 enable-tool-changes.sql 之後套用，新增換刀歷史的單筆編輯及刪除。
begin;

create or replace function public.update_tool_change(p_id uuid, p_change jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_record public.tool_change_records;
  v_position public.tool_positions;
  v_change public.tool_change_records := jsonb_populate_record(null::public.tool_change_records, p_change);
begin
  select * into v_record from public.tool_change_records
    where id = p_id and user_id = v_user_id for update;
  if not found then raise exception '換刀紀錄已不存在，請重新載入' using errcode = 'P0002'; end if;

  v_change.tool_number := upper(btrim(v_change.tool_number));
  if v_change.tool_number is distinct from v_record.tool_number then
    select * into v_position from public.tool_positions
      where user_id = v_user_id and product_code = v_record.product_code and machine = v_record.machine
        and tool_number = v_change.tool_number for share;
    if not found then raise exception '找不到這個刀位，請重新載入' using errcode = 'P0002'; end if;
    v_record.insert_spec := v_position.insert_spec;
    v_record.holder_spec := v_position.holder_spec;
  end if;

  if v_change.changed_on + v_change.changed_time > date_trunc('minute', now() at time zone 'Asia/Taipei') then
    raise exception '換刀時間不能晚於現在' using errcode = '22023';
  end if;

  update public.tool_change_records
    set tool_number = v_change.tool_number, insert_spec = v_record.insert_spec, holder_spec = v_record.holder_spec,
      changed_on = v_change.changed_on, changed_time = v_change.changed_time, piece_count = v_change.piece_count,
      change_action = v_change.change_action, reason = v_change.reason, notes = btrim(coalesce(v_change.notes, ''))
    where id = p_id and user_id = v_user_id returning * into v_record;
  return to_jsonb(v_record) - 'user_id';
end;
$$;

create or replace function public.delete_tool_change(p_id uuid)
returns void language plpgsql security definer set search_path = ''
as $$
declare v_user_id uuid := private.require_app_user();
begin
  delete from public.tool_change_records where id = p_id and user_id = v_user_id;
end;
$$;

revoke all on function public.update_tool_change(uuid, jsonb), public.delete_tool_change(uuid) from public, anon, authenticated;
grant execute on function public.update_tool_change(uuid, jsonb), public.delete_tool_change(uuid) to authenticated;

commit;
