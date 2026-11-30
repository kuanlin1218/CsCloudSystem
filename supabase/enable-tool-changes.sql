-- 在單一管理員及最後一支已使用的完整備份／還原 SQL 之後套用。
begin;

create table if not exists public.tool_positions (
  user_id uuid not null,
  product_code text not null check (product_code <> '' and product_code = upper(btrim(product_code))),
  machine text not null check (machine <> '' and machine = upper(btrim(machine))),
  tool_number text not null check (tool_number <> '' and tool_number = upper(btrim(tool_number))),
  insert_spec text not null check (btrim(insert_spec) <> ''),
  holder_spec text not null check (btrim(holder_spec) <> ''),
  primary key (user_id, product_code, machine, tool_number)
);

create table if not exists public.tool_change_records (
  id uuid primary key default gen_random_uuid(),
  user_id uuid not null,
  product_code text not null check (product_code <> '' and product_code = upper(btrim(product_code))),
  machine text not null check (machine <> '' and machine = upper(btrim(machine))),
  tool_number text not null check (tool_number <> '' and tool_number = upper(btrim(tool_number))),
  insert_spec text not null check (btrim(insert_spec) <> ''),
  holder_spec text not null check (btrim(holder_spec) <> ''),
  changed_on date not null check (isfinite(changed_on)),
  changed_time time(0) not null check (changed_time < time '24:00'),
  piece_count integer not null check (piece_count >= 0),
  change_action text not null check (change_action in ('edge', 'insert')),
  reason text not null check (reason in ('A', 'B', 'C', 'D')),
  notes text not null default '' check (reason <> 'D' or btrim(notes) <> '')
);

alter table public.tool_positions enable row level security;
alter table public.tool_change_records enable row level security;
revoke all on table public.tool_positions, public.tool_change_records from public, anon, authenticated;
create index if not exists tool_change_records_user_date_idx
  on public.tool_change_records (user_id, changed_on desc, changed_time desc, id);

create or replace function public.read_tool_changes()
returns jsonb language plpgsql stable security definer set search_path = ''
as $$
declare v_user_id uuid := private.require_app_user();
begin
  return jsonb_build_object(
    'positions', coalesce((select jsonb_agg(to_jsonb(p) - 'user_id' order by p.product_code, p.machine, p.tool_number)
      from public.tool_positions p where p.user_id = v_user_id), '[]'::jsonb),
    'records', coalesce((select jsonb_agg(to_jsonb(r) - 'user_id' order by r.changed_on desc, r.changed_time desc, r.id)
      from public.tool_change_records r where r.user_id = v_user_id), '[]'::jsonb)
  );
end;
$$;

create or replace function public.save_tool_position(p_position jsonb, p_editing boolean)
returns jsonb language plpgsql security definer set search_path = ''
as $$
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
      set insert_spec = btrim(v_position.insert_spec), holder_spec = btrim(v_position.holder_spec)
      where p.user_id = v_user_id and p.product_code = upper(btrim(v_position.product_code))
        and p.machine = v_position.machine and p.tool_number = upper(btrim(v_position.tool_number))
      returning * into v_position;
    if not found then raise exception '刀位已不存在，請重新載入' using errcode = 'P0002'; end if;
  else
    insert into public.tool_positions (user_id, product_code, machine, tool_number, insert_spec, holder_spec)
      values (v_user_id, upper(btrim(v_position.product_code)), v_position.machine, upper(btrim(v_position.tool_number)), btrim(v_position.insert_spec), btrim(v_position.holder_spec))
      returning * into v_position;
  end if;
  return to_jsonb(v_position) - 'user_id';
end;
$$;

create or replace function public.save_tool_change(p_id uuid, p_position jsonb, p_change jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_expected public.tool_positions := jsonb_populate_record(null::public.tool_positions, p_position);
  v_position public.tool_positions;
  v_change public.tool_change_records := jsonb_populate_record(null::public.tool_change_records, p_change);
  v_saved public.tool_change_records;
begin
  -- 相同送出 ID 可安全重試，避免連線中斷後再按一次產生重複紀錄。
  select * into v_saved from public.tool_change_records where id = p_id and user_id = v_user_id;
  if found then return to_jsonb(v_saved) - 'user_id'; end if;

  select * into v_position from public.tool_positions
    where user_id = v_user_id and product_code = v_expected.product_code and machine = v_expected.machine
      and tool_number = v_change.tool_number and tool_number = v_expected.tool_number for share;
  if not found or v_position.insert_spec is distinct from v_expected.insert_spec or v_position.holder_spec is distinct from v_expected.holder_spec then
    raise exception '刀位規格已變更，請重新載入後再登記' using errcode = '22023';
  end if;
  if v_change.changed_on + v_change.changed_time > date_trunc('minute', now() at time zone 'Asia/Taipei') then
    raise exception '換刀時間不能晚於現在' using errcode = '22023';
  end if;
  insert into public.tool_change_records (id, user_id, product_code, machine, tool_number, insert_spec, holder_spec,
    changed_on, changed_time, piece_count, change_action, reason, notes)
  values (p_id, v_user_id, v_position.product_code, v_position.machine, v_position.tool_number, v_position.insert_spec, v_position.holder_spec,
    v_change.changed_on, v_change.changed_time, v_change.piece_count, v_change.change_action, v_change.reason, btrim(coalesce(v_change.notes, '')))
  on conflict (id) do nothing returning * into v_saved;
  if not found then
    select * into strict v_saved from public.tool_change_records where id = p_id and user_id = v_user_id;
  end if;
  return to_jsonb(v_saved) - 'user_id';
end;
$$;

do $$
begin
  if to_regprocedure('private.admin_export_all_before_tool_changes()') is null then
    alter function public.admin_export_all() set schema private;
    alter function private.admin_export_all() rename to admin_export_all_before_tool_changes;
  end if;
  if to_regprocedure('private.admin_import_all_before_tool_changes(jsonb)') is null then
    alter function public.admin_import_all(jsonb) set schema private;
    alter function private.admin_import_all(jsonb) rename to admin_import_all_before_tool_changes;
  end if;
  if to_regprocedure('private.record_operation_log()') is not null then
    drop trigger if exists record_operation_log on public.tool_positions;
    create trigger record_operation_log after insert or update or delete on public.tool_positions
      for each row execute function private.record_operation_log();
    drop trigger if exists record_operation_log on public.tool_change_records;
    create trigger record_operation_log after insert or update or delete on public.tool_change_records
      for each row execute function private.record_operation_log();
  end if;
end;
$$;

create or replace function public.admin_export_all()
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_export jsonb := private.admin_export_all_before_tool_changes();
  v_tool_changes jsonb := public.read_tool_changes();
begin
  if not coalesce((v_export->>'ok')::boolean, false) then return v_export; end if;
  return jsonb_set(v_export, '{data}', (v_export->'data') || jsonb_build_object(
    'tool_positions', v_tool_changes->'positions', 'tool_change_records', v_tool_changes->'records'));
end;
$$;

create or replace function public.admin_import_all(p_payload jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_result jsonb := private.admin_import_all_before_tool_changes(p_payload);
  v_counts jsonb := '{}'::jsonb;
begin
  if not coalesce((v_result->>'ok')::boolean, false) then return v_result; end if;
  -- 舊 Excel 沒有換刀工作表，保留已存在的換刀資料。
  if p_payload ? 'tool_positions' then
    delete from public.tool_positions where user_id = v_user_id;
    insert into public.tool_positions (user_id, product_code, machine, tool_number, insert_spec, holder_spec)
    select v_user_id, upper(btrim(p.product_code)), upper(btrim(p.machine)), upper(btrim(p.tool_number)), btrim(p.insert_spec), btrim(p.holder_spec)
      from jsonb_populate_recordset(null::public.tool_positions, p_payload->'tool_positions') p;
    v_counts := v_counts || jsonb_build_object('tool_positions', jsonb_array_length(p_payload->'tool_positions'));
  end if;
  if p_payload ? 'tool_change_records' then
    delete from public.tool_change_records where user_id = v_user_id;
    insert into public.tool_change_records (user_id, product_code, machine, tool_number, insert_spec, holder_spec,
      changed_on, changed_time, piece_count, change_action, reason, notes)
    select v_user_id, upper(btrim(r.product_code)), upper(btrim(r.machine)), upper(btrim(r.tool_number)), btrim(r.insert_spec), btrim(r.holder_spec),
      r.changed_on, r.changed_time, r.piece_count, r.change_action, r.reason, btrim(coalesce(r.notes, ''))
      from jsonb_populate_recordset(null::public.tool_change_records, p_payload->'tool_change_records') r;
    v_counts := v_counts || jsonb_build_object('tool_change_records', jsonb_array_length(p_payload->'tool_change_records'));
  end if;
  return jsonb_set(v_result, '{counts}', (v_result->'counts') || v_counts);
end;
$$;

revoke all on function private.admin_export_all_before_tool_changes(), private.admin_import_all_before_tool_changes(jsonb)
  from public, anon, authenticated;
revoke all on function public.read_tool_changes(), public.save_tool_position(jsonb, boolean), public.save_tool_change(uuid, jsonb, jsonb),
  public.admin_export_all(), public.admin_import_all(jsonb) from public, anon, authenticated;
grant execute on function public.read_tool_changes(), public.save_tool_position(jsonb, boolean), public.save_tool_change(uuid, jsonb, jsonb),
  public.admin_export_all(), public.admin_import_all(jsonb) to authenticated;

commit;
