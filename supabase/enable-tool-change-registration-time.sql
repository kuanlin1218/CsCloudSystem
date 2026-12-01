-- 在換刀紀錄、換刀產品編號、預設壽命及其他完整備份／還原更新之後套用。
begin;

-- 分開新增欄位及預設值，保留舊紀錄的未知登記時間。
alter table public.tool_change_records add column if not exists created_at timestamptz;
alter table public.tool_change_records alter column created_at set default clock_timestamp();

do $backfill$
begin
  if to_regclass('public.operation_log') is null then return; end if;

  -- 舊操作紀錄未保留紀錄 ID，僅回填同一使用者且資料能唯一比對的新增操作。
  with inserts as (
    select entry.actor_id, entry.after_data, min(entry.occurred_at) as occurred_at
    from public.operation_log entry
    where entry.entity = 'tool_change_records' and entry.operation = 'INSERT'
      and entry.actor_id is not null and entry.after_data is not null
      and not exists (
        select 1 from public.operation_log later
        where later.actor_id = entry.actor_id
          and (later.occurred_at, later.id) > (entry.occurred_at, entry.id)
          and (
            (later.entity = 'admin_data' and later.operation = 'RESTORE')
            or (later.entity = 'tool_change_records' and later.operation in ('UPDATE', 'DELETE')
              and (later.before_data = entry.after_data or later.after_data = entry.after_data))
          )
      )
    group by entry.actor_id, entry.after_data
    having count(*) = 1
  ), matches as (
    select r.id, inserts.occurred_at,
      count(*) over (partition by inserts.actor_id, inserts.after_data) as matched_count
    from public.tool_change_records r
    join inserts on inserts.actor_id = r.user_id
      and inserts.after_data = to_jsonb(r) - array['id', 'user_id', 'created_at']
  )
  update public.tool_change_records r
    set created_at = matches.occurred_at
    from matches
    where r.id = matches.id and r.created_at is null and matches.matched_count = 1;
end;
$backfill$;

create or replace function public.check_tool_change_created_at()
returns boolean language sql stable security definer set search_path = ''
as $check$
  select private.require_app_user() is not null;
$check$;

do $migration$
begin
  if to_regprocedure('private.admin_import_all_before_tool_change_registration_time(jsonb)') is null then
    alter function public.admin_import_all(jsonb) set schema private;
    alter function private.admin_import_all(jsonb) rename to admin_import_all_before_tool_change_registration_time;
  end if;
end;
$migration$;

create or replace function public.admin_import_all(p_payload jsonb)
returns jsonb language plpgsql security definer set search_path = ''
as $restore$
declare
  v_user_id uuid := private.require_app_user();
  v_result jsonb := private.admin_import_all_before_tool_change_registration_time(p_payload - 'tool_change_records');
begin
  if not coalesce((v_result->>'ok')::boolean, false) or not (p_payload ? 'tool_change_records') then
    return v_result;
  end if;

  -- 其他工作表沿用現行還原流程。舊備份沒有登記時間時保留為空白。
  delete from public.tool_change_records where user_id = v_user_id;
  insert into public.tool_change_records (
    user_id, product_code, machine, tool_number, insert_spec, holder_spec,
    changed_on, changed_time, piece_count, change_action, reason, notes, created_at
  )
  select v_user_id, upper(btrim(r.product_code)), upper(btrim(r.machine)), upper(btrim(r.tool_number)),
    btrim(r.insert_spec), btrim(r.holder_spec), r.changed_on, r.changed_time, r.piece_count,
    r.change_action, r.reason, btrim(coalesce(r.notes, '')), r.created_at
  from jsonb_populate_recordset(null::public.tool_change_records, p_payload->'tool_change_records') as r;

  return jsonb_set(v_result, '{counts,tool_change_records}', to_jsonb(jsonb_array_length(p_payload->'tool_change_records')));
end;
$restore$;

revoke all on function private.admin_import_all_before_tool_change_registration_time(jsonb) from public, anon, authenticated;
revoke all on function public.check_tool_change_created_at(), public.admin_import_all(jsonb) from public, anon, authenticated;
grant execute on function public.check_tool_change_created_at(), public.admin_import_all(jsonb) to authenticated;

commit;
