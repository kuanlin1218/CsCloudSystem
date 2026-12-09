-- 先套用加工類型與最新版完工編輯 SQL。加班欄位加入既有登記及備份／還原流程。
begin;

alter table public.production_records
  add column if not exists overtime text not null default 'none'
  check (overtime in ('none', '18:00', '19:00', '20:00'));

grant update (overtime) on public.production_records to authenticated;

-- 保留現已部署的完工、權限與備份流程，只增補加工紀錄欄位。
do $migration$
declare
  v_function text;
  v_definition text;
  v_export text := pg_get_functiondef(to_regprocedure('private.admin_export_all_before_orders()'));
  v_import text := pg_get_functiondef(to_regprocedure('private.admin_import_all_before_orders(jsonb)'));
  v_record_columns text := 'insert into public.production_records (user_id, work_date,';
  v_completion_values text := 'values (v_user_id, v_input.work_date,';
  v_completion_notes text := $sql$notes = btrim(coalesce(v_input.notes, ''))$sql$;
  v_completion_conflict text := 'and r.notes is not distinct from v_expected.notes';
  v_export_stage text := $sql$'process_stage', r.process_stage$sql$;
  v_import_values text := $sql$values (v_user_id, coalesce(nullif(v_item->>'work_date', '')::date, current_date),$sql$;
begin
  foreach v_function in array array[
    'public.save_completed_production_record(jsonb,date,jsonb)',
    'private.save_edited_production_completion(jsonb,date,jsonb,date)'
  ] loop
    v_definition := pg_get_functiondef(to_regprocedure(v_function));
    if v_definition is null then
      raise exception '請先套用加工類型與最新版完工編輯 SQL，缺少函式 %', v_function;
    end if;
    if position('v_input.overtime' in v_definition) > 0 then continue; end if;
    if position(v_record_columns in v_definition) = 0 or position(v_completion_values in v_definition) = 0
       or position(v_completion_notes in v_definition) = 0 or position(v_completion_conflict in v_definition) = 0 then
      raise exception '完工函式 % 的加工欄位格式與預期不同。', v_function;
    end if;
    v_definition := replace(v_definition, v_record_columns, replace(v_record_columns, '(user_id,', '(user_id, overtime,'));
    v_definition := replace(v_definition, v_completion_values,
      $sql$values (v_user_id, coalesce(v_input.overtime, 'none'), v_input.work_date,$sql$);
    v_definition := replace(v_definition, v_completion_notes, v_completion_notes || $sql$,
        overtime = coalesce(v_input.overtime, r.overtime)$sql$);
    v_definition := replace(v_definition, v_completion_conflict, v_completion_conflict || $sql$
      and (not (p_expected ? 'overtime') or r.overtime = coalesce(v_expected.overtime, 'none'))$sql$);
    execute v_definition;
  end loop;

  if v_export is null or v_import is null or position(v_export_stage in v_export) = 0 then
    raise exception '找不到已支援加工類型的備份與還原函式。';
  end if;
  if position($sql$'overtime', r.overtime$sql$ in v_export) = 0 then
    execute replace(v_export, v_export_stage, v_export_stage || $sql$, 'overtime', r.overtime$sql$);
  end if;
  if position($sql$v_item->>'overtime'$sql$ in v_import) = 0 then
    if position(v_record_columns in v_import) = 0 or position(v_import_values in v_import) = 0 then
      raise exception '還原函式的加工欄位格式與預期不同。';
    end if;
    v_import := replace(v_import, v_record_columns, replace(v_record_columns, '(user_id,', '(user_id, overtime,'));
    execute replace(v_import, v_import_values,
      $sql$values (v_user_id, coalesce(nullif(btrim(v_item->>'overtime'), ''), 'none'), coalesce(nullif(v_item->>'work_date', '')::date, current_date),$sql$);
  end if;
end;
$migration$;

commit;
