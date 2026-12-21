-- 在單一管理員安全模式及操作紀錄已啟用的資料庫套用。
begin;

create or replace function public.correct_inbound_movement(
  p_movement_id uuid, p_quantity integer, p_unit_price numeric,
  p_expected_quantity integer, p_expected_unit_price numeric
)
returns void language plpgsql security definer set search_path = ''
as $$
declare
  v_user_id uuid := private.require_app_user();
  v_product_id uuid;
  v_product public.products%rowtype;
  v_target public.stock_movements%rowtype;
  v_current_purchase uuid;
  v_delta bigint;
  v_min bigint;
  v_max bigint;
  v_final bigint;
begin
  if p_quantity is null or p_quantity <= 0 then raise exception '數量必須是正整數'; end if;
  if p_unit_price is null or p_unit_price < 0 or p_unit_price >= 1000000000000 or p_unit_price <> round(p_unit_price, 2) then
    raise exception '單價須為非負數，最多兩位小數';
  end if;

  select product_id into v_product_id from public.stock_movements where id = p_movement_id and user_id = v_user_id;
  if not found then raise exception '找不到購入紀錄或沒有權限'; end if;
  -- 與既有入庫、出庫、盤點及刪除 RPC 使用相同的刀具鎖定順序。
  select * into v_product from public.products where id = v_product_id and user_id = v_user_id for update;
  if not found then raise exception '找不到刀具或沒有權限'; end if;
  select * into v_target from public.stock_movements where id = p_movement_id and user_id = v_user_id;
  if not found or v_target.movement_type <> 'in' or coalesce(v_target.notes, '') ~ '^庫存盤點調整[：:]' then
    raise exception '僅能更正購入及期初入庫紀錄';
  end if;
  if v_target.quantity is distinct from p_expected_quantity or v_target.unit_price is distinct from p_expected_unit_price then
    raise exception '購入紀錄已變更，請重新開啟後再修改';
  end if;
  if v_target.quantity = p_quantity and v_target.unit_price is not distinct from p_unit_price then return; end if;

  -- 目前單價由最近登記的購入日期對應紀錄決定；盤點不會改寫目前單價。
  select id into v_current_purchase from public.stock_movements
    where product_id = v_product_id and user_id = v_user_id and movement_type = 'in'
      and movement_date = v_product.purchased_at and coalesce(notes, '') !~ '^庫存盤點調整[：:]'
    order by created_at desc, id desc limit 1;

  v_delta := p_quantity::bigint - v_target.quantity;
  if v_delta <> 0 then
    -- 依現行歷史刪除相同排序重算，保留其他出入庫及盤點的原始差額。
    with balances as (
      select sum(case when id = p_movement_id then p_quantity when movement_type = 'in' then quantity else -quantity end)
        over (order by movement_date, created_at, id) as balance
      from public.stock_movements where product_id = v_product_id and user_id = v_user_id
    ) select min(balance), max(balance) into v_min, v_max from balances;
    if v_min < 0 or v_max > 2147483647 then raise exception '無法修改：歷史庫存將變成負數或超出範圍'; end if;
    select sum(case when id = p_movement_id then p_quantity when movement_type = 'in' then quantity else -quantity end)
      into v_final from public.stock_movements where product_id = v_product_id and user_id = v_user_id;
    if v_final <> v_product.stock_quantity::bigint + v_delta then raise exception '原始庫存與流水不一致，請先核對庫存'; end if;
  end if;

  update public.stock_movements set quantity = p_quantity, unit_price = p_unit_price
    where id = p_movement_id and user_id = v_user_id;
  if v_delta <> 0 then
    with balances as (
      select id, sum(case when movement_type = 'in' then quantity else -quantity end)
        over (order by movement_date, created_at, id) as balance
      from public.stock_movements where product_id = v_product_id and user_id = v_user_id
    ) update public.stock_movements m set stock_after = b.balance::integer from balances b
      where m.id = b.id and m.user_id = v_user_id and m.stock_after is distinct from b.balance::integer;
  end if;
  update public.products set stock_quantity = (v_product.stock_quantity::bigint + v_delta)::integer,
    unit_price = case when v_current_purchase = p_movement_id then p_unit_price else unit_price end
    where id = v_product_id and user_id = v_user_id;
end;
$$;

revoke all on function public.correct_inbound_movement(uuid, integer, numeric, integer, numeric) from public, anon, authenticated;
grant execute on function public.correct_inbound_movement(uuid, integer, numeric, integer, numeric) to authenticated;
commit;
