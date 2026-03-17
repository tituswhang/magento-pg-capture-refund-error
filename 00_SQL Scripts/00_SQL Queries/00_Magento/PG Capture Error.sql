SELECT so.increment_id
     , so.quote_id
     , so.created_at
     , so.status
     , round(so.grand_total, 2) AS grand_total
     , so.customer_balance_amount
     , round(so.total_invoiced, 2) AS total_invoiced
     , group_concat(lpl.id) AS ids
     , count(lpl.id) AS call_cnt
     , concat(min(lpl.created_at), ' | ', max(lpl.created_at)) AS capture_min_max_date
     , group_concat(DISTINCT lpl.payment_method) AS payment_method
     , group_concat(DISTINCT JSON_UNQUOTE(JSON_EXTRACT(lpl.request, '$.apiOperation'))) AS api_type
     , group_concat(DISTINCT JSON_UNQUOTE(JSON_EXTRACT(lpl.response, '$.result'))) AS api_result
FROM sales_order so
     INNER JOIN lg_payment_log lpl ON so.increment_id = lpl.order_id
WHERE so.created_at > '2025-10-01'
  AND lpl.request RLIKE 'CAPTURE'
  AND JSON_UNQUOTE(JSON_EXTRACT(lpl.response, '$.result')) IN ('ERROR', 'FAILURE')
  AND lpl.created_at > '2025-10-01'
  AND so.status NOT IN ('canceled', 'closed')
  AND round(so.grand_total, 2) <> round(ifnull(so.total_invoiced, 0), 2)
  -- Exclude already-handled orders (add resolved increment_ids here as needed):
  AND so.increment_id NOT IN (
    -- 'example_order_id_1',
    -- 'example_order_id_2'
  )
GROUP BY so.increment_id, so.quote_id, so.created_at, so.status, so.grand_total, so.customer_balance_amount, so.total_invoiced
ORDER BY so.created_at;
