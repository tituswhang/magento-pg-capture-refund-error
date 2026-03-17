SELECT so.increment_id
     , so.quote_id
     , so.created_at
     , so.status
     , round(so.grand_total, 2) AS grand_total
     , so.customer_balance_amount
     , round(so.total_invoiced, 2) AS total_invoiced
     , round(so.total_refunded, 2) AS total_refunded
     , CAST(JSON_UNQUOTE(JSON_EXTRACT(lpl.request, '$.transaction.amount')) AS DECIMAL(10,2)) AS req_refund
     , group_concat(lpl.id) AS ids
     , count(lpl.id) AS call_cnt
     , concat(min(lpl.created_at), ' | ', max(lpl.created_at)) AS refund_min_max_date
     , group_concat(DISTINCT lpl.payment_method) AS payment_method
     , group_concat(DISTINCT JSON_UNQUOTE(JSON_EXTRACT(lpl.request, '$.apiOperation'))) AS api_type
     , group_concat(DISTINCT JSON_UNQUOTE(JSON_EXTRACT(lpl.response, '$.result'))) AS api_result
FROM sales_order so
     INNER JOIN lg_payment_log lpl ON so.increment_id = lpl.order_id
     LEFT JOIN lg_sp_dispute lsd ON so.increment_id = lsd.magento_order_no
WHERE so.created_at > '2025-10-01'
  AND lpl.request RLIKE 'REFUND'
  AND JSON_UNQUOTE(JSON_EXTRACT(lpl.response, '$.result')) IS NULL
  AND lpl.created_at > '2025-10-01'
  -- Exclude already-handled payment log entries (add resolved lpl.id values here as the list grows):
  AND lpl.id NOT IN (
    -- 12345678,
    -- 12345679
  )
  AND round(ifnull(so.total_refunded, 0), 2) <> CAST(ifnull(JSON_UNQUOTE(JSON_EXTRACT(lpl.request, '$.transaction.amount')), 0) AS DECIMAL(10,2))
  AND round(ifnull(so.total_invoiced, 0), 2) <> round(ifnull(so.total_refunded, 0), 2)
  AND lsd.dispute_id IS NULL
GROUP BY so.increment_id, so.quote_id, so.created_at, so.status, so.grand_total, so.customer_balance_amount, so.total_invoiced, so.total_refunded
ORDER BY so.created_at;
