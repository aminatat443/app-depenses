function getRentPaymentPeriodsSql(paymentAlias = 'p', obligationAlias = 'o') {
  const receivedMonthSql = `COALESCE(
    NULLIF(${paymentAlias}.received_month_key, ''),
    to_char(${paymentAlias}.payment_date, 'YYYY-MM'),
    ${obligationAlias}.month_key
  )`;
  const obligationMonthSql = `CASE
    WHEN ${receivedMonthSql} = ${obligationAlias}.month_key
    THEN to_char((${obligationAlias}.month_key || '-01')::date - INTERVAL '1 month', 'YYYY-MM')
    ELSE ${obligationAlias}.month_key
  END`;
  return { receivedMonthSql, obligationMonthSql };
}

module.exports = { getRentPaymentPeriodsSql };
