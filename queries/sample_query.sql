-- Example query. Any .sql file placed in this folder will be run against
-- both Prod and PPE and compared as a full-row, order-independent set --
-- no ORDER BY or primary key required.

SELECT
    CustomerId,
    CustomerName,
    Region,
    TotalOrders,
    TotalRevenue
FROM dbo.CustomerSummary
ORDER BY CustomerId;
