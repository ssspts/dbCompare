-- Copy this to changed_rows.sql (or point --changed-rows-file at your own
-- path) and replace with your actual query -- the join across the few
-- tables that identifies which rows this requirement/deployment actually
-- touched in PPE.
--
-- Requirements for this query's result:
--   1. It needs at least one column that identifies the changed entity
--      (a key) -- pass that column name via --changed-rows-key, e.g.
--      --changed-rows-key CustomerId, or a composite:
--      --changed-rows-key CustomerId,Region
--   2. A descriptive column (ticket ID, change type, free text) is
--      optional but recommended -- point --changed-rows-reason-column at
--      it and its value will be shown as the "reason" next to every
--      Expected tag in the report.
--
-- This runs once, against PPE by default (see --changed-rows-env), before
-- any of the queries in queries/ are compared. Every one of those queries'
-- Added/Updated/Deleted results are then cross-checked against this
-- result's key column(s), via either an auto-match (when a query's own key
-- column has the exact same name here) or an explicit mapping in
-- keys.json's changed_rows_map (when the names differ) -- see
-- keys.example.json.

SELECT
    c.CustomerId,
    c.Region,
    c.ChangeType,       -- e.g. 'Added' / 'Updated' / 'Removed' -- purely informational
    t.TicketId AS ChangeReason
FROM dbo.CustomerAuditLog AS c
JOIN dbo.ChangeTickets AS t
    ON t.TicketId = c.TicketId
WHERE c.DeployedAt >= '2026-07-01';  -- scope this to the relevant deployment/date range
