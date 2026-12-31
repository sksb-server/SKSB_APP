-- ISS Enertech / inventory tools owner backfill migration:
--   1. public.vehicle_master.owner_company_id = 323 for vehicle_plate = 'WB 9962 Y'
--      (ISS ENERTECH SDN BHD, is_internal = FALSE, old SSM BRN 1435055-V = new 12-digit SSM BRN 202101034755).
--   2. public.inventory_tools.owner_company_id = 10 for all unowned hand tools
--      (PIPESMORE / Pipesmore Sdn. Bhd., BRN 0811635P). 12 rows at migration time.
--   sharing_scope is NOT changed (stays 'Shared').
--
--   Idempotent: every update is guarded by WHERE owner_company_id IS NULL.
--   Safe to re-run; the second run affects 0 rows.

BEGIN;

UPDATE public.vehicle_master
SET owner_company_id = 323,
    updated_at = CURRENT_TIMESTAMP
WHERE vehicle_plate = 'WB 9962 Y'
  AND owner_company_id IS NULL;

UPDATE public.inventory_tools
SET owner_company_id = 10,
    updated_at = CURRENT_TIMESTAMP
WHERE owner_company_id IS NULL;

COMMIT;
