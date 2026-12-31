-- Vehicle owner backfill migration:
--   Backfills public.vehicle_master.owner_company_id from visual inspection of the 44 JPJ VOC/Geran
--   PDFs stored under /srv/SKSB_Files/Vehicles/<plate>/Other/.
--   Only rows where owner_company_id IS NULL are updated. sharing_scope is NOT changed (stays 'Shared').
--
--   Mapping summary:
--     * 35 vehicles -> company_id = 1  : SKSB / SELEKSI KEKAL SDN BHD (BRN 665555-V / 200401027047).
--     *  5 vehicles -> company_id = 10 : PIPESMORE (BRN 811635-P / 0811635P).
--         Note: BKC 9964 and BKD 9985 show former name DEFINISI KEKAL SDN.BHD. with identical BRN 811635-P.
--     *  1 vehicle  -> company_id = 4  : CHK / CHK CONSTRUCTION SDN. BHD (BRN 567323-A).
--     *  2 vehicles -> company_id = 559: SETIA KEKAL CONSTRUCTION SDN BHD (is_internal = FALSE, BRN 1435386-T):
--         BKC 9962, WB 9965 T.
--     *  1 vehicle intentionally left NULL pending confirmation: WB 9962 Y (ISS ENERTECH SDN. BHD.).
--         VOC BRN 202101034755 does not match company_master row 323 BRN 1435055-V.
--
--   43 plates are mapped below. WB 9962 Y is deliberately omitted.
-- Idempotent and safe to re-run.

BEGIN;

UPDATE public.vehicle_master v
SET owner_company_id = m.company_id
FROM (VALUES
    -- company_id = 1 (SKSB / SELEKSI KEKAL SDN BHD)
    ('BJV 9967', 1::BIGINT),
    ('BJY 9987', 1),
    ('BKA 9989', 1),
    ('BKD 9982', 1),
    ('BKH 9983', 1),
    ('BKK 9965', 1),
    ('BKL 9984', 1),
    ('BPQ 5996', 1),
    ('BQT 331', 1),
    ('BSD 9965', 1),
    ('SK9968H', 1),
    ('VAW 9002', 1),
    ('VAW 9004', 1),
    ('VBB 9968', 1),
    ('VBY 9003', 1),
    ('VCA 9962', 1),
    ('VDC 9960', 1),
    ('VDC 9961', 1),
    ('VDS 9962', 1),
    ('VDS 9963', 1),
    ('VDW 9969', 1),
    ('VGB 9964', 1),
    ('VGC 9968', 1),
    ('VGL 9985', 1),
    ('VGN 991', 1),
    ('VGS 9901', 1),
    ('VHS 9960', 1),
    ('VHS 9967', 1),
    ('VMB 8820', 1),
    ('VMK 9963', 1),
    ('VMN 9967', 1),
    ('VMP 9960', 1),
    ('VPE 8828', 1),
    ('WB 9960 P', 1),
    ('WC 9961 F', 1),
    -- company_id = 10 (PIPESMORE / former DEFINISI KEKAL SDN.BHD., BRN 811635-P)
    ('BKC 9964', 10),
    ('BKD 9985', 10),
    ('VDF 9962', 10),
    ('VDF 9965', 10),
    ('VDK 9961', 10),
    -- company_id = 4 (CHK CONSTRUCTION SDN. BHD., BRN 567323-A)
    ('VKQ 5034', 4),
    -- company_id = 559 (SETIA KEKAL CONSTRUCTION SDN BHD, BRN 1435386-T)
    ('BKC 9962', 559),
    ('WB 9965 T', 559)
    -- WB 9962 Y: intentionally NOT mapped (pending confirmation of owner BRN).
) AS m(vehicle_plate, company_id)
WHERE v.vehicle_plate = m.vehicle_plate
  AND v.owner_company_id IS NULL;

COMMIT;
