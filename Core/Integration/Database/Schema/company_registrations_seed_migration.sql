-- ============================================================================
-- company_registrations seed migration (idempotent)
-- Seeds 48 company registration rows (CIDB, SPKK, SCORE, MOF, SPAN, TCC_LHDN, UPEN).
-- All 48 rows were visually verified from PDFs in /srv/SKSB_Files/ on 2026-12-31.
-- Schema: Core/Integration/Database/Schema/company_registrations_migration.sql
-- Re-running this script inserts nothing new (NOT EXISTS guard on
-- source_file_id + company_id + scheme).
-- ============================================================================

BEGIN;

WITH seed (company_id, scheme, grade_or_class, sub_codes, state_scope, certificate_no, issue_date, expiry_date, status, source_file_id, notes) AS (
    VALUES
    -- 1. CIDB / SPKK / SCORE (11 rows, all Active)
    (1,  'CIDB',  'G7',     ARRAY['B04','B10','B24','B27','B28','CE01','CE11','CE20','CE21','CE36','CE39','M15','M20']::text[], 'National', '0120050608-SL104695', '2024-05-06'::date, '2027-08-09'::date, 'Active', 554, 'Categories: B, CE, ME'),
    (1,  'SPKK',  'G7',     ARRAY['B','CE','ME']::text[], 'National', '0120050608-SL104695', '2025-02-19'::date, '2027-08-09'::date, 'Active', 555, 'Sijil Perolehan Kerja Kerajaan'),
    (6,  'CIDB',  'G1',     ARRAY['B04','B27','CE19','CE20','CE21','CE39','M15']::text[], 'National', '0120191126-WP036370', '2025-10-23'::date, '2028-12-11'::date, 'Active', 514, 'Categories: B, CE, ME'),
    (7,  'CIDB',  'G2',     ARRAY['B04','B27','CE19','CE20','CE21','CE39','M15']::text[], 'National', '0120191126-SL036340', '2025-10-23'::date, '2028-11-26'::date, 'Active', 204, 'Categories: B, CE, ME'),
    (8,  'CIDB',  'G3',     ARRAY['B04','B10','B27','CE21','CE39','M15']::text[], 'National', '0120191115-SL035525', '2025-09-29'::date, '2028-11-15'::date, 'Active', 94,  'Categories: B, CE, ME'),
    (9,  'CIDB',  'G1',     ARRAY['B04','B27','CE01','CE19','CE20','CE21','CE32','CE39','M15']::text[], 'National', '0120191202-PH036891', '2025-10-13'::date, '2028-12-03'::date, 'Active', 25,  'Categories: B, CE, ME'),
    (10, 'CIDB',  'G3',     ARRAY['B04','B14','B27','CE01','CE21','CE39','M15']::text[], 'National', '0120170801-WP001845', '2026-07-03'::date, '2029-07-09'::date, 'Active', 411, 'Categories: B, CE, ME; PDF expiry 2029-07-09 (filename said 7 July)'),
    (11, 'CIDB',  'G1',     ARRAY['B04','B27','CE19','CE20','CE21','CE39','M15']::text[], 'National', '0120191127-SL036451', '2025-12-09'::date, '2028-12-27'::date, 'Active', 60,  'Categories: B, CE, ME'),
    (12, 'CIDB',  'G2',     ARRAY['B04','B27','CE19','CE20','CE21','CE39','M15']::text[], 'National', '0120191128-SL036577', '2025-11-25'::date, '2029-01-07'::date, 'Active', 119, 'Categories: B, CE, ME'),
    (13, 'CIDB',  'G2',     ARRAY['B04','B27','CE19','CE20','CE21','CE39','M15']::text[], 'National', '0120191120-SL035936', '2025-11-10'::date, '2028-11-23'::date, 'Active', 326, 'Categories: B, CE, ME'),
    (13, 'SCORE', '1 Star', ARRAY[]::text[], 'National', 'SE158743', '2025-11-11'::date, '2027-11-10'::date, 'Active', 327, 'Registered grade G2; PDF expiry 2027-11-10 (filename said 2028)'),

    -- 2. MOF (2 rows, both Active)
    (1,  'MOF', NULL, ARRAY['080101','210203','220202','220301','220402','220502','220503','221001','221002','221003','221005','221101','221102','221104']::text[], 'National', 'K65833312804126846', '2025-04-09'::date, '2028-06-30'::date, 'Active', 651, 'Ref: 357-02200800'),
    (10, 'MOF', NULL, ARRAY['010201','010401','020201','020601','020801','020804','030401','080102','090101','090102','090201','100101','120401','120501','120601','120602','130101','130102','130201','140102','140201','140202','140502','210201','220507','221010','222405']::text[], 'National', 'K63625133974028491', '2025-01-13'::date, '2028-01-12'::date, 'Active', 468, 'Ref: 357-02173127'),

    -- 3. SPAN (23 rows: 22 Active, 1 Expired)
    (1,  'SPAN', 'C1', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C1(A)/2026/006604', '2027-01-30'::date, '2028-01-29'::date, 'Active', 602, NULL),
    (1,  'SPAN', 'C2', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C2(A)/2026/002528', '2026-08-21'::date, '2027-08-20'::date, 'Active', 599, NULL),
    (1,  'SPAN', 'C3', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C3(A)/2026/002526', '2026-07-20'::date, '2027-07-19'::date, 'Active', 600, NULL),
    (1,  'SPAN', 'C4', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C4(A)/2026/002527', '2026-07-17'::date, '2027-07-16'::date, 'Active', 601, NULL),
    (1,  'SPAN', 'D',  ARRAY[]::text[], 'KL',        'SPAN/D(A)/WPKL/2026/001449', '2026-05-18'::date, '2027-05-17'::date, 'Active', 603, NULL),
    (1,  'SPAN', 'D',  ARRAY[]::text[], 'Putrajaya', 'SPAN/D(A)/WPP/2026/001451',  '2026-06-14'::date, '2027-06-13'::date, 'Active', 604, NULL),
    (1,  'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2026/001450',  '2026-05-18'::date, '2027-05-17'::date, 'Active', 605, NULL),
    (6,  'SPAN', 'C4', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C4(A)/2026/006961', '2027-01-02'::date, '2028-01-01'::date, 'Active', 521, NULL),
    (6,  'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2026/007009',  '2027-01-09'::date, '2028-01-08'::date, 'Active', 523, NULL),
    (7,  'SPAN', 'C4', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C4(A)/2026/001454', '2026-05-06'::date, '2027-05-05'::date, 'Active', 211, NULL),
    (7,  'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2026/006759',  '2027-01-06'::date, '2028-01-05'::date, 'Active', 212, NULL),
    (8,  'SPAN', 'C4', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C4(A)/2026/001431', '2026-04-18'::date, '2027-04-17'::date, 'Active', 99,  NULL),
    (8,  'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2026/006702',  '2027-01-06'::date, '2028-01-05'::date, 'Active', 97,  NULL),
    (9,  'SPAN', 'C4', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C4(A)/2026/001482', '2026-04-25'::date, '2027-04-24'::date, 'Active', 30,  NULL),
    (9,  'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2026/007066',  '2027-01-09'::date, '2028-01-08'::date, 'Active', 31,  NULL),
    (10, 'SPAN', 'D',  ARRAY[]::text[], 'KL',        'SPAN/D(A)/WPKL/2026/003496', '2026-07-16'::date, '2027-07-15'::date, 'Active', 416, NULL),
    (10, 'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2026/003495',  '2026-07-16'::date, '2027-07-15'::date, 'Active', 418, NULL),
    (11, 'SPAN', 'C4', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C4(A)/2026/000905', '2026-02-27'::date, '2027-02-26'::date, 'Active', 62,  NULL),
    (11, 'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2025/006422',  '2025-12-26'::date, '2026-12-25'::date, 'Expired', 63, NULL),
    (12, 'SPAN', 'C4', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C4(A)/2026/003926', '2026-07-31'::date, '2027-07-30'::date, 'Active', 124, NULL),
    (12, 'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2026/006378',  '2026-12-23'::date, '2027-12-22'::date, 'Active', 125, NULL),
    (13, 'SPAN', 'C4', ARRAY[]::text[], 'Peninsular Malaysia, Putrajaya & Labuan', 'SPAN/C4(A)/2026/000311', '2026-02-05'::date, '2027-02-04'::date, 'Active', 340, NULL),
    (13, 'SPAN', 'D',  ARRAY[]::text[], 'Selangor',  'SPAN/D(A)/SEL/2026/005782',  '2026-12-26'::date, '2027-12-25'::date, 'Active', 339, NULL),

    -- 4. TCC_LHDN (9 rows, all Expired 2025-12-31)
    (1,  'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'C 12042746100',  '2025-01-01'::date, '2025-12-31'::date, 'Expired', 598, 'Holder: SELEKSI KEKAL SDN BHD'),
    (6,  'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'IG 24857441080', '2025-01-01'::date, '2025-12-31'::date, 'Expired', 519, 'Holder: NORNABILAANIS BINTI SABARUDIN'),
    (7,  'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'IG 23784852100', '2025-01-01'::date, '2025-12-31'::date, 'Expired', 208, 'Holder: IKA FAHLEHEEN BINTI HAIRUL ANUAR'),
    (8,  'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'IG 23491773030', '2025-01-01'::date, '2025-12-31'::date, 'Expired', 96,  'Holder: SITI SALWA BINTI ABDKADI R'),
    (9,  'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'IG 21651534030', '2025-01-01'::date, '2025-12-31'::date, 'Expired', 28,  'Holder: NORHAFIZA BINTI ABDUL KHALID'),
    (10, 'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'C 20774156050',  '2025-01-01'::date, '2025-12-31'::date, 'Expired', 414, 'Holder: PIPES MORE SDN BHD'),
    (11, 'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'IG 25560445090', '2025-01-01'::date, '2025-12-31'::date, 'Expired', 61,  'Holder: SITI NURFARHANA BINTI ABDUL HADI'),
    (12, 'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'IG 23491774010', '2025-01-01'::date, '2025-12-31'::date, 'Expired', 121, 'Holder: NUR SYUHADA BINTI MOHAMAD ISHAK'),
    (13, 'TCC_LHDN', NULL, ARRAY[]::text[], 'National', 'IG 25055431030', '2025-01-01'::date, '2025-12-31'::date, 'Expired', 338, 'Holder: DEENIA BINTI ZULKEFLY'),

    -- 5. UPEN Selangor (3 rows, all Expired March 2025)
    (13, 'UPEN', NULL, ARRAY[]::text[], 'Selangor', '24STOSA21597', '2024-03-06'::date, '2025-03-06'::date, 'Expired', 532, 'Ref: SA0532851D; misfiled under IZZDEEN/UPEN/ in company_files'),
    (7,  'UPEN', NULL, ARRAY[]::text[], 'Selangor', '24STOSA21616', '2024-03-06'::date, '2025-03-06'::date, 'Expired', 218, 'Ref: SA0532946D'),
    (9,  'UPEN', NULL, ARRAY[]::text[], 'Selangor', '24STOSA21178', '2024-03-05'::date, '2025-03-05'::date, 'Expired', 37,  'Ref: SA0532448M')
)
INSERT INTO public.company_registrations (
    company_id, scheme, grade_or_class, sub_codes, state_scope, certificate_no,
    issue_date, expiry_date, status, source_file_id, notes
)
SELECT
    s.company_id, s.scheme, s.grade_or_class, s.sub_codes, s.state_scope, s.certificate_no,
    s.issue_date, s.expiry_date, s.status, s.source_file_id, s.notes
FROM seed s
WHERE NOT EXISTS (
    SELECT 1
    FROM public.company_registrations r
    WHERE r.source_file_id = s.source_file_id
      AND r.company_id = s.company_id
      AND r.scheme = s.scheme
);

COMMIT;
