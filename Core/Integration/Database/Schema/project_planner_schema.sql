-- ProjectPlanner Phase 0 migration:
--   Adds six additive public.plan_* tables (templates, projects, scenarios, phases,
--   resource allocations, capacity settings), supporting indexes, and starter seed rows.
--   No existing tables are altered; optional FKs to project_master / staff_master use ON DELETE SET NULL.
-- Idempotent and safe to re-run.

BEGIN;

CREATE TABLE IF NOT EXISTS public.plan_templates (
    template_id           BIGSERIAL PRIMARY KEY,
    template_code         VARCHAR(50)   NOT NULL UNIQUE,
    template_name         VARCHAR(150)  NOT NULL,
    category              VARCHAR(50)   NOT NULL DEFAULT 'Internal',
    description           TEXT          NOT NULL DEFAULT '',
    default_man_days      NUMERIC(10,2) NOT NULL DEFAULT 1 CHECK (default_man_days >= 0),
    default_duration_days INTEGER       NOT NULL DEFAULT 1 CHECK (default_duration_days >= 1),
    default_days_per_week INTEGER       NOT NULL DEFAULT 5 CHECK (default_days_per_week BETWEEN 1 AND 7),
    default_skills        JSONB         NOT NULL DEFAULT '[]'::jsonb, -- [{skill, headcount}]
    default_vehicles      JSONB         NOT NULL DEFAULT '[]'::jsonb, -- [{vehicle_type, count}]
    default_office_hours  NUMERIC(10,2) NOT NULL DEFAULT 0 CHECK (default_office_hours >= 0),
    default_phases        JSONB         NOT NULL DEFAULT '[]'::jsonb, -- [{phase_order, name, pct_duration}]
    is_active             BOOLEAN       NOT NULL DEFAULT true,
    created_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS public.plan_projects (
    plan_id              BIGSERIAL PRIMARY KEY,
    project_id           VARCHAR(100)  NULL REFERENCES public.project_master(project_id) ON DELETE SET NULL,
    template_id          BIGINT        NULL REFERENCES public.plan_templates(template_id) ON DELETE SET NULL,
    title                VARCHAR(200)  NOT NULL,
    description          TEXT          NOT NULL DEFAULT '',
    location             VARCHAR(200)  NOT NULL DEFAULT '',
    status               VARCHAR(30)   NOT NULL DEFAULT 'Draft'
        CHECK (status IN ('Draft', 'Proposed', 'Under_Review', 'Approved', 'Active', 'Completed', 'Rejected', 'Cancelled')),
    priority             VARCHAR(30)   NOT NULL DEFAULT 'Standard'
        CHECK (priority IN ('Urgent', 'Standard', 'Flexible')),
    source               VARCHAR(20)   NOT NULL DEFAULT 'excel'
        CHECK (source IN ('excel', 'telegram', 'ai')),
    proposed_by_staff_id BIGINT        NULL REFERENCES public.staff_master(staff_id) ON DELETE SET NULL,
    owner_staff_id       BIGINT        NULL REFERENCES public.staff_master(staff_id) ON DELETE SET NULL,
    pic_name             VARCHAR(150)  NOT NULL DEFAULT '',
    is_store_visible     BOOLEAN       NOT NULL DEFAULT true,  -- drives Telegram Store-Worker Active Internal Projects Board
    store_directions     TEXT          NOT NULL DEFAULT '',    -- plain-language directions shown to store workers
    active_scenario_id   BIGINT        NULL,                   -- FK added below (after plan_scenarios exists)
    target_start_date    DATE          NULL,
    target_end_date      DATE          NULL,
    impact_score         NUMERIC(5,2)  NULL CHECK (impact_score IS NULL OR impact_score BETWEEN 0 AND 100),
    impact_level         VARCHAR(20)   NULL CHECK (impact_level IS NULL OR impact_level IN ('Low', 'Moderate', 'High', 'Critical')),
    estimated_cost       NUMERIC(14,2) NOT NULL DEFAULT 0 CHECK (estimated_cost >= 0),
    approved_by_staff_id BIGINT        NULL REFERENCES public.staff_master(staff_id) ON DELETE SET NULL,
    approved_at          TIMESTAMPTZ   NULL,
    rejection_reason     TEXT          NULL,
    attachments          JSONB         NOT NULL DEFAULT '[]'::jsonb, -- optional Telegram photo/voice/file references
    created_at           TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at           TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS public.plan_scenarios (
    scenario_id           BIGSERIAL PRIMARY KEY,
    plan_id               BIGINT       NOT NULL REFERENCES public.plan_projects(plan_id) ON DELETE CASCADE,
    scenario_name         VARCHAR(100) NOT NULL,
    scenario_type         VARCHAR(20)  NOT NULL DEFAULT 'Custom'
        CHECK (scenario_type IN ('Balanced', 'Fast_Track', 'Gentle', 'Custom')),
    start_date            DATE         NOT NULL,
    end_date              DATE         NOT NULL,
    days_per_week         INTEGER      NOT NULL DEFAULT 5 CHECK (days_per_week BETWEEN 1 AND 7),
    ot_allowed            BOOLEAN      NOT NULL DEFAULT false,
    subcon_flag           BOOLEAN      NOT NULL DEFAULT false,
    use_dedicated_team    BOOLEAN      NOT NULL DEFAULT false,
    overrides_json        JSONB        NOT NULL DEFAULT '{}'::jsonb,
    impact_score          NUMERIC(5,2) NULL CHECK (impact_score IS NULL OR impact_score BETWEEN 0 AND 100),
    impact_level          VARCHAR(20)  NULL CHECK (impact_level IS NULL OR impact_level IN ('Low', 'Moderate', 'High', 'Critical')),
    impact_breakdown_json JSONB        NOT NULL DEFAULT '{}'::jsonb,
    is_selected           BOOLEAN      NOT NULL DEFAULT false,
    notes                 TEXT         NOT NULL DEFAULT '',
    created_at            TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at            TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT chk_plan_scenarios_dates CHECK (end_date >= start_date)
);

CREATE TABLE IF NOT EXISTS public.plan_phases (
    phase_id            BIGSERIAL PRIMARY KEY,
    scenario_id         BIGINT        NOT NULL REFERENCES public.plan_scenarios(scenario_id) ON DELETE CASCADE,
    phase_order         INTEGER       NOT NULL DEFAULT 1 CHECK (phase_order >= 1),
    phase_name          VARCHAR(150)  NOT NULL,
    instructions        TEXT          NOT NULL DEFAULT '', -- surfaced to Store Workers when active
    start_date          DATE          NOT NULL,
    end_date            DATE          NOT NULL,
    duration_days       INTEGER       NOT NULL DEFAULT 1 CHECK (duration_days >= 1),
    depends_on_phase_id BIGINT        NULL REFERENCES public.plan_phases(phase_id) ON DELETE SET NULL,
    required_skills     JSONB         NOT NULL DEFAULT '[]'::jsonb,
    required_vehicles   JSONB         NOT NULL DEFAULT '[]'::jsonb,
    office_hours        NUMERIC(10,2) NOT NULL DEFAULT 0 CHECK (office_hours >= 0),
    status              VARCHAR(20)   NOT NULL DEFAULT 'Planned'
        CHECK (status IN ('Planned', 'Active', 'Completed', 'Blocked')),
    created_at          TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at          TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT chk_plan_phases_dates CHECK (end_date >= start_date)
);

CREATE TABLE IF NOT EXISTS public.plan_resource_allocations (
    allocation_id    BIGSERIAL PRIMARY KEY,
    plan_id          BIGINT        NOT NULL REFERENCES public.plan_projects(plan_id) ON DELETE CASCADE,
    scenario_id      BIGINT        NULL REFERENCES public.plan_scenarios(scenario_id) ON DELETE SET NULL,
    phase_id         BIGINT        NULL REFERENCES public.plan_phases(phase_id) ON DELETE SET NULL,
    allocation_date  DATE          NOT NULL,
    resource_type    VARCHAR(20)   NOT NULL CHECK (resource_type IN ('Skill', 'Vehicle', 'Staff', 'Tool')),
    resource_key     VARCHAR(100)  NOT NULL, -- e.g. General_Worker, Backhoe, staff_id, tool code
    quantity         NUMERIC(10,2) NOT NULL DEFAULT 1 CHECK (quantity > 0),
    reservation_mode VARCHAR(10)   NOT NULL DEFAULT 'Soft' CHECK (reservation_mode IN ('Soft', 'Hard')),
    created_at       TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS public.plan_capacity_settings (
    setting_id             BIGSERIAL PRIMARY KEY,
    resource_type          VARCHAR(20)   NOT NULL CHECK (resource_type IN ('Global', 'Skill', 'Vehicle')),
    resource_key           VARCHAR(100)  NOT NULL, -- e.g. DEFAULT, General_Worker, Backhoe, Lorry
    rolling_window_days    INTEGER       NOT NULL DEFAULT 60 CHECK (rolling_window_days BETWEEN 7 AND 365),
    urgent_job_buffer_pct  NUMERIC(5,2)  NOT NULL DEFAULT 0 CHECK (urgent_job_buffer_pct BETWEEN 0 AND 100),
    manual_buffer_override NUMERIC(10,2) NULL CHECK (manual_buffer_override IS NULL OR manual_buffer_override >= 0),
    max_utilisation_pct    NUMERIC(5,2)  NOT NULL DEFAULT 85 CHECK (max_utilisation_pct BETWEEN 1 AND 100),
    impact_weights_json    JSONB         NOT NULL DEFAULT '{}'::jsonb,
    notes                  TEXT          NOT NULL DEFAULT '',
    updated_by_staff_id    BIGINT        NULL REFERENCES public.staff_master(staff_id) ON DELETE SET NULL,
    updated_at             TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (resource_type, resource_key)
);

-- Deferred FK (avoids circular dependency at table creation).
DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conname = 'fk_plan_projects_active_scenario'
          AND conrelid = 'public.plan_projects'::regclass
    ) THEN
        ALTER TABLE public.plan_projects
            ADD CONSTRAINT fk_plan_projects_active_scenario
            FOREIGN KEY (active_scenario_id) REFERENCES public.plan_scenarios(scenario_id) ON DELETE SET NULL;
    END IF;
END $$;

CREATE INDEX IF NOT EXISTS ix_plan_projects_status_priority
    ON public.plan_projects (status, priority);

CREATE INDEX IF NOT EXISTS ix_plan_projects_project_id
    ON public.plan_projects (project_id) WHERE project_id IS NOT NULL;

CREATE INDEX IF NOT EXISTS ix_plan_projects_store_active
    ON public.plan_projects (status, is_store_visible) WHERE is_store_visible = true;

CREATE INDEX IF NOT EXISTS ix_plan_scenarios_plan_id
    ON public.plan_scenarios (plan_id);

CREATE INDEX IF NOT EXISTS ix_plan_phases_scenario_order
    ON public.plan_phases (scenario_id, phase_order);

CREATE INDEX IF NOT EXISTS ix_plan_resource_allocations_date_type_key
    ON public.plan_resource_allocations (allocation_date, resource_type, resource_key);

CREATE INDEX IF NOT EXISTS ix_plan_resource_allocations_plan_id
    ON public.plan_resource_allocations (plan_id);

-- Starter templates
INSERT INTO public.plan_templates
    (template_code, template_name, category, description, default_man_days, default_duration_days,
     default_days_per_week, default_skills, default_vehicles, default_office_hours, default_phases)
VALUES
    ('STORE_UPGRADE', 'Store Upgrade & Organization', 'Internal',
     'Clear, reorganize and relabel the store area.',
     10, 5, 5,
     '[{"skill":"General_Worker","headcount":2}]'::jsonb,
     '[{"vehicle_type":"Lorry","count":1}]'::jsonb,
     0,
     '[{"phase_order":1,"name":"Clear & Sort","pct_duration":30},{"phase_order":2,"name":"Install & Rearrange","pct_duration":50},{"phase_order":3,"name":"Label & Handover","pct_duration":20}]'::jsonb),
    ('CIVIL_FACILITY', 'Civil / Facility Maintenance', 'Internal',
     'Civil works and maintenance on company facilities.',
     20, 7, 5,
     '[{"skill":"General_Worker","headcount":3},{"skill":"Backhoe_Operator","headcount":1}]'::jsonb,
     '[{"vehicle_type":"Backhoe","count":1},{"vehicle_type":"Tipper_Lorry","count":1}]'::jsonb,
     0,
     '[{"phase_order":1,"name":"Prep & Marking","pct_duration":20},{"phase_order":2,"name":"Execution","pct_duration":60},{"phase_order":3,"name":"Inspection & Cleanup","pct_duration":20}]'::jsonb),
    ('ADMIN_IT_ROLLOUT', 'Admin / IT / Process Rollout', 'Internal',
     'Office-based system or process rollout with no field workers.',
     0, 10, 5,
     '[]'::jsonb,
     '[]'::jsonb,
     16,
     '[{"phase_order":1,"name":"Setup & Draft","pct_duration":40},{"phase_order":2,"name":"Pilot Test","pct_duration":30},{"phase_order":3,"name":"Team Rollout","pct_duration":30}]'::jsonb),
    ('PRE_TENDER_PREP', 'Pre-Tender Site & Document Prep', 'Internal',
     'Site survey and document/estimate preparation ahead of a tender.',
     5, 5, 5,
     '[{"skill":"General_Worker","headcount":1}]'::jsonb,
     '[{"vehicle_type":"Hilux","count":1}]'::jsonb,
     8,
     '[{"phase_order":1,"name":"Site Survey","pct_duration":40},{"phase_order":2,"name":"Docs & Estimate","pct_duration":60}]'::jsonb)
ON CONFLICT DO NOTHING;

-- Starter capacity settings
INSERT INTO public.plan_capacity_settings
    (resource_type, resource_key, rolling_window_days, urgent_job_buffer_pct, max_utilisation_pct, impact_weights_json, notes)
VALUES
    ('Global',  'DEFAULT',          60, 0, 85,
     '{"skill_bottleneck": 30, "fleet_contention": 25, "buffer_erosion": 25, "overtime_pressure": 10, "admin_load": 10}'::jsonb,
     'Global defaults'),
    ('Skill',   'Backhoe_Operator', 60, 0, 85, '{}'::jsonb, 'Constrained skill'),
    ('Skill',   'Lorry Driver',     60, 0, 85, '{}'::jsonb, 'Constrained skill'),
    ('Vehicle', 'Backhoe',          60, 0, 85, '{}'::jsonb, 'Constrained vehicle'),
    ('Vehicle', 'Lorry',            60, 0, 85, '{}'::jsonb, 'Constrained vehicle'),
    ('Vehicle', 'Tipper_Lorry',     60, 0, 85, '{}'::jsonb, 'Constrained vehicle')
ON CONFLICT DO NOTHING;

COMMIT;
