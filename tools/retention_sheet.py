"""
retention_sheet.py — definition of the 51 · DataRetention service sheet.

One service, one sheet, same 11-section format as the other 50 sheets.
`RETENTION_TABLES` is also reused by `split-workbooks.py` to append the service's
six tables to the `DB Tables` meta sheet.
"""

RETENTION_TITLE = '51 · DataRetention — Policy-Driven Disposition Across Every Store'

PATTERN_PORT_ADAPTER = (
    'The domain injects a port; the implementation lives in this service’s adapters/ folder and '
    'is bound in its module. Internal client adapters bind the target service’s exported port '
    'in-process through NestJS DI; 03 · HttpRequest is only for outbound third-party/external HTTP. '
    'Changing a package, a client or the infrastructure behind a capability means adding or '
    'replacing that adapter inside this service only — no other service, module or caller changes.'
)

PATTERN_NAMING = (
    'One canonical slug per service: sheet name → kebab-case slug → folder, module, port and '
    'adapter files, docs page. Files follow <slug>.port.ts · <slug>.module.ts · <slug>.config.ts · '
    '<slug>.prisma · *.spec.ts; infrastructure adapters are <package>-<capability>.adapter.ts and '
    'every reliance on another service is a client adapter named <target-slug>.client.adapter.ts in '
    'adapters/. Internal client adapters bind the target module’s exported port in-process via '
    'NestJS DI (no HTTP loopback); swap that one adapter to an HTTP adapter over 03 · HttpRequestPort '
    'only if the target is split into its own process. Swapping a package or client replaces that '
    'adapter file only; no other file changes.'
)

CLIENT_TRANSPORT = (
    'In-process NestJS DI — this module imports the target module and each '
    '<target-slug>.client.adapter.ts binds the target’s exported port with useExisting/useFactory '
    '(use forwardRef only for a module cycle; still in-process, never HTTP). Alternatives: replace '
    'that single client adapter with an HTTP adapter over 03 · HttpRequestPort only when the target '
    'service is split into its own process. 03 · HttpRequest itself is only for outbound '
    'third-party/external HTTP.'
)

RETENTION_SECTIONS = [
    ('Role', [
        ('Role',
         'The platform’s retention authority: one policy per data class decides how long a record '
         'is kept, whether a legal hold blocks it, and what happens when the clock runs out — '
         'anonymise, soft-delete, hard-delete or archive. It never deletes data itself: it '
         'instructs the owning service and keeps the evidence.'),
        ('Owns',
         'Retention classes and effective-dated policies (days, grace window, disposition action, '
         'legal basis) with tenant/company overrides; the data-asset registry (which service, '
         'table or object purpose belongs to which class); legal holds; due evaluation; the '
         'disposition run and its append-only evidence ledger; retention.* events through '
         '30 · Outbox.'),
        ('Does not own',
         'Deleting or anonymising any store — the owning service disposes its own rows through its '
         'RetentionDispositionPort (39 · ObjectStorage deletes bytes, 46 · Notification deletes '
         'deliveries, 28 · DeadLetterQueue purges parked messages, 43 · Import purges staging). '
         'Storage lifecycle mechanics (abandoned sessions, orphans, old versions) stay in '
         '39 · ObjectStorage. Backups expire by the backup policy, outside the database. The legal '
         'decision to hold belongs to the legal team — this service records and enforces it. '
         'Execution and retries are 31 · BackgroundJob; audit events are 30 · Outbox.'),
        ('Why a service',
         'Retention is a cross-cutting compliance obligation with one answer per data class. If '
         'every module invented its own “how long do we keep this”, two tables holding the same '
         'data would disagree and no auditor could get a straight answer. The modules keep the '
         'data; one service owns the rule and the proof.'),
        ('How it fits',
         'Every data-owning service registers its assets at boot or migration and implements '
         'RetentionDispositionPort. 51 evaluates what is due (policy → clock → hold) and calls the '
         'owner’s disposition port; the owner disposes inside its own transaction and returns '
         'counts; 51 records the run and the evidence and emits retention.* to 30 · Outbox. '
         '31 · BackgroundJob runs the sweep.'),
    ]),
    ('Public port', [
        ('Overview',
         'Inject DataRetentionPort to define classes and policies, register a data asset, evaluate '
         'when an asset is due, place or release a legal hold and run the disposition batch. The '
         'owning service implements RetentionDispositionPort; the sweep calls it — no service '
         'deletes another service’s data.'),
        ('definePolicy(input) → RetentionPolicy',
         'Upserts an effective-dated policy: { classCode, tenantId?, companyId?, retentionDays, '
         'graceDays, action: ANONYMIZE | SOFT_DELETE | HARD_DELETE | ARCHIVE, legalBasis? }. A more '
         'specific scope wins; a retention shorter than the class’s statutory minimum is refused at '
         'write.'),
        ('registerAsset(asset) → DataAsset',
         'Registers a data asset: { assetKey, owningService, storeType: POSTGRES_TABLE | '
         'POSTGRES_COLUMNS | OBJECT_STORAGE, target, classCode, scopeColumn, keyColumn, '
         'dispositionHandler }. Idempotent by assetKey; a service registers only its own assets.'),
        ('evaluate(assetKey, scope, at?) → RetentionVerdict',
         'Resolves the effective policy (company → tenant → class default) and returns { action, '
         'dueAt, cutoffAt, holdId? }. An ACTIVE legal hold always returns RETAIN; a sweep that '
         'meets it records SKIPPED_HOLD in the ledger.'),
        ('placeLegalHold(hold) → LegalHold',
         'Opens a hold on a scope (TENANT | COMPANY | ASSET) with case reference, reason and '
         'optional expiry. It takes effect on the next evaluation and on any in-flight claim.'),
        ('releaseLegalHold(holdId, releasedBy) → LegalHold',
         'Releases a hold; blocked assets become eligible again on the next sweep.'),
        ('runDueBatch({ limit, asOf? }) → DispositionRunSummary',
         'Claims due assets with FOR UPDATE SKIP LOCKED, re-checks holds and policies inside the '
         'claim, calls each owner’s disposition port in bounded batches, writes the evidence ledger '
         'and returns { evaluated, due, disposed, skippedHeld, failed }. Called by '
         '31 · BackgroundJob; safe to retry.'),
        ('getAssetState(assetKey, scope) → RetentionState',
         'Read-only: class, effective policy, hold state, last disposition and remaining count — '
         'for admin screens and audits.'),
        ('Reads nothing from another service',
         '51 exports DataRetentionPort only. RetentionDispositionPort is not its port: each '
         'data-owning service owns and implements it, and 51 calls it — the boundary runs through '
         'that port, never through another service’s tables.'),
    ]),
    ('Ports called on other services', [
        ('31 · BackgroundJob',
         'The retention sweep job and retries of failed dispositions; a paused job means nothing '
         'expires — overdue assets are reported on health.'),
        ('30 · Outbox',
         'retention.policy_changed / retention.hold_placed / retention.hold_released / '
         'retention.disposed / retention.run_failed in the state-change transaction.'),
        ('01 · TransactionManager',
         'Wraps registry, hold and evidence writes in one transaction boundary.'),
        ('02 · RequestContext',
         'Actor and correlation for manual runs and hold operations.'),
        ('05 · TenantIsolation',
         'Routes tenant-scoped persistence.'),
        ('07 · Calendar',
         'Working-day arithmetic for grace windows and statutory notice periods when a policy '
         'counts business days.'),
        ('46 · Notification',
         'Alerts on failed dispositions, overdue assets and unclassified assets.'),
        ('Data-owning services — RetentionDispositionPort (inbound SPI, owned by the caller’s peer)',
         'Every service that registers an asset owns and implements dispose({ assetKey, scopeType, '
         'scopeId, cutoffAt, action, cursor, limit }) → { affected, bytesFreed?, nextCursor?, done, '
         'evidence } on its own store; 51 calls it through a client adapter and the owner disposes '
         'inside its own transaction. Today: 39 · ObjectStorage (objects, versions, references), '
         '40 · FileManagement (file_records, file_versions), 43 · Import (staging), 44 · Export '
         '(export files), 46 · Notification (deliveries, attempts), 28 · DeadLetterQueue (parked '
         'messages), 29 · Inbox (processed messages), 30 · Outbox (published rows), '
         '31 · BackgroundJob (job history).'),
    ]),
    ('How it works', [
        ('Effective policy',
         'Company override → tenant override → class default. A scope may extend retention freely; '
         'shortening below the statutory minimum is refused, and equal specificity is ordered by '
         'effective_from.'),
        ('Hold precedence',
         'An ACTIVE legal hold short-circuits evaluation to RETAIN — no override, no grace, no '
         'manual shortcut; release makes the asset eligible on the next sweep.'),
        ('Instruction, not deletion',
         '51 never opens another service’s tables. It calls the owner’s disposition port with a '
         'cutoff and an action; the owner disposes and returns the count.'),
        ('Evidence on every call',
         'Each call writes a retention_dispositions row whether it succeeded or failed; nothing is '
         'reported as disposed without a recorded outcome.'),
        ('Bounded and resumable',
         'Every call is bounded (limit + cursor); a large asset is disposed across several runs and '
         'resumes at nextCursor.'),
    ]),
    ('Flow', [
        ('Step 1',
         'Register: each owning service registers its assets (assetKey, storeType, target, default '
         'class) at boot or migration. An asset that is not registered is reported as unclassified '
         '— never silently kept forever.'),
        ('Step 2',
         'Policy resolution: evaluate() resolves company → tenant → class default and computes '
         'dueAt = key column + retentionDays. A policy shorter than the statutory floor is refused '
         'at write.'),
        ('Step 3',
         'Sweep trigger: 31 · BackgroundJob calls runDueBatch on schedule; the batch claims due '
         'assets with FOR UPDATE SKIP LOCKED so two workers never dispose the same asset.'),
        ('Step 4',
         'Hold check: an ACTIVE legal hold on the asset’s scope returns SKIPPED_HOLD and the run '
         'records it; the hold is re-read inside the claim so a hold placed mid-run still blocks.'),
        ('Step 5',
         'Instruct: for each due asset 51 calls the owner’s RetentionDispositionPort with cutoffAt, '
         'action and a bounded limit. The owner anonymises, soft-deletes, hard-deletes or archives '
         'inside its own transaction and returns affected counts and evidence.'),
        ('Step 6',
         'Evidence: 51 writes retention_dispositions (append-only) and appends retention.disposed '
         'to 30 · Outbox in the same transaction; a failed call is recorded FAILED with the error '
         'and retried by 31 on the next run.'),
        ('Step 7',
         'Grace: SOFT_DELETE hides the data first; HARD_DELETE (or purge of a soft-deleted row) '
         'runs after graceDays. A legal hold during the grace window stops the purge and restores '
         'eligibility when released.'),
        ('Step 8',
         'Reconcile: remaining counts reported by the owner are compared with the expected eligible '
         'count; drift records retention.run_failed and alerts 46 · Notification instead of '
         'reporting success.'),
    ]),
    ('Tables', []),
    ('Configuration', [
        ('RETENTION_SWEEP_ENABLED',
         'true — the sweep job is registered and runs; false parks every disposition and is visible '
         'on health.'),
        ('RETENTION_SWEEP_CRON',
         '0 2 * * * — daily sweep schedule handed to 31 · BackgroundJob.'),
        ('RETENTION_BATCH_SIZE',
         '500 — rows per disposition call; one huge asset never locks a table.'),
        ('RETENTION_GRACE_DAYS_DEFAULT',
         '30 — grace window between SOFT_DELETE and purge when a policy omits one.'),
        ('RETENTION_ALLOW_SHORTER_OVERRIDE',
         'false — refuses a tenant/company policy shorter than the class’s statutory default.'),
        ('RETENTION_HOLD_EXPIRY_ALERT_DAYS',
         '14 — alert before a legal hold expires.'),
        ('RETENTION_FAILURE_ALERT_THRESHOLD',
         '3 — consecutive failed runs before 46 · Notification is alerted.'),
        ('RETENTION_UNCLASSIFIED_ACTION',
         'REPORT — an asset with no class is reported and alerted; it is never auto-disposed.'),
        ('RETENTION_DRY_RUN',
         'false — evaluate and log only; no disposition port is called.'),
    ]),
    ('Infrastructure', [
        ('Pattern — port & adapter', PATTERN_PORT_ADAPTER),
        ('Persistence — RetentionRepositoryPort',
         'Default: Prisma + PostgreSQL · Alternatives: Drizzle, TypeORM, pg · retention_* tables.'),
        ('Disposition transport — OwnerDispositionPort',
         'Default: in-process client adapters (NestJS DI to each owning service’s exported '
         'RetentionDispositionPort) · Alternatives: 03 · HttpRequest client adapter only when the '
         'owner is split into its own process · The owner deletes, 51 only instructs.'),
        ('Schedule trigger — JobTriggerAdapter',
         'Default: 31 · BackgroundJob client adapter (BullMQ + Redis) · Alternatives: 32 · Scheduler '
         'tick driving the same runDueBatch · Never an in-process timer.'),
        ('Clock — ClockPort',
         'Default: system clock · Alternatives: injected clock for deterministic tests and dry runs.'),
        ('Service clients',
         'Default: in-process client adapters (NestJS DI to the target modules’ exported ports) to '
         '01 · TransactionManager, 02 · RequestContext, 05 · TenantIsolation, 07 · Calendar, '
         '30 · Outbox, 31 · BackgroundJob, 46 · Notification · Alternatives: 03 · HttpRequest '
         'client adapters only if a target is split into its own process.'),
    ]),
    ('Rules', [
        ('One owner for the rule, one executor per store',
         '51 decides when; the owning service deletes its own rows. No service deletes another '
         'service’s table.'),
        ('A legal hold beats every policy',
         'An ACTIVE hold returns RETAIN — no override, no grace, no manual shortcut.'),
        ('Policies are effective-dated, never edited in place',
         'A change writes a new version with effective_from; past dispositions keep the policy they '
         'ran under.'),
        ('Never below the statutory floor',
         'A tenant or company override cannot shorten retention below the class minimum; the write '
         'is refused.'),
        ('No disposition without evidence',
         'Every call writes a retention_dispositions row with cutoff, counts and status; a failed '
         'call is recorded FAILED, never success.'),
        ('Unclassified data is reported, not silently deleted',
         'An asset with no class appears on the unclassified report and is alerted — never '
         'auto-purged.'),
        ('Register, then it is governed',
         'A store added without an asset registration is a finding, not a policy.'),
        ('Disposition is bounded and resumable',
         'Every owner call is limited (limit + cursor) and continues at nextCursor on the next run; '
         'no unbounded DELETE in one transaction.'),
        ('Deletion stays inside the owner’s transaction',
         'A disposition never spans services in one database transaction; the ledger records the '
         'outcome per owner call.'),
    ]),
    ('Layout', [
        ('Module root', 'src/platform/platform-common/data-retention/ — group common.'),
        ('ports/ data-retention.port.ts',
         'DataRetentionPort — definePolicy / registerAsset / evaluate / placeLegalHold / '
         'releaseLegalHold / runDueBatch / getAssetState.'),
        ('ports/ retention-disposition.port.ts',
         'RetentionDispositionPort — dispose({ assetKey, scopeType, scopeId, cutoffAt, action, '
         'cursor, limit }) — implemented by every data-owning service.'),
        ('types/ retention.types.ts',
         'RetentionPolicy, DataAsset, RetentionVerdict, LegalHold, DispositionRunSummary, '
         'DispositionRequest, DispositionResult.'),
        ('services/ policy-resolver.service.ts · hold-evaluator.service.ts · due-calculator.service.ts',
         'Effective policy resolution (company → tenant → class), hold decision and due-date '
         'arithmetic — pure.'),
        ('services/ disposition-orchestrator.service.ts',
         'Claims due assets, calls owner disposition ports in bounded batches, records evidence.'),
        ('adapters/ data-retention.adapter.ts',
         'Thin: port call → use case. Bound with useExisting.'),
        ('repositories/ prisma-data-retention.repository.adapter.ts',
         'retention_classes, retention_policies, retention_assets, retention_legal_holds, '
         'retention_runs, retention_dispositions.'),
        ('use-cases/ define-policy.usecase.ts · register-asset.usecase.ts · evaluate.usecase.ts · '
         'place-legal-hold.usecase.ts · release-legal-hold.usecase.ts · run-due-batch.usecase.ts · '
         'get-asset-state.usecase.ts',
         'One use case per port operation.'),
        ('./ data-retention.module.ts',
         'exports DataRetentionPort only; imports Outbox, BackgroundJob, Calendar, Notification; '
         'no @Global().'),
        ('prisma/schema/platform/ data-retention.prisma', 'the six retention_* tables.'),
        ('src/config/ data-retention.config.ts',
         'getRetention(): sweep cron, batch size, grace default, override rule, alert thresholds, '
         'dry-run.'),
        ('*.spec.ts',
         'effective policy precedence, hold beats policy, grace window, two workers never dispose '
         'the same asset, evidence on failure, unclassified report, statutory minimum refusal.'),
        ('Excluded',
         'NO deletion of another service’s rows, NO storage lifecycle mechanics (39 · ObjectStorage), '
         'NO backup expiry, NO legal decision to hold (recorded only), NO timer of its own '
         '(31 · BackgroundJob), NO @Global().'),
    ]),
    ('Files & dependencies', [
        ('Pattern — naming & dependencies', PATTERN_NAMING),
        ('Service files',
         'src/platform/platform-common/data-retention/ · data-retention.module.ts (exports its '
         'public port only) · config/data-retention.config.ts · '
         'prisma/schema/platform/data-retention.prisma · docs/common/51-data-retention.html'),
        ('Port files (owned)',
         'ports/data-retention.port.ts, ports/retention-disposition.port.ts'),
        ('Adapter files',
         'adapters/data-retention.adapter.ts, adapters/prisma-data-retention.repository.adapter.ts, '
         'adapters/transaction-manager.client.adapter.ts, adapters/request-context.client.adapter.ts, '
         'adapters/tenant-isolation.client.adapter.ts, adapters/calendar.client.adapter.ts, '
         'adapters/outbox.client.adapter.ts, adapters/background-job.client.adapter.ts, '
         'adapters/notification.client.adapter.ts'),
        ('Client transport (default)', CLIENT_TRANSPORT),
        ('Relies on (client adapters)',
         '01 · TransactionManager → adapters/transaction-manager.client.adapter.ts · '
         '02 · RequestContext → adapters/request-context.client.adapter.ts · '
         '05 · TenantIsolation → adapters/tenant-isolation.client.adapter.ts · '
         '07 · Calendar → adapters/calendar.client.adapter.ts · '
         '30 · Outbox → adapters/outbox.client.adapter.ts · '
         '31 · BackgroundJob → adapters/background-job.client.adapter.ts · '
         '46 · Notification → adapters/notification.client.adapter.ts'),
    ]),
]

# fields: (name, type, example, definition, constraint-or-None)
RETENTION_TABLES = [
    {
        'name': 'retention_classes',
        'desc': 'The catalogue of data classes and their default disposition — the one place a '
                '“how long do we keep this” answer starts.',
        'summary': 'Owned by 51 · DataRetention — The catalogue of data classes and their default '
                   'disposition.',
        'fields': [
            ('id', 'uuid', 'rc_7f21', 'surrogate primary key', 'PK'),
            ('code', 'varchar(100)', 'PII_FINANCIAL', 'stable class code referenced by policies and assets', 'UQ(code)'),
            ('name', 'varchar(150)', 'Financial records', 'display name', None),
            ('description', 'text', 'Invoices, payments and their audit trail', 'what the class covers', None),
            ('default_retention_days', 'integer', '2555', 'default retention in days; 0 = keep indefinitely', None),
            ('default_action', 'varchar(30)', 'ANONYMIZE', 'ANONYMIZE, SOFT_DELETE, HARD_DELETE or ARCHIVE', None),
            ('legal_basis', 'varchar(150)?', 'statutory:7y', 'statutory or contractual basis cited in the audit', None),
            ('is_system', 'boolean', 'true', 'true = seeded, cannot be deleted, only superseded', None),
            ('is_active', 'boolean', 'true', 'false retires the class for new assets', None),
            ('created_at', 'timestamptz', '2026-10-04T09:00:00.000Z', 'row creation time', None),
            ('updated_at', 'timestamptz', '2026-10-04T09:00:00.000Z', 'last change (@updatedAt)', '@updatedAt'),
        ],
    },
    {
        'name': 'retention_policies',
        'desc': 'Effective-dated overrides per tenant or company — the specific scope wins, and a '
                'shorter-than-statutory request is refused.',
        'summary': 'Owned by 51 · DataRetention — Effective-dated overrides per tenant or company; '
                   'never below the statutory floor.',
        'fields': [
            ('id', 'uuid', 'rp_7f21', 'surrogate primary key', 'PK'),
            ('tenant_id', 'uuid?', 't_001', 'owning tenant; NULL = applies to every tenant', None),
            ('company_id', 'uuid?', 'c_002', 'owning company; NULL = tenant-wide', None),
            ('class_code', 'varchar(100)', 'PII_FINANCIAL', 'class this policy overrides', 'IX(class_code, is_active)'),
            ('retention_days', 'integer', '3650', 'days from the asset’s key column; overrides the class default', None),
            ('grace_days', 'integer', '30', 'days between soft-delete and purge when the action is HARD_DELETE', None),
            ('action', 'varchar(30)', 'HARD_DELETE', 'ANONYMIZE, SOFT_DELETE, HARD_DELETE or ARCHIVE', None),
            ('jurisdiction', 'varchar(100)?', 'EU', 'legal jurisdiction this override serves', None),
            ('legal_basis', 'varchar(150)?', 'statutory:10y', 'citation for the override', None),
            ('effective_from', 'timestamptz', '2026-10-01T00:00:00.000Z', 'when this version starts to apply', 'UQ(tenant_id, company_id, class_code, effective_from)'),
            ('is_active', 'boolean', 'true', 'false stops the policy applying', None),
            ('created_by', 'varchar(100)', 'u_17', 'actor who made the change (04 · TenantContext)', None),
            ('created_at', 'timestamptz', '2026-09-01T08:00:00.000Z', 'row creation time', None),
            ('updated_at', 'timestamptz', '2026-10-01T08:00:00.000Z', 'last change (@updatedAt)', '@updatedAt'),
            ('version', 'integer', '3', 'optimistic counter; the losing writer re-reads', 'CAS'),
        ],
    },
    {
        'name': 'retention_assets',
        'desc': 'The data-asset registry: every store that holds retained data registers itself '
                'here with its class and its disposition port.',
        'summary': 'Owned by 51 · DataRetention — The data-asset registry: which owning service, '
                   'store and class, and the disposition port 51 calls.',
        'fields': [
            ('id', 'uuid', 'ra_7f21', 'surrogate primary key', 'PK'),
            ('asset_key', 'varchar(200)', 'notification.deliveries', 'unique key: service.table-or-purpose', 'UQ(asset_key)'),
            ('owning_service', 'varchar(100)', '46 · Notification', 'service that owns the rows and implements the disposition port', None),
            ('store_type', 'varchar(30)', 'POSTGRES_TABLE', 'POSTGRES_TABLE, POSTGRES_COLUMNS or OBJECT_STORAGE', None),
            ('target', 'varchar(150)', 'notification_deliveries', 'table name or object purpose', None),
            ('class_code', 'varchar(100)', 'COMMS_LOG', 'retention class governing this asset', 'IX(class_code)'),
            ('scope_column', 'varchar(100)?', 'company_id', 'column that scopes a batch (tenant/company); NULL = global', None),
            ('key_column', 'varchar(100)?', 'created_at', 'column the cutoff is applied to', None),
            ('disposition_handler', 'varchar(200)', 'NotificationDispositionPort', 'the port the owner implements and 51 calls', None),
            ('is_active', 'boolean', 'true', 'false pauses retention for the asset', None),
            ('registered_at', 'timestamptz', '2026-10-04T09:00:00.000Z', 'when the owner registered it', None),
            ('last_evaluated_at', 'timestamptz?', '2026-10-05T02:00:00.000Z', 'last sweep that evaluated the asset', None),
            ('created_at', 'timestamptz', '2026-10-04T09:00:00.000Z', 'row creation time', None),
            ('updated_at', 'timestamptz', '2026-10-04T09:00:00.000Z', 'last change (@updatedAt)', '@updatedAt'),
        ],
    },
    {
        'name': 'retention_legal_holds',
        'desc': 'Legal hold: always wins over policy and blocks disposition of a scope or a single '
                'asset until released.',
        'summary': 'Owned by 51 · DataRetention — Legal holds; always win over policy and block '
                   'disposition until released.',
        'fields': [
            ('id', 'uuid', 'rh_7f21', 'surrogate primary key', 'PK'),
            ('hold_code', 'varchar(100)', 'HOLD_2026_014', 'human-readable hold code', 'UQ(hold_code)'),
            ('case_reference', 'varchar(150)', 'CASE-2026-014', 'legal case or investigation reference', None),
            ('scope_type', 'varchar(20)', 'TENANT', 'TENANT, COMPANY or ASSET', None),
            ('scope_id', 'uuid?', 't_001', 'id of the held scope; NULL when scope_type = ASSET', None),
            ('asset_key', 'varchar(200)?', 'storage.objects', 'asset held when scope_type = ASSET', None),
            ('reason', 'text', 'Litigation hold — do not destroy', 'why the hold exists', None),
            ('placed_by', 'varchar(100)', 'u_04', 'actor who placed the hold', None),
            ('placed_at', 'timestamptz', '2026-10-01T09:00:00.000Z', 'when the hold took effect', None),
            ('expires_at', 'timestamptz?', '2027-10-01T09:00:00.000Z', 'optional expiry; NULL = until released', None),
            ('status', 'varchar(20)', 'ACTIVE', 'ACTIVE, RELEASED or EXPIRED', 'IX(status)'),
            ('released_by', 'varchar(100)?', 'u_04', 'actor who released it', None),
            ('released_at', 'timestamptz?', '—', 'release time', None),
            ('created_at', 'timestamptz', '2026-10-01T09:00:00.000Z', 'row creation time', None),
            ('updated_at', 'timestamptz', '2026-10-01T09:00:00.000Z', 'last change (@updatedAt)', '@updatedAt'),
        ],
    },
    {
        'name': 'retention_runs',
        'desc': 'One row per sweep: what was evaluated, what was due, what was disposed, what a '
                'hold skipped and what failed.',
        'summary': 'Owned by 51 · DataRetention — One row per sweep: evaluated, due, disposed, '
                   'skipped-held and failed counts.',
        'fields': [
            ('id', 'uuid', 'rr_7f21', 'surrogate primary key', 'PK'),
            ('run_code', 'varchar(100)', 'RUN_20261005_0200', 'stable run identifier for support', 'UQ(run_code)'),
            ('started_at', 'timestamptz', '2026-10-05T02:00:00.000Z', 'when the sweep started', None),
            ('finished_at', 'timestamptz?', '2026-10-05T02:00:14.000Z', 'when it ended', None),
            ('status', 'varchar(20)', 'COMPLETED', 'RUNNING, COMPLETED or FAILED', 'IX(status)'),
            ('evaluated_count', 'integer', '42', 'assets evaluated in this run', None),
            ('due_count', 'integer', '7', 'assets whose retention had elapsed', None),
            ('disposed_count', 'integer', '5', 'assets disposed successfully', None),
            ('skipped_held_count', 'integer', '1', 'due assets blocked by a legal hold', None),
            ('failed_count', 'integer', '1', 'disposition calls that failed (retried next run)', None),
            ('triggered_by', 'varchar(100)', 'system:background-job', 'actor or scheduler that triggered the run', None),
            ('correlation_id', 'varchar(100)', 'req_8f21', '04 · RequestContext correlation id', None),
            ('created_at', 'timestamptz', '2026-10-05T02:00:00.000Z', 'row creation time', None),
            ('updated_at', 'timestamptz', '2026-10-05T02:00:14.000Z', 'last change (@updatedAt)', '@updatedAt'),
        ],
    },
    {
        'name': 'retention_dispositions',
        'desc': 'Append-only evidence ledger: one row per disposition call — what was disposed, '
                'under which policy, how many rows and the outcome.',
        'summary': 'Owned by 51 · DataRetention — Append-only evidence of every disposition call: '
                   'policy, cutoff, counts, status and proof.',
        'fields': [
            ('id', 'uuid', 'rd_7f21', 'surrogate primary key', 'PK'),
            ('run_id', 'uuid', 'rr_7f21', 'the sweep that produced this disposition', 'FK retention_runs.id'),
            ('asset_key', 'varchar(200)', 'notification.deliveries', 'asset that was dispositioned', 'IX(asset_key, disposed_at)'),
            ('policy_id', 'uuid?', 'rp_7f21', 'effective policy the call ran under', None),
            ('class_code', 'varchar(100)', 'COMMS_LOG', 'class the asset belongs to', None),
            ('scope_type', 'varchar(20)', 'COMPANY', 'TENANT, COMPANY or ASSET', None),
            ('scope_id', 'uuid?', 'c_002', 'id of the disposed scope', None),
            ('action', 'varchar(30)', 'HARD_DELETE', 'ANONYMIZE, SOFT_DELETE, HARD_DELETE or ARCHIVE', None),
            ('cutoff_at', 'timestamptz', '2026-10-05T00:00:00.000Z', 'rows older than this were in scope', None),
            ('affected_count', 'integer', '1842', 'rows the owner reported disposed', None),
            ('bytes_freed', 'bigint?', '104857600', 'bytes freed when the owner is a byte store (39 · ObjectStorage)', None),
            ('evidence', 'jsonb?', '{"checksum":"sha256:9f31…","batch":"3/3"}', 'owner-provided proof: counts, digests, last cursor', None),
            ('status', 'varchar(20)', 'SUCCEEDED', 'SUCCEEDED, FAILED or SKIPPED_HOLD', 'IX(status)'),
            ('error', 'varchar(500)?', '—', 'failure reason recorded by 51', None),
            ('disposed_at', 'timestamptz', '2026-10-05T02:00:09.000Z', 'when the owner returned the result', None),
            ('created_at', 'timestamptz', '2026-10-05T02:00:09.000Z', 'row creation time', None),
        ],
    },
]


def build_retention_sheet(template_xml, intern):
    """Build the worksheet XML for 51-DataRetention from the sheet-39 template
    (same column widths, fonts and band styles)."""
    import math
    import re

    rows = []
    merges = []
    state = {'n': 0}

    def cell(col, num, style, text=None):
        if text is None:
            return '<c r="%s%d" s="%d"/>' % (col, num, style)
        return '<c r="%s%d" s="%d" t="s"><v>%d</v></c>' % (col, num, style, intern(text))

    def est_ht(pairs):
        lines = 1
        for width, text in pairs:
            lines = max(lines, int(math.ceil(len(text) / max(8.0, width * 1.05))))
        return max(30, int(lines * 15) + 3)

    def add_heading(section):
        state['n'] += 1
        n = state['n']
        rows.append('<row r="%d">%s%s%s%s</row>' % (
            n, cell('A', n, 3, section), cell('B', n, 2), cell('C', n, 2), cell('D', n, 2)))
        merges.append('A%d:D%d' % (n, n))

    def add_body(section, label, text):
        state['n'] += 1
        n = state['n']
        ht = est_ht([(22, section), (36, label), (30, text)])
        rows.append('<row r="%d" ht="%s">%s%s%s</row>' % (
            n, ht, cell('A', n, 4, section), cell('B', n, 4, label), cell('C', n, 4, text)))

    def add_table_row(section, b, c, d=None):
        state['n'] += 1
        n = state['n']
        parts = [cell('A', n, 4, section), cell('B', n, 4, b), cell('C', n, 4, c)]
        if d is not None:
            parts.append(cell('D', n, 4, d))
        pairs = [(22, section), (36, b), (30, c)] + ([(62, d)] if d else [])
        rows.append('<row r="%d" ht="%s">%s</row>' % (n, est_ht(pairs), ''.join(parts)))

    state['n'] = 1
    rows.append('<row r="1">%s%s%s%s</row>' % (
        cell('A', 1, 1, RETENTION_TITLE), cell('B', 1, 2), cell('C', 1, 2), cell('D', 1, 2)))
    merges.append('A1:D1')

    for section, items in RETENTION_SECTIONS:
        add_heading(section)
        for label, text in items:
            add_body(section, label, text)
        if section == 'Tables':
            for t in RETENTION_TABLES:
                add_table_row('Tables', t['name'], t['desc'])
                add_table_row('Tables', 'Field', 'Example')
                for f in t['fields']:
                    add_table_row('Tables', '%s %s' % (f[0], f[1]), f[2], f[3])

    n = state['n']
    head_i = template_xml.find('<sheetData>')
    head = template_xml[:head_i]
    head = re.sub(r'<dimension ref="[^"]+"/>', '<dimension ref="A1:D%d"/>' % n, head)
    tail = ('<mergeCells count="%d">%s</mergeCells>'
            '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0" footer="0"/>'
            '<pageSetup orientation="landscape"/></worksheet>') % (
        len(merges), ''.join('<mergeCell ref="%s"/>' % m for m in merges))
    return head + '<sheetData>' + ''.join(rows) + '</sheetData>' + tail
