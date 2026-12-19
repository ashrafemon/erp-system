#!/usr/bin/env python3
"""
split-workbooks.py — split `Common Services.xlsx` into 13 category workbooks.

  one sheet = one service = one module (unchanged content, unchanged styling)
  one workbook = one category (filing only — never a runtime grouping)

Also applies the release infrastructure decisions to the adapter defaults
(RabbitMQ via @golevelup/nestjs-rabbitmq, Zod, Puppeteer, AWS SNS for SMS+Push,
node:crypto with AWS KMS planned, AWS Secrets Manager).

Run from the repo root:
    python3 tools/split-workbooks.py           # writes ../workbooks/*.xlsx
    python3 tools/split-workbooks.py --dry-run # report only

The source workbook is never modified.
"""
import os
import re
import sys
import math
import html
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SRC = os.path.join(os.path.dirname(ROOT), 'Common Services.xlsx')
OUT = os.path.join(os.path.dirname(ROOT), 'workbooks')
DRY = '--dry-run' in sys.argv

# ── 13 categories + meta (sheet numbers are the service numbers) ─────────────
CATEGORIES = [
    ('00-meta', None),  # filled below, not a service category
    ('01-runtime-and-tenancy', [1, 2, 4, 5]),
    ('02-http-client', [3]),
    ('03-reference-data', [6, 7, 8, 9, 10, 11, 12]),
    ('04-data-contracts', [13, 14, 21, 25]),
    ('05-security-and-secrets', [15, 16, 17]),
    ('06-cache-lock-idempotency', [18, 19, 20]),
    ('07-numbering', [22]),
    ('08-messaging', [23, 24, 26, 27, 28, 29, 30]),
    ('09-jobs-and-scheduling', [31, 32, 33, 34, 35, 43]),
    ('10-workflow', [36, 37]),
    ('11-storage', [39, 40]),
    ('12-documents', [38, 41, 42, 44]),
    ('13-notification', [45, 46, 47, 48, 49, 50]),
]
META_SHEETS = [51, 52, 53]  # Links, DB Tables, RoughWork

# ── release infrastructure decisions (sheet_no, old, new, mode) ─────────────
# mode 'exact' = whole cell text equals old; 'sub' = substring replacement.
RULES = [
    # 13 DataValidation → Zod
    (13, 'None — pure library', 'Schema engine — ValidationPort', 'exact'),
    (13,
     'Default: in-module schema engine (TypeScript, no runtime dependency) · '
     'Alternatives: Zod, AJV or class-validator behind ValidationPort if adopted · '
     'Swapping = add/replace the adapter inside this service only.',
     'Default: Zod schema engine (zod) · Alternatives: AJV or class-validator behind '
     'ValidationPort · Swapping = add/replace the adapter inside this service only.',
     'exact'),
    (13, 'adapters/data-validation.adapter.ts, adapters/re2-regex.adapter.ts',
     'adapters/data-validation.adapter.ts, adapters/zod-validation.adapter.ts, '
     'adapters/re2-regex.adapter.ts', 'sub'),

    # 15 Encryption → node:crypto, AWS KMS planned
    (15,
     'Default: AWS KMS adapter (@aws-sdk/client-kms) · Alternatives: HashiCorp Vault Transit, '
     'Azure Key Vault, local-dev software key · Selected by ENCRYPTION_PROVIDER; key material '
     'stays in the provider.',
     'Default: Node crypto key provider (node:crypto) · Alternatives: AWS KMS adapter '
     '(@aws-sdk/client-kms) (planned), HashiCorp Vault Transit, Azure Key Vault, local-dev '
     'software key · Selected by ENCRYPTION_PROVIDER; key material stays in the provider.',
     'exact'),
    (15, 'AWS_KMS | VAULT | AZURE_KV | LOCAL_DEV — selects the key-provider adapter.',
     'NODE_CRYPTO | AWS_KMS | VAULT | AZURE_KV | LOCAL_DEV — selects the key-provider adapter.',
     'exact'),
    (15, 'adapters/ kms/ aws-kms.adapter.ts · vault-transit.adapter.ts · local-dev.adapter.ts',
     'adapters/ kms/ node-crypto.adapter.ts · aws-kms.adapter.ts · vault-transit.adapter.ts · '
     'local-dev.adapter.ts', 'exact'),
    (15, 'a key-encryption key in a managed KMS',
     'a key-encryption key in the key provider (node:crypto now, AWS KMS planned)', 'sub'),
    (15, 'Key material never leaves the KMS boundary.',
     'Key material never leaves the key provider.', 'sub'),
    (15, 'adapters/encryption.adapter.ts, adapters/aws-kms.adapter.ts',
     'adapters/encryption.adapter.ts, adapters/node-crypto.adapter.ts, adapters/aws-kms.adapter.ts',
     'sub'),

    # 16 KeyManagement → node:crypto, AWS KMS planned
    (16,
     'Default: AWS KMS adapter (create / describe / schedule destruction) · Alternatives: '
     'Vault Transit, Azure Key Vault, local-dev adapter · Keys are never exported.',
     'Default: Node crypto key store adapter (node:crypto; create / describe / rotate; KEK '
     'wrapped in DB) · Alternatives: AWS KMS adapter (@aws-sdk/client-kms) (planned), Vault '
     'Transit, Azure Key Vault, local-dev adapter · Keys are never exported.',
     'exact'),
    (16, 'AWS_KMS | VAULT | AZURE_KV | LOCAL_DEV — selects the KMS adapter.',
     'NODE_CRYPTO | AWS_KMS | VAULT | AZURE_KV | LOCAL_DEV — selects the KMS adapter.', 'exact'),
    (16, 'adapters/ kms/ aws-kms.adapter.ts · vault-kms.adapter.ts · local-dev.adapter.ts',
     'adapters/ kms/ node-crypto.adapter.ts · aws-kms.adapter.ts · vault-kms.adapter.ts · '
     'local-dev.adapter.ts', 'exact'),
    (16, 'Key material stays in the external KMS;',
     'Key material stays in the key provider (node:crypto now, AWS KMS planned);', 'sub'),
    (16, 'plaintext keys exist only inside the KMS boundary.',
     'plaintext keys exist only inside the key provider.', 'sub'),
    (16, 'adapters/key-management.adapter.ts, adapters/aws-kms.adapter.ts',
     'adapters/key-management.adapter.ts, adapters/node-crypto.adapter.ts, '
     'adapters/aws-kms.adapter.ts', 'sub'),

    # 17 SecretManagement → AWS Secrets Manager
    (17,
     'Default: HashiCorp Vault adapter · Alternatives: AWS Secrets Manager, Azure Key Vault, '
     'ENV adapter (dev only) · Values never stored locally.',
     'Default: AWS Secrets Manager adapter (@aws-sdk/client-secrets-manager) · Alternatives: '
     'HashiCorp Vault, Azure Key Vault, ENV adapter (dev only) · Values never stored locally.',
     'exact'),
    (17, 'VAULT | AWS_SECRETS_MANAGER | AZURE_KEY_VAULT | ENV — selects the provider adapter.',
     'AWS_SECRETS_MANAGER | VAULT | AZURE_KEY_VAULT | ENV — selects the provider adapter.',
     'exact'),
    (17,
     'adapters/ providers/ vault.adapter.ts · aws-secrets-manager.adapter.ts · '
     'azure-key-vault.adapter.ts · env.adapter.ts',
     'adapters/ providers/ aws-secrets-manager.adapter.ts · vault.adapter.ts · '
     'azure-key-vault.adapter.ts · env.adapter.ts', 'exact'),
    (17, 'adapters/secret-management.adapter.ts, adapters/vault.adapter.ts',
     'adapters/secret-management.adapter.ts, adapters/aws-secrets-manager.adapter.ts, '
     'adapters/vault.adapter.ts', 'sub'),

    # 24 MessageBroker → @golevelup/nestjs-rabbitmq
    (24,
     'Default: RabbitMQ via amqplib · Alternatives: Kafka (kafkajs), AWS SQS/SNS, NATS, '
     'Redis Streams adapter · Selected by config; publisher/consumer code unchanged.',
     'Default: RabbitMQ via @golevelup/nestjs-rabbitmq · Alternatives: Kafka (kafkajs), '
     'AWS SQS/SNS, NATS, Redis Streams adapter · Selected by config; publisher/consumer code '
     'unchanged.', 'exact'),
    (24,
     'Default: amqplib connection/channel manager · Alternatives: matching adapter for the '
     'chosen broker · Reconnect/backoff stays local.',
     'Default: @golevelup/nestjs-rabbitmq connection/channel manager (AmqpConnection) · '
     'Alternatives: matching adapter for the chosen broker · Reconnect/backoff stays local.',
     'exact'),
    (24, 'amqplib / kafkajs / SQS SDKs are ESLint-banned; only src/infrastructure wraps them.',
     '@golevelup/nestjs-rabbitmq / kafkajs / SQS SDKs are ESLint-banned; only '
     'src/infrastructure wraps them.', 'exact'),
    (24, 'adapters/amqplib-broker.adapter.ts', 'adapters/golevelup-rabbitmq.adapter.ts', 'sub'),

    # 26 MessageConsumer
    (26,
     'Default: platform MessageBroker client adapter (amqplib) · Alternatives: client adapter '
     'for the chosen broker · Offset runtime sees the port only.',
     'Default: platform MessageBroker client adapter (@golevelup/nestjs-rabbitmq) · '
     'Alternatives: client adapter for the chosen broker · Offset runtime sees the port only.',
     'exact'),

    # 30 Outbox
    (30, '(amqplib)', '(@golevelup/nestjs-rabbitmq)', 'sub'),

    # 37 Saga plan validator → Zod
    (37, 'Default: in-module JSON schema validator · Alternatives: AJV or Zod adapter.',
     'Default: Zod schema validator (zod) · Alternatives: AJV adapter.', 'exact'),

    # 42 DocumentGeneration → Puppeteer PDF
    (42,
     'Default: pdfkit (PDF), SheetJS xlsx (XLSX), csv-stringify + Node streams (CSV), '
     'HTML builder · Alternatives: Puppeteer/Playwright PDF adapter, exceljs XLSX adapter, '
     'other CSV adapter · One adapter per format, registered in the format registry; '
     'swapping adds an adapter only.',
     'Default: Puppeteer (PDF), SheetJS xlsx (XLSX), csv-stringify + Node streams (CSV) · '
     'Alternatives: pdfkit PDF adapter, exceljs XLSX adapter, other CSV adapter · One adapter '
     'per format, registered in the format registry; swapping adds an adapter only.', 'exact'),
    (42, 'adapters/pdfkit.engine.ts', 'adapters/puppeteer.engine.ts', 'sub'),

    # 48 SMS → AWS SNS
    (48,
     'Default: Twilio adapter (twilio SDK) · Alternatives: Vonage, MessageBird, local '
     'aggregator adapters · Same SmsChannelPort contract; segment encoding inside the adapter.',
     'Default: AWS SNS adapter (@aws-sdk/client-sns) · Alternatives: Twilio adapter (twilio '
     'SDK), Vonage, MessageBird, local aggregator adapters · Same SmsChannelPort contract; '
     'segment encoding inside the adapter.', 'exact'),
    (48, 'adapters/sms.adapter.ts, adapters/twilio-sms.adapter.ts',
     'adapters/sms.adapter.ts, adapters/sns-sms.adapter.ts, adapters/twilio-sms.adapter.ts',
     'sub'),

    # 49 Push → AWS SNS
    (49,
     'Default: Firebase Admin FCM adapter (firebase-admin) · Alternatives: OneSignal adapter '
     '(onesignal-node), APNs adapter (http2), Web Push adapter (web-push) — each provider is '
     'a separate adapter implementing PushGatewayPort · Token invalidation feedback stays in '
     'the adapter; PushChannelPort unchanged.',
     'Default: AWS SNS adapter (@aws-sdk/client-sns, platform endpoints) · Alternatives: '
     'Firebase Admin FCM adapter (firebase-admin), OneSignal adapter (onesignal-node), APNs '
     'adapter (http2), Web Push adapter (web-push) — each provider is a separate adapter '
     'implementing PushGatewayPort · Token invalidation feedback stays in the adapter; '
     'PushChannelPort unchanged.', 'exact'),
    (49,
     'adapters/push.adapter.ts, adapters/firebase-fcm.adapter.ts',
     'adapters/push.adapter.ts, adapters/sns-push.adapter.ts, adapters/firebase-fcm.adapter.ts',
     'sub'),
    (49, 'adapters/gateways/ apns.adapter.ts · fcm.adapter.ts',
     'adapters/gateways/ sns-push.adapter.ts · apns.adapter.ts · fcm.adapter.ts', 'exact'),
    (49, 'IOS=APNS, ANDROID=FCM, WEB=FCM — per-platform routing; a missing platform is a boot failure.',
     'IOS=APNS, ANDROID=FCM, WEB=FCM — per-platform routing through AWS SNS platform '
     'applications; a missing platform is a boot failure.', 'exact'),

    # 53 RoughWork — release defaults note
    (53,
     'Firebase Admin FCM with OneSignal/APNs/Web Push adapters.',
     'AWS SNS for SMS and Push (alternatives Twilio, Firebase Admin FCM, APNs, Web Push), '
     'RabbitMQ via @golevelup/nestjs-rabbitmq, Zod for validation, Puppeteer for PDF, '
     'AWS Secrets Manager for secrets, node:crypto for key management (AWS KMS planned).',
     'sub'),
]


# ── Independence contract rows appended to every service sheet ──────────────
INDEPENDENCE = (
    'Own port, own adapter, own client/config and own failure domain — no shared adapter, '
    'client or key namespace. Neighbours are called through their public ports via client '
    'adapters only (in-process DI today, HTTP adapter if split); swapping infrastructure = '
    'one adapter file + one DI binding inside this service.'
)

DRIVER_FAILURE = {
    1: ('TRANSACTION_DEFAULT_PROPAGATION · TRANSACTION_DEFAULT_ISOLATION · TRANSACTION_TIMEOUT_MS · TRANSACTION_MAX_WAIT_MS · TRANSACTION_SQL_FLAVOR',
        'Mandatory without an active transaction fails; timeout or maxWait exceeded rolls back and returns the error; pool exhausted fails the request — never a write outside a boundary.'),
    2: ('none — in-process (nestjs-cls AsyncLocalStorage)',
        'Missing context fails fast at the boundary (no fallback tenant/user); never cached in a singleton.'),
    3: ('HTTP_REQUEST_TIMEOUT_MS · HTTP_REQUEST_RETRY_* · HTTP_REQUEST_BASE_URLS / HTTP_REQUEST_ALLOWED_HOSTS',
        'Timeout or 5xx is retried per policy then returned as a typed error; an unlisted host is refused before any call; no external call bypasses the adapter.'),
    4: ('TENANT_TOKEN_JWKS_URL · TENANT_TOKEN_CACHE_TTL',
        'Missing or invalid token → 401; JWKS unreachable → fail closed (cached keys used only until TTL).'),
    5: ('TENANT_ISOLATION_MODE (STRICT | READ_REPLICA | GLOBAL)',
        'No tenant scope → the query is refused (fail closed); an isolation-mode mismatch rejects the write.'),
    6: ('none — IANA tz database from the Node runtime',
        'Unknown zone → refused, never guessed; no default timezone.'),
    7: ('CALENDAR_CACHE_TTL',
        'Cache miss → DB; DB unavailable → the request fails (no silent default calendar).'),
    8: ('FISCAL_YEAR_START_MONTH · FISCAL_PERIOD_PATTERN',
        'Locked or unknown period → posting refused; cache miss → DB.'),
    9: ('CURRENCY_CACHE_TTL',
        'Unknown or retired currency → refused; cache miss → DB.'),
    10: ('EXCHANGE_RATE_MAX_QUOTE_AGE_HOURS · strict_stale · allow_inverse',
         'No quote inside the effective window → conversion refused (never approximated); stale quote → flagged or refused per policy.'),
    11: ('none — ISO 3166 seed by migration',
         'Cache miss → DB; unknown country or subdivision code → refused.'),
    12: ('UOM_CACHE_TTL',
         'Unknown unit → refused; a conversion the catalogue does not define → typed error, never a silent 1:1.'),
    13: ('none — Zod engine in-process',
         'Invalid contract → 422 violation list; input is never coerced silently.'),
    14: ('none — in-module canonical JSON codec',
         'Unserializable value → refused (no partial or lossy JSON).'),
    15: ('ENCRYPTION_PROVIDER (NODE_CRYPTO now, AWS_KMS planned) · ENCRYPTION_ALLOW_LOCAL_PROVIDER',
         'Key provider unavailable → fail closed (encrypt/decrypt refused); plaintext is never persisted or logged.'),
    16: ('KEYS_PROVIDER (NODE_CRYPTO now, AWS_KMS planned) · KEYS_ALLOW_LOCAL_PROVIDER',
         'Unknown key or version → denied; provider down → fail closed; the grace window keeps retired versions decryptable.'),
    17: ('SECRETS_PROVIDER (AWS_SECRETS_MANAGER | VAULT | AZURE_KEY_VAULT | ENV) · SECRETS_ALLOW_ENV_PROVIDER',
         'Secret unavailable → fail closed (no empty or default credential); cached values expire on the hard TTL.'),
    18: ('CACHE_DRIVER=redis|memory · CACHE_REDIS_URL',
         'Miss → DB; Redis down → treated as a miss, the request still succeeds.'),
    19: ('LOCK_DRIVER=redis|postgres|memory · LOCK_REDIS_URL',
         'Lock store unavailable → fail closed (the critical section is refused, not run unlocked).'),
    20: ('IDEMPOTENCY_DRIVER=postgres|redis|memory',
         'Store unavailable → fail closed (a duplicate-risk write is refused); own unique index, no dependency on 19.'),
    21: ('DUPLICATE_TRIGRAM_THRESHOLD',
         'Store unavailable → the check fails (never assumed unique); matches are advisory until confirmed.'),
    22: ('NUMBERING_SEQUENCE_*',
         'Sequence unavailable → the operation fails (never a duplicate or recycled number).'),
    23: ('none — in-process EventEmitter',
         'A listener error is isolated and logged; best effort only — durability belongs to 30 Outbox.'),
    24: ('MESSAGE_BROKER_URL · MESSAGE_BROKER_EXCHANGE · MESSAGE_BROKER_PUBLISH_TIMEOUT_MS',
         'Publish failure returns to the caller and the Outbox row is retried; broker down → outbox retains the rows.'),
    25: ('MESSAGE_CACHE_TTL',
         'Unknown code → the code is returned and logged; cache miss → DB.'),
    26: ('MESSAGE_CONSUMER_PREFETCH · MESSAGE_CONSUMER_POLL_INTERVAL_MS · ack timeout',
         'Handler failure → retry then DLQ; broker down → subscriptions pause and resume without loss.'),
    27: ('RETRY_* policy per operation',
         'Missing policy → default exponential backoff; a permanent error is not retried and ends in the DLQ.'),
    28: ('DLQ_* retention',
         'Redrive failure → the row stays parked and an alert goes through 46 Notification; nothing is deleted silently.'),
    29: ('none — Postgres inbox table',
         'Inbox store unavailable → fail closed (the message is not processed without dedupe).'),
    30: ('OUTBOX_POLL_INTERVAL_MS · OUTBOX_BATCH_SIZE · OUTBOX_MAX_ATTEMPTS',
         'Publish failure → the row is kept and backed off; rows are never dropped; a stuck row is visible on health.'),
    31: ('JOB_QUEUE_* · BullMQ + ioredis (JOB_REDIS_URL)',
         'Redis down → the DB row stays PENDING and the sweeper re-adds it (slower, never lost); job failure → retry then DLQ.'),
    32: ('SCHEDULER_* (misfire window)',
         'Clock or rule failure → the tick is skipped and logged; the misfire window comes from 07 Calendar.'),
    33: ('JOB_SCHEDULING_*',
         'Invalid cron or rrule → refused at save time; scheduler unavailable → schedules persist and resume.'),
    34: ('RECURRING_*',
         'Invalid rule → refused at save; next-instant failure → the occurrence is skipped and logged.'),
    35: ('BATCH_CHUNK_SIZE · BATCH_*',
         'Chunk failure → job retry from the recorded position; the partial result is recorded, never reported as complete.'),
    36: ('EVENT_TRIGGER_*',
         'Condition evaluation error → logged and skipped (never fires blind); action failure → job retry / DLQ.'),
    37: ('SAGA_* · SAGA_RECOVERY_*',
         'Step failure → compensation runs in reverse order; a stuck instance is recovered by the recovery scanner.'),
    38: ('TEMPLATE_CACHE_TTL',
         'Template missing or invalid → render refused; cache miss → DB.'),
    39: ('STORAGE_* (S3 bucket/region) · STORAGE_SCAN_*',
         'Provider down → upload fails; virus scan failure → the file is quarantined (fail closed).'),
    40: ('FILE_* retention',
         'Ledger write failure → the operation fails; orphaned bytes are swept from 39 ObjectStorage.'),
    41: ('DOCUMENT_*',
         'Numbering failure → the document is refused; signing failure keeps the draft unsigned.'),
    42: ('DOCGEN_* (sync bounds, async limits) · Puppeteer engine',
         'Render failure → job retry; above the sync bound the request is queued instead of rendered inline.'),
    43: ('IMPORT_MAX_ROWS · IMPORT_*',
         'Row violation → staged rejection with reasons; a partial import never commits.'),
    44: ('EXPORT_* batch size',
         'Stream failure → job retry; an incomplete file is deleted, never published.'),
    45: ('PREFERENCE_DEFAULT_* · PREFERENCE_CACHE_TTL',
         'Preference store unavailable → the configured default policy applies and the fallback is logged.'),
    46: ('NOTIFICATION_* retry budget',
         'Channel failure → retry then DLQ; the delivery row keeps the state; a late ACCEPTED is reconciled, not resent.'),
    47: ('EMAIL_GATEWAY=ses|smtp · SMTP/SES credentials via 17',
         'Provider timeout after accept → UNKNOWN, 46 decides the retry; a duplicate send is refused.'),
    48: ('SMS_GATEWAY=sns|twilio · SMS_SEND_TIMEOUT_MS · SMS_MAX_SEGMENTS',
         'Timeout after accept → UNKNOWN (no blind retry); provider error → classified retryable or permanent.'),
    49: ('PUSH_GATEWAYS (IOS=APNS, ANDROID=FCM, WEB=FCM via AWS SNS) · PUSH_SEND_TIMEOUT_MS',
         'Timeout → UNKNOWN and not retried past the budget; unregistered token → retired, not retried.'),
    50: ('none — in-process',
         'Delivery row missing → PENDING until 46 commits; no network call, nothing leaves the process.'),
}

NEW_ROWS = [('Driver / env', 'driver'), ('Failure policy', 'failure'), ('Independence', 'independence')]


def esc(s):
    return (s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))


def load():
    z = zipfile.ZipFile(SRC)
    ss = z.read('xl/sharedStrings.xml').decode('utf-8')
    m = re.search(r'(<sst\b[^>]*>)(.*)(</sst>)', ss, re.S)
    head, body, tail = m.group(1), m.group(2), m.group(3)
    entries = re.findall(r'<si\b.*?</si>', body, re.S)
    texts = [html.unescape(''.join(re.findall(r'<t[^>]*>(.*?)</t>', e, re.S)))
             for e in entries]
    return z, head, entries, texts, tail


def main():
    z, sst_head, si_entries, texts, sst_tail = load()
    wb = z.read('xl/workbook.xml').decode('utf-8')
    sheet_defs = re.findall(r'<sheet\b[^>]*/>', wb)
    sheet_names = {}
    for sd in sheet_defs:
        nm = re.search(r'name="([^"]+)"', sd).group(1)
        sid = int(re.search(r'sheetId="(\d+)"', sd).group(1))
        sheet_names[sid] = html.unescape(nm)

    # shared-string pool: original entries + appended replacements
    new_entries = list(si_entries)
    new_texts = list(texts)
    lookup = {t: i for i, t in enumerate(new_texts)}

    def intern(text):
        if text in lookup:
            return lookup[text]
        idx = len(new_entries)
        new_entries.append('<si><t xml:space="preserve">%s</t></si>' % esc(text))
        new_texts.append(text)
        lookup[text] = idx
        return idx

    # per-sheet map: old shared-string index -> new shared-string index
    sheet_maps = {}
    applied = {}
    for sheet_no, old, new, mode in RULES:
        smap = sheet_maps.setdefault(sheet_no, {})
        hits = 0
        for idx, t in enumerate(texts):
            if mode == 'exact':
                if t != old:
                    continue
                nt = new
            else:
                if old not in t:
                    continue
                nt = t.replace(old, new)
            if idx in smap:
                cur = new_texts[smap[idx]]
                nt = nt if mode == 'exact' else cur.replace(old, new)
            smap[idx] = intern(nt)
            hits += 1
        applied.setdefault(sheet_no, []).append((old[:48], hits))

    def insert_rows(raw, sheet_no):
        """Append Driver / Failure policy / Independence rows at the end of the
        Infrastructure section (shifts following rows, merges and dimension)."""
        m = re.search(r'(<sheetData>)(.*?)(</sheetData>)', raw, re.S)
        body = m.group(2)
        infos = []
        for rm in re.finditer(r'<row\b[^>]*?(?:/>|>.*?</row>)', body, re.S):
            rx = rm.group(0)
            rn = int(re.search(r'<row\b[^>]*\br="(\d+)"', rx).group(1))
            nvalued = len(re.findall(r'<c\b[^>]*\bt="s"[^>]*><v>\d+</v></c>', rx))
            am = re.search(r'<c r="A%d"[^>]*t="s"[^>]*><v>(\d+)</v></c>' % rn, rx)
            a_idx = int(am.group(1)) if am else None
            infos.append((rn, rx, nvalued, a_idx))
        start = None
        for i, (rn, rx, nv, ai) in enumerate(infos):
            if nv == 1 and ai is not None and new_texts[ai] == 'Infrastructure':
                start = i
                break
        if start is None:
            return raw
        insert_num = None
        for rn, rx, nv, ai in infos[start + 1:]:
            if nv == 1 and ai is not None:
                insert_num = rn
                break
        if insert_num is None:
            insert_num = max(i[0] for i in infos) + 1
        drv, fail = DRIVER_FAILURE[sheet_no]
        infra_idx = intern('Infrastructure')
        new_rows = []
        for k, (label, text) in enumerate(
                [('Driver / env', drv), ('Failure policy', fail),
                 ('Independence', INDEPENDENCE)]):
            n = insert_num + k
            lidx, tidx = intern(label), intern(text)
            ht = max(30, int(math.ceil(len(text) / 26.0)) * 15)
            new_rows.append(
                '<row r="%d" ht="%s"><c r="A%d" s="4" t="s"><v>%d</v></c>'
                '<c r="B%d" s="4" t="s"><v>%d</v></c>'
                '<c r="C%d" s="4" t="s"><v>%d</v></c></row>'
                % (n, ht, n, infra_idx, n, lidx, n, tidx))
        out, inserted = [], False
        for rn, rx, nv, ai in infos:
            if rn >= insert_num:
                if not inserted:
                    out.extend(new_rows)
                    inserted = True
                nn = rn + 3
                rx = re.sub(r'(<row\b[^>]*\br=")%d(")' % rn,
                            r'\g<1>%d\g<2>' % nn, rx, count=1)
                rx = re.sub(r'(<c r="[A-Z]+)%d(")' % rn,
                            r'\g<1>%d\g<2>' % nn, rx)
            out.append(rx)
        if not inserted:
            out.extend(new_rows)
        new_raw = raw[:m.start(2)] + ''.join(out) + raw[m.end(2):]

        def shift_ref(m2):
            c1, r1, c2, r2 = m2.groups()
            r1i, r2i = int(r1), int(r2)
            if r1i >= insert_num:
                r1i += 3
            if r2i >= insert_num:
                r2i += 3
            return 'ref="%s%d:%s%d"' % (c1, r1i, c2, r2i)

        return re.sub(r'ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', shift_ref, new_raw)

    # rewrite every worksheet xml: append contract rows, then apply text map
    def rewrite_sheet(sheet_no):
        raw = z.read('xl/worksheets/sheet%d.xml' % sheet_no).decode('utf-8')
        if sheet_no in DRIVER_FAILURE:
            raw = insert_rows(raw, sheet_no)
        smap = sheet_maps.get(sheet_no)
        if not smap:
            return raw

        def repl(m):
            c_open, idx = m.group(1), int(m.group(2))
            return '%s<v>%d</v></c>' % (c_open, smap.get(idx, idx))

        return re.sub(r'(<c\b[^>]*\bt="s"[^>]*>)<v>(\d+)</v></c>', repl, raw)

    # shared strings are compacted per workbook inside build()
    def compact_sst(used, refs):
        head = re.sub(r'uniqueCount="\d+"', 'uniqueCount="%d"' % len(used), sst_head)
        head = re.sub(r'count="\d+"', 'count="%d"' % refs, head)
        return head + ''.join(new_entries[i] for i in used) + sst_tail

    ct_orig = z.read('[Content_Types].xml').decode('utf-8')
    rels_orig = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    tail_rels = ''.join(re.findall(r'<Relationship Id="rId(5[4-9]|6\d)"[^>]*/>', rels_orig)
                        and re.findall(r'<Relationship Id="rId(?:5[4-9]|6\d)"[^>]*/>', rels_orig))
    # safer: take styles/theme/sharedStrings relationships explicitly
    tail_rels = ''
    for t in ('styles.xml', 'theme/theme1.xml', 'sharedStrings.xml'):
        m = re.search(r'<Relationship [^>]*Target="%s"[^>]*/>' % re.escape(t), rels_orig)
        tail_rels += m.group(0)

    def build(fname, sheet_nos):
        # 1) rewrite cells with the sheet-scoped replacement map
        sheet_xml = {no: rewrite_sheet(no) for no in sheet_nos}

        # 2) compact the shared-string pool to only what this workbook references
        seen, used = set(), []
        for xml in sheet_xml.values():
            for m in re.finditer(r'<c\b[^>]*\bt="s"[^>]*><v>(\d+)</v></c>', xml):
                i = int(m.group(1))
                if i not in seen:
                    seen.add(i)
                    used.append(i)
        used.sort()
        compact = {old: new for new, old in enumerate(used)}
        refs = [0]

        def compact_cells(xml):
            def r(m):
                refs[0] += 1
                return '%s<v>%d</v></c>' % (m.group(1), compact[int(m.group(2))])
            return re.sub(r'(<c\b[^>]*\bt="s"[^>]*>)<v>(\d+)</v></c>', r, xml)

        sheet_xml = {no: compact_cells(xml) for no, xml in sheet_xml.items()}
        sst = compact_sst(used, refs[0])

        sheet_entries = []
        rels = []
        for pos, no in enumerate(sheet_nos, start=1):
            rid = 'rId%d' % pos
            sheet_entries.append('<sheet name="%s" sheetId="%d" r:id="%s"/>' % (
                esc(sheet_names[no]), pos, rid))
            rels.append(
                '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/'
                '2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (rid, no))
        n = len(sheet_nos)
        for k, t in enumerate(('styles.xml', 'theme/theme1.xml', 'sharedStrings.xml'), start=1):
            m = re.search(r'<Relationship [^>]*Target="%s"[^>]*/>' % re.escape(t), rels_orig)
            rels.append(re.sub(r'Id="rId\d+"', 'Id="rId%d"' % (n + k), m.group(0)))
        wb_xml = wb.replace(
            re.search(r'<sheets>.*</sheets>', wb, re.S).group(0),
            '<sheets>' + ''.join(sheet_entries) + '</sheets>')
        wb_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                   'relationships">' + ''.join(rels) + '</Relationships>')
        keep = {'/xl/worksheets/sheet%d.xml' % no for no in sheet_nos}

        def ct_filter(m):
            part = re.search(r'PartName="([^"]+)"', m.group(0)).group(1)
            if part.startswith('/xl/worksheets/'):
                return m.group(0) if part in keep else ''
            return m.group(0)

        ct = re.sub(r'<Override [^>]*/>', ct_filter, ct_orig)
        zip_path = os.path.join(OUT, fname + '.xlsx')
        if DRY:
            print('would write', fname, '←', [sheet_names[x] for x in sheet_nos])
            return
        os.makedirs(OUT, exist_ok=True)
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as o:
            o.writestr('[Content_Types].xml', ct)
            o.writestr('_rels/.rels', z.read('_rels/.rels'))
            o.writestr('docProps/app.xml', z.read('docProps/app.xml'))
            o.writestr('docProps/core.xml', z.read('docProps/core.xml'))
            o.writestr('xl/workbook.xml', wb_xml)
            o.writestr('xl/_rels/workbook.xml.rels', wb_rels)
            o.writestr('xl/styles.xml', z.read('xl/styles.xml'))
            o.writestr('xl/theme/theme1.xml', z.read('xl/theme/theme1.xml'))
            o.writestr('xl/sharedStrings.xml', sst)
            for no in sheet_nos:
                o.writestr('xl/worksheets/sheet%d.xml' % no, sheet_xml[no])
                part = 'xl/worksheets/_rels/sheet%d.xml.rels' % no
                if part in z.namelist():
                    o.writestr(part, z.read(part))
        print('wrote', os.path.relpath(zip_path, os.path.dirname(ROOT)),
              '·', len(sheet_nos), 'sheets ·', ', '.join(sheet_names[x] for x in sheet_nos))

    build('00-meta', META_SHEETS)
    for fname, nos in CATEGORIES:
        if nos is None:
            continue
        build(fname, nos)

    print('\nreplacement hits per sheet:')
    for no in sorted(applied):
        for old, hits in applied[no]:
            print('  sheet %-2d %-50s %d' % (no, old, hits))


if __name__ == '__main__':
    main()
