import { CONFIGURATIONS, type Configuration } from "../mcp/tool-configurations.js";
import { z } from "zod";
import { AccountingSchema, type AccountingConfig } from "./accounting.js";
import { homedir } from "node:os";
import { resolve, join } from "node:path";

/**
 * Конфигурация сервера. Поддерживает несколько баз 1С одновременно.
 *
 * Способы задать базы в .env:
 *  1) Одна база (обратная совместимость):
 *       ODATA_BASE_URL / ODATA_USERNAME / ODATA_PASSWORD  → база "default"
 *  2) Несколько баз — индексируются по <ИМЯ> в названии переменной:
 *       ODATA_DB_BUH_BASE_URL / ODATA_DB_BUH_USERNAME / ODATA_DB_BUH_PASSWORD
 *       ODATA_DB_BUH_LABEL   (необязательно — человекочитаемое название)
 *       ODATA_DB_TORG_BASE_URL / ...
 *       ODATA_DEFAULT_DB=buh (необязательно; иначе первая по алфавиту)
 */

export interface ConnectionConfig {
  name: string;
  label?: string;
  baseUrl: string;
  username: string;
  /** Пароль из настроек. Без него — команда, хранилище ОС или окно (secrets/password.ts). */
  password?: string | undefined;
  /** Команда, которая печатает пароль (менеджер паролей). */
  passwordCommand?: string | undefined;
  /** Переменная пароля этой базы: ODATA_PASSWORD или ODATA_DB_<ИМЯ>_PASSWORD. */
  passwordEnv?: string | undefined;
  /** Разрешена ли запись в эту базу (POST/PATCH). По умолчанию false. */
  writable: boolean;
  /** Переменная, которой включается запись в эту базу: ODATA_WRITABLE (одна база) или ODATA_DB_<ИМЯ>_WRITABLE. */
  writableEnv?: string;
  /** Читать только записи, разрешённые пользователю 1С (RLS): src/odata/allowed-only.ts. */
  allowedOnly?: boolean;
  /** Токен HTTP, которому видна только эта база. */
  httpToken?: string | undefined;
  accounting?: AccountingConfig;
  /** Явное значение только для этой базы; иначе используется общая настройка. */
  regulatedCurrencyCode?: string;
}

export interface Behavior {
  timeoutMs: number;
  /** Таймаут записи (POST, PATCH, проведение); без него — timeoutMs. Чтение он не задевает. */
  writeTimeoutMs?: number | undefined;
  retries: number;
  pageSize: number;
  maxRows: number;
  /** Потолок строк для агрегаторов (они только суммируют, строки наружу не отдают). */
  analyticsMaxRows: number;
  readOnly: boolean;
  /** Durable local state for idempotent confirmed document creates. */
  writeJournalDir: string;
  /**
   * Дописывать «[op:<operationId>]» в «Комментарий» создаваемых документов. По умолчанию выключено:
   * сверка идёт по назначенному Ref_Key; метка — только для тех, кому нужна видимая в 1С привязка.
   */
  writeOperationMarker: boolean;
  /**
   * Читаемый вид (`view`) в предпросмотре записи: названия вместо GUID — до 4 запросов к справочникам.
   * По умолчанию включён: запись подтверждает человек. false — для интеграций с массовой записью без
   * человека в цикле; машинная часть предпросмотра не меняется.
   */
  previewView?: boolean;
  /**
   * Правка и проведение — только после предпросмотра с тем же operationId (по умолчанию). false — прежнее поведение:
   * confirm=true первым вызовом. Создание требует предпросмотра всегда.
   */
  requirePreview?: boolean;
  /** Предел одновременных HTTP-запросов одного подключения; 0 — без предела (по умолчанию). */
  maxConcurrentRequests: number;
  /** Сколько ждать свободного места под запрос, мс. */
  queueTimeoutMs: number;
  /** Общий лимит времени на вызов инструмента чтения, мс; 0 — без лимита (по умолчанию). */
  toolDeadlineMs: number;
  /**
   * Срок предпросмотра записи, мс: подтверждение более старого предпросмотра — отказ «сделайте новый предпросмотр».
   * 0 — без срока (stdio по умолчанию: подтверждает человек сразу). В HTTP с записью по умолчанию 15 минут:
   * интеграция может подтвердить старый предпросмотр, а документ получил бы дату и цены того дня.
   */
  previewMaxAgeMs?: number;
  /** Предел текста ответа инструмента чтения, символов: только уменьшение нормы для клиентов с малым контекстом. */
  maxResponseChars: number;
  /** Сервер доступен по сети: ответы не раскрывают адрес базы. */
  networkTransport?: boolean;
  /** Какие инструменты видит клиент: all — все, read — только чтение. Запись защищена не этим, а READ_ONLY. */
  toolsProfile: "all" | "read";
  /** Точный список инструментов вместо профиля. */
  toolsAllow?: string[] | undefined;
  /** Конфигурации баз: инструменты, бесполезные во всех, не показываются. Без настройки — все. */
  toolsConfigurations?: Configuration[] | undefined;
  /**
   * Код валюты регламентированного учёта (по справочнику «Валюты»): по нему договор относится к виду
   * расчётов «в валюте регламентированного учёта» при подборе счетов расчётов. По умолчанию 643 (рубль).
   */
  regulatedCurrencyCode?: string;
  regulatedCurrencySource?: "global" | "default";
}

/** Настройки HTTP-транспорта. Без них сервер работает через stdio. */
export interface HttpTransport {
  host: string;
  port: number;
  /** Общий токен: видны все базы. Не задан — у каждой базы свой (ConnectionConfig.httpToken). */
  token?: string | undefined;
  /** Допустимые имена в заголовках Host и Origin; без списка — только loopback. */
  allowedHosts?: string[] | undefined;
}

export type LogLevel = "trace" | "debug" | "info" | "warn" | "error" | "fatal";

export interface RuntimeConfig {
  connections: ConnectionConfig[];
  defaultName: string;
  behavior: Behavior;
  logLevel: LogLevel;
  http?: HttpTransport | undefined;
  /** Настройки, которые не мешают запуску, но, похоже, действуют не так, как задумано. */
  warnings: string[];
}

const normalizeUrl = (u: string): string => (u.endsWith("/") ? u : `${u}/`);

// Catalog Code is a string, not necessarily an ISO numeric code. Blank means unset.
const CurrencyCodeSchema = z.preprocess(
  (value) => (typeof value === "string" && value.trim() === "" ? undefined : value),
  z
    .string()
    .trim()
    .min(1)
    .max(100)
    .refine(
      (value) => [...value].every((char) => char.charCodeAt(0) >= 32 && char.charCodeAt(0) !== 127),
      "не должен содержать управляющие символы",
    )
    .optional(),
);

const BehaviorSchema = z.object({
  ODATA_TIMEOUT_MS: z.coerce.number().int().positive().default(30_000),
  ODATA_WRITE_TIMEOUT_MS: z.coerce.number().int().positive().optional(),
  ODATA_RETRIES: z.coerce.number().int().min(0).max(10).default(3),
  ODATA_PAGE_SIZE: z.coerce.number().int().positive().max(5_000).default(100),
  ODATA_MAX_ROWS: z.coerce.number().int().positive().max(100_000).default(1_000),
  ODATA_ANALYTICS_MAX_ROWS: z.coerce.number().int().positive().max(1_000_000).default(200_000),
  ODATA_WRITE_JOURNAL_DIR: z.string().min(1).optional(),
  ODATA_WRITE_OPERATION_MARKER: z.enum(["true", "false"]).default("false"),
  ODATA_PREVIEW_VIEW: z.enum(["true", "false"]).default("true"),
  ODATA_REQUIRE_PREVIEW: z.enum(["true", "false"]).default("true"),
  // Предел одновременных HTTP-запросов к одной базе (0 — без предела) и сколько ждать места.
  ODATA_MAX_CONCURRENT_REQUESTS: z.coerce.number().int().min(0).max(64).default(0),
  ODATA_QUEUE_TIMEOUT_MS: z.coerce.number().int().positive().default(30_000),
  ODATA_TOOL_DEADLINE_MS: z.coerce.number().int().min(0).default(0),
  // Срок предпросмотра записи, минут: подтверждение старше — отказ. Пусто — в stdio без срока, в HTTP с записью 15.
  ODATA_WRITE_PREVIEW_MAX_AGE: z.preprocess(
    (v) => (v === "" ? undefined : v),
    z.coerce.number().int().min(0).max(10_080).optional(),
  ),
  ODATA_MAX_RESPONSE_CHARS: z.preprocess(
    (v) => (v === "" ? undefined : v),
    z.coerce.number().int().min(10_000).max(45_000).default(45_000),
  ),
  TOOLS_PROFILE: z.preprocess((v) => (v === "" ? undefined : v), z.enum(["all", "read"]).optional()),
  TOOLS_ALLOW: z.string().optional(),
  TOOLS_CONFIGURATIONS: z.string().optional(),
  MCP_TRANSPORT: z.preprocess((v) => (v === "" ? undefined : v), z.enum(["stdio", "http"]).default("stdio")),
  MCP_HTTP_HOST: z.preprocess((v) => (v === "" ? undefined : v), z.string().default("127.0.0.1")),
  MCP_HTTP_PORT: z.preprocess(
    (v) => (v === "" ? undefined : v),
    z.coerce.number().int().min(0).max(65_535).default(8787),
  ),
  MCP_HTTP_TOKEN: z.string().optional(),
  MCP_HTTP_ALLOWED_HOSTS: z.string().optional(),
  // Пустое значение (обычное в шаблонах .env) = «не задано», а не ошибка старта.
  ODATA_REGULATED_CURRENCY_CODE: CurrencyCodeSchema,
  LOG_LEVEL: z.enum(["trace", "debug", "info", "warn", "error", "fatal"]).default("info"),
  READ_ONLY: z.enum(["true", "false"]).default("true"),
});

const nonblank = (value: string | undefined): string | undefined => value?.trim() || undefined;
const JsonAccountingSchema = z.preprocess((value, ctx) => {
  if (typeof value !== "string") return value;
  if (!value.trim()) return undefined;
  try {
    return JSON.parse(value);
  } catch {
    ctx.addIssue({ code: "custom", message: "должна быть корректным JSON настройки плана счетов" });
    return z.NEVER;
  }
}, AccountingSchema.optional());

const ConnSchema = z.object({
  accounting: JsonAccountingSchema,
  regulatedCurrencyCode: CurrencyCodeSchema,
  name: z.string().min(1),
  label: z.string().min(1).optional(),
  baseUrl: z
    .string()
    .url("должен быть валидным URL")
    // Логин и пароль в самом адресе fetch не принимает, а его ошибка с адресом целиком уходила модели и в лог.
    .refine((u) => {
      // .url() разбор не останавливает: невалидную строку уже описала она, здесь — только разобранный адрес.
      if (!URL.canParse(u)) return true;
      const parsed = new URL(u);
      return !parsed.username && !parsed.password;
    }, "должен быть без логина и пароля: задайте их в ODATA_USERNAME и ODATA_PASSWORD (ODATA_DB_<ИМЯ>_USERNAME и _PASSWORD для нескольких баз)")
    .transform(normalizeUrl),
  username: z.string({ error: "обязателен" }).min(1, "обязателен"),
  password: z.string().optional(),
  passwordCommand: z.string().optional(),
  passwordEnv: z.string().optional(),
  writable: z.preprocess((v) => v === true || v === "true", z.boolean()).default(false),
  writableEnv: z.string().optional(),
  allowedOnly: z.preprocess((v) => v === true || v === "true", z.boolean()).default(false),
  httpToken: z.string().optional(),
});

type Env = Record<string, string | undefined>;

/** Собирает «сырые» описания баз из переменных окружения. */
function collectRawConnections(env: Env): Array<Record<string, unknown>> {
  const out: Array<Record<string, unknown>> = [];

  // Индексированные базы: ODATA_DB_<ИМЯ>_BASE_URL
  for (const key of Object.keys(env)) {
    const m = /^ODATA_DB_(.+)_BASE_URL$/.exec(key);
    if (!m) continue;
    const tag = m[1] as string;
    out.push({
      name: tag.toLowerCase(),
      label: env[`ODATA_DB_${tag}_LABEL`],
      baseUrl: env[key],
      username: env[`ODATA_DB_${tag}_USERNAME`],
      password: env[`ODATA_DB_${tag}_PASSWORD`] || undefined,
      passwordCommand: nonblank(env[`ODATA_DB_${tag}_PASSWORD_COMMAND`]),
      passwordEnv: `ODATA_DB_${tag}_PASSWORD`,
      writable: env[`ODATA_DB_${tag}_WRITABLE`],
      writableEnv: `ODATA_DB_${tag}_WRITABLE`,
      allowedOnly: env[`ODATA_DB_${tag}_ALLOWED_ONLY`],
      httpToken: nonblank(env[`ODATA_DB_${tag}_HTTP_TOKEN`]),
      regulatedCurrencyCode: env[`ODATA_DB_${tag}_REGULATED_CURRENCY_CODE`],
      accounting: nonblank(env[`ODATA_DB_${tag}_ACCOUNTING_CONFIG`]) ?? nonblank(env.ODATA_ACCOUNTING_CONFIG),
    });
  }

  // Обратная совместимость: одиночная база.
  if (out.length === 0 && env.ODATA_BASE_URL) {
    out.push({
      name: (env.ODATA_DB_NAME ?? "default").toLowerCase(),
      label: env.ODATA_DB_LABEL,
      baseUrl: env.ODATA_BASE_URL,
      username: env.ODATA_USERNAME,
      password: env.ODATA_PASSWORD || undefined,
      passwordCommand: nonblank(env.ODATA_PASSWORD_COMMAND),
      passwordEnv: "ODATA_PASSWORD",
      writable: env.ODATA_WRITABLE,
      writableEnv: "ODATA_WRITABLE",
      allowedOnly: env.ODATA_ALLOWED_ONLY,
      accounting: nonblank(env.ODATA_ACCOUNTING_CONFIG),
    });
  }

  return out;
}

let cached: RuntimeConfig | undefined;

export function loadConfig(): RuntimeConfig {
  if (cached) return cached;
  cached = parseConfig(process.env as Env);
  return cached;
}

const LOOPBACK_HOSTS = new Set(["127.0.0.1", "localhost", "::1"]);
const LOOPBACK_URL_HOSTS = new Set(["127.0.0.1", "localhost", "[::1]"]);
const MIN_TOKEN_LENGTH = 32;

/**
 * Требования к сетевому режиму. Отказ при старте, а не предупреждение: сервер с паролем 1С без токена доступен
 * всем в сети, а запись в этом режиме не защищена. Журнал без тома теряется вместе с контейнером и повтор создаёт
 * дубль, а держатель токена неотличим от человека, подтверждающего запись.
 */
const TOKEN_RULE = `не короче ${MIN_TOKEN_LENGTH} символов, латиница и цифры, без пробелов и кавычек`;
const goodToken = (token: string): boolean =>
  token.length >= MIN_TOKEN_LENGTH && /^[\x21-\x7e]+$/.test(token) && !/["']/.test(token);

/**
 * Токены логинов: у каждого свой. Совпавшие не отличить, и второй логин открылся бы тому, кому дали первый, — так
 * бывает, когда строку шаблона скопировали. База без токена при отсутствии общего недоступна никому.
 */
function tokenIssues(common: string | undefined, connections: readonly ConnectionConfig[]): string[] {
  const issues: string[] = [];
  const owners = new Map<string, string>(common ? [[common, "MCP_HTTP_TOKEN"]] : []);
  for (const c of connections) {
    const variable = `ODATA_DB_${c.name.toUpperCase()}_HTTP_TOKEN`;
    if (!c.httpToken) {
      if (!common)
        issues.push(
          connections.length > 1
            ? `не задан ${variable} (или общий MCP_HTTP_TOKEN): к базе "${c.name}" никто не обратится`
            : `MCP_HTTP_TOKEN обязателен при MCP_TRANSPORT=http: ${TOKEN_RULE}`,
        );
      continue;
    }
    if (!goodToken(c.httpToken)) issues.push(`${variable}: ${TOKEN_RULE}`);
    const twin = owners.get(c.httpToken);
    if (twin) issues.push(`${variable} совпадает с ${twin}: у каждого подключения свой токен`);
    owners.set(c.httpToken, variable);
  }
  return issues;
}

function httpIssues(b: z.infer<typeof BehaviorSchema>): string[] {
  if (b.MCP_TRANSPORT !== "http") return [];
  const issues: string[] = [];
  // Пробел или кавычка в значении — обычно комментарий или кавычки из шаблона .env, попавшие в токен;
  // не-ASCII нельзя передать в заголовке HTTP.
  if (b.MCP_HTTP_TOKEN !== undefined && b.MCP_HTTP_TOKEN !== "" && !goodToken(b.MCP_HTTP_TOKEN))
    issues.push(`MCP_HTTP_TOKEN: ${TOKEN_RULE}`);
  // Запись по HTTP (#67): рубильник — READ_ONLY=false, и тогда обязательны журнал на томе и инструменты записи
  // поимённо. Кто подтверждает — ответственность интеграции: ядро не отличает человека от программы.
  const writeTools = toolList(b.TOOLS_ALLOW)?.filter((name) => !name.startsWith("read.")) ?? [];
  const readOnly = b.READ_ONLY === "true";
  if (b.TOOLS_PROFILE === "all") {
    issues.push(
      "MCP_TRANSPORT=http: TOOLS_PROFILE=all не задаётся — запись подключается только поимённо в TOOLS_ALLOW, иначе сервер работает только для чтения",
    );
  } else if (readOnly && writeTools.length) {
    issues.push(
      "MCP_TRANSPORT=http при READ_ONLY=true работает только для чтения: инструменты записи в TOOLS_ALLOW — только вместе с READ_ONLY=false и журналом записи",
    );
  }
  if (!readOnly) {
    const missing = [
      !b.ODATA_WRITE_JOURNAL_DIR?.trim()
        ? "ODATA_WRITE_JOURNAL_DIR (каталог на томе: журнал переживает рестарт, повтор не создаёт дубль)"
        : "",
      !writeTools.some((name) => name !== "write.operation.status")
        ? "инструменты записи поимённо в TOOLS_ALLOW"
        : "",
      writeTools.length && !writeTools.includes("write.operation.status")
        ? "write.operation.status в TOOLS_ALLOW (сверка операций с неизвестным исходом)"
        : "",
    ].filter(Boolean);
    if (missing.length)
      issues.push(
        `запись по HTTP (READ_ONLY=false) требует: ${missing.join("; ")}. Иначе работайте только для чтения: READ_ONLY=true`,
      );
  }
  for (const host of toolList(b.MCP_HTTP_ALLOWED_HOSTS) ?? []) {
    if (!/^(\[[0-9a-f:]+\]|[a-z0-9.-]+)$/i.test(host)) {
      issues.push(`MCP_HTTP_ALLOWED_HOSTS: «${host}» — нужно только имя, без схемы и порта`);
    }
  }
  if (!LOOPBACK_HOSTS.has(b.MCP_HTTP_HOST) && !toolList(b.MCP_HTTP_ALLOWED_HOSTS)) {
    issues.push(
      `MCP_HTTP_ALLOWED_HOSTS обязателен, если MCP_HTTP_HOST=${b.MCP_HTTP_HOST}: перечислите имена, по которым клиент обращается к серверу`,
    );
  }
  return issues;
}

/** Список имён через запятую; пустое значение (обычное в шаблонах .env) — «не задано». */
const toolList = (value: string | undefined): string[] | undefined => {
  const names = (value ?? "")
    .split(",")
    .map((n) => n.trim())
    .filter(Boolean);
  return names.length ? names : undefined;
};

/**
 * Базы с нешифрованным адресом не на этой машине: логин и пароль 1С идут по такому каналу открытым текстом.
 * Только имена: адрес в журнал не нужен. Локальная сеть может быть защищена, поэтому это предупреждение, а не отказ.
 */
export function unencryptedDatabases(connections: readonly ConnectionConfig[]): string[] {
  return connections
    .filter((c) => {
      const { protocol, hostname } = new URL(c.baseUrl);
      return protocol === "http:" && !LOOPBACK_URL_HOSTS.has(hostname);
    })
    .map((c) => c.name);
}

const PER_DB = /^ODATA_DB_(.+)_(USERNAME|PASSWORD|PASSWORD_COMMAND|WRITABLE|ALLOWED_ONLY|HTTP_TOKEN)$/;

/** Переменные базы, у которой нет адреса: обычно опечатка в имени. Значения не называем — там бывает пароль. */
function orphanSettings(env: Env): string[] {
  const byTag = new Map<string, string[]>();
  for (const [k, v] of Object.entries(env)) {
    const tag = PER_DB.exec(k)?.[1];
    if (tag && nonblank(v) && !nonblank(env[`ODATA_DB_${tag}_BASE_URL`]))
      byTag.set(tag, [...(byTag.get(tag) ?? []), k]);
  }
  return [...byTag].map(
    ([tag, keys]) => `Не действует: ${keys.join(", ")} — нет ODATA_DB_${tag}_BASE_URL. Проверьте имя базы.`,
  );
}

/** Настройки, которые раньше подменялись молча: опечатка в имени базы, переменная без действия, «True» вместо true. */
function settingWarnings(env: Env, connections: readonly ConnectionConfig[]): string[] {
  const names = connections.map((c) => c.name).sort();
  const wanted = nonblank(env.ODATA_DEFAULT_DB)?.toLowerCase();
  const indexed = Object.keys(env).some((k) => /^ODATA_DB_.+_BASE_URL$/.test(k));
  return [
    ...(wanted && !names.includes(wanted)
      ? [
          `ODATA_DEFAULT_DB=${wanted}: такой базы нет (есть: ${names.join(", ")}). По умолчанию используется «${names[0]}».`,
        ]
      : []),
    ...(indexed && nonblank(env.ODATA_BASE_URL)
      ? ["ODATA_BASE_URL не действует: базы заданы переменными ODATA_DB_<ИМЯ>_BASE_URL."]
      : []),
    ...Object.entries(env)
      .filter(([k, v]) => /^ODATA_(DB_.+_)?WRITABLE$/.test(k) && nonblank(v) && v !== "true" && v !== "false")
      .map(([k, v]) => `${k}=${v}: ожидается true или false — запись в эту базу выключена.`),
    ...Object.entries(env)
      .filter(
        ([k, v]) => /^ODATA_(DB_.+_)?ALLOWED_ONLY$/.test(k) && nonblank(v) && v !== "true" && v !== "false",
      )
      .map(([k, v]) => `${k}=${v}: ожидается true или false — режим «только разрешённые записи» выключен.`),
    ...(indexed && nonblank(env.ODATA_ALLOWED_ONLY)
      ? ["ODATA_ALLOWED_ONLY не действует: базы заданы поимённо, нужна ODATA_DB_<ИМЯ>_ALLOWED_ONLY."]
      : []),
    ...orphanSettings(env),
    ...(env.MCP_TRANSPORT !== "http" && connections.some((c) => c.httpToken)
      ? ["ODATA_DB_<ИМЯ>_HTTP_TOKEN действует только при MCP_TRANSPORT=http: сейчас видны все базы."]
      : []),
  ];
}

/** Чистый разбор конфигурации из объекта env (без кеша) — удобно для тестов. */
export function parseConfig(env: Env): RuntimeConfig {
  const issues: string[] = [];

  const behaviorParsed = BehaviorSchema.safeParse(env);
  if (!behaviorParsed.success) {
    for (const i of behaviorParsed.error.issues) issues.push(`${i.path.join(".")}: ${i.message}`);
  }

  if (
    behaviorParsed.success &&
    behaviorParsed.data.TOOLS_PROFILE &&
    toolList(behaviorParsed.data.TOOLS_ALLOW)
  ) {
    issues.push("TOOLS_PROFILE и TOOLS_ALLOW вместе не задаются: оставьте одну из настроек");
  }

  const configurations = behaviorParsed.success
    ? toolList(behaviorParsed.data.TOOLS_CONFIGURATIONS)?.map((c) => c.toLowerCase())
    : undefined;
  const strange = configurations?.filter((c) => !(CONFIGURATIONS as readonly string[]).includes(c));
  if (strange?.length)
    issues.push(
      `TOOLS_CONFIGURATIONS: неизвестная конфигурация ${strange.join(", ")}. Можно: ${CONFIGURATIONS.join(", ")}`,
    );
  if (configurations && behaviorParsed.success && toolList(behaviorParsed.data.TOOLS_ALLOW))
    issues.push("TOOLS_CONFIGURATIONS и TOOLS_ALLOW вместе не задаются: TOOLS_ALLOW уже точный список");

  if (behaviorParsed.success) issues.push(...httpIssues(behaviorParsed.data));

  const raw = collectRawConnections(env);
  if (raw.length === 0) {
    issues.push(
      "не задана ни одна база: укажите ODATA_BASE_URL (одна база) или ODATA_DB_<ИМЯ>_BASE_URL (несколько)",
    );
  }

  const connections: ConnectionConfig[] = [];
  const seen = new Set<string>();
  for (const r of raw) {
    const parsed = ConnSchema.safeParse(r);
    if (!parsed.success) {
      const who = typeof r.name === "string" ? r.name : "?";
      for (const i of parsed.error.issues) {
        const field = i.path.join(".");
        // Пустой логин или пароль — именем переменной, которую задать: «password обязателен» не говорит, где.
        const envName =
          field === "username" && typeof r.writableEnv === "string"
            ? r.writableEnv.replace(/WRITABLE$/, field.toUpperCase())
            : undefined;
        issues.push(envName ? `база "${who}": не задан ${envName}` : `база "${who}": ${field} ${i.message}`);
      }
      continue;
    }
    if (seen.has(parsed.data.name)) {
      issues.push(`дублирующееся имя базы: "${parsed.data.name}"`);
      continue;
    }
    seen.add(parsed.data.name);
    const { password, passwordCommand, passwordEnv } = parsed.data;
    if (password && passwordCommand)
      issues.push(`база "${parsed.data.name}": ${passwordEnv} и ${passwordEnv}_COMMAND вместе не задаются`);
    // У сетевого сервера нет ни экрана для окна, ни связки ключей пользователя: отказ при старте, а не на первом запросе.
    if (!password && !passwordCommand && behaviorParsed.data?.MCP_TRANSPORT === "http")
      issues.push(`база "${parsed.data.name}": не задан ${passwordEnv} (или ${passwordEnv}_COMMAND)`);
    connections.push(parsed.data);
  }

  if (behaviorParsed.data?.MCP_TRANSPORT === "http" && connections.length)
    issues.push(...tokenIssues(behaviorParsed.data.MCP_HTTP_TOKEN || undefined, connections));

  // Запись по HTTP без единой базы на запись — включённый режим, которым ничего не записать: отказ с причиной.
  if (
    behaviorParsed.success &&
    behaviorParsed.data.MCP_TRANSPORT === "http" &&
    behaviorParsed.data.READ_ONLY !== "true" &&
    connections.length &&
    !connections.some((c) => c.writable)
  )
    issues.push(
      "запись по HTTP (READ_ONLY=false): ни одна база не открыта на запись — задайте ODATA_WRITABLE=true или ODATA_DB_<ИМЯ>_WRITABLE=true",
    );

  if (issues.length > 0) {
    throw new Error(
      `Некорректная конфигурация (переменные окружения или блок env MCP-клиента):\n${issues.map((s) => `  • ${s}`).join("\n")}`,
    );
  }

  const b = behaviorParsed.success ? behaviorParsed.data : BehaviorSchema.parse({});
  const wantDefault = env.ODATA_DEFAULT_DB?.toLowerCase();
  const sortedNames = connections.map((c) => c.name).sort();
  const warnings = settingWarnings(env, connections);
  const defaultName = wantDefault && seen.has(wantDefault) ? wantDefault : (sortedNames[0] as string);

  return {
    connections,
    defaultName,
    warnings,
    logLevel: b.LOG_LEVEL,
    http:
      b.MCP_TRANSPORT === "http"
        ? {
            host: b.MCP_HTTP_HOST,
            port: b.MCP_HTTP_PORT,
            token: b.MCP_HTTP_TOKEN || undefined,
            allowedHosts: toolList(b.MCP_HTTP_ALLOWED_HOSTS)?.map((host) => host.toLowerCase()),
          }
        : undefined,
    behavior: {
      timeoutMs: b.ODATA_TIMEOUT_MS,
      writeTimeoutMs: b.ODATA_WRITE_TIMEOUT_MS,
      retries: b.ODATA_RETRIES,
      pageSize: b.ODATA_PAGE_SIZE,
      maxRows: b.ODATA_MAX_ROWS,
      analyticsMaxRows: b.ODATA_ANALYTICS_MAX_ROWS,
      readOnly: b.READ_ONLY === "true",
      writeOperationMarker: b.ODATA_WRITE_OPERATION_MARKER === "true",
      previewView: b.ODATA_PREVIEW_VIEW === "true",
      requirePreview: b.ODATA_REQUIRE_PREVIEW === "true",
      maxConcurrentRequests: b.ODATA_MAX_CONCURRENT_REQUESTS,
      queueTimeoutMs: b.ODATA_QUEUE_TIMEOUT_MS,
      toolDeadlineMs: b.ODATA_TOOL_DEADLINE_MS,
      previewMaxAgeMs:
        (b.ODATA_WRITE_PREVIEW_MAX_AGE ?? (b.MCP_TRANSPORT === "http" && b.READ_ONLY !== "true" ? 15 : 0)) *
        60_000,
      maxResponseChars: b.ODATA_MAX_RESPONSE_CHARS,
      networkTransport: b.MCP_TRANSPORT === "http",
      // По HTTP по умолчанию только чтение: запись — только поимённо в TOOLS_ALLOW (тогда профиль не действует).
      toolsProfile: b.TOOLS_PROFILE ?? (b.MCP_TRANSPORT === "http" ? "read" : "all"),
      toolsAllow: toolList(b.TOOLS_ALLOW),
      toolsConfigurations: configurations as Configuration[] | undefined,
      regulatedCurrencyCode: b.ODATA_REGULATED_CURRENCY_CODE ?? "643",
      regulatedCurrencySource: b.ODATA_REGULATED_CURRENCY_CODE ? "global" : "default",
      writeJournalDir: resolve(
        b.ODATA_WRITE_JOURNAL_DIR ?? join(homedir(), ".1c-odata-mcp", "write-journal"),
      ),
    },
  };
}

/** Как включить запись в базу — для подсказок в отказах и предпросмотре (ревью документации: одна база — ODATA_WRITABLE). */
export function writableHint(cfg: Pick<ConnectionConfig, "name" | "writableEnv">): string {
  return `${cfg.writableEnv ?? `ODATA_DB_${cfg.name.toUpperCase()}_WRITABLE`}=true`;
}
