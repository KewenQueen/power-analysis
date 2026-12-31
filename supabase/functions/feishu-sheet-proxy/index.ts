// 飞书电子表格读取代理（Supabase Edge Function）—— 用户身份授权（OAuth）版
//
// 用途：纯前端应用无法安全保存飞书 App Secret，浏览器直连 open.feishu.cn 也会被 CORS 拦截。
// 本函数与「导出到云文档」lark-sheet-export 共用同一个飞书自建应用（FEISHU_APP_ID / FEISHU_APP_SECRET）：
//   1. 前端跳转飞书授权页（用户同意后带 code 回跳），本函数用应用凭证换取 user_access_token / refresh_token；
//   2. access_token 过期时用 refresh_token 刷新（refresh_token 单次有效，刷新后必须保存新值）；
//   3. 用「用户身份」的 user_access_token 读取电子表格——能读哪些表由当前登录用户自己的文档权限决定，
//      不需要再把应用机器人加为协作者，也不需要修改文档共享范围。
// 前端不保存 App Secret；函数只返回 code 错误与中文提示，不记录/不回显任何 token。
//
// 需要配置的环境变量（Supabase → Edge Functions → Secrets，或 `supabase secrets set`）：
//   FEISHU_APP_ID              飞书开放平台应用 App ID（与 lark-sheet-export 共用）
//   FEISHU_APP_SECRET          飞书开放平台应用 App Secret（与 lark-sheet-export 共用）
//   FEISHU_OAUTH_REDIRECT_URI  用户授权回调地址，必须与开放平台「安全设置 → 重定向 URL」完全一致
//                              （例如 https://kewenqueen.github.io/power-analysis/ ）
// 可选：
//   FEISHU_OAUTH_SCOPE         默认 "sheets:spreadsheet:readonly offline_access"
//                              （查看电子表格 + 离线访问；若想显示用户姓名可再加 contact:user.base:readonly）
//   FEISHU_OAUTH_AUTHORIZE_URL 默认 https://accounts.feishu.cn/open-apis/authen/v1/authorize
//   FEISHU_OAUTH_TOKEN_URL     默认 https://accounts.feishu.cn/oauth/v3/token
//                              （若 v3 不可用可改为 https://open.feishu.cn/open-apis/authen/v2/oauth/token）
//   LARK_API_BASE              默认 https://open.feishu.cn/open-apis（Lark 国际版改为 https://open.larksuite.com/open-apis）
//   FEISHU_PROXY_TOKEN         设置后，前端必须在请求头 x-proxy-token 中带上同样的值（简单的访问口令）
//
// 部署：supabase functions deploy feishu-sheet-proxy --project-ref <project-ref>
// 接口（均为 POST JSON，除 GET 健康检查）：
//   { action: "exchange", code, redirectUri? }                 授权码换 user token（返回 tokens + user）
//   { action: "refresh",  refreshToken }                       刷新 user token（返回轮换后的 tokens）
//   { action: "meta",     url | spreadsheetToken, accessToken, refreshToken? }  读取工作表列表
//   { action: "read",     url | spreadsheetToken, sheetId | sheetName, accessToken, refreshToken? }  读取二维数组
//   accessToken 失效且带了 refreshToken 时，函数会自动刷新一次并在响应里返回 tokens（前端需保存）。

const corsHeaders = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Headers': 'authorization, apikey, content-type, x-client-info, x-proxy-token',
  'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
};

const API_BASE = (Deno.env.get('LARK_API_BASE') || 'https://open.feishu.cn/open-apis').replace(/\/+$/, '');
const DEFAULT_AUTHORIZE_URL = 'https://accounts.feishu.cn/open-apis/authen/v1/authorize';
const DEFAULT_TOKEN_URL = 'https://accounts.feishu.cn/oauth/v3/token';
const DEFAULT_SCOPE = 'sheets:spreadsheet:readonly offline_access';
const MAX_ROWS = 4000;
const MAX_COLUMNS = 60;

type Json = Record<string, unknown>;

const json = (body: Json, status = 200) =>
  new Response(JSON.stringify(body), {
    status,
    headers: { ...corsHeaders, 'Content-Type': 'application/json; charset=utf-8' },
  });

class ProxyError extends Error {
  code: string;
  hint: string;
  status: number;
  constructor(message: string, code = 'PROXY_ERROR', hint = '', status = 400) {
    super(message);
    this.code = code;
    this.hint = hint;
    this.status = status;
  }
}

const TOKEN_INVALID_CODES = new Set([99991661, 99991663, 99991664, 99991668, 99991677]);

/** 把飞书返回的错误码翻译成可执行的中文提示 */
function describeFeishuError(code: number | string, message: string, stage: string): ProxyError {
  const numeric = Number(code);
  if (TOKEN_INVALID_CODES.has(numeric)) {
    return new ProxyError(
      `飞书用户授权已失效（${message || code}）`,
      'FEISHU_TOKEN_INVALID',
      '请在「云文档导入」卡片点击「授权飞书账号」重新授权。',
      401,
    );
  }
  if (numeric === 99991679) {
    return new ProxyError(
      `飞书授权缺少读取电子表格所需权限（${message || code}）`,
      'FEISHU_SCOPE_FORBIDDEN',
      '请确认开放平台已为应用开通「查看电子表格」(sheets:spreadsheet:readonly) 权限并发布应用版本，然后重新点击「授权飞书账号」。',
      403,
    );
  }
  if (numeric === 1061004 || numeric === 1310213 || numeric === 91403 || numeric === 1770001 || numeric === 1254302) {
    return new ProxyError(
      `当前飞书账号无权访问该文档（${message || code}）`,
      'FEISHU_FORBIDDEN',
      '请确认你本人能在飞书中打开该表格；若刚被添加为协作者，可稍后重试或重新授权。',
      403,
    );
  }
  if (numeric === 1310211 || numeric === 1310212 || numeric === 90215 || numeric === 90202) {
    return new ProxyError(
      `表格 token 或 sheet 不存在（${message || code}）`,
      'FEISHU_NOT_FOUND',
      '请确认链接是「电子表格」而不是多维表格/文档，并确认所选工作表仍然存在。',
      404,
    );
  }
  return new ProxyError(
    `${stage}失败：${message || code}`,
    'FEISHU_API_ERROR',
    '可稍后重试；若持续失败请检查飞书开放平台应用状态与权限。',
    502,
  );
}

function oauthTokenError(result: Json, httpStatus: number, stage: string): ProxyError {
  const code = Number(result.code);
  const description = String(result.error_description || result.msg || result.error || '');
  if (code === 20010) {
    return new ProxyError(
      '当前飞书账号没有该应用的使用权限',
      'FEISHU_APP_UNAVAILABLE',
      '请让应用管理员在开放平台「可用范围」中加入该账号，或发布应用版本后重试。',
      403,
    );
  }
  if (code === 20037 || code === 20038 || code === 20014 || code === 20004) {
    return new ProxyError(
      '飞书授权已过期或已失效，请重新授权',
      'FEISHU_AUTH_REQUIRED',
      '请点击「授权飞书账号」重新完成授权。',
      401,
    );
  }
  return new ProxyError(
    `${stage}失败：${description || ('错误码 ' + (Number.isFinite(code) ? code : httpStatus))}`,
    'OAUTH_TOKEN_FAILED',
    '请重新点击「授权飞书账号」；若仍失败，请检查 FEISHU_APP_ID / FEISHU_APP_SECRET、重定向 URL 与用户授权权限配置。',
    502,
  );
}

type TokenBundle = {
  accessToken: string;
  refreshToken: string;
  expiresIn: number;
  refreshTokenExpiresIn: number;
  expiresAt: number;
  refreshExpiresAt: number;
  scope: string;
  tokenType: string;
};

function toTokenBundle(result: Json): TokenBundle {
  const now = Date.now();
  const expiresIn = Number(result.expires_in) || 7200;
  const refreshToken = String(result.refresh_token || '');
  const refreshTokenExpiresIn = Number(result.refresh_token_expires_in) || 0;
  return {
    accessToken: String(result.access_token || ''),
    refreshToken,
    expiresIn,
    refreshTokenExpiresIn,
    expiresAt: now + expiresIn * 1000,
    refreshExpiresAt: refreshToken && refreshTokenExpiresIn ? now + refreshTokenExpiresIn * 1000 : 0,
    scope: String(result.scope || ''),
    tokenType: String(result.token_type || 'Bearer'),
  };
}

/** 用应用凭证调用 OAuth 令牌端点（authorization_code / refresh_token） */
async function requestToken(body: Json, stage: string): Promise<Json> {
  const appId = Deno.env.get('FEISHU_APP_ID');
  const appSecret = Deno.env.get('FEISHU_APP_SECRET');
  if (!appId || !appSecret) {
    throw new ProxyError(
      '云文档服务尚未配置飞书应用凭证',
      'OAUTH_NOT_CONFIGURED',
      '请在 Supabase 为 feishu-sheet-proxy 配置 FEISHU_APP_ID 与 FEISHU_APP_SECRET 后重新部署。',
      503,
    );
  }
  const tokenUrl = Deno.env.get('FEISHU_OAUTH_TOKEN_URL') || DEFAULT_TOKEN_URL;
  let response: Response;
  try {
    response = await fetch(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json; charset=utf-8' },
      body: JSON.stringify({ ...body, client_id: appId, client_secret: appSecret }),
    });
  } catch (_error) {
    throw new ProxyError(`${stage}失败：无法连接飞书授权服务`, 'OAUTH_NETWORK', '请稍后重试。', 502);
  }
  const result = await response.json().catch(() => ({} as Json)) as Json;
  if (!response.ok || Number(result.code) !== 0 || !result.access_token) {
    throw oauthTokenError(result, response.status, stage);
  }
  return result;
}

async function feishuGet(token: string, path: string, stage: string): Promise<Json> {
  let response: Response;
  try {
    response = await fetch(`${API_BASE}${path}`, {
      headers: { Authorization: `Bearer ${token}` },
    });
  } catch (_error) {
    throw new ProxyError(`${stage}失败：无法连接飞书开放平台`, 'FEISHU_NETWORK', '请稍后重试。', 502);
  }
  const result = await response.json().catch(() => ({} as Json)) as Json;
  if (!response.ok || Number(result.code) !== 0) {
    throw describeFeishuError(result.code as number, String(result.msg || ''), stage);
  }
  return (result.data || {}) as Json;
}

/** 读取当前授权用户资料（仅用于界面显示；失败不影响取数） */
async function fetchUserInfo(token: string): Promise<Json | null> {
  try {
    const response = await fetch(`${API_BASE}/authen/v1/user_info`, {
      headers: { Authorization: `Bearer ${token}` },
    });
    const result = await response.json().catch(() => ({} as Json)) as Json;
    if (!response.ok || Number(result.code) !== 0) return null;
    const data = (result.data || {}) as Json;
    return {
      name: String(data.name || ''),
      enName: String(data.en_name || ''),
      avatarUrl: String(data.avatar_url || ''),
      openId: String(data.open_id || ''),
      tenantKey: String(data.tenant_key || ''),
    };
  } catch (_error) {
    return null;
  }
}

type SheetMeta = {
  sheetId: string;
  title: string;
  index: number;
  hidden: boolean;
  rowCount: number;
  columnCount: number;
};

async function listSheets(token: string, spreadsheetToken: string): Promise<SheetMeta[]> {
  const data = await feishuGet(
    token,
    `/sheets/v3/spreadsheets/${encodeURIComponent(spreadsheetToken)}/sheets/query`,
    '读取工作表列表',
  );
  const sheets = Array.isArray(data.sheets) ? data.sheets as Json[] : [];
  return sheets.map((sheet, position) => {
    const grid = (sheet.grid_properties || {}) as Json;
    return {
      sheetId: String(sheet.sheet_id || ''),
      title: String(sheet.title || `Sheet${position + 1}`),
      index: Number(sheet.index ?? position),
      hidden: Boolean(sheet.hidden),
      rowCount: Number(grid.row_count || 0),
      columnCount: Number(grid.column_count || 0),
    };
  }).sort((a, b) => a.index - b.index);
}

function columnLetter(index: number): string {
  let n = Math.max(1, index);
  let label = '';
  while (n > 0) {
    n -= 1;
    label = String.fromCharCode(65 + (n % 26)) + label;
    n = Math.floor(n / 26);
  }
  return label;
}

async function readValues(token: string, spreadsheetToken: string, range: string): Promise<unknown[][]> {
  const data = await feishuGet(
    token,
    `/sheets/v2/spreadsheets/${encodeURIComponent(spreadsheetToken)}/values/${encodeURIComponent(range)}?valueRenderOption=ToString`,
    '读取表格数据',
  );
  const valueRange = (data.valueRange || {}) as Json;
  const values = valueRange.values;
  if (!Array.isArray(values)) return [];
  return values.map((row) => (Array.isArray(row) ? row.map((cell) => {
    if (cell === null || cell === undefined) return '';
    if (typeof cell === 'object') {
      const rich = cell as Json;
      if (typeof rich.text === 'string') return rich.text;
      if (Array.isArray(rich.segments)) {
        return (rich.segments as Json[]).map((seg) => String(seg.text || '')).join('');
      }
      return '';
    }
    return String(cell);
  }) : []));
}

/** 支持完整链接 / 带查询参数的链接 / 裸 token */
function parseSpreadsheetToken(raw: unknown): string {
  const value = String(raw || '').trim();
  if (!value) return '';
  const fromUrl = value.match(/\/(?:sheets|spreadsheets)\/([A-Za-z0-9]{6,})/);
  if (fromUrl) return fromUrl[1];
  if (/^[A-Za-z0-9]{6,}$/.test(value)) return value;
  return '';
}

function pickSheet(sheets: SheetMeta[], wantedId: string, wantedName: string): SheetMeta | null {
  if (wantedId) {
    const byId = sheets.find((sheet) => sheet.sheetId === wantedId);
    if (byId) return byId;
  }
  if (wantedName) {
    const exact = sheets.find((sheet) => sheet.title === wantedName);
    if (exact) return exact;
    const loose = sheets.find((sheet) => sheet.title.includes(wantedName) || wantedName.includes(sheet.title));
    if (loose) return loose;
  }
  const visible = sheets.filter((sheet) => !sheet.hidden);
  return visible[0] || sheets[0] || null;
}

function checkProxyToken(request: Request) {
  const expected = Deno.env.get('FEISHU_PROXY_TOKEN');
  if (!expected) return;
  const provided = request.headers.get('x-proxy-token') || '';
  if (provided !== expected) {
    throw new ProxyError('云文档代理访问口令不正确', 'PROXY_TOKEN_INVALID', '请检查请求头 x-proxy-token 是否与部署时配置的口令一致。', 401);
  }
}

/**
 * 以用户身份执行飞书只读操作：
 * - 没有 accessToken 或已过期时，先用 refreshToken 换新；
 * - 飞书返回 token 失效（如用户提前撤销/过期）且尚未刷新过，则自动刷新一次并重试；
 * - 刷新产生的新 token 通过返回值交还前端保存（refresh_token 单次有效，旧值会立即失效）。
 */
async function runWithUserToken<T extends Json>(
  body: Json,
  operation: (accessToken: string) => Promise<T>,
): Promise<{ result: T; tokens: TokenBundle | null }> {
  let accessToken = String(body.accessToken || '').trim();
  const refreshToken = String(body.refreshToken || '').trim();
  let tokens: TokenBundle | null = null;
  let refreshed = false;

  const refresh = async () => {
    if (!refreshToken) {
      throw new ProxyError(
        '尚未完成飞书账号授权或授权已过期，请重新授权',
        'FEISHU_AUTH_REQUIRED',
        '请点击「授权飞书账号」，完成后再点「导入」。',
        401,
      );
    }
    const result = await requestToken({ grant_type: 'refresh_token', refresh_token: refreshToken }, '刷新飞书用户授权');
    tokens = toTokenBundle(result);
    if (!tokens.accessToken) {
      throw new ProxyError('刷新飞书用户授权失败：未返回访问令牌', 'OAUTH_TOKEN_FAILED', '请重新点击「授权飞书账号」。', 502);
    }
    accessToken = tokens.accessToken;
    refreshed = true;
  };

  if (!accessToken) await refresh();
  try {
    const result = await operation(accessToken);
    return { result, tokens };
  } catch (error) {
    if (error instanceof ProxyError && error.code === 'FEISHU_TOKEN_INVALID' && !refreshed && refreshToken) {
      await refresh();
      const result = await operation(accessToken);
      return { result, tokens };
    }
    throw error;
  }
}

Deno.serve(async (request: Request) => {
  if (request.method === 'OPTIONS') return new Response('ok', { headers: corsHeaders });

  const appId = Deno.env.get('FEISHU_APP_ID') || '';
  const appSecret = Deno.env.get('FEISHU_APP_SECRET') || '';
  const configured = Boolean(appId && appSecret);
  const authorizeUrl = Deno.env.get('FEISHU_OAUTH_AUTHORIZE_URL') || DEFAULT_AUTHORIZE_URL;
  const redirectUri = Deno.env.get('FEISHU_OAUTH_REDIRECT_URI') || '';
  const scope = Deno.env.get('FEISHU_OAUTH_SCOPE') || DEFAULT_SCOPE;
  const oauthEnabled = Boolean(configured && redirectUri);

  if (request.method === 'GET') {
    return json({
      ok: true,
      service: 'feishu-sheet-proxy',
      authMode: 'user',
      configured,
      oauth: {
        enabled: oauthEnabled,
        appId,
        authorizeUrl,
        redirectUri,
        scope,
      },
      hint: oauthEnabled
        ? 'POST { "action": "exchange" | "refresh" | "meta" | "read", ... } 使用飞书用户身份读取表格；首次需完成飞书用户授权'
        : '尚未完成飞书授权配置：需设置 FEISHU_APP_ID、FEISHU_APP_SECRET 与 FEISHU_OAUTH_REDIRECT_URI 并重新部署',
    });
  }

  if (request.method !== 'POST') {
    return json({ ok: false, error: '只支持 GET / POST', code: 'METHOD_NOT_ALLOWED' }, 405);
  }

  try {
    checkProxyToken(request);
    const body = await request.json().catch(() => ({} as Json)) as Json;
    const action = String(body.action || 'read');

    if (action === 'exchange') {
      if (!redirectUri) {
        throw new ProxyError(
          '云文档服务尚未配置飞书授权回调地址',
          'OAUTH_NOT_CONFIGURED',
          '请在 Supabase 为 feishu-sheet-proxy 配置 FEISHU_OAUTH_REDIRECT_URI（与开放平台「重定向 URL」完全一致）后重新部署。',
          503,
        );
      }
      const code = String(body.code || '').trim();
      if (!code) {
        throw new ProxyError('缺少飞书授权码', 'OAUTH_CODE_MISSING', '请重新点击「授权飞书账号」。', 400);
      }
      const providedRedirect = String(body.redirectUri || '').trim();
      if (providedRedirect && providedRedirect !== redirectUri) {
        throw new ProxyError(
          '飞书授权回调地址与当前配置不一致',
          'OAUTH_REDIRECT_MISMATCH',
          '请刷新页面后重新授权；若仍失败，请核对 FEISHU_OAUTH_REDIRECT_URI 与开放平台「重定向 URL」是否完全一致。',
          400,
        );
      }
      const result = await requestToken(
        { grant_type: 'authorization_code', code, redirect_uri: redirectUri },
        '飞书授权换取令牌',
      );
      const tokens = toTokenBundle(result);
      const user = tokens.accessToken ? await fetchUserInfo(tokens.accessToken) : null;
      return json({ ok: true, tokens, user });
    }

    if (action === 'refresh') {
      const refreshToken = String(body.refreshToken || '').trim();
      if (!refreshToken) {
        throw new ProxyError('缺少飞书刷新令牌，请重新授权', 'FEISHU_AUTH_REQUIRED', '请点击「授权飞书账号」重新完成授权。', 401);
      }
      const result = await requestToken({ grant_type: 'refresh_token', refresh_token: refreshToken }, '刷新飞书用户授权');
      return json({ ok: true, tokens: toTokenBundle(result) });
    }

    if (action !== 'meta' && action !== 'read') {
      throw new ProxyError('不支持的云文档代理操作', 'INVALID_ACTION', '仅支持 exchange / refresh / meta / read。', 400);
    }

    const { result, tokens } = await runWithUserToken(body, async (accessToken) => {
      const spreadsheetToken = parseSpreadsheetToken(body.url ?? body.spreadsheetToken ?? body.documentUrl);
      if (!spreadsheetToken) {
        throw new ProxyError(
          '未能从链接中识别表格 token',
          'INVALID_URL',
          '请粘贴形如 https://xxx.larkoffice.com/sheets/XXXXXXXX 的飞书「电子表格」链接。',
          400,
        );
      }
      const sheets = await listSheets(accessToken, spreadsheetToken);
      if (action === 'meta') {
        return { spreadsheetToken, sheets } as Json;
      }

      const sheet = pickSheet(sheets, String(body.sheetId || ''), String(body.sheetName || ''));
      if (!sheet) {
        throw new ProxyError('该表格中没有任何工作表', 'EMPTY_SPREADSHEET', '请确认链接指向的是含数据的电子表格。', 404);
      }
      const rowLimit = Math.min(Math.max(Number(body.maxRows) || MAX_ROWS, 1), MAX_ROWS);
      const columnLimit = Math.min(Math.max(Number(body.maxColumns) || MAX_COLUMNS, 1), MAX_COLUMNS);
      const lastRow = Math.min(sheet.rowCount || rowLimit, rowLimit);
      const lastColumn = Math.min(sheet.columnCount || columnLimit, columnLimit);
      const range = typeof body.range === 'string' && body.range.trim()
        ? String(body.range).trim()
        : `${sheet.sheetId}!A1:${columnLetter(lastColumn)}${lastRow}`;
      const values = await readValues(accessToken, spreadsheetToken, range);
      return {
        spreadsheetToken,
        sheet: {
          sheetId: sheet.sheetId,
          title: sheet.title,
          index: sheet.index,
          rowCount: sheet.rowCount,
          columnCount: sheet.columnCount,
        },
        sheets,
        range,
        values,
      } as Json;
    });

    const response: Json = { ok: true, ...result };
    if (tokens) response.tokens = tokens;
    return json(response);
  } catch (error) {
    if (error instanceof ProxyError) {
      return json({ ok: false, error: error.message, code: error.code, hint: error.hint }, error.status);
    }
    console.error(error);
    return json({
      ok: false,
      error: `云文档代理异常：${(error as Error)?.message || '未知错误'}`,
      code: 'PROXY_EXCEPTION',
      hint: '请稍后重试；若持续失败请查看 Edge Function 日志。',
    }, 500);
  }
});
