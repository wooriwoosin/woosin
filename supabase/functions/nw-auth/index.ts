// ════════════════════════════════════════════════════════════
//  우신 인트라넷 — 네이버웍스 로그인 (Supabase Edge Function: nw-auth)
//
//  흐름
//   1) 인트라넷 "네이버웍스로 로그인" 버튼 → GET /functions/v1/nw-auth/start
//   2) 네이버웍스 일반 로그인 화면(휴대폰번호/ID + 메신저 승인)으로 이동
//   3) 로그인 성공 → GET /functions/v1/nw-auth/callback?code&state
//   4) 서버에서 code → 토큰 교환 → UserInfo 확인(email_verified, 회사 도메인)
//   5) 직원 테이블 nwEmail 과 일치하는 직원 찾기(퇴사자 거부)
//   6) 그 직원의 Supabase 로그인용 1회용 토큰을 만들어 인트라넷으로 돌려보냄
//
//  비밀값(Client Secret, service_role 키)은 Supabase Secrets 에만 둔다.
//  필요한 Secrets: NAVER_WORKS_CLIENT_ID, NAVER_WORKS_CLIENT_SECRET (협력점관리앱과 공용)
//  (선택) WOOSIN_NW_CLIENT_ID / WOOSIN_NW_CLIENT_SECRET / WOOSIN_NW_ALLOWED_DOMAINS — 있으면 우선 사용
//  네이버웍스 토큰은 UserInfo 확인 후 바로 버리고 어디에도 저장/로그하지 않는다.
//
//  배포 시 "JWT 검증(Verify JWT)" 은 반드시 꺼야 한다(브라우저 이동으로 호출되기 때문).
// ════════════════════════════════════════════════════════════
import { createClient } from "npm:@supabase/supabase-js@2";

const AUTHORIZE_URL = "https://auth.worksmobile.com/oauth2/v2.0/authorize";
const TOKEN_URL = "https://auth.worksmobile.com/oauth2/v2.0/token";
const USERINFO_URL = "https://auth.worksmobile.com/oauth2/v2.0/userinfo";
// 휴대폰번호 로그인/메신저 승인이 되는 "일반 로그인" 화면. (authorize 로 바로 보내면 ID만 입력 가능)
const NORMAL_LOGIN_URL = "https://auth.worksmobile.com/login/login";

const LOGIN_EMAIL_DOMAIN = "woosin.local"; // 인트라넷 Supabase 계정 이메일 = 직원아이디@woosin.local
const STATE_COOKIE = "nw_state";
const STATE_MAX_AGE_SEC = 600; // 10분
const HTTP_TIMEOUT_MS = 8000;

// ⚠️ Supabase Secrets 는 같은 프로젝트의 모든 Edge Function 이 함께 쓴다.
//    지금은 협력점관리앱과 네이버웍스 Client App 하나를 같이 쓰므로 공용 NAVER_WORKS_CLIENT_ID/SECRET 을 읽는다.
//    나중에 앱별로 Client App 을 나누면 WOOSIN_NW_CLIENT_ID/SECRET 을 추가하면 그 값이 우선 사용된다.
const env = (k: string) => (Deno.env.get(k) || "").trim();
const CLIENT_ID = env("WOOSIN_NW_CLIENT_ID") || env("NAVER_WORKS_CLIENT_ID");
const CLIENT_SECRET = env("WOOSIN_NW_CLIENT_SECRET") || env("NAVER_WORKS_CLIENT_SECRET");
// 돌아갈 주소는 비밀값이 아니므로 코드에 고정 (공용 Secret 에 두면 다른 앱이 바꿔버릴 수 있음)
const APP_URL = "https://wooriwoosin.github.io/woosin/";
const ALLOWED_DOMAINS = (env("WOOSIN_NW_ALLOWED_DOMAINS") || "woori777.by-works.com")
  .toLowerCase().split(",").map((s) => s.trim().replace(/^@/, "")).filter(Boolean);
const SUPABASE_URL = env("SUPABASE_URL").replace(/\/+$/, "");
const SERVICE_KEY = env("SUPABASE_SERVICE_ROLE_KEY");
const FN_BASE_PATH = "/functions/v1/nw-auth";
const CALLBACK_URL = `${SUPABASE_URL}${FN_BASE_PATH}/callback`;

// ── 공통 헬퍼 ──────────────────────────────────
function b64url(bytes: Uint8Array): string {
  let s = "";
  for (const b of bytes) s += String.fromCharCode(b);
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}
async function sha256(text: string): Promise<string> {
  const d = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text));
  return b64url(new Uint8Array(d));
}
function timingSafeEq(a: string, b: string): boolean {
  if (a.length !== b.length) return false;
  let r = 0;
  for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}
function decodeJwtPayload(jwt: string): Record<string, unknown> {
  try {
    const part = jwt.split(".")[1];
    if (!part) return {};
    const b64 = part.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((part.length + 3) % 4);
    const bin = atob(b64);
    const bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0));
    const obj = JSON.parse(new TextDecoder().decode(bytes));
    return obj && typeof obj === "object" ? obj : {};
  } catch (_e) {
    return {};
  }
}
function getCookie(req: Request, name: string): string {
  const raw = req.headers.get("cookie") || "";
  for (const part of raw.split(";")) {
    const i = part.indexOf("=");
    if (i > 0 && part.slice(0, i).trim() === name) return part.slice(i + 1).trim();
  }
  return "";
}
function stateCookie(value: string, maxAge: number): string {
  return `${STATE_COOKIE}=${value}; Path=${FN_BASE_PATH}; Max-Age=${maxAge}; HttpOnly; Secure; SameSite=Lax`;
}
function redirect(location: string, extraHeaders: Record<string, string> = {}): Response {
  return new Response(null, {
    status: 302,
    headers: { location, "cache-control": "no-store", "referrer-policy": "no-referrer", ...extraHeaders },
  });
}
// 인트라넷으로 실패 사유 코드만 돌려보냄(상세 내용/토큰은 절대 URL에 넣지 않음)
function fail(code: string, detail = ""): Response {
  console.log(JSON.stringify({ event: "auth.login_denied", method: "naver_works", reason: code, detail }));
  return redirect(`${APP_URL}#nwerr=${encodeURIComponent(code)}`, { "set-cookie": stateCookie("", 0) });
}
async function fetchT(url: string, init: RequestInit = {}): Promise<Response> {
  return await fetch(url, { ...init, signal: AbortSignal.timeout(HTTP_TIMEOUT_MS) });
}

// ── 1) 로그인 시작 ─────────────────────────────
async function start(): Promise<Response> {
  const state = b64url(crypto.getRandomValues(new Uint8Array(32)));
  const issuedAt = Math.floor(Date.now() / 1000);
  const authorize = new URL(AUTHORIZE_URL);
  authorize.search = new URLSearchParams({
    client_id: CLIENT_ID,
    redirect_uri: CALLBACK_URL,
    scope: "openid email profile",
    response_type: "code",
    state,
  }).toString();
  const normal = new URL(NORMAL_LOGIN_URL);
  normal.searchParams.set("accessUrl", authorize.toString());
  // 쿠키에는 state 원문이 아니라 해시+발급시각만 저장 (HttpOnly, 10분, 1회용)
  return redirect(normal.toString(), {
    "set-cookie": stateCookie(`${await sha256(state)}.${issuedAt}`, STATE_MAX_AGE_SEC),
  });
}

// ── 2) 콜백 ────────────────────────────────────
async function callback(url: URL, req: Request): Promise<Response> {
  if (url.searchParams.get("error")) return fail("cancel", url.searchParams.get("error") || "");
  const code = url.searchParams.get("code") || "";
  const state = url.searchParams.get("state") || "";
  if (!code || !state || code.length > 2048 || state.length > 256) return fail("state", "missing");

  // state 검증 (쿠키 해시와 비교 + 10분 이내). 쿠키는 응답에서 항상 삭제 → 재사용 불가
  const [savedHash, savedTs] = getCookie(req, STATE_COOKIE).split(".");
  const age = Math.floor(Date.now() / 1000) - Number(savedTs || 0);
  if (!savedHash || !(age >= 0 && age <= STATE_MAX_AGE_SEC)) return fail("state", "no cookie/expired");
  if (!timingSafeEq(savedHash, await sha256(state))) return fail("state", "mismatch");

  // code → access token (서버에서만)
  let accessToken = "";
  let idClaims: Record<string, unknown> = {};
  try {
    const tr = await fetchT(TOKEN_URL, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        code,
        grant_type: "authorization_code",
        client_id: CLIENT_ID,
        client_secret: CLIENT_SECRET,
        redirect_uri: CALLBACK_URL,
      }),
    });
    if (!tr.ok) {
      // 네이버웍스가 준 오류 코드(예: invalid_client)와 사용 중인 Client ID 앞 6자리만 기록 (Secret 은 기록 안 함)
      let perr = "";
      try { perr = String((await tr.json()).error || ""); } catch (_e) { /* 무시 */ }
      return fail("token", `status ${tr.status} ${perr} client_id=${CLIENT_ID.slice(0, 6)}…`);
    }
    const tj = await tr.json();
    accessToken = String(tj.access_token || "");
    // id_token 은 토큰 엔드포인트에서 서버가 TLS로 직접 받은 것이므로 내용(claims)만 읽어 보조로 사용
    idClaims = decodeJwtPayload(String(tj.id_token || ""));
  } catch (_e) {
    return fail("token", "network");
  }
  if (!accessToken) return fail("token", "empty");

  // UserInfo 확인 → 토큰은 여기서 끝 (저장 안 함)
  let info: Record<string, unknown> = {};
  try {
    const ur = await fetchT(USERINFO_URL, { headers: { authorization: `Bearer ${accessToken}` } });
    if (!ur.ok) return fail("userinfo", `status ${ur.status}`);
    info = await ur.json();
  } catch (_e) {
    return fail("userinfo", "network");
  } finally {
    accessToken = "";
  }

  // 이메일/인증여부: UserInfo 우선, 없으면 id_token claims 사용
  const email = String(info.email || idClaims.email || "").trim().toLowerCase();
  const evRaw = info.email_verified !== undefined ? info.email_verified : idClaims.email_verified;
  // 진단용(값이 아닌 "어떤 항목이 왔는지"만 기록)
  const diag = `ui=[${Object.keys(info).join(",")}] id=[${Object.keys(idClaims).join(",")}] ev=${typeof evRaw}`;
  if (!email) return fail("noemail", diag);
  // 명시적으로 미인증(false)이면 거부. 네이버웍스는 회사 관리자가 발급한 계정이라 값이 아예 없을 수 있어
  // 그 경우엔 아래의 회사 도메인 + 관리자가 미리 등록한 nwEmail 정확 일치로 판단한다.
  if (evRaw === false || evRaw === "false") return fail("unverified", diag);
  const domain = email.split("@")[1] || "";
  if (!ALLOWED_DOMAINS.includes(domain)) return fail("domain", domain);

  // 직원 매칭 (관리자가 직원관리에서 입력한 nwEmail 과 정확히 일치해야 함)
  const admin = createClient(SUPABASE_URL, SERVICE_KEY, { auth: { persistSession: false, autoRefreshToken: false } });
  const { data: rows, error } = await admin.from("직원").select("id, retired").eq("nwEmail", email).limit(2);
  if (error) return fail("server", "employee lookup");
  if (!rows || rows.length === 0) return fail("notlinked");
  if (rows.length > 1) return fail("dup");
  const emp = rows[0] as { id: string; retired: unknown };
  if (emp.retired === true || emp.retired === "Y" || emp.retired === "true") return fail("retired");

  // 인트라넷(Supabase) 로그인용 1회용 토큰 발급 (메일 발송 없음)
  const loginEmail = `${String(emp.id).trim().toLowerCase()}@${LOGIN_EMAIL_DOMAIN}`;
  let { data: link, error: linkErr } = await admin.auth.admin.generateLink({ type: "magiclink", email: loginEmail });
  if (linkErr || !link?.properties?.hashed_token) {
    // 신규 직원: Supabase 로그인 계정이 없으면 비밀번호 없이 만든 뒤 다시 시도 (비밀번호 로그인은 불가)
    const { error: cErr } = await admin.auth.admin.createUser({ email: loginEmail, email_confirm: true });
    if (!cErr) ({ data: link, error: linkErr } = await admin.auth.admin.generateLink({ type: "magiclink", email: loginEmail }));
  }
  const tokenHash = link?.properties?.hashed_token;
  if (linkErr || !tokenHash) return fail("server", `generateLink ${linkErr?.message || ""}`.trim());
  // 신규 직원처럼 Supabase 계정이 아직 없으면 generateLink 가 계정을 만들고 'signup' 토큰을 준다
  const vtype = String(link?.properties?.verification_type || "magiclink");

  console.log(JSON.stringify({ event: "auth.login_succeeded", method: "naver_works", empId: emp.id, vtype }));
  // # 뒤(fragment)는 서버로 전송되지 않음. 인트라넷이 받자마자 주소창에서 지움.
  const frag = new URLSearchParams({ nwt: tokenHash, nwid: String(emp.id), nwty: vtype }).toString();
  return redirect(`${APP_URL}#${frag}`, { "set-cookie": stateCookie("", 0) });
}

Deno.serve(async (req) => {
  const url = new URL(req.url);
  if (req.method !== "GET") return new Response("Method Not Allowed", { status: 405 });
  if (!CLIENT_ID || !CLIENT_SECRET || !SUPABASE_URL || !SERVICE_KEY || ALLOWED_DOMAINS.length === 0) {
    const missing = [!CLIENT_ID && "NAVER_WORKS_CLIENT_ID", !CLIENT_SECRET && "NAVER_WORKS_CLIENT_SECRET"].filter(Boolean).join(",");
    return fail("config", `missing secrets: ${missing}`);
  }
  try {
    if (url.pathname.endsWith("/start")) return await start();
    if (url.pathname.endsWith("/callback")) return await callback(url, req);
    return new Response("Not Found", { status: 404 });
  } catch (_e) {
    return fail("server", "unexpected");
  }
});
