const $ = id => document.getElementById(id);
const scopes = ["Files.ReadWrite.AppFolder"];
const redirectUri = location.origin + location.pathname;
const fileUrl = "https://graph.microsoft.com/v1.0/me/drive/special/approot:/test.csv:/content";
const log = m => { $("log").textContent += new Date().toLocaleTimeString("ja-JP") + " " + m + "\n"; };
const load = k => { try { return localStorage.getItem(k) || ""; } catch { return ""; } };
const save = (k, v) => { try { localStorage.setItem(k, v); } catch {} };

let client;
async function init() {
  const clientId = $("cid").value.trim();
  if (!clientId) throw new Error("クライアントIDを入力してください");
  if (client) return client;
  const c = new msal.PublicClientApplication({
    auth: { clientId, authority: "https://login.microsoftonline.com/consumers", redirectUri },
    cache: { cacheLocation: "localStorage" }
  });
  await c.initialize();
  const result = await c.handleRedirectPromise();
  const account = result?.account || c.getAllAccounts()[0];
  if (account) { c.setActiveAccount(account); log("サインイン済みです"); }
  return (client = c);
}

async function token() {
  const c = await init();
  const account = c.getActiveAccount();
  if (!account) throw new Error("先にサインインしてください");
  try {
    return (await c.acquireTokenSilent({ scopes, account })).accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError ||
        ["monitor_window_timeout", "timed_out"].includes(e.errorCode)) {
      log("再サインインが必要です。画面が切り替わります");
      await c.acquireTokenRedirect({ scopes, account });
      return new Promise(() => {});
    }
    throw e;
  }
}

async function graph(options = {}) {
  const res = await fetch(fileUrl, {
    ...options,
    headers: { ...options.headers, Authorization: "Bearer " + await token() }
  });
  if (!res.ok) throw new Error("HTTP " + res.status + " " + await res.text());
  return res;
}

// アプリ用フォルダは、呼び出すまで作られないことがあるため、書き込み前に確認する
async function ensureFolder() {
  const auth = { Authorization: "Bearer " + await token() };
  const base = "https://graph.microsoft.com/v1.0/me/drive/special/approot";
  for (const [name, url] of [["approot", base], ["approot/children", base + "/children"]]) {
    const res = await fetch(url, { headers: auth });
    log("フォルダ確認 " + name + ": HTTP " + res.status);
    if (res.ok) return;
  }
}

const on = (id, fn) => $(id).addEventListener("click", () =>
  fn().catch(e => log("エラー: " + (e.errorCode || "") + " " + e.message)));

on("login", async () => { const c = await init(); await c.loginRedirect({ scopes }); });
on("write", async () => {
  const csv = "\uFEFF日時,メモ\r\n" + new Date().toISOString() + ",接続テスト\r\n";
  await ensureFolder();
  await graph({ method: "PUT", headers: { "Content-Type": "text/csv" }, body: csv });
  log("書き込みに成功しました");
});
on("read", async () => { log("読み戻し:\n" + await (await graph()).text()); });
on("logout", async () => { const c = await init(); await c.logoutRedirect(); });

$("uri").textContent = redirectUri;
$("cid").value = load("clientId");
$("cid").addEventListener("change", () => { save("clientId", $("cid").value.trim()); client = undefined; });
log(matchMedia("(display-mode: standalone)").matches || navigator.standalone ? "起動方法: ホーム画面" : "起動方法: ブラウザ");
if ($("cid").value) init().catch(e => log("エラー: " + e.message));
