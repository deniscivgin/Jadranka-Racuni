(() => {
  "use strict";
  const cfg = window.RACUNI_CONFIG || {};
  const SCOPES = ["Files.ReadWrite"];
  const $ = (id) => document.getElementById(id);
  const show = (el, on) => { el.hidden = !on; };
  let pca = null;
  let account = null;

  function showError(msg) {
    $("error").textContent = msg || "";
    show($("error"), !!msg);
  }

  // ---------- prijava ----------
  async function init() {
    if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
    $("folderLabel").textContent = "OneDrive / " + cfg.folder;

    if (!cfg.clientId || !cfg.tenantId) { show($("setupView"), true); return; }

    pca = new msal.PublicClientApplication({
      auth: {
        clientId: cfg.clientId,
        authority: "https://login.microsoftonline.com/" + cfg.tenantId,
        redirectUri: location.origin + location.pathname.replace(/[^/]*$/, "")
      },
      cache: { cacheLocation: "localStorage" }
    });
    await pca.initialize();
    const result = await pca.handleRedirectPromise();
    account = (result && result.account) || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
    if (account) pca.setActiveAccount(account);
    render();
  }

  function render() {
    show($("loginView"), !account);
    show($("captureView"), !!account);
    show($("account"), !!account);
    if (account) $("accountName").textContent = account.username;
  }

  async function getToken() {
    try {
      return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) {
        await pca.acquireTokenRedirect({ scopes: SCOPES, account });
      }
      throw e;
    }
  }

  // ---------- slika ----------
  function pad(n) { return String(n).padStart(2, "0"); }

  function fileName(note) {
    const d = new Date();
    const stamp = d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()) +
      "_" + pad(d.getHours()) + pad(d.getMinutes()) + pad(d.getSeconds());
    // znakovi koje OneDrive ne dopušta u nazivu datoteke
    const clean = (note || "").replace(/["*:<>?\/\\|#%~]/g, " ").replace(/\s+/g, " ").trim().replace(/[. ]+$/, "");
    return "racun_" + stamp + (clean ? "_" + clean : "") + ".jpg";
  }

  // Smanji i pretvori u JPEG (slike s mobitela znaju imati 10+ MB).
  async function toJpeg(file) {
    try {
      const bmp = await createImageBitmap(file, { imageOrientation: "from-image" });
      const scale = Math.min(1, (cfg.maxSide || 2400) / Math.max(bmp.width, bmp.height));
      const canvas = document.createElement("canvas");
      canvas.width = Math.round(bmp.width * scale);
      canvas.height = Math.round(bmp.height * scale);
      canvas.getContext("2d").drawImage(bmp, 0, 0, canvas.width, canvas.height);
      bmp.close && bmp.close();
      const blob = await new Promise((res) => canvas.toBlob(res, "image/jpeg", cfg.jpegQuality || 0.85));
      if (blob) return blob;
    } catch (e) { /* ako preglednik ne zna obraditi sliku, šaljemo original */ }
    return file;
  }

  // ---------- upload ----------
  function graphPath(name) {
    const parts = cfg.folder.split("/").filter(Boolean).concat(name).map(encodeURIComponent).join("/");
    return "https://graph.microsoft.com/v1.0/me/drive/root:/" + parts + ":";
  }

  async function graphError(res) {
    let msg = "HTTP " + res.status;
    try { const j = await res.json(); if (j.error && j.error.message) msg += " – " + j.error.message; } catch (e) {}
    return new Error(msg);
  }

  async function upload(blob, name) {
    const token = await getToken();
    const auth = { Authorization: "Bearer " + token };
    const SIMPLE_LIMIT = 4 * 1024 * 1024;

    if (blob.size <= SIMPLE_LIMIT) {
      const res = await fetch(graphPath(name) + "/content?@microsoft.graph.conflictBehavior=rename", {
        method: "PUT", headers: { ...auth, "Content-Type": "image/jpeg" }, body: blob
      });
      if (!res.ok) throw await graphError(res);
      return res.json();
    }

    // Veće datoteke idu kroz upload sesiju, u komadima.
    const sres = await fetch(graphPath(name) + "/createUploadSession", {
      method: "POST", headers: { ...auth, "Content-Type": "application/json" },
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "rename" } })
    });
    if (!sres.ok) throw await graphError(sres);
    const { uploadUrl } = await sres.json();
    const CHUNK = 320 * 1024 * 10;
    let last = null;
    for (let start = 0; start < blob.size; start += CHUNK) {
      const end = Math.min(start + CHUNK, blob.size);
      last = await fetch(uploadUrl, {
        method: "PUT",
        headers: { "Content-Range": "bytes " + start + "-" + (end - 1) + "/" + blob.size },
        body: blob.slice(start, end)
      });
      if (!last.ok) throw await graphError(last);
    }
    return last.json();
  }

  // ---------- popis ----------
  function addItem(file, note) {
    const li = document.createElement("li");
    const img = document.createElement("img");
    img.alt = "";
    img.src = URL.createObjectURL(file);
    const info = document.createElement("div");
    info.className = "info";
    const nameEl = document.createElement("div");
    nameEl.className = "name";
    const statusEl = document.createElement("div");
    statusEl.className = "status";
    info.append(nameEl, statusEl);
    const retry = document.createElement("button");
    retry.type = "button";
    retry.textContent = "Ponovi";
    retry.hidden = true;
    li.append(img, info, retry);
    $("list").prepend(li);

    const name = fileName(note);
    nameEl.textContent = name;
    let blob = null;

    async function run() {
      li.className = "";
      retry.hidden = true;
      statusEl.textContent = "Šaljem…";
      try {
        if (!blob) blob = await toJpeg(file);
        const item = await upload(blob, name);
        if (item && item.name) nameEl.textContent = item.name;
        li.className = "ok";
        statusEl.textContent = "Spremljeno ✓";
      } catch (e) {
        li.className = "fail";
        statusEl.textContent = navigator.onLine ? "Greška: " + e.message : "Nema internetske veze";
        retry.hidden = false;
      }
    }
    retry.addEventListener("click", run);
    return run();
  }

  async function onFiles(input) {
    const files = Array.from(input.files || []);
    input.value = "";
    const note = $("note").value;
    for (const f of files) {
      await addItem(f, note);
      // dvije slike u istoj sekundi ne smiju dobiti isti naziv
      if (files.length > 1) await new Promise((r) => setTimeout(r, 1000));
    }
    if (files.length) $("note").value = "";
  }

  $("camera").addEventListener("change", (e) => onFiles(e.target));
  $("gallery").addEventListener("change", (e) => onFiles(e.target));
  $("loginBtn").addEventListener("click", () => pca.loginRedirect({ scopes: SCOPES }).catch((e) => showError(e.message)));
  $("logoutBtn").addEventListener("click", () => pca.logoutRedirect({ account }).catch((e) => showError(e.message)));
  window.addEventListener("online", () => {
    document.querySelectorAll("#list li.fail button").forEach((b) => b.click());
  });

  init().catch((e) => showError("Greška pri pokretanju: " + e.message));
})();
