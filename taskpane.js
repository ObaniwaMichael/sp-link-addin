const CLIENT_ID = "7840216f-eb0f-45e0-9811-e6e8977bee5b";
const TENANT_ID = "2a8976da-96d2-40b7-b485-aeaee79f433b";
const HOST = "https://proallyworld.sharepoint.com";

const $ = (id) => document.getElementById(id);
const say = (text) => { $("status").textContent = text; };
let pca, port, channelId;

Office.onReady(async () => {
  try {
    pca = await msal.createNestablePublicClientApplication({
      auth: { clientId: CLIENT_ID, authority: `https://login.microsoftonline.com/${TENANT_ID}` }
    });
    $("open").disabled = false;
    await loadSites();
  } catch (e) { say("Sign-in setup failed: " + e.message); }
});

async function loadSites() {
  try {
    const token = await getToken(HOST);
    const res = await fetch(
      HOST + "/_api/search/query?querytext='contentclass:STS_Site'&selectproperties='Title,Path'&rowlimit=200&trimduplicates=false",
      { headers: { Authorization: "Bearer " + token, Accept: "application/json;odata=nometadata" } }
    );
    if (!res.ok) throw new Error("SharePoint returned " + res.status);
    const data = await res.json();
    const rows = data.PrimaryQueryResult.RelevantResults.Table.Rows || [];
    const sites = rows.map((row) => {
      const cell = Object.fromEntries((row.Cells || []).map((c) => [c.Key, c.Value]));
      return { title: cell.Title, path: cell.Path };
    }).filter((s) => s.title && s.path)
      .sort((a, b) => a.title.localeCompare(b.title));
    const select = $("sites");
    for (const site of sites) {
      const option = document.createElement("option");
      option.value = site.path;
      option.textContent = site.title;
      select.append(option);
    }
  } catch (e) { say("Could not load sites: " + e.message); }
}

$("sites").onchange = () => {
  if ($("sites").value) $("site").value = $("sites").value;
};

async function getToken(resource) {
  const origin = new URL(resource).origin;
  if (![HOST, "https://proallyworld-my.sharepoint.com"].includes(origin)) throw new Error("Unexpected resource: " + origin);
  const request = { scopes: [`${origin}/.default`] };
  try { return (await pca.acquireTokenSilent(request)).accessToken; }
  catch { return (await pca.acquireTokenPopup(request)).accessToken; }
}

$("open").onclick = async () => {
  try {
    const site = new URL($("site").value.trim());
    if (site.origin !== HOST) return say("Enter a " + HOST + " address.");
    say("Signing in…");
    const token = await getToken(site.href);
    channelId = crypto.randomUUID();
    const options = {
      sdk: "8.0",
      entry: { sharePoint: {} },
      authentication: {},
      messaging: { origin: location.origin, channelId },
      selection: { mode: "single" },
      typesAndSources: { mode: "files" }
    };
    const form = document.createElement("form");
    form.method = "POST";
    form.target = "picker";
    form.action = site.href.replace(/\/$/, "") + "/_layouts/15/FilePicker.aspx?" +
      new URLSearchParams({ filePicker: JSON.stringify(options) });
    const field = document.createElement("input");
    field.type = "hidden"; field.name = "access_token"; field.value = token;
    form.append(field);
    document.body.append(form);
    form.submit();
    form.remove();
    say("");
  } catch (e) { say("Could not open SharePoint: " + e.message); }
};

window.addEventListener("message", (event) => {
  const msg = event.data;
  if (event.source !== $("picker").contentWindow || event.origin !== HOST) return;
  if (msg.type !== "initialize" || msg.channelId !== channelId) return;
  port = event.ports[0];
  port.addEventListener("message", onPickerMessage);
  port.start();
  port.postMessage({ type: "activate" });
});

async function onPickerMessage({ data: msg }) {
  if (msg.type !== "command") return;
  port.postMessage({ type: "acknowledge", id: msg.id });
  const reply = (data) => port.postMessage({ type: "result", id: msg.id, data });
  const command = msg.data;
  try {
    if (command.command === "authenticate") {
      reply({ result: "token", token: await getToken(resourceUrl(command.resource)) });
    } else if (command.command === "pick") {
      await insertLink(command.items[0]);
      reply({ result: "success" });
      say("Link inserted.");
    } else if (command.command === "close") {
      $("picker").src = "about:blank";
    } else {
      reply({ result: "error", error: { code: "unsupportedCommand", message: command.command }, isExpected: true });
    }
  } catch (e) {
    reply({ result: "error", error: { code: "failed", message: e.message } });
    say("Could not insert the link: " + e.message);
  }
}

function isAbsoluteHttpUrl(value) {
  try {
    const url = new URL(value);
    return url.protocol === "https:" || url.protocol === "http:";
  } catch {
    return false;
  }
}

function resourceUrl(resource) {
  if (isAbsoluteHttpUrl(resource)) return resource;
  try { return new URL(resource || "", HOST).href; } catch { return HOST; }
}

async function fetchDriveItem(url, resource) {
  const token = await getToken(resource);
  return fetch(url, { headers: { Authorization: "Bearer " + token } });
}

async function resolveFile(item) {
  if (!item) throw new Error("fields: ; HTTP status: none");
  if (isAbsoluteHttpUrl(item.webUrl) && item.name) return { name: item.name, webUrl: item.webUrl };
  const driveId = item.parentReference && item.parentReference.driveId;
  const endpoint = item["@sharepoint.endpoint"];
  let status = "none";
  if (isAbsoluteHttpUrl(endpoint)) {
    const res = await fetchDriveItem(`${endpoint}/drives/${driveId}/items/${item.id}`, endpoint);
    status = String(res.status);
    if (res.ok) return await res.json();
  } else if (driveId && item.id) {
    for (const origin of [HOST, "https://proallyworld-my.sharepoint.com"]) {
      const res = await fetchDriveItem(`${origin}/_api/v2.0/drives/${driveId}/items/${item.id}`, origin);
      status = String(res.status);
      if (res.ok) return await res.json();
    }
  }
  throw new Error("fields: " + Object.keys(item || {}).join(", ") + "; HTTP status: " + status);
}

async function insertLink(item) {
  const file = await resolveFile(item);
  const body = Office.context.mailbox.item.body;
  const type = await officeCall((done) => body.getTypeAsync(done));
  const a = document.createElement("a");
  a.href = file.webUrl; a.textContent = file.name;
  const isHtml = type === Office.CoercionType.Html;
  await officeCall((done) => body.setSelectedDataAsync(
    isHtml ? a.outerHTML : `${file.name}: ${file.webUrl}`, { coercionType: type }, done));
}

function officeCall(start) {
  return new Promise((resolve, reject) => start((r) =>
    r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(new Error(r.error.message))));
}
