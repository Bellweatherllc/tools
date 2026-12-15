/* Bellweather +Selection (Chrome and Edge). Clicking the toolbar button or pressing the shortcut (Alt+S by default; change it at
   chrome://extensions/shortcuts or edge://extensions/shortcuts) reads the open shop page with collect.js and opens Gather's
   +Selection window with the product, exactly as the +Selection bookmark does. The extension can read only the tab you click it on
   (activeTab), and only at that moment. Nothing is stored and nothing goes anywhere except the Gather window it opens. */
importScripts("collect.js");
const GATHER = "https://bellweatherllc.github.io/tools/selections/design.html";

function toast(msg, ms) {   // runs in the shop page: a short note in the corner
  var id = "core-selection-note", b = document.getElementById(id); if (b) b.remove();
  b = document.createElement("div"); b.id = id; b.textContent = msg;
  b.style.cssText = "position:fixed;z-index:2147483647;right:20px;bottom:20px;max-width:360px;padding:12px 16px;border-radius:8px;background:#263860;color:#fff;font:15px/1.35 system-ui,sans-serif;box-shadow:0 6px 24px rgba(0,0,0,.25)";
  document.body.appendChild(b); setTimeout(function () { b.remove(); }, ms || 5000);
}
async function flag(tabId, text) {   // when the page itself can't be touched (browser pages, the store): a mark on the button
  try { await chrome.action.setBadgeBackgroundColor({ tabId, color: "#9A3F2A" }); await chrome.action.setBadgeText({ tabId, text }); setTimeout(() => chrome.action.setBadgeText({ tabId, text: "" }), 4000); } catch (_) {}
}
async function send(tab) {
  if (!tab || tab.id == null) return;
  const url = String(tab.url || "");
  if (!/^https?:/.test(url)) return flag(tab.id, "!");
  const target = { tabId: tab.id };
  if (url.split(/[?#]/)[0] === GATHER) return chrome.scripting.executeScript({ target, func: toast, args: ["+Selection works on a shop's product page. Open one, then click +Selection (or press Alt+S)."] }).catch(() => {});
  let p = null;
  try { const [r] = await chrome.scripting.executeScript({ target, func: gxCollectSrc }); p = r && r.result; } catch (e) { return flag(tab.id, "!"); }
  if (!p || !p.url) return flag(tab.id, "!");
  p.via = "ext"; p.xv = chrome.runtime.getManifest().version;   // Gather says when a newer version is out
  await chrome.windows.create({ url: GATHER + "#gx-send=" + encodeURIComponent(JSON.stringify(p)), type: "popup", width: 520, height: 760, focused: true });
  chrome.scripting.executeScript({ target, func: toast, args: ["Choose where it goes in the +Selection window."] }).catch(() => {});
}
chrome.action.onClicked.addListener(send);
