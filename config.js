// Shared settings for the vote, results and status pages.
// The key below is Supabase's publishable key. It is meant to be public:
// it can only call the five poll functions, never read individual votes.
window.POLL_CONFIG = {
  url: "https://anzpmwtduvzkijywecgs.supabase.co",
  key: "sb_publishable_4MU_G2cRL2rc8F5n9wNeZQ_WVKJ0wUG"
};

// Small helper used by every page. Calls one database function and returns its JSON.
window.pollApi = function (fn, args, timeoutMs) {
  var cfg = window.POLL_CONFIG;
  var ctrl = typeof AbortController !== "undefined" ? new AbortController() : null;
  var timer = ctrl ? setTimeout(function () { ctrl.abort(); }, timeoutMs || 10000) : null;
  return fetch(cfg.url + "/rest/v1/rpc/" + fn, {
    method: "POST",
    headers: { "apikey": cfg.key, "Content-Type": "application/json" },
    body: JSON.stringify(args || {}),
    cache: "no-store",
    signal: ctrl ? ctrl.signal : undefined
  }).then(function (res) {
    if (timer) clearTimeout(timer);
    if (!res.ok) throw new Error("HTTP " + res.status);
    return res.json();
  }, function (err) {
    if (timer) clearTimeout(timer);
    throw err;
  });
};

// Reads ?p=poll-name from the address. Falls back to "demo".
window.pollParam = function (name, fallback) {
  try {
    var v = new URLSearchParams(window.location.search).get(name);
    return v === null || v === "" ? fallback : v;
  } catch (e) { return fallback; }
};
