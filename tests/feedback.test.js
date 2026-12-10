/**
 * Feedback-channel gate (FEEDBACK SPEC 1.0.0, rules F1–F4).
 *
 * The task pane loads classic scripts, so the shipped `src/feedback.js` is
 * required directly and the pane markup is read as the page ships it.
 */
const test = require("node:test");
const assert = require("node:assert");
const fs = require("node:fs");
const path = require("node:path");

const ROOT = path.join(__dirname, "..");
const pkg = require("../package.json");
const feedback = require("../src/feedback.js");

const KEYS = ["btnFeedback", "feedbackIntro", "feedbackOpenIssue", "feedbackSendEmail"];
const LOCALE_CODES = fs
  .readdirSync(path.join(ROOT, "locales"))
  .filter((name) => fs.existsSync(path.join(ROOT, "locales", name, "messages.json")));
const INFO = { version: pkg.version, platform: "Linux" };

function localeMessages(code) {
  return JSON.parse(fs.readFileSync(path.join(ROOT, "locales", code, "messages.json"), "utf8"));
}

test("feedback destinations point at this repository and carry diagnostics (F2)", () => {
  const url = new URL(feedback.buildIssueUrl(INFO));
  assert.equal(`${url.origin}${url.pathname}`, `https://github.com/${feedback.REPO}/issues/new`);
  const body = url.searchParams.get("body") || "";
  assert.match(url.searchParams.get("title") || "", /Outlook/);
  assert.ok(body.includes("Outlook"));
  assert.ok(body.includes(pkg.version));
  assert.match(body, /platform/i);
  assert.ok(feedback.buildIssueUrl(INFO).length <= 1800);

  const mailto = new URL(feedback.buildMailtoUrl(INFO));
  assert.equal(mailto.protocol, "mailto:");
  assert.equal(mailto.pathname, feedback.EMAIL);
  assert.ok((mailto.searchParams.get("subject") || "").includes(pkg.version));
});

test("the prefill never carries a key or an endpoint (F4 red line)", () => {
  const clean = { version: pkg.version, platform: "Linux" };
  for (const needle of ["apiKey", "api_key", "Bearer ", "sk-live-abcdef123456"]) {
    assert.ok(!feedback.buildIssueUrl(clean).includes(needle));
    assert.ok(!feedback.buildMailtoUrl(clean).includes(needle));
  }
  assert.doesNotMatch(feedback.formatDiagnostics({ ...clean, platform: "Linux sk-live-abcdef123456" }), /https?:\/\//);
});

test("the settings panel renders both destinations (F1)", () => {
  const html = fs.readFileSync(path.join(ROOT, "src/taskpane.html"), "utf8");
  assert.match(html, /id="settingsPanel"[\s\S]*id="feedbackIssue"/, "the feedback entry sits in the settings panel");
  assert.match(html, /id="feedbackIssue"[^>]*data-i18n="feedbackOpenIssue"/);
  assert.match(html, /id="feedbackEmail"[^>]*>seigwen@gmail\.com</);
  const scripts = Array.from(html.matchAll(/<script src="([^"]+)"/g)).map((match) => match[1]);
  assert.ok(scripts.indexOf("feedback.js") > -1);
  assert.ok(scripts.indexOf("feedback.js") < scripts.indexOf("taskpane.js"));
  const pane = fs.readFileSync(path.join(ROOT, "src/taskpane.js"), "utf8");
  assert.ok(pane.includes("buildIssueUrl"));
  assert.ok(pane.includes("buildMailtoUrl"));
  assert.ok(pane.includes('window.open('));
});

test("every locale ships the four keys (F3)", () => {
  assert.equal(LOCALE_CODES.length, 38);
  for (const code of LOCALE_CODES) {
    const messages = localeMessages(code);
    for (const key of KEYS) assert.ok(messages[key] && messages[key].message, `${code}:${key}`);
    if (!/^zh|^ja/.test(code)) {
      assert.doesNotMatch(KEYS.map((key) => messages[key].message).join(" "), /[\u4e00-\u9fff]/, code);
    }
  }
  assert.equal(localeMessages("zh_CN").btnFeedback.message, "反馈问题");
});

test("the payload built from the real pane validates, after the negative controls", async () => {
  const kit = await import("../scripts/feedback/validate.mjs");
  assert.equal(kit.feedbackSelfTest(), 6);
  const en = localeMessages("en");
  const payload = {
    spec: kit.FEEDBACK_SPEC_VERSION,
    host: "dualtran-outlook",
    displayName: "Outlook",
    repo: feedback.REPO,
    email: feedback.EMAIL,
    version: pkg.version,
    entries: [{ kind: "settings", label: en.btnFeedback.message, labelKey: "btnFeedback", actions: 2 }],
    destinations: { issue: feedback.buildIssueUrl(INFO), mailto: feedback.buildMailtoUrl(INFO) },
    i18n: {
      localeCount: LOCALE_CODES.length,
      keys: KEYS,
      missing: LOCALE_CODES.filter((code) => KEYS.some((key) => !localeMessages(code)[key]?.message)),
    },
    platformLimits: [],
    silent: false,
  };
  assert.deepEqual(kit.validateFeedback(payload), {
    host: "dualtran-outlook",
    entries: 1,
    locales: 38,
    issueLength: feedback.buildIssueUrl(INFO).length,
  });
});
