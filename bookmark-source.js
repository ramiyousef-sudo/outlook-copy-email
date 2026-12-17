(() => {
  const toast = (msg, ok) => {
    const t = document.createElement("div");
    t.textContent = msg;
    t.style.cssText = "position:fixed;z-index:2147483647;top:16px;left:50%;transform:translateX(-50%);" +
      "padding:10px 18px;border-radius:6px;font:600 14px 'Segoe UI',sans-serif;color:#fff;box-shadow:0 4px 14px rgba(0,0,0,.25);" +
      "background:" + (ok ? "#107c10" : "#c50f1f");
    document.body.appendChild(t);
    setTimeout(() => t.remove(), ok ? 1400 : 3500);
  };

  const pane = document.querySelector("#ReadingPaneContainerId") || document;
  const esc = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const clean = (s) => String(s ?? "").replace(/[\u200b-\u200f\u00a0]/g, " ").replace(/\s+/g, " ").trim();

  // ---- Pick the message: the one containing your text selection / last click, else the first open one
  const bodies = [...pane.querySelectorAll('[id^="UniqueMessageBody"], [aria-label="Message body"]')];
  if (!bodies.length) return toast("Open an email first", false);

  const containerOf = (body) => {
    let el = body;
    while (el && el !== pane && !el.querySelector('[id$="_FROM"]')) el = el.parentElement;
    return el || pane;
  };
  let body = bodies[0];
  const sel = window.getSelection && window.getSelection();
  const anchor = (sel && sel.anchorNode) || document.activeElement;
  if (anchor) {
    const hit = bodies.find((b) => containerOf(b).contains(anchor));
    if (hit) body = hit;
  }
  const msg = containerOf(body);
  const q = (suffix) => msg.querySelector('[id$="' + suffix + '"]') || pane.querySelector('[id$="' + suffix + '"]');

  // ---- Header fields
  const subjectEl = q("_SUBJECT");
  const subject = clean(subjectEl && (subjectEl.getAttribute("title") || subjectEl.textContent));
  const fromEl = q("_FROM");
  const from = clean(fromEl && fromEl.innerText);

  const buckets = { to: [], cc: [] };
  const toEl = q("_TO");
  if (toEl) {
    let cur = "to";
    toEl.innerText.split(/\n|;/).forEach((line) => {
      const l = clean(line);
      if (!l) return;
      const lab = /^(To|Cc|Bcc):?$/i.exec(l);
      if (lab) { cur = lab[1].toLowerCase() === "cc" ? "cc" : (lab[1].toLowerCase() === "bcc" ? "bcc" : "to"); return; }
      if (l.length < 2 || cur === "bcc") return;
      buckets[cur].push(l);
    });
  }
  const list = (a) => (a.length ? a.join("; ") : "None");

  const dateEl = q("_DATETIME");
  let sent = clean(dateEl && dateEl.textContent);
  const parsed = new Date(sent.replace(/^[A-Za-z]{3,}\.?,?\s+/, ""));
  if (!isNaN(parsed)) {
    sent = parsed.toLocaleString("en-US", { weekday: "long", year: "numeric", month: "long", day: "numeric", hour: "numeric", minute: "2-digit" }).replace(" at ", " ");
  }

  // ---- Body: latest message only
  const copy = body.cloneNode(true);
  const marks = [];
  ["[id$='divRplyFwdMsg']", "[id$='appendonsend']", ".gmail_quote", ".x_gmail_quote", "[class$='gmail_quote']",
   ".OutlookMessageHeader", "blockquote", "div[style*='border-top:solid #E1E1E1']", "div[style*='border-top: solid #E1E1E1']",
   "div[style*='border-top:solid #B5C4DF']", "div[style*='border-top: solid #B5C4DF']"]
    .forEach((s) => copy.querySelectorAll(s).forEach((e) => marks.push(e)));
  const w = document.createTreeWalker(copy, NodeFilter.SHOW_TEXT);
  let n;
  while ((n = w.nextNode())) if (/-{3,}\s*Original Message\s*-{3,}/i.test(n.nodeValue) && n.parentElement) marks.push(n.parentElement);
  if (marks.length) {
    const first = marks.reduce((a, b) => (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_PRECEDING ? b : a));
    let node = first;
    while (node && node !== copy) { while (node.nextSibling) node.nextSibling.remove(); node = node.parentNode; }
    first.remove();
    let last = copy.lastElementChild;
    while (last && last.tagName === "HR") { last.remove(); last = copy.lastElementChild; }
  }
  // Drop Outlook UI bits (e.g., "Show original message" buttons) from the copy
  copy.querySelectorAll("button, [role='button']").forEach((e) => e.remove());
  copy.removeAttribute("id");

  const headerHtml =
    '<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000;margin-bottom:16px;line-height:1.4;">' +
    "<b>From:</b> " + esc(from) + "<br>" +
    "<b>Sent:</b> " + esc(sent) + "<br>" +
    "<b>To:</b> " + esc(list(buckets.to)) + "<br>" +
    "<b>Cc:</b> " + esc(list(buckets.cc)) + "<br>" +
    "<b>Subject:</b> " + esc(subject) + "<br></div>" +
    '<hr style="border:none;border-top:1px solid #E0E0E0;margin-bottom:16px;">';
  const html = headerHtml + copy.innerHTML;
  const text = "From: " + from + "\nSent: " + sent + "\nTo: " + list(buckets.to) + "\nCc: " + list(buckets.cc) +
    "\nSubject: " + subject + "\n\n" + (copy.innerText || copy.textContent || "").trim();

  // ---- Copy
  let ok = false;
  const onCopy = (e) => { e.clipboardData.setData("text/html", html); e.clipboardData.setData("text/plain", text); e.preventDefault(); ok = true; };
  document.addEventListener("copy", onCopy, true);
  try { document.execCommand("copy"); } catch (e) {}
  document.removeEventListener("copy", onCopy, true);
  if (ok) return toast("Email copied ✓", true);

  if (navigator.clipboard && window.ClipboardItem) {
    navigator.clipboard.write([new ClipboardItem({
      "text/html": new Blob([html], { type: "text/html" }),
      "text/plain": new Blob([text], { type: "text/plain" })
    })]).then(() => toast("Email copied ✓", true), () => toast("Copy blocked — click the email, then try again", false));
  } else {
    toast("Copy failed", false);
  }
})();
