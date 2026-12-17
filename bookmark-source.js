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
  // ---- Outlook's own message record (has full email addresses), found via the page's React data
  const getRecord = () => {
    const fromEl = msg.querySelector('[id$="_FROM"]') || pane.querySelector('[id$="_FROM"]');
    if (!fromEl) return null;
    for (const el of [fromEl, ...fromEl.querySelectorAll("*")]) {
      const fk = Object.keys(el).find((k) => k.startsWith("__reactFiber"));
      if (!fk) continue;
      let fib = el[fk];
      for (let d = 0; d < 25 && fib; d++, fib = fib.return) {
        const p = fib.memoizedProps;
        if (p && p.message && p.message.From) return p.message;
      }
    }
    return null;
  };
  let rec = null;
  try { rec = getRecord(); } catch (e) {}
  const arr = (x) => (!x ? [] : Array.isArray(x) ? x : Array.from({ length: x.length || 0 }, (_, i) => x[i]));
  const fmtBox = (b) => {
    if (!b) return "";
    const name = clean(b.Name), addr = clean(b.EmailAddress);
    if (addr && addr.includes("@")) return name && name.toLowerCase() !== addr.toLowerCase() ? name + " <" + addr + ">" : addr;
    return name;
  };

  const subjectOf = (el) => {
    if (!el) return "";
    let t = clean(el.getAttribute("title") || el.textContent);
    if (!t && el.getAttribute("aria-labelledby")) {
      const ref = document.getElementById(el.getAttribute("aria-labelledby"));
      if (ref) t = clean(ref.getAttribute("title") || ref.textContent);
    }
    return t;
  };
  let subject = subjectOf(q("_SUBJECT"));
  if (!subject) {
    const h = [...pane.querySelectorAll('[id$="_SUBJECT"], [role="heading"][title]')].find((e) => subjectOf(e));
    subject = subjectOf(h);
  }
  const fromEl = q("_FROM");
  let from = clean(fromEl && fromEl.innerText);

  const buckets = { to: [], cc: [] };
  const readRecips = (el, fallback) => {
    if (!el) return;
    let cur = fallback;
    el.innerText.split(/\n|;/).forEach((line) => {
      let l = clean(line);
      const lab = /^(To|Cc|Bcc):\s*/i.exec(l);
      if (lab) {
        const k = lab[1].toLowerCase();
        cur = k === "cc" ? "cc" : (k === "bcc" ? "bcc" : "to");
        l = l.slice(lab[0].length);
      }
      if (l.length < 2 || cur === "bcc") return;
      buckets[cur].push(l);
    });
  };
  readRecips(q("_TO"), "to");
  readRecips(q("_CC"), "cc");
  const list = (a) => (a.length ? a.join("; ") : "None");

  const dateEl = q("_DATETIME");
  let sent = clean(dateEl && dateEl.textContent);
  const parsed = new Date(sent.replace(/^[A-Za-z]{3,}\.?,?\s+/, ""));
  if (!isNaN(parsed)) {
    sent = parsed.toLocaleString("en-US", { weekday: "long", year: "numeric", month: "long", day: "numeric", hour: "numeric", minute: "2-digit" }).replace(" at ", " ");
  }

  if (rec) {
    try {
      if (rec.Subject) subject = clean(rec.Subject);
      const f = fmtBox(rec.From && rec.From.Mailbox);
      if (f) from = f;
      const to = arr(rec.ToRecipients).map(fmtBox).filter(Boolean);
      const cc = arr(rec.CcRecipients).map(fmtBox).filter(Boolean);
      if (to.length || cc.length) { buckets.to = to; buckets.cc = cc; }
      const d = rec.DateTimeSent ? new Date(rec.DateTimeSent) : null;
      if (d && !isNaN(d)) sent = d.toLocaleString("en-US", { weekday: "long", year: "numeric", month: "long", day: "numeric", hour: "numeric", minute: "2-digit" }).replace(" at ", " ");
    } catch (e) {}
  }

  // ---- Body: latest message only
  const copy = body.cloneNode(true);
  const origImgs = [...body.querySelectorAll("img")];
  const imgPairs = [...copy.querySelectorAll("img")].map((c, i) => [origImgs[i], c]);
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
  copy.querySelectorAll("button, [role='button'], style, script, meta, link, title").forEach((e) => e.remove());
  const cw = document.createTreeWalker(copy, NodeFilter.SHOW_COMMENT);
  const comments = []; let cm;
  while ((cm = cw.nextNode())) comments.push(cm);
  comments.forEach((c) => c.remove());
  copy.removeAttribute("id");

  // Plain-text version with real line breaks (innerText needs the element on the page)
  const holder = document.createElement("div");
  holder.style.cssText = "position:fixed;left:-100000px;top:0;width:800px;white-space:normal;";
  holder.appendChild(copy);
  document.body.appendChild(holder);
  const bodyText = (copy.innerText || copy.textContent || "").replace(/\n{3,}/g, "\n\n").trim();
  holder.remove();

  const headerHtml =
    '<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000;margin-bottom:16px;line-height:1.4;">' +
    "<b>From:</b> " + esc(from) + "<br>" +
    "<b>Sent:</b> " + esc(sent) + "<br>" +
    "<b>To:</b> " + esc(list(buckets.to)) + "<br>" +
    "<b>Cc:</b> " + esc(list(buckets.cc)) + "<br>" +
    "<b>Subject:</b> " + esc(subject) + "<br></div>" +
    '<hr style="border:none;border-top:1px solid #E0E0E0;margin-bottom:16px;">';
  const text = "From: " + from + "\nSent: " + sent + "\nTo: " + list(buckets.to) + "\nCc: " + list(buckets.cc) +
    "\nSubject: " + subject + "\n\n" + bodyText;

  // ---- Images: embed each one so it still shows after pasting (Outlook's image links only work inside Outlook)
  const readAsDataUrl = (blob) => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(blob); });
  const embed = async ([orig, clone]) => {
    if (!orig || !copy.contains(clone)) return;
    const src = orig.currentSrc || orig.src || "";
    if (!src || src.startsWith("data:")) return;
    if (!clone.getAttribute("width") && orig.width) clone.setAttribute("width", orig.width);
    if (!clone.getAttribute("height") && orig.height) clone.setAttribute("height", orig.height);
    clone.removeAttribute("srcset");
    try {
      const r = await fetch(src, { credentials: "include" });
      if (!r.ok) throw 0;
      const blob = await r.blob();
      if (!blob.type.startsWith("image/") || blob.size > 8e6) throw 0;
      clone.src = await readAsDataUrl(blob);
      return;
    } catch (e) {}
    try {
      const c = document.createElement("canvas");
      c.width = orig.naturalWidth; c.height = orig.naturalHeight;
      c.getContext("2d").drawImage(orig, 0, 0);
      clone.src = c.toDataURL("image/png");
      return;
    } catch (e) {}
    if (src.startsWith("blob:")) clone.remove(); // can't be shown anywhere else
  };

  const writeClipboard = (html) => {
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
  };

  const live = imgPairs.filter(([, c]) => copy.contains(c));
  if (!live.length) return writeClipboard(headerHtml + copy.innerHTML);
  const timeout = new Promise((r) => setTimeout(r, 3000)); // keep within the click's clipboard permission window
  Promise.race([Promise.all(live.map((p) => embed(p).catch(() => {}))), timeout])
    .then(() => writeClipboard(headerHtml + copy.innerHTML));
})();
