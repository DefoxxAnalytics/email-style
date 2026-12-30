// An email whose embedded pictures Outlook would drop must be left as it is, and other pictures must not stop the
// styling. Also covers the vstx-plain marker. Usage: node tests/check-pictures.cjs site/launchevent.js
const fs = require("node:fs");
const vm = require("node:vm");

const source = fs.readFileSync(process.argv[2], "utf8");
const ok = (value) => ({ status: "succeeded", value });

async function run(handler, body, subject = "Onboarding", attachments = [{ isInline: false, contentId: null }]) {
  const state = { body, subject, writes: 0, notice: "", handlers: {} };
  const item = {
    subject: { getAsync: (cb) => cb(ok(state.subject)), setAsync: (value, cb) => { state.subject = value; cb(ok()); } },
    body: {
      getTypeAsync: (cb) => cb(ok("html")),
      getAsync: (_type, cb) => cb(ok(state.body)),
      setAsync: (html, _options, cb) => { state.body = html; state.writes++; cb(ok()); },
    },
    getAttachmentsAsync: (cb) => cb(attachments ? ok(attachments) : { status: "failed", error: { message: "boom" } }),
    notificationMessages: { replaceAsync: (_key, value, cb) => { state.notice = value.message; if (cb) cb(ok()); } },
  };
  const Office = {
    actions: { associate: (name, fn) => { state.handlers[name] = fn; } },
    AsyncResultStatus: { Succeeded: "succeeded" },
    CoercionType: { Html: "html", Text: "text" },
    MailboxEnums: { SendModeOverride: { PromptUser: "promptUser" }, ItemNotificationMessageType: {} },
    context: { mailbox: { item }, requirements: { isSetSupported: () => true } },
  };
  const context = { Office, Promise, String };
  vm.createContext(context);
  vm.runInContext(source, context);
  state.outcome = await new Promise((resolve) => state.handlers[handler]({ completed: resolve }));
  return state;
}

const check = (name, passed) => {
  console.log((passed ? "PASS " : "FAIL ") + name);
  if (!passed) process.exitCode = 1;
};

// What getAsync returned in Outlook on the web on 2026-12-30 (ids shortened).
const rest = 'data-imagetype="AttachmentByCid" data-custom="AAk" width="600" height="126"';
const AT_RISK = {
  "a template picture": `<img src="blob:https://outlook.cloud.microsoft/8b03" alt="Logo" originalsrc="cid:header@versatex" ${rest}>`,
  "a template picture still loading": `<img src="data:image/gif;base64,R0lGODlhAQABAIAAAAAA" originalsrc="cid:hexagon@versatex" ${rest}>`,
  "a temporary address with no real one": '<img src="blob:https://outlook.cloud.microsoft/8b03" alt="Logo">',
};
const SAFE = {
  "a picture in a reply": `<img src="cid:d8af5631" alt="Logo" originalsrc="cid:d8af5631" ${rest}>`,
  "a linked picture": '<img src="https://example.com/logo.png">',
  "a linked picture shown through a proxy": '<img src="https://proxy.example/1" originalsrc="https://example.com/logo.png">',
  "a data: picture": '<img src="data:image/png;base64,iVBORw0KGgo=">',
};
const email = (img) => `<table role="presentation"><tr><td>${img}</td></tr><tr><td>Hello, your account is active.</td></tr></table>`;
const quote = (content) => `<div>Thanks, received.</div><div id="divRplyFwdMsg">From: Sam</div><div>${content}</div>`;
const marked = (id, content = "Your account is active.") => `<table id="${id}"><tr><td>${content}</td></tr></table>`;

(async () => {
  for (const handler of ["onMessageSendHandler", "previewStyle"]) {
    for (const [name, img] of Object.entries(AT_RISK)) {
      const body = email(img);
      const r = await run(handler, body);
      check(`${handler}: ${name} leaves the email as it is`, r.writes === 0 && r.body === body);
    }
    for (const [name, img] of Object.entries(SAFE)) {
      for (const [place, body] of [["own text", email(img)], ["quoted thread", quote(img)]]) {
        const r = await run(handler, body);
        check(`${handler}: ${name} in the ${place} is kept and the email styled`, r.writes === 1 && r.body.includes("vstx-bar") && r.body.includes(img));
      }
    }
  }

  const atRisk = email(AT_RISK["a template picture"]);
  const typedAbove = await run("onMessageSendHandler", "<div>Hi Sam,</div>" + atRisk);
  check("text typed above a template with pictures: still left as it is", typedAbove.writes === 0);
  const sent = await run("onMessageSendHandler", atRisk);
  check("Send still goes through when styling is skipped", sent.outcome.allowEvent === true);
  const review = await run("onMessageSendHandler", atRisk, "[review] Onboarding");
  check("[review] still pauses when a picture stops the styling, and says why",
    review.writes === 0 && review.outcome.allowEvent === false && /picture/.test(review.outcome.errorMessage) && review.subject === "Onboarding");
  const applied = await run("previewStyle", atRisk);
  check("Apply email style says why the email was left alone", /picture/.test(applied.notice));

  for (const id of ["vstx-plain", "x_vstx-plain", "x_x_vstx-plain"]) {
    const body = "<div>Hi Sam,</div>" + marked(id);
    const r = await run("onMessageSendHandler", body);
    check(`${id}: left as it is, even with text typed above`, r.writes === 0 && r.body === body && r.outcome.allowEvent === true);
  }
  const markedApply = await run("previewStyle", marked("x_vstx-plain"));
  check("vstx-plain: Apply email style says the email keeps its own design", markedApply.writes === 0 && /own design/.test(markedApply.notice));
  const replyToMarked = await run("onMessageSendHandler", quote(marked("x_vstx-plain")));
  check("a marker in the quoted thread doesn't switch off the reply's style", replyToMarked.writes === 1 && replyToMarked.body.includes("vstx-bar"));
  for (const other of ['<div id="vstx-plainer">Hello</div>', "<div>id=vstx-plain</div>"]) {
    const r = await run("onMessageSendHandler", other);
    check(`not a marker: ${other}`, r.writes === 1);
  }

  // A forward, as Outlook on the web returned it on 2026-12-30: placeholder pictures, each listed as an attachment.
  const waiting = (cid) => `<img data-imagetype="AttachmentByCid" originalsrc="cid:${cid}" naturalwidth="0" src="data:image/gif;base64,R0lGOD==" style="max-width:746px">`;
  const listed = (contentId) => ({ isInline: true, contentId });
  const file = { isInline: null, contentId: null };
  const twoPictures = quote(waiting("d0ee2edb-1459") + waiting("8055f780-c875"));
  for (const handler of ["onMessageSendHandler", "previewStyle"]) {
    const forward = await run(handler, twoPictures, "Fw: Onboarding", [listed("d0ee2edb-1459"), file, listed("8055f780-c875")]);
    check(`${handler}: a forward whose pictures are all attached is styled, with their permanent addresses`,
      forward.writes === 1 && forward.body.includes("vstx-bar") && !forward.body.includes('src="data:') &&
      forward.body.includes(' src="cid:d0ee2edb-1459"') && forward.body.includes(' src="cid:8055f780-c875"'));
    for (const [name, attachments] of [
      ["one picture isn't attached", [listed("d0ee2edb-1459"), file]],
      ["the attachments have other ids", [listed("d0ee2edb"), listed("8055f780-c875-1")]],
      ["Outlook gives no content ids", [{ isInline: true }, { isInline: true }]],
      ["the attachment lookup fails", null],
    ]) {
      const r = await run(handler, twoPictures, "Fw: Onboarding", attachments);
      check(`${handler}: a forward is left as it is when ${name}`, r.writes === 0 && r.body === twoPictures);
    }
  }
  const loaded = await run("onMessageSendHandler", quote(AT_RISK["a template picture"]), "Fw: Onboarding", [listed("header@versatex")]);
  check("a forwarded picture that has loaded (blob:) gets its permanent address too", loaded.writes === 1 && loaded.body.includes(' src="cid:header@versatex"') && !loaded.body.includes("blob:"));
  const noAddress = await run("onMessageSendHandler", quote(AT_RISK["a temporary address with no real one"]), "Fw: Onboarding", [listed("header@versatex")]);
  check("a picture with no permanent address still stops the styling", noAddress.writes === 0);
  const mixed = quote(waiting("d0ee2edb-1459") + SAFE["a linked picture"] + SAFE["a picture in a reply"]);
  const mixedSent = await run("onMessageSendHandler", mixed, "Fw: Onboarding", [listed("d0ee2edb-1459")]);
  check("other pictures in the forward aren't touched", mixedSent.writes === 1 && mixedSent.body.includes(SAFE["a linked picture"]) && mixedSent.body.includes(SAFE["a picture in a reply"]));

  // The words "src=" can also appear inside another attribute, which a sender controls.
  const trap = (alt) => quote(`<img alt="${alt}" originalsrc="cid:pic-1" src="data:image/gif;base64,R0lGOD==">`);
  for (const alt of ["a src=x onerror=run() b", "a src='x' b", "a src=cid:other b", "a originalsrc=cid:other b", "a > src=x b"]) {
    const r = await run("onMessageSendHandler", trap(alt), "Fw: Onboarding", [listed("pic-1")]);
    check(`only the picture's own address changes: alt="${alt}"`, r.writes === 1 && r.body.includes(`<img alt="${alt}" originalsrc="cid:pic-1" src="cid:pic-1">`));
  }
  // Text that looks like a picture tag, or HTML that browsers may read in two ways, leaves the whole email alone.
  const real = waiting("pic-1");
  for (const unclear of [
    '<a title="<img originalsrc=cid:pic-1 src=blob:x onerror=run()>">b</a>',
    '<a title="<img originalsrc=cid:pic-1 src=">b</a><b title=" onclick=run() >">c</b>',
    '<a title="<img originalsrc=cid:pic-1 src=" class=" onclick=run() >">b</a>',
    '<a title="<img originalsrc=cid:pic-1 src="blob:x=" onclick=run() >">b</a>',
    '<style><img title="</style><b title="></style>">c</b>',
    '<!--><img title="--><b title=">">c</b>',
    '<!-- a --!><img title="--><b title=">">c</b>',
    "<p>1 <2</p>",
    '<b title=x/y="><i title=" ><img originalsrc=cid:pic-1 src=blob:x onclick=run()>">c</i></b>',
    '<b title=x\u00a0y="><i title=" ><img originalsrc=cid:pic-1 src=blob:x onclick=run()>">c</i></b>',
    '<b title=x\u000by="><i title=" ><img originalsrc=cid:pic-1 src=blob:x onclick=run()>">c</i></b>',
  ]) {
    const r = await run("onMessageSendHandler", quote(unclear + real), "Fw: Onboarding", [listed("pic-1")]);
    check(`a forward is left as it is when it holds ${unclear}`, r.writes === 0);
  }
  const usual = '<!--[if mso]><table><tr><td><![endif]--><style type="text/css"><!-- p > a { color: red } --></style><p title="1 < 2">c<br/></p>';
  const usualSent = await run("onMessageSendHandler", quote(usual + real), "Fw: Onboarding", [listed("pic-1")]);
  check("the comments and styles of an ordinary email don't stop the styling", usualSent.writes === 1 && usualSent.body.includes('src="cid:pic-1"'));
  const valueless = await run("onMessageSendHandler", quote('<img originalsrc="cid:pic-1" src>'), "Fw: Onboarding", [listed("pic-1")]);
  check("a picture whose src has no value is left as it is", valueless.writes === 0);
  const twice = await run("onMessageSendHandler", quote('<img alt="a" src="blob:x" originalsrc="cid:pic-1" src="cid:pic-1">'), "Fw: Onboarding", [listed("pic-1")]);
  check("the first of two addresses counts, as in a browser", twice.writes === 1 && twice.body.includes('<img alt="a" src="cid:pic-1" originalsrc="cid:pic-1" src="cid:pic-1">'));

  const workaround = marked("x_vstx-bar", SAFE["a linked picture"]);
  const kept = await run("onMessageSendHandler", workaround);
  check("templates that open with x_vstx-bar are still left alone", kept.writes === 0 && kept.body === workaround);
})();
