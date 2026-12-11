// Runs in the background (no visible page) at two moments:
//
// 1. When you start writing an email: shows a slim bar at the top of the email.
//      "Not filed yet · Suggested: 12697 · Henrietta Mews Garage"   [File to a job]
//    or, for a reply in a thread that's already filed (and AUTO_FILE_REPLIES is on):
//      "Will be filed to 12697 · Henrietta Mews Garage, like the rest of this thread"
//
// 2. When you press Send: if no job has been chosen, Outlook shows a pop-up:
//      File this email before it goes?  Suggested job: 12697 · …   [File it first] [Send Anyway]
//    It sends straight away, without asking, when:
//      - a job was already chosen in the panel,
//      - everyone on the email is at Mann Williams (SKIP_INTERNAL), or
//      - it's a reply in a thread that's already filed (AUTO_FILE_REPLIES): it's filed to that job.
//
// Filing on send: the chosen job is stored on the email (custom property mwFileJob). Once it's in
// Sent Items, the panel (src/sentSweep.js) files it and adds the "Filed" label.
// (Outlook doesn't allow adding a label at the moment of sending, so none is added here.)

// ---- Settings: switch these off if staff find them unhelpful ----
var SKIP_INTERNAL = false; // true = no pop-up when every recipient is at one of these domains (off: internal emails can be project related)
var INTERNAL_DOMAINS = ["mannwilliams.com"];
var AUTO_FILE_REPLIES = true; // replies in an already-filed thread go to the same job without asking

var NOTICE_ID = "mwFiling";
var COMPOSE_BUTTON = "mwComposeButton";

// Development: report progress to the test server window (see vite.config.js).
function report(message) {
  try {
    fetch("https://localhost:3000/__log?" + encodeURIComponent(message)).catch(function () {});
  } catch (e) {}
}
report("send check script loaded");

// Only the new Outlook on Windows and Outlook on the web. Anywhere else (classic Outlook, Mac, mobile) these
// checks do nothing at all: no bar, no pop-up, no sign-in. (Unknown = allow, so a missing value never blocks.)
function supportedOutlook() {
  try {
    var h = Office.context.mailbox.diagnostics.hostName;
    return !h || h === "newOutlookWindows" || h === "OutlookWebApp";
  } catch (e) {
    return true;
  }
}

// ---- Shared helpers ----

function threadKey(text) {
  // Same short fingerprint as src/memory.js uses.
  var h = 5381;
  for (var i = 0; i < text.length; i++) h = ((h << 5) + h + text.charCodeAt(i)) >>> 0;
  return h.toString(36) + text.length.toString(36);
}

function setting(name) {
  try {
    return Office.context.roamingSettings.get(name);
  } catch (e) {
    return null;
  }
}

function threadJob(item) {
  var threads = setting("threads") || {};
  var entry = item.conversationId ? threads[threadKey(item.conversationId)] : null;
  return entry ? entry.job : null;
}

// "12697 · Henrietta Mews Garage" when the name is known, otherwise just "12697".
function jobLabel(job) {
  var names = setting("jobNames") || {};
  if (/^ADM-/.test(job)) return names[job] || job; // admin destination (Enquiries, HR-Emails ...): name only
  return names[job] ? job + " · " + names[job] : job;
}

// The job you most often file this person's emails to (from the panel's sender history).
function recipientJob(recipients) {
  var senders = setting("senders") || {};
  var best = null;
  for (var i = 0; i < recipients.length; i++) {
    var address = (recipients[i].emailAddress || "").toLowerCase();
    var entry = address ? senders[threadKey(address)] : null;
    if (!entry) continue;
    for (var job in entry.jobs) {
      if (!best || entry.jobs[job] > best.count) best = { job: job, count: entry.jobs[job] };
    }
  }
  return best ? best.job : null;
}

function isInternal(address) {
  var domain = (address || "").toLowerCase().split("@")[1] || "";
  return INTERNAL_DOMAINS.indexOf(domain) !== -1;
}

function getRecipients(item, done) {
  var all = [];
  var fields = [item.to, item.cc, item.bcc].filter(Boolean);
  var left = fields.length;
  if (!left) return done(all);
  fields.forEach(function (field) {
    field.getAsync(function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) all = all.concat(result.value || []);
      if (--left === 0) done(all);
    });
  });
}

function loadProps(item, done) {
  item.loadCustomPropertiesAsync(function (result) {
    done(result.status === Office.AsyncResultStatus.Succeeded ? result.value : null);
  });
}

function chooseJob(props, job, done) {
  if (!props) return done(false);
  props.set("mwFileJob", job);
  props.saveAsync(function (result) {
    done(result.status === Office.AsyncResultStatus.Succeeded);
  });
}

function showNotice(item, details, done) {
  details.icon = "Icon16";
  details.message = details.message.slice(0, 150); // Outlook's limit
  item.notificationMessages.replaceAsync(NOTICE_ID, details, function (result) {
    report("notice: " + result.status + (result.error ? " " + result.error.message : ""));
    done();
  });
}

function notFiledNotice(item, suggestion, done) {
  showNotice(
    item,
    {
      type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
      message: suggestion ? "Not filed yet · Suggested: " + jobLabel(suggestion) : "Not filed yet · Choose a job so it's saved with the project.",
      actions: [
        {
          actionText: "File to a job",
          actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
          commandId: COMPOSE_BUTTON,
          contextData: JSON.stringify({ from: "notice" }),
        },
      ],
    },
    done
  );
}

function willFileNotice(item, job, why, done) {
  showNotice(
    item,
    {
      type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
      message: "Will be filed to " + jobLabel(job) + (why ? ", " + why : ""),
      actions: [
        {
          actionText: "Change",
          actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
          commandId: COMPOSE_BUTTON,
          contextData: JSON.stringify({ from: "notice" }),
        },
      ],
    },
    done
  );
}

// ---- 1. When you start writing an email ----

function onNewMessageComposeHandler(event) {
  if (!supportedOutlook()) return event.completed();
  report("new email being written");
  var finished = false;
  function finish() {
    if (finished) return;
    finished = true;
    event.completed();
  }
  var timer = setTimeout(finish, 4000);

  try {
    var item = Office.context.mailbox.item;
    loadProps(item, function (props) {
      var chosen = props ? props.get("mwFileJob") : null;
      if (chosen) {
        // e.g. a draft reopened after a job was chosen
        return willFileNotice(item, chosen, "", done);
      }
      var job = threadJob(item);
      if (job && AUTO_FILE_REPLIES) {
        return chooseJob(props, job, function (saved) {
          if (saved) willFileNotice(item, job, "like the rest of this thread", done);
          else notFiledNotice(item, job, done);
        });
      }
      if (job) return notFiledNotice(item, job, done);
      getRecipients(item, function (recipients) {
        notFiledNotice(item, recipientJob(recipients), done);
      });
    });
  } catch (e) {
    report("compose error: " + (e && e.message));
    done();
  }

  function done() {
    clearTimeout(timer);
    finish();
  }
}

// ---- 2. When you press Send ----

function onMessageSendHandler(event) {
  if (!supportedOutlook()) return event.completed({ allowEvent: true });
  report("Send pressed");
  // Never leave Outlook waiting: if something goes wrong, show the error and let the user decide.
  var finished = false;
  function finish(options) {
    if (finished) return;
    finished = true;
    report("finished: " + JSON.stringify({ allow: options.allowEvent }));
    event.completed(options);
  }
  var timer = setTimeout(function () {
    report("timed out waiting for Outlook");
    finish({ allowEvent: false, errorMessage: "MW Filing couldn't check this email. Send anyway, or choose a job from the toolbar.", sendModeOverride: Office.MailboxEnums.SendModeOverride.PromptUser });
  }, 4000);

  try {
    runCheck(function (options) {
      clearTimeout(timer);
      finish(options);
    });
  } catch (e) {
    clearTimeout(timer);
    report("error: " + (e && e.message));
    finish({ allowEvent: false, errorMessage: "MW Filing error: " + (e && e.message), sendModeOverride: Office.MailboxEnums.SendModeOverride.PromptUser });
  }
}

function runCheck(done) {
  var item = Office.context.mailbox.item;
  loadProps(item, function (props) {
    if (props && props.get("mwFileJob")) {
      report("job already chosen: " + props.get("mwFileJob"));
      return done({ allowEvent: true }); // filed from Sent Items afterwards (src/sentSweep.js)
    }
    getRecipients(item, function (recipients) {
      if (SKIP_INTERNAL && recipients.length && recipients.every(function (r) { return isInternal(r.emailAddress); })) {
        report("internal only: no prompt");
        return done({ allowEvent: true });
      }
      var job = threadJob(item);
      if (job && AUTO_FILE_REPLIES) {
        return chooseJob(props, job, function (saved) {
          report("reply in filed thread: " + (saved ? "filed to " + job : "couldn't record job"));
          if (saved) done({ allowEvent: true });
          else prompt(job, true);
        });
      }
      if (job) return prompt(job, true);
      prompt(recipientJob(recipients), false);
    });
  });

  function prompt(suggestion, fromThread) {
    var why = fromThread ? "Earlier emails in this thread are filed there." : "You usually file emails with these people there.";
    var plain = suggestion
      ? "File this email before it goes? Suggested job: " + jobLabel(suggestion) + ". " + why
      : "File this email before it goes? Choose a job so it's saved with the project.";
    var markdown = suggestion
      ? "**File this email before it goes?**\n\nSuggested job: **" + jobLabel(suggestion) + "**\n\n" + why
      : "**File this email before it goes?**\n\nChoose a job so it's saved with the project.";
    done({
      allowEvent: false,
      errorMessage: plain,
      errorMessageMarkdown: markdown, // newer Outlook shows this version (bold text)
      cancelLabel: "File it first",
      commandId: COMPOSE_BUTTON,
      sendModeOverride: Office.MailboxEnums.SendModeOverride.PromptUser,
    });
  }
}

Office.onReady(function () {
  report("Office ready");
});
Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
