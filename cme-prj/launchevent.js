/* Event-handlers: OnNewMessageCompose (auto-tag) en OnMessageSend (vangnet + waarschuwing). */
async function onNewMessageComposeHandler(event) {
  try {
    var r = await PRJ.autoTagCompose(Office.context.mailbox.item, false);
    PRJ.log("compose:", JSON.stringify(r));
  } catch (e) {
    PRJ.log("compose fout:", e && (e.message || e.code || JSON.stringify(e)));
  }
  event.completed();
}

async function onMessageSendHandler(event) {
  var item = Office.context.mailbox.item;
  try {
    var subject = (await PRJ.getSubject(item)) || "";
    if (PRJ.subjectHasAnyTag(subject)) return event.completed({ allowEvent: true });

    // Vangnet: antwoord/doorsturen waarbij de tag bij openen niet gezet kon worden (bv. inline antwoord)
    var ct = await PRJ.getComposeType(item);
    if (ct && ct.composeType !== "newMail") {
      try {
        var r = await PRJ.withTimeout(PRJ.autoTagCompose(item, false), PRJ.cfg.sendLookupTimeoutMs);
        if (r.status === "tagged") return event.completed({ allowEvent: true });
      } catch (e) { PRJ.log("send-lookup fout:", e && e.message); }
    }

    if (PRJ.cfg.warnOnSend) {
      var rcpts = await PRJ.getRecipients(item);
      var external = rcpts.some(function (x) { return PRJ.isExternalAddress(x.emailAddress, PRJ.cfg.internalDomains); });
      if (external) {
        return event.completed({
          allowEvent: false,
          errorMessage: "Geen projectnummer [PRJxxx] in het onderwerp. Voeg het projectnummer toe (knop 'Projectnummer'), of kies 'Toch verzenden' als dit geen projectmail is.",
          sendModeOverride: Office.MailboxEnums.SendModeOverride.PromptUser
        });
      }
    }
  } catch (e) {
    PRJ.log("send fout:", e && e.message);       // bij twijfel nooit mail blokkeren
  }
  event.completed({ allowEvent: true });
}

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
