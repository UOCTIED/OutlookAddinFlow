function sendToFlow() {
  Office.context.mailbox.item.body.getAsync("text", function (result) {
    const payload = {
      idMail: Office.context.mailbox.item.itemId,
      subject: Office.context.mailbox.item.subject,
      from: Office.context.mailbox.item.from.emailAddress,
      body: result.value
    };

    fetch("https://default4e2f04a61b3d4bbabb3fc878243770.0d.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/24b51f5fdfba408591d593a7f0b3997c/triggers/manual/paths/invoke?api-version=1", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    });
  });
}
