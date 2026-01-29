Office.onReady(() => {
  document.getElementById("checkBtn").onclick = () => {
    const item = Office.context.mailbox.item;

    item.body.getAsync(Office.CoercionType.Text, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        document.getElementById("result").textContent =
          "Failed to read email body.";
        return;
      }

      const emailData = {
        subject: item.subject,
        from: item.from?.emailAddress,
        body: res.value
      };

      // For now: just show the extracted email data
      document.getElementById("result").textContent =
        JSON.stringify(emailData, null, 2);
    });
  };
});
