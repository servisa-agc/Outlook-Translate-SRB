/* Ribbon-Befehl „Na srpski": läuft ohne Oberfläche. */
/* global Office, PrevodCore */
(function () {
  "use strict";

  var NOTIFICATION_KEY = "prevodStatus";

  function notify(type, message) {
    return new Promise(function (resolve) {
      var details = { type: type, message: message.substring(0, 150) };
      if (type === Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage) {
        details.icon = "Icon.16x16";
        details.persistent = false;
      }
      Office.context.mailbox.item.notificationMessages.replaceAsync(
        NOTIFICATION_KEY, details, function () { resolve(); }
      );
    });
  }

  async function translateToSerbian(event) {
    var types = Office.MailboxEnums.ItemNotificationMessageType;
    try {
      await notify(types.InformationalMessage, "Übersetze ins Serbische …");
      var result = await PrevodCore.run();
      await notify(types.InformationalMessage, PrevodCore.describeResult(result));
    } catch (error) {
      await notify(types.ErrorMessage, "Übersetzung fehlgeschlagen: " + (error && error.message ? error.message : error));
    }
    event.completed();
  }

  Office.onReady(function () {
    Office.actions.associate("translateToSerbian", translateToSerbian);
  });
})();
