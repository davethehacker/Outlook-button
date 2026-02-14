/* global Office, ForwardConfig */

/**
 * Report Suspicious Email – Outlook Web Add-in Command
 *
 * Uses EWS (makeEwsRequestAsync) to create a new message with the
 * currently open email attached as an ItemAttachment, then sends it
 * to the security team address defined in config.js.
 *
 * Compatible with Exchange 2016+ on-premises (Mailbox requirement set 1.5).
 */

(function () {
  "use strict";

  Office.initialize = function () {
    // Initialization complete – commands are now available.
  };

  /**
   * Escapes XML special characters in a string.
   */
  function escapeXml(str) {
    if (!str) return "";
    return str
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  /**
   * Builds the EWS CreateItem SOAP envelope to save a draft (no send).
   */
  function buildCreateDraftRequest(toEmail, subject) {
    return '<?xml version="1.0" encoding="utf-8"?>' +
      '<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"' +
      '  xmlns:xsd="http://www.w3.org/2001/XMLSchema"' +
      '  xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"' +
      '  xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"' +
      '  xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">' +
      '<soap:Header>' +
      '  <t:RequestServerVersion Version="Exchange2013"/>' +
      '</soap:Header>' +
      '<soap:Body>' +
      '  <m:CreateItem MessageDisposition="SaveOnly">' +
      '    <m:SavedItemFolderId>' +
      '      <t:DistinguishedFolderId Id="drafts"/>' +
      '    </m:SavedItemFolderId>' +
      '    <m:Items>' +
      '      <t:Message>' +
      '        <t:Subject>' + escapeXml(subject) + '</t:Subject>' +
      '        <t:Body BodyType="Text">This email was reported as suspicious via the Report Suspicious Email add-in.</t:Body>' +
      '        <t:ToRecipients>' +
      '          <t:Mailbox>' +
      '            <t:EmailAddress>' + escapeXml(toEmail) + '</t:EmailAddress>' +
      '          </t:Mailbox>' +
      '        </t:ToRecipients>' +
      '      </t:Message>' +
      '    </m:Items>' +
      '  </m:CreateItem>' +
      '</soap:Body>' +
      '</soap:Envelope>';
  }

  /**
   * Builds the EWS CreateAttachment SOAP envelope to attach the original
   * email as an ItemAttachment to a draft message.
   */
  function buildCreateAttachmentRequest(parentItemId, originalItemId, attachmentName) {
    return '<?xml version="1.0" encoding="utf-8"?>' +
      '<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"' +
      '  xmlns:xsd="http://www.w3.org/2001/XMLSchema"' +
      '  xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"' +
      '  xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"' +
      '  xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">' +
      '<soap:Header>' +
      '  <t:RequestServerVersion Version="Exchange2013"/>' +
      '</soap:Header>' +
      '<soap:Body>' +
      '  <m:CreateAttachment>' +
      '    <m:ParentItemId Id="' + escapeXml(parentItemId) + '"/>' +
      '    <m:Attachments>' +
      '      <t:ItemAttachment>' +
      '        <t:Name>' + escapeXml(attachmentName) + '</t:Name>' +
      '        <t:IsInline>false</t:IsInline>' +
      '        <t:Item>' +
      '          <t:ItemId Id="' + escapeXml(originalItemId) + '"/>' +
      '        </t:Item>' +
      '      </t:ItemAttachment>' +
      '    </m:Attachments>' +
      '  </m:CreateAttachment>' +
      '</soap:Body>' +
      '</soap:Envelope>';
  }

  /**
   * Builds the EWS SendItem SOAP envelope to send a draft message.
   */
  function buildSendItemRequest(itemId, changeKey) {
    return '<?xml version="1.0" encoding="utf-8"?>' +
      '<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"' +
      '  xmlns:xsd="http://www.w3.org/2001/XMLSchema"' +
      '  xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"' +
      '  xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"' +
      '  xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">' +
      '<soap:Header>' +
      '  <t:RequestServerVersion Version="Exchange2013"/>' +
      '</soap:Header>' +
      '<soap:Body>' +
      '  <m:SendItem SaveItemToFolder="true">' +
      '    <m:ItemIds>' +
      '      <t:ItemId Id="' + escapeXml(itemId) + '" ChangeKey="' + escapeXml(changeKey) + '"/>' +
      '    </m:ItemIds>' +
      '    <m:SavedItemFolderId>' +
      '      <t:DistinguishedFolderId Id="sentitems"/>' +
      '    </m:SavedItemFolderId>' +
      '  </m:SendItem>' +
      '</soap:Body>' +
      '</soap:Envelope>';
  }

  /**
   * Parses the EWS response XML and returns the ResponseClass attribute.
   */
  function getResponseClass(responseXml) {
    var parser = new DOMParser();
    var doc = parser.parseFromString(responseXml, "text/xml");
    var responseMessage = doc.querySelector("[ResponseClass]");
    if (responseMessage) {
      return responseMessage.getAttribute("ResponseClass");
    }
    return null;
  }

  /**
   * Extracts the ItemId and ChangeKey from a CreateItem response.
   */
  function extractItemId(responseXml) {
    var parser = new DOMParser();
    var doc = parser.parseFromString(responseXml, "text/xml");
    var itemId = doc.getElementsByTagNameNS(
      "http://schemas.microsoft.com/exchange/services/2006/types",
      "ItemId"
    )[0];
    if (itemId) {
      return {
        id: itemId.getAttribute("Id"),
        changeKey: itemId.getAttribute("ChangeKey")
      };
    }
    return null;
  }

  /**
   * Extracts the updated parent ItemId from a CreateAttachment response.
   * After attaching, the parent item gets a new ChangeKey.
   */
  function extractParentItemId(responseXml) {
    var parser = new DOMParser();
    var doc = parser.parseFromString(responseXml, "text/xml");
    var rootItemId = doc.getElementsByTagNameNS(
      "http://schemas.microsoft.com/exchange/services/2006/types",
      "RootItemId"
    )[0];
    if (rootItemId) {
      return {
        id: rootItemId.getAttribute("RootItemId"),
        changeKey: rootItemId.getAttribute("RootItemChangeKey")
      };
    }
    return null;
  }

  /**
   * Shows a notification banner on the current message.
   */
  function showNotification(key, message, type) {
    var notificationType = type === "error"
      ? Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
      : Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage;

    Office.context.mailbox.item.notificationMessages.replaceAsync(key, {
      type: notificationType,
      message: message,
      icon: "icon16",
      persistent: false
    });
  }

  /**
   * Main entry point: Report the current email as suspicious.
   *
   * Forwards the email as an attachment to the security team address
   * defined in config.js using a three-step EWS approach:
   * 1. CreateItem with SaveOnly to create a draft message
   * 2. CreateAttachment to attach the original email as an ItemAttachment
   * 3. SendItem to send the draft with the attachment
   */
  function reportSuspiciousEmail(event) {
    var item = Office.context.mailbox.item;

    if (!item) {
      showNotification("report-error", "No email is currently open.", "error");
      event.completed();
      return;
    }

    var toEmail = ForwardConfig.FORWARD_TO_EMAIL;
    var originalItemId = item.itemId;
    var originalSubject = item.subject || "(no subject)";
    var forwardSubject = ForwardConfig.SUBJECT_PREFIX + originalSubject;

    // Step 1: Create a draft message
    var draftRequest = buildCreateDraftRequest(toEmail, forwardSubject);

    Office.context.mailbox.makeEwsRequestAsync(draftRequest, function (createResult) {
      if (createResult.status !== Office.AsyncResultStatus.Succeeded) {
        showNotification("report-error", "Failed to create draft: " + createResult.error.message, "error");
        event.completed();
        return;
      }

      var responseClass = getResponseClass(createResult.value);
      if (responseClass !== "Success") {
        showNotification("report-error", "EWS error creating draft. Check permissions.", "error");
        event.completed();
        return;
      }

      var draftItem = extractItemId(createResult.value);
      if (!draftItem) {
        showNotification("report-error", "Could not parse draft item ID from EWS response.", "error");
        event.completed();
        return;
      }

      // Step 2: Attach the original email to the draft
      var attachRequest = buildCreateAttachmentRequest(
        draftItem.id,
        originalItemId,
        originalSubject + ".eml"
      );

      Office.context.mailbox.makeEwsRequestAsync(attachRequest, function (attachResult) {
        if (attachResult.status !== Office.AsyncResultStatus.Succeeded) {
          showNotification("report-error", "Failed to attach email: " + attachResult.error.message, "error");
          event.completed();
          return;
        }

        var attachResponseClass = getResponseClass(attachResult.value);
        if (attachResponseClass !== "Success") {
          showNotification("report-error", "EWS error attaching email. The email may be too large.", "error");
          event.completed();
          return;
        }

        // Get the updated parent item info (ChangeKey changes after attachment)
        var updatedParent = extractParentItemId(attachResult.value);
        var sendId = updatedParent ? updatedParent.id : draftItem.id;
        var sendChangeKey = updatedParent ? updatedParent.changeKey : draftItem.changeKey;

        // Step 3: Send the draft
        var sendRequest = buildSendItemRequest(sendId, sendChangeKey);

        Office.context.mailbox.makeEwsRequestAsync(sendRequest, function (sendResult) {
          if (sendResult.status !== Office.AsyncResultStatus.Succeeded) {
            showNotification("report-error", "Failed to send report: " + sendResult.error.message, "error");
            event.completed();
            return;
          }

          var sendResponseClass = getResponseClass(sendResult.value);
          if (sendResponseClass !== "Success") {
            showNotification("report-error", "EWS error sending report.", "error");
            event.completed();
            return;
          }

          showNotification(
            "report-success",
            "Suspicious email reported to the security team.",
            "info"
          );
          event.completed();
        });
      });
    });
  }

  // Register the function command with Office
  if (Office.actions) {
    Office.actions.associate("reportSuspiciousEmail", reportSuspiciousEmail);
  }
})();
