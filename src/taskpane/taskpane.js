/* global Office, ForwardConfig */

(function () {
  "use strict";

  var emailInput;
  var prefixInput;
  var saveBtn;
  var testBtn;
  var statusEl;

  Office.initialize = function () {
    document.addEventListener("DOMContentLoaded", onReady);
    // In case DOMContentLoaded already fired
    if (document.readyState !== "loading") {
      onReady();
    }
  };

  function onReady() {
    emailInput = document.getElementById("forwardEmail");
    prefixInput = document.getElementById("subjectPrefix");
    saveBtn = document.getElementById("saveBtn");
    testBtn = document.getElementById("testBtn");
    statusEl = document.getElementById("statusMessage");

    // Load saved settings
    loadSettings();

    // Wire up buttons
    saveBtn.addEventListener("click", saveSettings);
    testBtn.addEventListener("click", sendTestForward);
  }

  function loadSettings() {
    var settings = Office.context.roamingSettings;
    var savedEmail = settings.get("forwardToEmail");
    var savedPrefix = settings.get("subjectPrefix");

    emailInput.value = savedEmail || ForwardConfig.FORWARD_TO_EMAIL;
    prefixInput.value = savedPrefix !== null && savedPrefix !== undefined
      ? savedPrefix
      : ForwardConfig.SUBJECT_PREFIX;
  }

  function saveSettings() {
    var email = emailInput.value.trim();
    var prefix = prefixInput.value;

    if (!email) {
      showStatus("Please enter a valid email address.", "error");
      return;
    }

    // Basic email validation
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      showStatus("The email address format appears invalid.", "error");
      return;
    }

    var settings = Office.context.roamingSettings;
    settings.set("forwardToEmail", email);
    settings.set("subjectPrefix", prefix);

    settings.saveAsync(function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        showStatus("Settings saved. The recipient is now: " + email, "success");
      } else {
        showStatus("Failed to save settings: " + result.error.message, "error");
      }
    });
  }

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
   * Sends a test forward of the currently open email using the configured address.
   * Replicates the same three-step EWS logic as the ribbon button command.
   */
  function sendTestForward() {
    var item = Office.context.mailbox.item;

    if (!item || !item.itemId) {
      showStatus("Please open an email first, then try again.", "error");
      return;
    }

    var toEmail = emailInput.value.trim();
    if (!toEmail) {
      showStatus("Please enter a recipient email address first.", "error");
      return;
    }

    showStatus("Forwarding email as attachment...", "info");

    var originalItemId = item.itemId;
    var originalSubject = item.subject || "(no subject)";
    var prefix = prefixInput.value || ForwardConfig.SUBJECT_PREFIX;
    var forwardSubject = prefix + originalSubject;

    // Step 1: Create draft
    var draftRequest = buildCreateDraftRequest(toEmail, forwardSubject);
    Office.context.mailbox.makeEwsRequestAsync(draftRequest, function (createResult) {
      if (createResult.status !== Office.AsyncResultStatus.Succeeded) {
        showStatus("Failed to create draft: " + createResult.error.message, "error");
        return;
      }

      var draftItem = extractItemId(createResult.value);
      if (!draftItem) {
        showStatus("Could not parse draft response. Check Exchange connectivity.", "error");
        return;
      }

      // Step 2: Attach original email
      var attachRequest = buildCreateAttachmentRequest(draftItem.id, originalItemId, originalSubject + ".eml");
      Office.context.mailbox.makeEwsRequestAsync(attachRequest, function (attachResult) {
        if (attachResult.status !== Office.AsyncResultStatus.Succeeded) {
          showStatus("Failed to attach email: " + attachResult.error.message, "error");
          return;
        }

        var updatedParent = extractParentItemId(attachResult.value);
        var sendId = updatedParent ? updatedParent.id : draftItem.id;
        var sendChangeKey = updatedParent ? updatedParent.changeKey : draftItem.changeKey;

        // Step 3: Send
        var sendRequest = buildSendItemRequest(sendId, sendChangeKey);
        Office.context.mailbox.makeEwsRequestAsync(sendRequest, function (sendResult) {
          if (sendResult.status !== Office.AsyncResultStatus.Succeeded) {
            showStatus("Failed to send: " + sendResult.error.message, "error");
            return;
          }

          var responseClass = getResponseClass(sendResult.value);
          if (responseClass === "Success") {
            showStatus("Test forward sent to " + toEmail + ".", "success");
          } else {
            showStatus("EWS returned an error when sending. Check server logs.", "error");
          }
        });
      });
    });
  }

  // --- EWS helper functions (shared with commands.js) ---

  function buildCreateDraftRequest(toEmail, subject) {
    return '<?xml version="1.0" encoding="utf-8"?>' +
      '<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"' +
      '  xmlns:xsd="http://www.w3.org/2001/XMLSchema"' +
      '  xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"' +
      '  xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"' +
      '  xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">' +
      '<soap:Header><t:RequestServerVersion Version="Exchange2013"/></soap:Header>' +
      '<soap:Body>' +
      '  <m:CreateItem MessageDisposition="SaveOnly">' +
      '    <m:SavedItemFolderId><t:DistinguishedFolderId Id="drafts"/></m:SavedItemFolderId>' +
      '    <m:Items><t:Message>' +
      '      <t:Subject>' + escapeXml(subject) + '</t:Subject>' +
      '      <t:Body BodyType="Text">This message was forwarded as an attachment by the Forward as Attachment add-in.</t:Body>' +
      '      <t:ToRecipients><t:Mailbox><t:EmailAddress>' + escapeXml(toEmail) + '</t:EmailAddress></t:Mailbox></t:ToRecipients>' +
      '    </t:Message></m:Items>' +
      '  </m:CreateItem>' +
      '</soap:Body></soap:Envelope>';
  }

  function buildCreateAttachmentRequest(parentItemId, originalItemId, attachmentName) {
    return '<?xml version="1.0" encoding="utf-8"?>' +
      '<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"' +
      '  xmlns:xsd="http://www.w3.org/2001/XMLSchema"' +
      '  xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"' +
      '  xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"' +
      '  xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">' +
      '<soap:Header><t:RequestServerVersion Version="Exchange2013"/></soap:Header>' +
      '<soap:Body>' +
      '  <m:CreateAttachment>' +
      '    <m:ParentItemId Id="' + escapeXml(parentItemId) + '"/>' +
      '    <m:Attachments><t:ItemAttachment>' +
      '      <t:Name>' + escapeXml(attachmentName) + '</t:Name>' +
      '      <t:IsInline>false</t:IsInline>' +
      '      <t:Item><t:ItemId Id="' + escapeXml(originalItemId) + '"/></t:Item>' +
      '    </t:ItemAttachment></m:Attachments>' +
      '  </m:CreateAttachment>' +
      '</soap:Body></soap:Envelope>';
  }

  function buildSendItemRequest(itemId, changeKey) {
    return '<?xml version="1.0" encoding="utf-8"?>' +
      '<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"' +
      '  xmlns:xsd="http://www.w3.org/2001/XMLSchema"' +
      '  xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"' +
      '  xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"' +
      '  xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">' +
      '<soap:Header><t:RequestServerVersion Version="Exchange2013"/></soap:Header>' +
      '<soap:Body>' +
      '  <m:SendItem SaveItemToFolder="true">' +
      '    <m:ItemIds><t:ItemId Id="' + escapeXml(itemId) + '" ChangeKey="' + escapeXml(changeKey) + '"/></m:ItemIds>' +
      '    <m:SavedItemFolderId><t:DistinguishedFolderId Id="sentitems"/></m:SavedItemFolderId>' +
      '  </m:SendItem>' +
      '</soap:Body></soap:Envelope>';
  }

  function getResponseClass(responseXml) {
    var parser = new DOMParser();
    var doc = parser.parseFromString(responseXml, "text/xml");
    var el = doc.querySelector("[ResponseClass]");
    return el ? el.getAttribute("ResponseClass") : null;
  }

  function extractItemId(responseXml) {
    var parser = new DOMParser();
    var doc = parser.parseFromString(responseXml, "text/xml");
    var el = doc.getElementsByTagNameNS(
      "http://schemas.microsoft.com/exchange/services/2006/types", "ItemId"
    )[0];
    if (el) {
      return { id: el.getAttribute("Id"), changeKey: el.getAttribute("ChangeKey") };
    }
    return null;
  }

  function extractParentItemId(responseXml) {
    var parser = new DOMParser();
    var doc = parser.parseFromString(responseXml, "text/xml");
    var el = doc.getElementsByTagNameNS(
      "http://schemas.microsoft.com/exchange/services/2006/types", "RootItemId"
    )[0];
    if (el) {
      return { id: el.getAttribute("RootItemId"), changeKey: el.getAttribute("RootItemChangeKey") };
    }
    return null;
  }

  function showStatus(message, type) {
    statusEl.textContent = message;
    statusEl.className = "status " + type;
    statusEl.style.display = "block";
  }
})();
