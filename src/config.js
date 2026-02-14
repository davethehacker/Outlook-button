/**
 * Default configuration for the Forward as Attachment add-in.
 *
 * FORWARD_TO_EMAIL: Change this to the email address that should
 * receive the forwarded messages. Users can also override this
 * via the Settings task pane (stored in Outlook roaming settings).
 */
var ForwardConfig = {
  FORWARD_TO_EMAIL: "archive@example.com",
  SUBJECT_PREFIX: "FW (as attachment): "
};
