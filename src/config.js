/**
 * Configuration for the Report Suspicious Email add-in.
 *
 * FORWARD_TO_EMAIL: The security team email address that receives
 * reported suspicious emails. This is the same for all users.
 * Change this before deploying.
 */
var ForwardConfig = {
  FORWARD_TO_EMAIL: "security@example.com",
  SUBJECT_PREFIX: "[Suspicious] "
};
