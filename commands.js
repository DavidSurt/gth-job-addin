// commands.js – On-send handler for GTH Job Subject Checker
// Validates subject matches: [digits] - [job title] - [anything]

Office.initialize = function () {};

function validateSubjectOnSend(event) {
  Office.context.mailbox.item.subject.getAsync(function (result) {
    if (result.status === Office.AsyncResultStatus.Failed) {
      event.completed({ allowEvent: true });
      return;
    }

    var subject = (result.value || "").trim();

    // Pattern: job number (digits) - job title - anything
    var pattern = /^\d+\s+-\s+.+\s+-\s+.+$/;

    if (pattern.test(subject)) {
      event.completed({ allowEvent: true });
    } else {
      Office.context.mailbox.item.notificationMessages.replaceAsync(
        "subjectWarning",
        {
          type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
          message: buildErrorMessage(subject),
        },
        function () {
          event.completed({ allowEvent: false });
        }
      );
    }
  });
}

function buildErrorMessage(subject) {
  if (!subject) {
    return "Please select a job using the 'Select Job' button in the ribbon before sending.";
  }
  var pattern = /^\d+\s+-\s+.+\s+-\s+.+$/;
  if (!pattern.test(subject)) {
    return "Subject line must start with a job number and job title. Use the 'Select Job' button in the ribbon to set it correctly.";
  }
  return "Subject format incorrect. Required: 8856 - LBS Kendal - Your subject here";
}

Office.actions.associate("validateSubjectOnSend", validateSubjectOnSend);
