export function notifyInfo(message) {
    safeNotify("info", {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        icon: "icon-16",
        message: message,
        persistent: false
    });
}

export function notifyError(message) {
    safeNotify("error", {
        type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
        icon: "icon-16",
        message: message,
        persistent: false
    });
}

export function clearNotification(key) {
    try {
        Office.context.mailbox.item?.notificationMessages.removeAsync(key, ()=>{});
    } catch (_) {}
}

// IMPORTANT FIX HERE
function safeNotify(key, details) {
    try {
        if (!Office?.context?.mailbox?.item) {
            console.warn("Notifications unavailable in this context.");
            return;
        }

        Office.context.mailbox.item.notificationMessages.addAsync(key, details);
    } catch (err) {
        console.warn("Notification failed silently:", err);
    }
}
