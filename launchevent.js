/* Alerte créneau passé : bandeau pendant la saisie et confirmation avant envoi aux invités. */
var KEY = "creneauPasse";
var TOLERANCE_MS = 60 * 1000;
var TIMEOUT_MS = 3000;
var MESSAGE = "Attention : ce créneau est déjà passé. Vérifie la date et l'heure.";

function getValue(field) {
return new Promise(function (resolve) {
if (!field || !field.getAsync) return resolve(null);
var timer = setTimeout(function () { resolve(null); }, TIMEOUT_MS);
field.getAsync(function (r) {
clearTimeout(timer);
resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : null);
});
});
}

function isPast() {
var item = Office.context.mailbox.item;
return Promise.all([getValue(item.start), getValue(item.end)]).then(function (v) {
if (!v[0]) return false;
var start = new Date(v[0]);
var end = v[1] ? new Date(v[1]) : start;
// Événement d'une journée ou plus : alerte seulement s'il est terminé.
var ref = end - start >= 23 * 3600 * 1000 ? end : start;
return ref.getTime() < Date.now() - TOLERANCE_MS;
});
}

function checkSlot(event) {
var done = function () { event.completed(); };
isPast().then(function (past) {
var messages = Office.context.mailbox.item.notificationMessages;
if (past) {
messages.replaceAsync(KEY, {
type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
message: MESSAGE
}, done);
} else {
messages.removeAsync(KEY, done);
}
}).catch(done);
}

function checkBeforeSend(event) {
isPast().then(function (past) {
event.completed(past ? { allowEvent: false, errorMessage: MESSAGE } : { allowEvent: true });
}).catch(function () {
event.completed({ allowEvent: true });
});
}

Office.onReady();
Office.actions.associate("checkSlot", checkSlot);
Office.actions.associate("checkBeforeSend", checkBeforeSend);
