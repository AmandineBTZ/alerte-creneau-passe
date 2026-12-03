/* Alerte créneau passé : bandeau si le rendez-vous en cours de saisie commence avant maintenant. */
var KEY = "creneauPasse";
var TOLERANCE_MS = 60 * 1000;

function getValue(field) {
return new Promise(function (resolve) {
if (!field || !field.getAsync) return resolve(null);
field.getAsync(function (r) {
resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : null);
});
});
}

function checkSlot(event) {
var item = Office.context.mailbox.item;
var done = function () { event.completed(); };

Promise.all([getValue(item.start), getValue(item.end), getValue(item.isAllDayEvent)])
.then(function (v) {
// Journée entière : alerte seulement si la journée est terminée.
var ref = v[2] ? v[1] : v[0];
if (!ref) return done();

if (new Date(ref).getTime() < Date.now() - TOLERANCE_MS) {
item.notificationMessages.replaceAsync(KEY, {
type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
message: "Attention : ce créneau est déjà passé. Vérifie la date et l'heure."
}, done);
} else {
item.notificationMessages.removeAsync(KEY, done);
}
})
.catch(done);
}

Office.onReady();
Office.actions.associate("checkSlot", checkSlot);
