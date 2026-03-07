/**
 * @OnlyCurrentDoc
 */

const SHEET_NAME = "Reminders";
const START_ROW = 2;
const COL_ITEM_NAME = 1;
const COL_ADVANCE = 5;

function createMenu() {
    const menu = SpreadsheetApp.getUi().createMenu("⚙️ Admin Settings");
    menu.addItem("Update My Trigger", "updateMyTrigger");
    menu.addToUi();
}

function onOpen(e) {
    createMenu();
}

/* --------------------------------------------------------- */
/* --------------- TRIGGER MANAGEMENT ---------------------- */

function updateMyTrigger() {
    deleteMyTriggers();
    createMyTrigger();
}

function createMyTrigger() {
    ScriptApp.newTrigger("notifyViaMail")
        .timeBased()
        .everyDays(1)
        .atHour(2)
        .create();

    console.log("Daily trigger created.");
}

function deleteMyTriggers() {
    const triggers = getProjectTriggersByName("notifyViaMail");

    for (let i = 0; i < triggers.length; i++) {
        ScriptApp.deleteTrigger(triggers[i]);
    }

    console.log(triggers.length + " triggers deleted.");
}

function getProjectTriggersByName(name) {
    return ScriptApp.getProjectTriggers().filter(
        function (s) { return s.getHandlerFunction() === name; }
    );
}

/* --------------------------------------------------------- */
/* --------------- MAIL MANAGEMENT ------------------------- */

function notifyViaMail() {
    // https://developers.google.com/apps-script/articles/sending_emails
    const subject = "Dates Reminder notification";
    const items = getTodayItems();

    for (const emailAddress of Object.keys(items)) {
        let body = "Remember to update the following items:";

        for (const item of items[emailAddress]) {
            body += "\n\t- " + item;
        }

        console.log(emailAddress, subject, body);
        MailApp.sendEmail(emailAddress, subject, body);
    }
}

function getTodayItems() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) {
        console.error(`Sheet "${SHEET_NAME}" not found`);
        return {};
    }

    // Compute number of rows dynamically
    const numRows = sheet.getLastRow() - START_ROW + 1;
    if (numRows <= 0) return {};

    const numCols = COL_ADVANCE;

    const data = sheet.getRange(START_ROW, COL_ITEM_NAME, numRows, numCols).getValues();

    const items = {};
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    const timeZone = Session.getScriptTimeZone();

    for (let i = 0; i < data.length; i++) {
        const row = data[i];
        const [itemName, , email, dueDays, advance] = row;

        // Skip incomplete rows
        if (!itemName || !email || !dueDays || !advance) continue;

        const dueDate = new Date(dueDays);
        dueDate.setHours(0, 0, 0, 0);

        // Compute alert date dynamically
        const alertDate = new Date(dueDate);
        alertDate.setDate(alertDate.getDate() - advance);
        alertDate.setHours(0, 0, 0, 0);

        if (alertDate.getTime() === today.getTime()) {
            const dueFormatted = Utilities.formatDate(dueDate, timeZone, 'E dd/MM/yyyy');
            const itemText = `${itemName} [${advance} days remaining, due on ${dueFormatted}]`;

            if (!items[email]) items[email] = [];
            items[email].push(itemText);
        }
    }

    return items;
}
