const TOTAL_ITEMS_CELL = "I1";
const DATE_COLUMN = 6;
const START_ROW = 2;

/**
 * @OnlyCurrentDoc
 */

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
            body = body + "\n\t- " + item;
        }

        console.log(emailAddress, subject, body);
        MailApp.sendEmail(emailAddress, subject, body);
    }
}

function getTodayItems() {

    // Column offset from column F (with alert date)
    const COLUMN_OFFSET_ITEM_NAME = -5;
    const COLUMN_OFFSET_DATE_MAIL = -3;
    const COLUMN_OFFSET_ITEM_DUE = -2;
    const COLUMN_OFFSET_ITEM_ADVANCE = -1;

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const numRows = sheet.getRange(TOTAL_ITEMS_CELL).getValue();
    const data = sheet.getRange(START_ROW, DATE_COLUMN, numRows, 1).getValues();

    const today = new Date();
    today.setHours(0, 0, 0, 0);

    const items = {};

    for (let i = 0; i < data.length; i++) {

        const mail = sheet.getRange(START_ROW, DATE_COLUMN)
            .offset(i, COLUMN_OFFSET_DATE_MAIL).getValue();

        const item_name = sheet.getRange(START_ROW, DATE_COLUMN)
            .offset(i, COLUMN_OFFSET_ITEM_NAME).getValue();

        const item_due_full = sheet.getRange(START_ROW, DATE_COLUMN)
            .offset(i, COLUMN_OFFSET_ITEM_DUE).getValue();

        const item_advance = sheet.getRange(START_ROW, DATE_COLUMN)
            .offset(i, COLUMN_OFFSET_ITEM_ADVANCE).getValue();

        const item_due_date = new Date(item_due_full);
        item_due_date.setHours(0, 0, 0, 0);

        const alert_date = new Date(item_due_date);
        alert_date.setDate(alert_date.getDate() - item_advance);
        alert_date.setHours(0, 0, 0, 0);

        if (alert_date.getTime() === today.getTime()) {

            const item_due = Utilities.formatDate(item_due_date, "GMT+2", 'E dd/MM/yyyy');

            const item = item_name + " [" + item_advance + " days remaining (due on " + item_due + ")]";

            if (items[mail]) {
                items[mail].push(item);
            } else {
                items[mail] = [item];
            }
        }
    }

    return items;
}