const TOTAL_ITEMS_CELL = "I1";
const DATE_COLUMN = 6;
const START_ROW = 2;

/**
 * @OnlyCurrentDoc
 */

function createMenu() {
    const menu = SpreadsheetApp.getUi().createMenu("⚙️ Admin Settings");
    menu.addItem("Update My Triggers", "updateMyTriggers");
    menu.addToUi();
}

function onOpen(e) {
    createMenu();
}

/* --------------------------------------------------------- */
/* --------------- TRIGGER MANAGEMENT ---------------------- */

function updateMyTriggers() {
    deleteMyTriggers();
    createMyTriggers();
}

function createMyTriggers() {
    const uniqueDates = getUniqueDates();
    uniqueDates.forEach(addTrigger);

    console.log(uniqueDates.length + " triggers added.");
}

function getUniqueDates() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const numRows = sheet.getRange(TOTAL_ITEMS_CELL).getValue();

    let fullDates = sheet.getRange(START_ROW, DATE_COLUMN, numRows, 1).getValues();
    fullDates = fullDates.map(x => new Date(x[0]).setHours(2, 0, 0, 0));

    const uniqueDates = Array.from(new Set(fullDates)).sort();
    return uniqueDates.map(x => new Date(x));
}

function addTrigger(triggerDay) {
    ScriptApp.newTrigger("notifyViaMail")
        .timeBased()
        .at(triggerDay)
        .create();

    console.log("Added trigger: " + new Date(triggerDay).toString());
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
        const rowDate = new Date(data[i]);

        if (rowDate.getTime() === today.getTime()) {

            const mail = sheet.getRange(START_ROW, DATE_COLUMN)
                .offset(i, COLUMN_OFFSET_DATE_MAIL).getValue();

            const item_name = sheet.getRange(START_ROW, DATE_COLUMN)
                .offset(i, COLUMN_OFFSET_ITEM_NAME).getValue();

            const item_due_full = sheet.getRange(START_ROW, DATE_COLUMN)
                .offset(i, COLUMN_OFFSET_ITEM_DUE).getValue();

            const item_advance = sheet.getRange(START_ROW, DATE_COLUMN)
                .offset(i, COLUMN_OFFSET_ITEM_ADVANCE).getValue();

            const item_due_date = new Date(item_due_full);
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