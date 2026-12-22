"use strict";
//deployed 
var verboseLog = false;
function onOpen() {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('🌱 DeskGen') //🖋️✒️🪺🌱🦆🐣🌻⚡✨
        .addItem('↺ Redo schedule for current date', 'buildDeskScheduleRedo')
        .addItem('→ New schedule for following date', 'buildDeskScheduleTomorrow')
        .addItem('＋ New schedule for other date...', 'buildDeskScheduleInputDate')
        .addItem('⛭ Settings', 'openSettings')
        .addItem('⧖ Open archive', 'openArchive')
        .addToUi();
    if (Session.getActiveUser().getEmail() === "candroski@omahalibrary.org") {
        let menu = ui.createMenu('🪛 DeskGen Admin')
            .addItem('archive past schedules', 'archivePastSchedules')
            .addItem('Schedule info', 'scheduleInfoSidebar')
            .addSeparator();
        let subMenu = ui.createMenu("Load branch settings + template...");
        for (const [key, value] of Object.entries(LoadBranchFuncs)) {
            subMenu.addItem(key.replace("Load", ""), "LoadBranchFuncs." + key);
        }
        menu.addSubMenu(subMenu).addToUi();
    }
}
function LoadBranch(url) {
    const ui = SpreadsheetApp.getUi();
    const currentSpreadsheet = SpreadsheetApp.getActive();
    if (!currentSpreadsheet.getName().includes("Universal Testing")) {
        ui.alert(`the spreadsheet open doesn't have a name including "Universal Testing" -- cancel if you're copying settings to the wrong spreadsheet!`);
    }
    //get sheet, then settings, then template
    const branchSpreadSheet = SpreadsheetApp.openByUrl(url);
    if (!branchSpreadSheet) {
        ui.alert(`branch sheet not found at ${url}`);
        return;
    }
    const branchSettingsSheet = branchSpreadSheet.getSheetByName("SETTINGS");
    const branchSettings = branchSettingsSheet?.getRange("A1").getValue();
    const branchTemplateSheet = branchSpreadSheet.getSheetByName('TEMPLATE');
    if (!branchTemplateSheet) {
        ui.alert(`branch template not found ${branchSpreadSheet.getName()}`);
        return;
    }
    if (!branchSettings) {
        ui.alert(`branch settings not found in A1 cell of sheet ${branchSpreadSheet.getName()}, ${branchSettingsSheet?.getName()}`);
        return;
    }
    //delete backup template
    let templateSheet = currentSpreadsheet.getSheetByName("TEMPLATE");
    let templateBackupSheet = currentSpreadsheet.getSheetByName("TEMPLATE BACKUP");
    if (templateSheet && templateBackupSheet)
        currentSpreadsheet.deleteSheet(templateBackupSheet);
    //rename current template as backup template
    templateSheet?.setName("TEMPLATE BACKUP");
    //copy branch template to testing sheet
    branchTemplateSheet.copyTo(currentSpreadsheet).setName("TEMPLATE");
    //move current settings to backup A2 cell
    const settingsSheet = currentSpreadsheet.getSheetByName("SETTINGS");
    const settings = settingsSheet?.getRange("A1").getValue();
    if (!settingsSheet || !settings) {
        ui.alert(`settings not found in A1 cell of sheet "SETTINGS"`);
        return;
    }
    settingsSheet.getRange("A2").setValue(settings); //backup current settings in A2
    //load settings into A1 cell
    settingsSheet.getRange("A1").setValue(branchSettings);
    currentSpreadsheet.getSheetByName("SETTINGS")?.activate();
    currentSpreadsheet.moveActiveSheet(currentSpreadsheet.getNumSheets());
    currentSpreadsheet.getSheetByName("TEMPLATE BACKUP")?.activate();
    currentSpreadsheet.moveActiveSheet(currentSpreadsheet.getNumSheets());
    currentSpreadsheet.getSheetByName("TEMPLATE")?.activate();
    currentSpreadsheet.moveActiveSheet(currentSpreadsheet.getNumSheets() - 1);
}
const LoadBranchFuncs = {
    LoadAbrahams() { LoadBranch("https://docs.google.com/spreadsheets/d/1iNFRjgRzrtqvVgO5TTzg3BTnxdGWvwTgy2-t-r4uSbI/edit"); },
    LoadAVS() { LoadBranch("https://docs.google.com/spreadsheets/d/1ePFVCSPyz8Dx4LdeGebZvaJNcKYE7IksxFnpsJI-Yvk/edit"); },
    LoadBenson() { LoadBranch("https://docs.google.com/spreadsheets/d/1WuowjKo7LryEtgUnn9LY7j0wJqWFG38m0KPAwwoGUAA/edit"); },
    LoadCentral() { LoadBranch("https://docs.google.com/spreadsheets/d/1ezUHTMq_x5CtEpwZfRZlfjgofgAKAgiVIHyvucRvj5c/edit"); },
    LoadDowntown() { LoadBranch("https://docs.google.com/spreadsheets/d/1sjLNWBemeO5VFSiQWZ1iguqHQdmPFVyfKR7xOti2X7A/edit"); },
    LoadElkhorn() { LoadBranch("https://docs.google.com/spreadsheets/d/1NmB1WY2pBlzwJFAIbv8gAPapSZyYJm235qgkZbygJ7Q/edit"); },
    LoadFlorence() { LoadBranch("https://docs.google.com/spreadsheets/d/1wvgUnQsFajm5WvX-2ueueBJcKg-1fd87LNmaBYdw1-c/edit"); },
    LoadMillard() { LoadBranch("https://docs.google.com/spreadsheets/d/184g1gC9YW3pUFjQ8w59FBXTS7xK9eyrKvKMl8hlyqoE/edit"); },
    LoadSaddlebrook() { LoadBranch("https://docs.google.com/spreadsheets/d/1HdAbWWYf1u-VvSe2ZekY9XAEu_h_H6Dr2zDfGj-GYeg/edit"); },
    LoadSouth() { LoadBranch("https://docs.google.com/spreadsheets/d/1J3T-7LlPUinJFZRdibiT8rz_qmSYMHGtI3AK3GoVqE4/edit"); },
    LoadSwanson() { LoadBranch("https://docs.google.com/spreadsheets/d/1vwEBeYOa_HLm_m4zNnRP1dpP8iNEyfPRUgi6HriAG70/edit"); },
    LoadWashington() { LoadBranch("https://docs.google.com/spreadsheets/d/1vYAU79fMrplX9Ot-xg9TJB7VAzI9q36SZvsuSlkhZzc/edit"); },
};
// function scheduleInfoSidebar(){
//   let displayCells: DisplayCells = new DisplayCells(SpreadsheetApp.getActiveSpreadsheet().getActiveSheet())
//   // displayCells.getByName('scheduleInfo').getValue()
//   const html = HtmlService.createHtmlOutput(`<b>wowee!</b> its html\n\n${displayCells.getByName('scheduleInfo').getValue()}`).setTitle('Schedule Info')
//   SpreadsheetApp.getUi().showSidebar(html)
// }
function openArchive() {
    let settings = new Settings(new Date());
    if (!settings.archiveSheetURL) {
        console.log(`No archive set!\n\nGo to the SETTINGS sheet and change "archiveSheetURL" to the URL of a spreadsheet you'd like old schedules to be archived in.`);
    }
    else {
        showAnchor("Schedule archive", "Click here to open archive:", "Desk schedule archive", settings.archiveSheetURL);
    }
}
function unhideAllArchivedSheets() {
    let settings = new Settings(new Date());
    if (!settings.archiveSheetURL) {
        console.error("no archive sheet defined in settings, skipping archiving");
        return;
    }
    let archiveSpreadsheet = SpreadsheetApp.openByUrl(settings.archiveSheetURL);
    archiveSpreadsheet.getSheets().forEach(sh => sh.showSheet());
}
function archivePastSchedules() {
    let count = 7;
    //get first sheet by index. check date, if today/future stop. otherwise, check if it exists in archive, if so stop and warn. if not, copy to archive spreadsheet. then check if it exists in archive spreadsheet, if so delete. repeat x nums of times or until reaching today/future date.
    let settings = new Settings(new Date());
    if (!settings.archiveSheetURL) {
        console.error("no archive sheet defined in settings, skipping archiving");
        return;
    }
    let sourceSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let archiveSpreadsheet = SpreadsheetApp.openByUrl(settings.archiveSheetURL);
    let sourceSheetList = sourceSpreadsheet.getSheets();
    let todayStart = new Date();
    todayStart.setHours(0, 0, 0, 0);
    for (let i = 0; i < count; i++) {
        let scheduleSheetDate = getScheduleSheetDate(sourceSheetList[i]);
        if (scheduleSheetDate == undefined) {
            console.error(`can't get date from sheet ${+sourceSheetList[i].getName()}. result: ${scheduleSheetDate}`);
            return;
        }
        if (!sourceSheetList[i].getRange('A1').getValue()) {
            console.error("no value in A1 of " + sourceSheetList[i].getName());
            return;
        }
        if (sourceSheetList.length < 3 || scheduleSheetDate.getTime() >= todayStart.getTime()) {
            console.log("up to the present, no sheets left to archive (or less than three sheets in spreadsheet)");
            return;
        }
        let archivedSheetMatchingDate = archiveSpreadsheet.getSheetByName(sheetNameFromDate(scheduleSheetDate, true));
        if (archivedSheetMatchingDate) {
            console.log(archivedSheetMatchingDate.getName() + " sheet in archive matches date of " + sourceSheetList[i].getName() + ", deleting");
            sourceSpreadsheet.deleteSheet(sourceSheetList[i]);
        }
        else {
            sourceSheetList[i].copyTo(archiveSpreadsheet).setName(sheetNameFromDate(scheduleSheetDate, true)); //.hideSheet()
            sourceSheetList[i].hideSheet();
            console.log("no name+date match for past sheet " + sourceSheetList[i].getName() + " in archive, copying sheet to archive. Will delete next interval.");
        }
    }
}
function getScheduleSheetDate(schedSheet, addMissingYear = false) {
    let name = schedSheet.getName();
    let dateNumberArr = name.split('.').map(substr => substr.replace(/\D/g, ''));
    let monthStr = dateNumberArr[0];
    let dayStr = dateNumberArr[1];
    let yearStr = dateNumberArr[2];
    if (isNumeric(monthStr) && isNumeric(dayStr)) {
        let month = parseInt(monthStr);
        let day = parseInt(dayStr);
        let year;
        if (!isNumeric(yearStr)) { //if year is missing from sheet name, get from cell
            let a1Date = schedSheet.getRange('A1').getValue();
            year = a1Date.getFullYear();
        }
        else
            year = parseInt(yearStr);
        let date = new Date(year, month - 1, day, 0, 0, 0, 0);
        if (addMissingYear)
            schedSheet.setName(sheetNameFromDate(date, true));
        return date;
    }
    else {
        console.log("can't read date from sheet name...", schedSheet.getName());
        return undefined;
    }
}
function buildDeskScheduleRedo() {
    var dateCell = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getRange('A1').getValue();
    if (isNaN(Date.parse(dateCell))) {
        SpreadsheetApp.getUi().alert("No date found in top-left of sheet, please enter date in mm/dd/yyyy format", SpreadsheetApp.getUi().ButtonSet.OK);
        return;
    }
    else {
        buildDeskSchedule(new Date(dateCell.getFullYear(), dateCell.getMonth(), dateCell.getDate(), 0, 0, 0, 0));
    }
}
function buildDeskScheduleTomorrow() {
    var dateCell = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getRange('A1').getValue();
    if (isNaN(Date.parse(dateCell))) {
        SpreadsheetApp.getUi().alert("No date found in top-left of sheet, please enter date in mm/dd/yyyy format", SpreadsheetApp.getUi().ButtonSet.OK);
        return;
    }
    else {
        let newDate = new Date(dateCell.getFullYear(), dateCell.getMonth(), dateCell.getDate(), 0, 0, 0, 0);
        newDate.setDate(dateCell.getDate() + 1);
        buildDeskSchedule(newDate);
    }
}
function openSettings() {
    var htmlTemplate = HtmlService.createTemplateFromFile("settings.html");
    // htmlTemplate.settings = getSettingsJSON() 
    var htmlOutput = htmlTemplate.evaluate().setWidth(1000).setHeight(1000);
    SpreadsheetApp.getUi().showModelessDialog(htmlOutput, "Settings");
}
function getSettingsJSON() {
    if (!SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SETTINGS")) {
        SpreadsheetApp.getUi().alert("No SETTINGS sheet found.");
        return null;
    }
    let settings = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SETTINGS")?.getRange("A1").getValue();
    if (!settings || settings == "") {
        SpreadsheetApp.getUi().alert("No settings data found in A1 cell of SETTINGS sheet.");
        return null;
    }
    return settings;
}
function saveSettings(json) {
    let settingsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SETTINGS");
    if (!settingsSheet) {
        console.error("Unable to find settings sheet while attempting to save settings. Settings have not been saved.");
        SpreadsheetApp.getUi().alert("Unable to find settings sheet while attempting to save settings. Settings have not been saved.");
        return;
    }
    settingsSheet.getRange('A1').setValue(json);
}
function buildDeskScheduleInputDate() {
    var dateInputWindow = HtmlService.createHtmlOutput(`
    <html>
      <head>
        <base target="_top">
        <script>
        function sendDate() {
          google.script.run.buildDeskScheduleFromDateString(document.getElementById('input-date').value)
          setTimeout(google.script.host.close, 5000)
          document.getElementById('button').value="Loading..."
          document.getElementById('button').disable="true"
          }
          function initValue(){
            document.getElementById('input-date').valueAsDate = new Date()
          }
        </script>
      </head>
      <body style="text-align: center" onload="initValue()">
      <br>
      <input type="date" id="input-date" style="font-size: 1.2em; padding: 5px; text-align: center"/>
      <br>
      <input type="button" id="button" class="button" value="generate schedule" style="font-size: 1em; padding: 4px; margin: 12px 0px;"
      onclick="sendDate()">
      </body>
    </html>
    `).setWidth(320).setHeight(128);
    SpreadsheetApp.getUi().showModelessDialog(dateInputWindow, "Input date for new schedule");
}
function buildDeskScheduleFromDateString(dateString) {
    let date;
    if (typeof dateString == "string")
        date = new Date(dateString.replaceAll('-', '/'));
    else
        date = dateString;
    buildDeskSchedule(date);
}
function buildDeskSchedule(deskSchedDate) {
    performanceLog("start");
    var settings = new Settings(deskSchedDate);
    performanceLog("load settings");
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var deskSheet = ss.getActiveSheet();
    const ui = SpreadsheetApp.getUi();
    const templateSheet = ss.getSheetByName('TEMPLATE');
    if (templateSheet == null) {
        ui.alert("No TEMPLATE sheet found.");
        return;
    }
    deskSheet = ss.getActiveSheet();
    var newSheetName = sheetNameFromDate(deskSchedDate);
    log(`setting up sheet:${deskSchedDate}, ${newSheetName}, ${ /*ss.getSheetByName(newSheetName)*/'removed lookup for perf'}`);
    let existingSheet = ss.getSheetByName(newSheetName);
    //if sheet exists but is not the active sheet, open it
    if (existingSheet !== null && ss.getActiveSheet().getName() !== newSheetName) {
        let result = ui.alert("A sheet for " + newSheetName + " already exists.", "Open this sheet?", ui.ButtonSet.YES_NO);
        if (result == ui.Button.YES) {
            existingSheet.activate();
        }
        return;
    }
    else {
        //if sheet already exists and is open, save index...
        let sheetIndex = undefined;
        if (existingSheet !== null && ss.getActiveSheet().getName() == newSheetName) {
            sheetIndex = ss.getActiveSheet().getIndex();
        }
        //...if previous loading sheet exists, use that, otherwise make a new one from template
        let existingLoadingSheet = ss.getSheetByName("loading...");
        deskSheet = existingLoadingSheet !== null ? existingLoadingSheet : ss.insertSheet("loading...", { template: templateSheet });
        deskSheet.activate();
        //move to previous spot, if saved
        if (sheetIndex !== undefined)
            ss.moveActiveSheet(sheetIndex);
        //...and delete old sheet if it exists
        if (existingSheet !== null)
            ss.deleteSheet(existingSheet);
        deskSheet.setName(newSheetName);
    }
    let displayCells = new DisplayCells(deskSheet);
    displayCells.getByName('date')?.setValue(deskSchedDate.toDateString());
    displayCells.getByName('date')?.protect().setWarningOnly(true);
    log('deskSchedDate: ' + deskSchedDate);
    performanceLog("sheet setup");
    var token = null; //token doesn't seem to be required for anything we're doing with WIW API
    const wiwData = getWiwData(token, deskSchedDate, settings);
    performanceLog("load WIW data");
    if (!wiwData) {
        console.error("Unable to load WIW data");
        ui.alert("Unable to load WIW data");
        return;
    }
    let deskSchedDateEnd = new Date(deskSchedDate.getTime() + 86399000);
    const gCal = CalendarApp.getCalendarById(settings.googleCalendarID);
    if (gCal === null) {
        const cid = Utilities.base64Encode(`${settings.googleCalendarID}`).replaceAll('=', '');
        const calUrl = `https://calendar.google.com/calendar/u/0?cid=${cid}`;
        showAnchor("Not subscribed to branch calendar", "You are not subscribed to the branch calender. Subscribe to this calendar, then try again:", "Branch calendar", calUrl);
        return;
    }
    const gCalEvents = gCal.getEvents(deskSchedDate, deskSchedDateEnd);
    log(`Loaded events from google calendar: ${gCal.getName()}`);
    //MUST BE SUBSCRIBED TO CAL - add check if user is subscribed, if they're not, notify them that you're subscribing them to it, give option to unsubscribe after
    performanceLog("load gCal events");
    var deskSchedule = new DeskSchedule(deskSchedDate, wiwData, gCalEvents, settings, deskSheet, displayCells);
    performanceLog("initialize DeskSchedule");
    let openTime = deskSchedule.settings.openTime(deskSchedule.date);
    let closeTime = deskSchedule.settings.closeTime(deskSchedule.date);
    //init timeline
    deskSchedule.timelineInit();
    performanceLog("timeline init");
    deskSchedule.timelineAddAvailabilityAndEvents();
    performanceLog("timeline add availability and events");
    //central only
    if (settings.locationID == 5786790) {
        deskSchedule.timelineAddStations(deskSchedule.stations.filter(station => station.name == "HOP" /*|| station.name==deskSchedule.defaultStations.available.name*/), deskSchedule.shifts, false, false);
        performanceLog("timeline add HOP");
        //initial floor balance
        let dayLength = (closeTime.getTime() - openTime.getTime()) / 3600000;
        let midDay = new Date(closeTime.getTime() / 2 + openTime.getTime() / 2);
        midDay.setMinutes(0, 0, 0);
        if (dayLength > 8) {
            deskSchedule.timelineBalanceFloors(openTime, midDay, false);
            deskSchedule.timelineBalanceFloors(midDay, closeTime, false);
            // deskSchedule.timelineBalanceFloors(openTime, closeTime, false)
            performanceLog("timeline balance floors");
            deskSchedule.logDeskData('after init floor balance at close');
        }
        else
            deskSchedule.timelineBalanceFloors(openTime, closeTime, false);
        performanceLog("timeline balance floors");
        deskSchedule.logDeskData('after init floor balance at open');
        deskSchedule.timelineBreakUpASRS();
        deskSchedule.logDeskData('after first passing breaking up ft asrs');
    }
    deskSchedule.timelineAddStations(deskSchedule.stations.filter(station => station.name != "HOP"), deskSchedule.shifts);
    performanceLog("timeline add stations");
    deskSchedule.timelineAssignPics();
    performanceLog("timeline assign PICs");
    //replace undefined with available
    deskSchedule.shifts.forEach(shift => {
        shift.stationTimeline = shift.stationTimeline.map(station => station.name == deskSchedule.defaultStations.undefined.name ?
            deskSchedule.defaultStations.available : station);
    });
    //display timeline
    deskSchedule.displayTimeline();
    performanceLog("display timeline");
    //other displays
    deskSchedule.displayEvents(displayCells, gCalEvents, deskSchedule.annotationsString);
    performanceLog("display events");
    deskSchedule.displayPicTimeline(displayCells);
    performanceLog("display PIC Timeline");
    deskSchedule.displayStationKey(displayCells);
    performanceLog("display station key");
    deskSchedule.displayDuties(displayCells);
    performanceLog("display duties");
    //cleanup - clear template notes used for displayCells
    deskSheet.getDataRange().clearNote();
    performanceLog("clear notes");
    // ui.alert(JSON.stringify(deskSchedule, circularReplacer()))
    deskSchedule.popupDeskDataLog();
    // ui.alert(performanceLogOutput + "\nTotal: " + performanceLogOutput.split('\n').map(e=>Number.isNaN(parseFloat(e.split(' ')[0])) ? 0 : parseFloat(e.split(' ')[0])).reduce((prev,curr)=>prev+curr).toFixed(3)+" sec")
}
class DeskSchedule {
    constructor(date, wiwData, gCalEvents, settings, deskSheet, displayCells) {
        this.settings = settings;
        this.deskSheet = deskSheet;
        this.displayCells = displayCells;
        this.date = date;
        this.dayStartTime = new Date(this.date);
        this.dayStartTime.setHours(8, 30);
        this.dayEndTime = new Date(this.date);
        this.dayEndTime.setHours(20);
        this.shifts = [];
        this.eventsErrorLog = [];
        this.logDeskDataRecord = [];
        if (this.settings.locationID == 5786790) {
            this.floors = [
                {
                    index: 1,
                    reassignStaffPriority: 3,
                    name: "Genealogy",
                    preferredTag: "Genealogy",
                    minimumStaff: 1,
                    preferredStaff: 2, //move back up to 3 after first couple weeks?
                    overstaffMin: 0,
                    overstaffCounts: [],
                    lowTimes: [],
                    // color: "#afb5f5"
                },
                {
                    index: 2,
                    reassignStaffPriority: 2,
                    name: "2nd Floor",
                    preferredTag: "Service Desk",
                    minimumStaff: 3,
                    preferredStaff: 4,
                    overstaffMin: 0,
                    overstaffCounts: [],
                    lowTimes: [],
                    // color: "#f6cf9b"
                },
                {
                    index: 3,
                    reassignStaffPriority: 1,
                    name: "1st Floor",
                    preferredTag: "Service Desk",
                    minimumStaff: 3,
                    preferredStaff: 4,
                    overstaffMin: 0,
                    overstaffCounts: [],
                    lowTimes: [],
                    // color: "#aae5a6"
                },
                {
                    index: 4,
                    reassignStaffPriority: 4,
                    name: "ASRS",
                    preferredTag: null,
                    minimumStaff: 1,
                    preferredStaff: 2,
                    overstaffMin: 0,
                    overstaffCounts: [],
                    lowTimes: [],
                    // color: "#be95d7"
                },
            ];
        }
        else
            this.floors = [
                {
                    index: 0,
                    reassignStaffPriority: 0,
                    name: "null",
                    preferredTag: null,
                    minimumStaff: 0,
                    preferredStaff: 0,
                    overstaffMin: 0,
                    overstaffCounts: [],
                    lowTimes: [],
                    // color: "#fff"
                }
            ];
        this.allOplNames = wiwData.users.map(user => user.first_name + ' ' + user.last_name);
        this.settings.stations.forEach(s => {
            s.duration = !s.duration || Number.isNaN(s.duration) ? 2 : s.duration;
        });
        this.defaultStations = {
            undefined: new Station(0, "#cccccc", "undefined"),
            // undefined: new Station(0, "#222222", "undefined"),
            // undefined: new Station(0, "#ffffff", "undefined"),
            programMeeting: new Station(4, "#ffd966", "Program/Meeting"),
            available: new Station(2, "#ffffff", "Available", 99),
            training: new Station(5, "#d7bda8", "In Training", 99),
            off: new Station(1, "#666666", "Off"),
            mealBreak: new Station(3, "#e69138", "Meal/Break"),
            offFloorStation: new Station(6, "#403d6b", "Covering Other Floor")
        };
        this.stations = [];
        settings.stations.forEach(station => {
            this.stations.push(new Station(-1, station.color, station.name, station.numOfStaff, station.floor, station.positionPriority, station.duration, station.hourLimit, station.hourLimitType, station.assignDuring, station.limitXHours, station.limitYHours, station.limitToStartTime ? station.limitToStartTime.HHMM24toDate(this.date) : null, station.limitToEndTime ? station.limitToEndTime.HHMM24toDate(this.date) : null, station.days, station.requiredTags ? station.requiredTags.split(',').map(e => e.trim()) : [], station.preferredTags ? station.preferredTags.split(',').map(e => e.trim()) : []));
        });
        //add required stations if they don't already exist
        for (const property in this.defaultStations) {
            let requiredStation = this.defaultStations[property];
            let existingStation = this.stations.find(station => station.name == requiredStation.name);
            if (!existingStation)
                this.stations.push(requiredStation);
            else
                existingStation.id = requiredStation.id; //give the first occurance of a station loaded from settings which matches a required station that required station's id - so ids of required stations will always be the present and consistent
        }
        this.stations.forEach(station => station.id === -1 ? station.id = NewUID(this.stations) : station.id);
        //save WIW announcements/closures for display in Happening Today. does not include events with times, those should be gcal events.
        this.annotationsString = wiwData.annotations
            .filter(a => {
            // log("a.all_locations: ", a.all_locations, " a.locations: ", a.locations, " location_id:", location_id)
            if (a.all_locations == true)
                return true;
            else
                return a.locations.some(l => l.id == settings.locationID);
        })
            .reduce((acc, cur) => acc + (cur.business_closed ? 'Closed: ' : '') + cur.title + (cur.message.length > 1 ? ' - ' + cur.message : '') + '\n', '');
        this.positionHierarchy = [
            { "id": 11534158, "name": "Branch Manager", "group": "Reference", "offDeskRatio": 30 / 40, "picDurationMax": 3, "abbreviation": "BM🌕" },
            { "id": 11534159, "name": "Assistant Branch Manager", "group": "Reference", "offDeskRatio": 20 / 40, "picDurationMax": 3, "abbreviation": "AM🌕" },
            { "id": 11534161, "name": "Library Specialist", "group": "Reference", "offDeskRatio": 10 / 40, "picDurationMax": 2, "abbreviation": "SP🌗" },
            { "id": 11566533, "name": "Part-Time Library Specialist", "group": "Reference", "offDeskRatio": 4 / 20, "picDurationMax": 2, "abbreviation": "SP🌕" },
            { "id": 11534164, "name": "Associate Library Specialist", "group": "Reference", "offDeskRatio": 5 / 40, "picDurationMax": 2, "abbreviation": "AS🌕" },
            { "id": 11656177, "name": "Part-Time Associate Library Specialist", "group": "Reference", "offDeskRatio": 2 / 20, "picDurationMax": 2, "abbreviation": "AS🌗" },
            { "id": 11534162, "name": "Senior Clerk", "group": "Clerk", "offDeskRatio": 5 / 40, "picDurationMax": 0, "abbreviation": "CL🌕" },
            { "id": 11534163, "name": "Clerk II", "group": "Clerk", "offDeskRatio": 5 / 40, "picDurationMax": 0, "abbreviation": "C2🌕" },
            { "id": 11762122, "name": "Part-Time Clerk II", "group": "Clerk", "offDeskRatio": 2 / 20, "picDurationMax": 0, "abbreviation": "C2🌗" },
            { "id": 11534165, "name": "Part-Time Library Aide", "group": "Aide", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "AD🌗" },
            { "id": 11810398, "name": "Part-Time Applications Analyst", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810399, "name": "Librarian II", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810400, "name": "Librarian I", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810401, "name": "Marketing and Communications Specialist", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810402, "name": "Library Technology Specialist", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810403, "name": "Library Special Projects Manager", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810404, "name": "Office Supervisor", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810405, "name": "Librarian III", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810406, "name": "Marketing Manager", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810407, "name": "Library Director", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810408, "name": "Graphics Specialist", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810409, "name": "Part-Time Social Media Manager", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810410, "name": "Office Manager", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810411, "name": "Assistant Library Director", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810412, "name": "Social Media Manager", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            { "id": 11810413, "name": "Executive Secretary", "group": "Departments", "offDeskRatio": 0 / 40, "picDurationMax": 0, "abbreviation": "???" },
            //custom, not in WIW, for annotation events
            { "id": 1, "name": "Annotation Event", "group": "utils", "offDeskRatio": 0, "picDurationMax": 0, "abbreviation": "AN📣" },
            { "id": 0, "name": "undefined position", "group": "utils", "offDeskRatio": 0, "picDurationMax": 0, "abbreviation": "UNDEFINED" }
        ];
        this.ui = SpreadsheetApp.getUi();
        wiwData.shifts /*.concat(annotationShifts)*/.forEach(s => {
            let eventsFormatted = [];
            let wiwUserObj = wiwData.users /*.concat(annotationUser)*/.filter(u => u.id == s.user_id)[0];
            let wiwTags = [];
            if (wiwData.tagsUsers.filter(u => u.id == s.user_id)[0] !== undefined) {
                let user = wiwData.tagsUsers.filter(u => u.id == s.user_id)[0];
                if (user.tags !== undefined)
                    user.tags.forEach(ut => {
                        wiwData.tags.forEach(tag => {
                            if (tag.id == ut)
                                wiwTags.push(tag);
                        });
                    });
            }
            if (wiwUserObj != undefined) {
                //get events from gcal
                gCalEvents.forEach(gCalEvent => {
                    let guestEmailList = gCalEvent.getGuestList().map(guest => guest.getEmail().toLowerCase());
                    if (guestEmailList.some(guestEmail => guestEmail.localeCompare(wiwUserObj.email, "en", { sensitivity: "base" }) === 0)) {
                        //if event last all day (gcal without start/end) clamp event start/end to shift start/end
                        let startTime = new Date(gCalEvent.getStartTime().getTime());
                        let endTime = new Date(gCalEvent.getEndTime().getTime());
                        let allDayEvent = Math.abs(endTime.getTime() - startTime.getTime()) / 3600000 > 22 ? true : false;
                        eventsFormatted.push(new ShiftEvent(gCalEvent.getTitle(), startTime, endTime, this.getEventUrl(gCalEvent)));
                    }
                });
                let startTime = new Date(s.start_time);
                let endTime = new Date(s.end_time);
                let idealEarlyMealHour = settings.idealEarlyMealHour.HHMM24toDate(this.date);
                let idealLateMealHour = settings.idealLateMealHour.HHMM24toDate(this.date);
                let idealMealTime = null;
                //if working 8+ hours, assign whichever mealtime is closest to midpoint of shift
                if (endTime.getHours() - startTime.getHours() >= 8) {
                    if (!idealEarlyMealHour || !idealLateMealHour) {
                        console.error(`idealEarlyMealHour ${idealEarlyMealHour} or idealLateMealHour ${idealLateMealHour} are undefined on >= 8hr shift of user ${s.user_id}`);
                    }
                    else {
                        let timeToEarlyMeal = Math.abs((endTime.getTime() + startTime.getTime()) / 2 - idealEarlyMealHour.getTime());
                        let timeToLateMeal = Math.abs((endTime.getTime() + startTime.getTime()) / 2 - idealLateMealHour.getTime());
                        idealMealTime = new Date(timeToEarlyMeal < timeToLateMeal ? idealEarlyMealHour : idealLateMealHour);
                    }
                }
                let tags = wiwTags.map(tagObj => tagObj.name);
                let positionGroup;
                if (settings.groupPicsAtTop && tags.includes('PIC')) {
                    positionGroup = 'PIC';
                }
                else
                    positionGroup = this.positionHierarchy.filter(obj => obj.id == wiwUserObj.positions[0])[0].group || 'unknown position group';
                this.shifts.push(new Shift(this, s.user_id, wiwUserObj.first_name + ' ' + wiwUserObj.last_name, wiwUserObj.email, startTime, endTime, eventsFormatted, idealMealTime, this.getHighestPosition(wiwUserObj.positions)?.id || 0, positionGroup, tags));
            }
        });
        // this.ui.alert(wiwData.users.map(user=>`${user.first_name} ${user.last_name} - ${typeof settings.locationID}, ${user.locations.includes(settings.locationID)}, ${user.locations.map(l=>typeof l).join(',')}, ${typeof user.id}, ${typeof user.role}`).join('\n'))
        wiwData.users /*.concat(annotationUser)*/.forEach(u => {
            if (settings.alwaysShowAllStaff || (settings.alwaysShowBranchManager && u.role == 1) || (settings.alwaysShowAssistantBranchManager && u.role == 2)) {
                if (u.locations.includes(Number(settings.locationID))) { //if user is assigned to this location...
                    if (wiwData.shifts /*.concat(annotationShifts)*/.filter(shift => { return shift.user_id == u.id; }).length == 0) { //and doesn't appear in todays shifts...
                        this.shifts.push(new Shift(this, u.id, u.first_name + ' ' + u.last_name, u.email, this.dayStartTime, this.dayStartTime, [], this.dayStartTime, this.getHighestPosition(u.positions)?.id || 0, this.positionHierarchy.filter(obj => obj.id == u.positions[0])[0].group || 'unknown position group'));
                    }
                }
            }
        });
        this.shifts.forEach(s => {
            if (s.startTime != undefined && s.endTime != undefined) {
                if (s.startTime < this.dayStartTime)
                    this.dayStartTime = s.startTime;
                if (s.endTime > this.dayEndTime)
                    this.dayEndTime = s.endTime;
                s.events.forEach(e => {
                    if (e.startTime != undefined && e.endTime != undefined && e.getDurationInHours() < 22) {
                        if (e.startTime < this.dayStartTime)
                            this.dayStartTime = e.startTime;
                        if (e.endTime > this.dayEndTime)
                            this.dayEndTime = e.endTime;
                    }
                });
            }
            let earliestDisplayTime = settings.earliestDisplayTime.HHMM24toDate(this.date) || this.dayStartTime;
            if (earliestDisplayTime > this.dayStartTime)
                this.dayStartTime = earliestDisplayTime;
        });
        if (this.settings.locationID == 5786790)
            this.AssignCentralFloors();
        if (this.shifts.length < 1)
            this.ui.alert('No shifts found for today, and no closure marked in WIW. If the branch is closed today, that day should have a closure annotation in WIW.');
        //add gcal events that don't include scheduled users
        let nonScheduledStaffEvents = [];
        gCalEvents.forEach(gCalEvent => {
            let guestEmailList = gCalEvent.getGuestList().map(guest => guest.getEmail().toLowerCase());
            let guestIdList = wiwData.users.filter(u => guestEmailList.some(guestEmail => guestEmail.localeCompare(u.email, "en", { sensitivity: "base" }) === 0)).map(u => u.id);
            //if event guest list doesn't include any scheduled users
            if (!wiwData.shifts.some(shift => guestIdList.includes(shift.user_id))) {
                let startTime = new Date(gCalEvent.getStartTime().getTime());
                let endTime = new Date(gCalEvent.getEndTime().getTime());
                nonScheduledStaffEvents.push(new ShiftEvent(gCalEvent.getTitle(), startTime, endTime, this.getEventUrl(gCalEvent)));
                // if event guest list doesn't include ANY wiw users, scheduled or not
                // if(!wiwData.users.some(u=>guestEmailList.includes(u.email))){}
            }
        });
        function overlap(e1, e2) {
            var e1start = e1.startTime.getTime();
            var e1end = e1.endTime.getTime();
            var e2start = e2.startTime.getTime();
            var e2end = e2.endTime.getTime();
            return (e1start > e2start && e1start <= e2end || e2start > e1start && e2start <= e1end);
        }
        let eventShifts = [];
        if (nonScheduledStaffEvents.length > 0) {
            nonScheduledStaffEvents.sort((a, b) => a.startTime.getTime() - b.startTime.getTime());
            mainloop: for (const event of nonScheduledStaffEvents) {
                if (eventShifts.length > 0) {
                    for (let i = 0; i < eventShifts.length; i++) {
                        //if new event doesn't overlap with any es events, add to es events and break
                        if (!eventShifts[i].events.some(shiftEvent => overlap(event, shiftEvent))) {
                            eventShifts[i].events.push(event);
                            continue mainloop;
                        }
                    }
                }
                //if no eventshifts or not broken by above, make a new shift and add event to it
                let oneoclock = new Date(this.date);
                oneoclock.setHours(13);
                let nonScheduledStaffShift = new Shift(this, 0, "📣 ", undefined, this.dayStartTime, this.dayStartTime);
                nonScheduledStaffShift.floor = this.floors[0];
                nonScheduledStaffShift.events = [event];
                nonScheduledStaffShift.position = 1;
                nonScheduledStaffShift.startTime = oneoclock;
                nonScheduledStaffShift.endTime = oneoclock;
                eventShifts.push(nonScheduledStaffShift);
            }
            // this.ui.alert(JSON.stringify(eventShifts, circularReplacer()))
            this.shifts = this.shifts.concat(eventShifts);
            // this.ui.alert(JSON.stringify(this.shifts, circularReplacer()))
            // log('shifts:\n'+ JSON.stringify(this.shifts, circularReplacer()))
            // this.ui.alert('shifts:\n' + JSON.stringify(this.shifts, circularReplacer()))
        }
    }
    AssignCentralFloors() {
        this.sortShiftsByFairRotation(this.shifts);
        let genShifts = this.shifts.filter(shift => shift.tags.includes("Genealogy"));
        let genFloor = this.getFloor("Genealogy");
        let asrsShifts = this.shifts.filter(shift => this.getPositionHierarchyIndex(shift.position) >= this.getPositionHierarchyIndex(this.getPositionByName("Associate Library Specialist").id));
        let asrsFloor = this.getFloor("ASRS");
        if (!genFloor || !asrsFloor) {
            console.error("Genealogy/ASRS floors are required, but missing");
            return;
        }
        genShifts.forEach(shift => shift.floor = genFloor);
        // log('gen shifts:\n'+genShifts.map(shift=>`${this.getPositionById(shift.position).name} - ${shift.name} - ${shift.floor.name}`).join('\n'))
        asrsShifts.forEach(shift => shift.floor = asrsFloor);
        // log('asrs shifts:\n'+asrsShifts.map(shift=>`${this.getPositionById(shift.position).name} - ${shift.name} - ${shift.floor.name}`).join('\n'))
        let nonGenAsrsShifts = this.shifts.filter(shift => !shift.tags.includes("Genealogy") && this.getPositionHierarchyIndex(shift.position) < this.getPositionHierarchyIndex(this.getPositionByName("Associate Library Specialist").id));
        // log('nongenasrs shifts:\n'+nonGenAsrsShifts.map(shift=>`${this.getPositionById(shift.position).name} - ${shift.name} - ${shift.floor?.name}`).join('\n'))
        //sort by start time
        nonGenAsrsShifts.sort((a, b) => a.startTime.getTime() - b.startTime.getTime());
        // log(nonGenAsrsShifts.map(shift=>`${shift.startTime.getTimeStringHHMM12()} - ${shift.positionGroup} - ${shift.name}`).join('\n'))
        //sort by position
        // nonGenAsrsShifts.sort((a: Shift, b: Shift)=>a.positionGroup?.localeCompare(b.positionGroup))
        // log(nonGenAsrsShifts.map(shift=>`${shift.positionGroup} - ${shift.name}`).join('\n'))
        nonGenAsrsShifts.sort((a, b) => this.getPositionHierarchyIndex(a.position) - this.getPositionHierarchyIndex(b.position));
        nonGenAsrsShifts.sort((a, b) => (a.isPIC ? -1 : 0) - (b.isPIC ? -1 : 0));
        // log(nonGenAsrsShifts.map(shift=>`${this.getPositionById(shift.position)} - ${shift.name}`).join('\n'))
        //put in training at end
        nonGenAsrsShifts.sort((aShift, bShift) => {
            let a = aShift.tags.includes("In training (do not assign to stations)");
            let b = bShift.tags.includes("In training (do not assign to stations)");
            return (a === b) ? 0 : a ? 1 : -1;
        });
        // this.ui.alert(nonGenAsrsShifts.map(shift=>`${shift.isPIC} - ${shift.name}`).join('\n'))
        //sort by 1-2 stagger (123456 => 1 4, 2 5, 3 6)
        let twoarrs = [[], []];
        nonGenAsrsShifts.forEach((shift, i) => {
            twoarrs[i % 2].push(shift);
        });
        nonGenAsrsShifts = twoarrs.flat();
        nonGenAsrsShifts.sort((shiftA, shiftB) => {
            let bVal = shiftB.tags.includes("Do Space") ? -1 : 0;
            let aVal = shiftA.tags.includes("Do Space") ? -1 : 0;
            return aVal - bVal;
        });
        // this.ui.alert(nonGenAsrsShifts.map(shift=>`${shift.isPIC} - ${shift.name}, ${shift.tags.includes("Do Space")}`).join('\n'))
        nonGenAsrsShifts.sort((shiftA, shiftB) => {
            let aVal = shiftA.tags.includes("Only Assign 2nd Floor") ? -1 : 0;
            let bVal = shiftB.tags.includes("Only Assign 2nd Floor") ? -1 : 0;
            return aVal - bVal;
        });
        // this.ui.alert(nonGenAsrsShifts.map(shift=>`${shift.tags.join(',')} - ${shift.name}, ${shift.tags.includes("Only Assign 2nd Floor")}`).join('\n'))
        // log('after stagger by 2s\n'+nonGenAsrsShifts.map(shift=>`${shift.startTime.getTimeStringHHMM12()} - ${shift.positionGroup} - ${shift.name}`).join('\n'))
        let evenlySplitShifts = splitToNChunks(nonGenAsrsShifts, 2);
        evenlySplitShifts[0].forEach(shift => shift.floor = this.getFloor("2nd Floor"));
        evenlySplitShifts[1].forEach(shift => shift.floor = this.getFloor("1st Floor"));
        //sort for debug 
        // display
        // for (const floor in this.floors){
        //   this.shifts.sort((a: Shift, b: Shift)=>{
        //     if (a.floor?.name == this.floors[floor]?.name && b.floor?.name != this.floors[floor]?.name) return 1
        //     if (a.floor?.name != this.floors[floor]?.name && b.floor?.name == this.floors[floor]?.name) return -1
        //     // console.log(''+this.floors[floor]?.name +', '+ a.floor?.name  +', '+  b.floor?.name  +', '+ JSON.stringify(a.floor?.name == this.floors[floor]?.name) +', '+ JSON.stringify(b.floor?.name == this.floors[floor]?.name) +', '+ val)
        //     return 0
        //   })
        // }
        // this.ui.alert(this.shifts.map(shift=>`${shift?.name}: ${shift.floor?.name}`).join('\n'))
    }
    getFloor(floorName) {
        return this.floors.find(floor => floor.name == floorName);
    }
    getStation(stationName) {
        let matches = this.stations.filter(d => d.name == stationName);
        if (matches.length < 1) {
            SpreadsheetApp.getUi().alert(`station '${stationName}' is required and does not exist in stations:\n${JSON.stringify(this.stations)}`);
        }
        else
            return matches[0];
    }
    getStationCountAtTime(shifts, station, time, floorName = undefined) {
        let count = 0;
        shifts.forEach(shift => {
            // this.ui.alert(`${time.toLocaleTimeString()}: ${shift.getStationAtTime(time).name}, station.floor:${station.floor}, floorName:${floorName}, shift.floor.name:${shift.floor.name}`)
            if (shift.getStationAtTime(time).name == station.name) { //does station name match?
                if (station.floor == shift.floor.name
                    || floorName == shift.floor.name
                    || (floorName == undefined || floorName == "") && (station.floor == undefined || station.floor == "") // undef || ""
                )
                    count += 1; //or does the floorName arg match the currently assigned floor?
            }
        });
        return count;
    }
    getTotalStationCount(shift, stationName, upToTime) {
        let count = 0;
        for (let time = new Date(this.dayStartTime); time < upToTime; time.addTime(0, 30)) {
            if (shift.getStationAtTime(time).name == stationName)
                count += 0.5;
        }
        return count;
    }
    getTotalStationCountAllStaff(stationName, upToTime) {
        let count = 0;
        for (let time = new Date(this.dayStartTime); time < upToTime; time.addTime(0, 30)) {
            this.shifts.forEach(s => {
                if (s.getStationAtTime(time).name == stationName)
                    count += 0.5;
            });
        }
        return count;
    }
    getEventUrl(calendarEvent) {
        const calendarId = this.settings.googleCalendarID;
        const eventId = calendarEvent.getId();
        const splitEventId = eventId.split('@')[0];
        const eid = Utilities.base64Encode(`${splitEventId} ${calendarId}`).replaceAll('=', '');
        const eventUrl = `https://www.google.com/calendar/event?eid=${eid}`;
        return eventUrl;
    }
    displayEvents(displayCells, gCalEvents, annotationsString) {
        displayCells.update(this.deskSheet);
        let boldStyle = SpreadsheetApp.newTextStyle().setBold(true).build();
        let removeLinkStyle = SpreadsheetApp.newTextStyle().setUnderline(false).setForegroundColor("black").build();
        performanceLog("display events - setup styles");
        const happeningTodayRichTextArray = [
            // SpreadsheetApp.newRichTextValue().setText('\n').setTextStyle(SpreadsheetApp.newTextStyle().setItalic(true).build()).build(),
            ...gCalEvents.map((ev, i) => {
                let guestList = ev.getGuestList(); /*todo: filter out 'no' responses*/
                let guestNames = guestList.map(guest => this.shortenFullName(((this.shifts.find(shift => shift.email?.localeCompare(guest.getEmail(), "en", { sensitivity: "base" }) === 0)) || { name: guest.getName() }).name)); //to do: handle 
                let timesString = new Date(ev.getStartTime().getTime()).getTimeStringHHMM12() + '-' + new Date(ev.getEndTime().getTime()).getTimeStringHHMM12();
                timesString = timesString.replace('12:00-12:00', 'All Day');
                let concatRT = concatRichText([
                    SpreadsheetApp.newRichTextValue().setText((i === 0 ? '\n' : '') + timesString + ' • ').build(),
                    SpreadsheetApp.newRichTextValue().setText(!this.settings.addNamesToEvents ? ' ' : guestNames.join(', ') + (guestNames.length > 0 ? ': ' : '')).setTextStyle(boldStyle).build(),
                    SpreadsheetApp.newRichTextValue().setText(ev.getTitle() + (i === gCalEvents.length - 1 ? '\n' : '')).build()
                ]).setLinkUrl(this.getEventUrl(ev)).setTextStyle(removeLinkStyle).build();
                return concatRT;
            })
        ];
        happeningTodayRichTextArray.push(SpreadsheetApp.newRichTextValue().setText('' + annotationsString).build());
        performanceLog("display events - setup RTV array");
        //Add WIW day annotation
        // console.log('annotationsString:', annotationsString)
        let htDisplayCell = displayCells.getByName('happeningToday');
        if (!htDisplayCell) {
            this.ui.alert(`happening today cell missing from template!`);
            return;
        }
        if (happeningTodayRichTextArray.length > 2)
            this.deskSheet.insertRowsAfter(htDisplayCell.getRow(), Math.max(0, happeningTodayRichTextArray.length - 2));
        displayCells.update(this.deskSheet);
        performanceLog("display events - add rows, update DCs");
        if (this.settings.locationID != 5786790) {
            happeningTodayRichTextArray.forEach((rt, i) => {
                this.deskSheet.getRange(htDisplayCell.getRow() + i, htDisplayCell.getColumn(), 1, this.deskSheet.getDataRange().getNumColumns() - (htDisplayCell.getColumn() - 1))
                    .merge();
            });
        }
        performanceLog("display events - merge RTVs");
        this.deskSheet.getRange(htDisplayCell.getRow(), htDisplayCell.getColumn(), happeningTodayRichTextArray.length)
            .setRichTextValues(happeningTodayRichTextArray.map(e => [e]));
        performanceLog("display events - display");
    }
    displayPicTimeline(displayCells) {
        //Merge individual shift picTimelines into one timeline of names
        if (!this.settings.generatePicAssignments || this.shifts.length < 1)
            return;
        let picNamesArr = this.shifts[0].picTimeline.map(e => "");
        picNamesArr.forEach((status, i) => {
            let name = '';
            this.shifts.forEach(shift => {
                if (shift.picTimeline[i])
                    name = shift.name;
            });
            picNamesArr[i] = this.shortenFullName(name);
        });
        //Display
        let picTimelineRange = displayCells.getByName2D('picTimeStart', '', 1, this.shifts[0].picTimeline.length);
        if (!picTimelineRange) {
            console.error(`unable to displayPicTimeline, range not found`);
            return;
        }
        picTimelineRange.setValues([picNamesArr]);
        mergeConsecutiveInRow(picTimelineRange);
    }
    //add error alerts when position can't be found
    getPositionById(id) {
        let position = this.positionHierarchy.filter(pos => pos.id == id)[0];
        if (!position) {
            console.error(`can't find position of id ${id}`);
            return this.getPositionById(0); //return undefined position
        }
        else
            return position;
    }
    getPositionByName(name) {
        let position = this.positionHierarchy.filter(pos => pos.name == name)[0];
        if (!position) {
            console.error(`can't find position of name ${name}`);
            return this.getPositionById(0); //return undefined position
        }
        else
            return position;
    }
    getHighestPosition(positions) {
        for (const i in this.positionHierarchy) {
            let position = this.positionHierarchy[i];
            if (positions.some(p => p == position.id)) {
                return position;
            }
        }
        this.ui.alert('Contact Corson! These positions are missing definitions:\n' + positions.join('\n'));
        return this.getPositionById(0);
    }
    getPositionHierarchyIndex(id) {
        if (!id)
            return this.positionHierarchy.length - 1;
        return this.positionHierarchy.map(p => p.id).indexOf(id);
    }
    sortShiftsByPositionHiearchyAsc(shifts) {
        shifts.sort((shiftA, shiftB) => this.getPositionHierarchyIndex(shiftA.position) - this.getPositionHierarchyIndex(shiftB.position));
    }
    sortShiftsByPositionHiearchyDesc(shifts) {
        shifts.sort((shiftA, shiftB) => this.getPositionHierarchyIndex(shiftB.position) - this.getPositionHierarchyIndex(shiftA.position));
    }
    sortShiftsByNameAlphabetically(shifts) {
        shifts
            .sort((shiftA, shiftB) => shiftA.name.localeCompare(shiftB.name, "en", { sensitivity: "base" }));
    }
    sortShiftsByFairRotation(shifts) {
        this.sortShiftsByNameAlphabetically(shifts);
        offset(shifts, this.date.getDayOfYear());
        if (this.date.getDayOfYear() % 2 == 0)
            shifts.reverse();
    }
    sortShiftsForDisplay(shifts) {
        this.sortShiftsByNameAlphabetically(shifts);
        this.sortShiftsByPositionHiearchyAsc(shifts);
        if (this.settings.groupPicsAtTop)
            this.sortShiftsByPicStatus(shifts);
        this.sortShiftsByFloor(shifts);
    }
    sortShiftsByPicStatus(shifts) {
        shifts.sort((shiftA, shiftB) => (shiftA.isPIC === shiftB.isPIC) ? 0 : shiftA.isPIC ? -1 : 1);
    }
    // sortShiftsByUserPositionPriority(shifts: Shift[], positionPriority: PositionPriority[]) {
    //   if (positionPriority.length<2) {
    //     this.sortShiftsByPositionHiearchyDesc(shifts)
    //     return
    //   }
    //   shifts.sort((shiftA:Shift, shiftB:Shift)=>{
    //     let iA = positionPriority.map(p=>this.getPositionByName(p.title).id).indexOf(shiftA.position)
    //     let iB = positionPriority.map(p=>this.getPositionByName(p.title).id).indexOf(shiftB.position)
    //     return iA - iB
    //   })
    // }
    sortShiftsByWhetherAssignmentLengthReached(shifts, stationBeingAssigned, time) {
        shifts.sort((shiftA, shiftB) => {
            let prevTime = new Date(time).addTime(0, -30);
            let hoursPastMaxA = shiftA.countHowLongOverAssignmentLength(stationBeingAssigned, prevTime);
            let hoursPastMaxB = shiftB.countHowLongOverAssignmentLength(stationBeingAssigned, prevTime);
            // console.log(time.getTimeStringHHMM24(), stationBeingAssigned, shiftA.name, 'hoursPastMaxA', hoursPastMaxA, shiftB.name, 'hoursPastMaxB', hoursPastMaxB, hoursPastMaxA - hoursPastMaxB)
            return hoursPastMaxA - hoursPastMaxB;
        });
    }
    sortShiftsByFloor(shifts) {
        shifts.sort((shiftA, shiftB) => {
            return shiftA.floor.index - shiftB.floor.index;
        });
    }
    timelineInit() {
        this.shifts.forEach(shift => {
            for (let time = new Date(this.dayStartTime); time < this.dayEndTime; time.addTime(0, 30)) {
                shift.stationTimeline.push(this.defaultStations.undefined);
                shift.noteTimeline.push("");
                shift.picTimeline.push(0);
            }
        });
        this.logDeskData("initialized empty");
    }
    timelineAddAvailabilityAndEvents() {
        //fill in availability and events
        this.forEachShiftBlock(this.dayStartTime, this.dayEndTime, (shift, time) => {
            if (time >= shift.startTime && time < shift.endTime)
                if (shift.tags.includes("In training (do not assign to stations)"))
                    shift.setStationAtTime(this.defaultStations.training, time);
                else
                    shift.setStationAtTime(this.defaultStations.undefined, time);
            else
                shift.setStationAtTime(this.defaultStations.off, time);
            shift.events.forEach(event => {
                if (time >= event.startTime && time < event.endTime)
                    //all day events only get shown during a person's shift. always display normal meeting/program/events even outside scheduled shift
                    if ((event.getDurationInHours() > 22 && time >= shift.startTime && time < shift.endTime)
                        ||
                            (event.getDurationInHours() <= 22 && time))
                        shift.setStationAtTime(this.defaultStations.programMeeting, time);
            });
        });
        this.logDeskData('after initializing availability and events');
    }
    timelineAddMeals(time) {
        if (!this.settings.assignStations || this.shifts.length < 1)
            return;
        let mealAssignmentTimeStart = this.dayStartTime;
        let mealAssignmentTimeEnd = this.dayEndTime;
        let idealEarlyMealHour = this.settings.idealEarlyMealHour.HHMM24toDate(this.date);
        let idealLateMealHour = this.settings.idealLateMealHour.HHMM24toDate(this.date);
        if (!time || !idealEarlyMealHour || !idealLateMealHour) {
            console.error(`unable to add meals to timeline at time ${time}, idealEarlyMealHour ${idealEarlyMealHour}, idealLateMealHour ${idealLateMealHour}`);
            return;
        }
        let nearestMealTime = Math.abs(idealEarlyMealHour.getTime() - time.getTime()) < Math.abs(idealLateMealHour.getTime() - time.getTime())
            ? idealEarlyMealHour : idealLateMealHour;
        mealAssignmentTimeStart = new Date(nearestMealTime).addTime(-this.settings.idealMealTimePlusMinusHours);
        if (time.getTime() != mealAssignmentTimeStart.getTime() - 30 * 60 * 1000)
            return; //only assign meals half hour before start of block
        if (mealAssignmentTimeStart.getTime() < time.getTime())
            mealAssignmentTimeStart = new Date(time);
        mealAssignmentTimeEnd = new Date(nearestMealTime).addTime(this.settings.idealMealTimePlusMinusHours);
        //sort floors by which is most preferable for mealtime when shift is split during mealtime range
        //sort by desc reassignment priority, then by overstaff count desc
        this.updateFloorOverstaffCount(mealAssignmentTimeStart, mealAssignmentTimeEnd);
        this.floors.sort((a, b) => b.reassignStaffPriority - a.reassignStaffPriority);
        this.floors.sort((a, b) => b.overstaffMin - a.overstaffMin);
        //for each floor...
        this.floors.forEach(floor => {
            let floorShifts = this.shifts.filter(shift => shift.floor?.name == floor.name);
            let floorShiftsDuringMealBlock = floorShifts.filter(shift => mealAssignmentTimeStart <= (shift.idealMealTime || 0) && (shift.idealMealTime || 0) < mealAssignmentTimeEnd);
            //for each shift...
            // this.ui.alert(time.toLocaleTimeString()+'\n'+floorShiftsDuringMealBlock.map(shift=>`${shift.name} - ${shift.idealMealTime.getTimeStringHHMM24()}`).join('\n'))
            for (const shift of floorShiftsDuringMealBlock) {
                if (!shift.idealMealTime)
                    continue; //idealMealTime will be undefined if <8hr shift
                //break if already been assigned meal on another floor
                if (this.shifts.some(dupShift => dupShift.name == shift.name && dupShift.stationTimeline.some(station => station.name == this.defaultStations.mealBreak.name)))
                    continue;
                // this.ui.alert('finding meal time for: ' + shift.name +' at ' + time.toLocaleTimeString())
                let highestAvailabilityTimes = [];
                //in 30 minute increments, step alternating forward/back (0, 30, -30, 60, -60) to possible start times, in decreasing proximity to ideal
                for (let startMinutes = 0; startMinutes <= this.settings.idealMealTimePlusMinusHours * 60; startMinutes = startMinutes > 0 ? startMinutes * -1 : startMinutes * -1 + 30) {
                    let startTime = new Date(shift.idealMealTime).addTime(0, startMinutes);
                    if (startTime < time)
                        continue;
                    let availabilityTotal = 0;
                    //for each start time, count total available staff for each half hour over length of break
                    let duringOpenHours = false;
                    for (let minutes = 0; minutes < this.settings.mealBreakLength * 60; minutes += 30) {
                        let time = new Date(shift.idealMealTime).addTime(0, startMinutes + minutes);
                        availabilityTotal += this.getStationCountAtTime(this.shifts, this.defaultStations.undefined, time, floor.name);
                        availabilityTotal += this.getStationCountAtTime(this.shifts, this.defaultStations.available, time, floor.name);
                        // log(`${floor.name} ${this.defaultStations.undefined.name} count at ${time.getTimeStringHHMM12()}:  ${this.getStationCountAtTime(this.defaultStations.undefined, time, floor.name)}`)
                        if (!(shift.getStationAtTime(time).name == this.defaultStations.undefined.name
                            || shift.getStationAtTime(time).name == this.defaultStations.available.name
                            || shift.getStationAtTime(time).name == this.defaultStations.training.name))
                            availabilityTotal -= 1000;
                        if (time >= this.settings.openTime(this.date) && time < this.settings.closeTime(this.date))
                            duringOpenHours = true;
                    }
                    if (!duringOpenHours)
                        availabilityTotal += 100;
                    //add count to array
                    if (availabilityTotal > 0)
                        highestAvailabilityTimes.push({ time: startTime, availabilityTotal: availabilityTotal });
                }
                //sort to avoid half hours if changeOnTheHour
                if (this.settings.changeOnTheHour && this.settings.mealBreakLength % 1 == 0)
                    highestAvailabilityTimes.sort((a, b) => (a.time.getMinutes() == 0 ? 0 : 1) - (b.time.getMinutes() == 0 ? 0 : 1));
                //sort to prefer mealbreaks that don't have only half hour of availability adjacent
                highestAvailabilityTimes.sort((a, b) => {
                    let aVal = 0;
                    let prevTime = new Date(a.time).addTime(0, -30);
                    let prevPrevTime = new Date(a.time).addTime(0, -60);
                    let nextTime = new Date(a.time).addTime(0, 30);
                    let nextNextTime = new Date(a.time).addTime(0, 60);
                    if (shift.getStationAtTime(nextTime).name != this.defaultStations.undefined.name)
                        aVal++;
                    else if (shift.getStationAtTime(nextNextTime).name == this.defaultStations.undefined.name)
                        aVal++;
                    if (shift.getStationAtTime(prevTime).name != this.defaultStations.undefined.name) {
                        if (shift.countHowLongAtCurrentStation(prevTime) > 0.5)
                            aVal++;
                    }
                    else if (shift.getStationAtTime(prevPrevTime).name == this.defaultStations.undefined.name)
                        aVal++;
                    let bVal = 0;
                    prevTime = new Date(b.time).addTime(0, -30);
                    prevPrevTime = new Date(b.time).addTime(0, -60);
                    nextTime = new Date(b.time).addTime(0, 30);
                    if (shift.getStationAtTime(nextTime).name != this.defaultStations.undefined.name)
                        bVal++;
                    else if (shift.getStationAtTime(nextNextTime).name == this.defaultStations.undefined.name)
                        bVal++;
                    if (shift.getStationAtTime(prevTime).name != this.defaultStations.undefined.name) {
                        if (shift.countHowLongAtCurrentStation(prevTime) > 0.5)
                            bVal++;
                    }
                    else if (shift.getStationAtTime(prevPrevTime).name == this.defaultStations.undefined.name)
                        bVal++;
                    return bVal - aVal;
                });
                //sort resulting array by availability total (tie broken by existing proximity to ideal order)
                highestAvailabilityTimes.sort((a, b) => b.availabilityTotal - a.availabilityTotal);
                // this.ui.alert(time.toLocaleTimeString()+'- '+shift.name +'\n\n'+ highestAvailabilityTimes.map(hat=>`${hat.time.toLocaleTimeString()} - ${hat.availabilityTotal}`).join('\n'))
                //assign staff to best meal time
                if (highestAvailabilityTimes.length > 0
                // && highestAvailabilityTimes[0].time.getTime() == time.getTime()
                ) {
                    for (let minutes = 0; minutes < this.settings.mealBreakLength * 60; minutes += 30) {
                        shift.setStationAtTime(this.defaultStations.mealBreak, new Date(highestAvailabilityTimes[0].time).addTime(0, minutes));
                        if (highestAvailabilityTimes[0].time.getTime() <= time.getTime())
                            shift.idealMealTime = null;
                    }
                }
            }
        });
        this.logDeskData('after adding meal breaks ' + mealAssignmentTimeStart.toLocaleTimeString() + '-' + mealAssignmentTimeEnd.toLocaleTimeString());
    }
    updateFloorOverstaffCount(timeStart, timeEnd, useLowMinimums = true, halfHourGrace = true) {
        // let overstaffCounts = this.floors.map(floor=>0)
        this.floors.forEach((floor) => {
            let target = useLowMinimums ? floor.minimumStaff : floor.preferredStaff;
            let availableCountsForEachTime = [];
            for (let time = new Date(timeStart); time < timeEnd; time.addTime(0, 30)) {
                let availableCount = this.getStationCountAtTime(this.shifts, this.defaultStations.undefined, time, floor.name) + this.getStationCountAtTime(this.shifts, this.defaultStations.available, time, floor.name);
                availableCountsForEachTime.push({ time: new Date(time), availableCount: availableCount - target });
            }
            let lowestAvailableCount = Math.min(...availableCountsForEachTime.map(obj => obj.availableCount));
            let lowTimes = availableCountsForEachTime.filter(count => count.availableCount == lowestAvailableCount).map(obj => obj.time);
            if (halfHourGrace && !useLowMinimums && lowTimes.length == 1) {
                //TODO: OR if length is < 4 and non adjacent (min difference between elements in array)
                //TODO: halfHourGrace shouldn't be used if there is only one person on floor - Jul 26?
                //if 
                lowestAvailableCount++;
            }
            // this.ui.alert(`${timeStart.toLocaleTimeString()}-${timeEnd.toLocaleTimeString()}\nfloor.name: ${floor.name}\navailableCountsForEachTime: ${availableCountsForEachTime.join(', ')}\nlowestAvailableCount: ${lowestAvailableCount}`)
            floor.overstaffMin = lowestAvailableCount;
            floor.overstaffCounts = availableCountsForEachTime;
            floor.lowTimes = lowTimes;
        });
        // console.log(`after updateFloorOverstaffCount\n\n${this.floors.map(floor=>`${floor.name}\n${floor.overstaffCounts.map(obj=>obj.time.toLocaleTimeString() +' - '+obj.availableCount).join('\n')}`).join('\n\n')}`)
    }
    timelineBalanceFloors(balanceTimeStart = this.settings.openTime(this.date), balanceTimeEnd = this.settings.openTime(this.date), useLowMinimums = true, initialBalance = true) {
        //exit if there aren't multiple floors to balance
        if (this.floors.length < 2)
            return;
        if (!balanceTimeStart || !balanceTimeEnd)
            return;
        this.updateFloorOverstaffCount(balanceTimeStart, balanceTimeEnd, useLowMinimums);
        //do rebalancing pass 20 times, or until no floors are disproportionately overstaffed above ideal counts AND any remainder is not on ASRS, or until no floors are below their minimums
        for (let i = 0; i < 20 &&
            ((!useLowMinimums && maxDifference(this.floors.map(floor => floor.overstaffMin)) > 1)
                // || (!useLowMinimums && this.floors.some(floor=>floor.overstaffMin<this.getFloor("ASRS").overstaffMin))
                || (!useLowMinimums &&
                    Math.max(this.getFloor("ASRS")?.overstaffMin || 0, this.getFloor("Genealogy")?.overstaffMin || 0)
                        >
                            Math.min(this.getFloor("1st Floor")?.overstaffMin || 0, this.getFloor("2nd Floor")?.overstaffMin || 0))
                // || (!useLowMinimums && ([this.getFloor("1st Floor"),this.getFloor("2nd Floor")].some(highPriorityFloor=>(highPriorityFloor.overstaffMin<this.getFloor("ASRS").overstaffMin || highPriorityFloor.overstaffMin<this.getFloor("Genealogy").overstaffMin))))
                || (useLowMinimums && this.floors.some(floor => floor.overstaffMin < 0))); i++) { //or if ASRS is > other stations?
            // this.ui.alert(balanceTimeStart.toLocaleString() + " - maxdif:"+ maxDifference(this.floors.map(floor=>floor.overstaffMin)) +'\n'+this.floors.map((floor)=>floor.name +":    "+ floor.overstaffMin).join('\n'))
            //sort by default order, then by furthest below preferred staffing count to highest above
            this.floors.sort((a, b) => a.reassignStaffPriority - b.reassignStaffPriority);
            this.floors.sort((a, b) => a.overstaffMin - b.overstaffMin);
            mainloop: for (const takingFloor of this.floors) {
                let givingFloor = this.floors[this.floors.length - 1];
                if (!useLowMinimums || takingFloor.overstaffMin < 0) {
                    let givingFloorShifts = this.shifts.filter(shift => shift.floor?.name == givingFloor.name);
                    this.sortShiftsByFairRotation(givingFloorShifts);
                    this.sortShiftsByPositionHiearchyAsc(givingFloorShifts);
                    //sort shifts by shortest if there are mostly short shifts in this pool, by long if there are more long?
                    let longCount = givingFloorShifts.reduce((acc, cur) => (cur.endTime.getTime() - cur.startTime.getTime()) / 3600000 > 6 ? acc + 1 : acc, 0);
                    let shortCount = givingFloorShifts.length - longCount;
                    givingFloorShifts.sort((shiftA, shiftB) => {
                        let aLength = shiftA.endTime.getTime() - shiftA.startTime.getTime();
                        let bLength = shiftB.endTime.getTime() - shiftB.startTime.getTime();
                        if (longCount <= shortCount)
                            return aLength - bLength;
                        else
                            return bLength - aLength;
                    });
                    // console.log(`long ${longCount}, short ${shortCount}, sorted ${longCount<=shortCount?"asc":"desc"}\n${givingFloorShifts.map(shift=>shift.name).join('\n')}`)
                    //TODO: sort shifts by how many of their givingfloor's lowTimes they cover, asc?
                    //sort shifts by how many of the low points in this balance timespan which they can cover
                    givingFloorShifts.sort((shiftA, shiftB) => {
                        let aNumOfLowTimesAvailable = 0;
                        let bNumOfLowTimesAvailable = 0;
                        takingFloor.lowTimes.forEach(time => {
                            if (shiftA.getStationAtTime(time).name == this.defaultStations.undefined.name)
                                aNumOfLowTimesAvailable++;
                            if (shiftB.getStationAtTime(time).name == this.defaultStations.undefined.name)
                                bNumOfLowTimesAvailable++;
                        });
                        // console.log(`${balanceTimeStart.toLocaleTimeString()} - ${balanceTimeEnd.toLocaleTimeString()} ${givingFloor.name} to ${takingFloor.name}\n\n${shiftA.name}: ${aNumOfLowTimesAvailable}\n\n${shiftB.name}: ${bNumOfLowTimesAvailable}`)
                        return bNumOfLowTimesAvailable - aNumOfLowTimesAvailable;
                    });
                    givingFloorShifts.sort((shiftA, shiftB) => {
                        let aVal = shiftA.tags.includes("Only Assign 2nd Floor") ? 1 : 0;
                        let bVal = shiftB.tags.includes("Only Assign 2nd Floor") ? 1 : 0;
                        return aVal - bVal;
                    });
                    // console.log(`${balanceTimeStart.toLocaleTimeString()} - ${balanceTimeEnd.toLocaleTimeString()} ${givingFloor.name}\ngivingFloorShifts after sorting by coverage of lowTimes:\n${givingFloorShifts.map(shift=>shift.name).join('\n')}`)
                    for (const givingShift of givingFloorShifts) {
                        if ((!useLowMinimums && givingFloor.overstaffMin - takingFloor.overstaffMin > 1)
                            || (useLowMinimums && takingFloor.overstaffMin < 0 && givingFloor.overstaffMin > 0)
                            || (givingFloor.name == "ASRS" && takingFloor.overstaffMin < givingFloor.overstaffMin)
                            || (givingFloor.name == "Genealogy" && takingFloor.name != "ASRS" && takingFloor.overstaffMin < givingFloor.overstaffMin)) {
                            // this.ui.alert((useLowMinimums?"balancing by minimum count":"balancing by preferred count")+'\n'+balanceTimeStart.toLocaleString() + " - maxdif:"+ maxDifference(this.floors.map(floor=>floor.overstaffMin)) +'\n'+this.floors.map((floor)=>`${floor.name.padEnd(9,'-')}---${useLowMinimums?'min:'+floor.minimumStaff:'pref:'+floor.preferredStaff}, actual:${this.getStationCountAtTime(this.shifts, this.defaultStations.undefined, balanceTimeStart, floor.name) + this.getStationCountAtTime(this.shifts, this.defaultStations.available, balanceTimeStart, floor.name)}, overstaff count:${floor.overstaffMin}`).join('\n')+`\n\nmoving ${givingShift.name} from ${givingFloor.name} to ${takingFloor.name}`)
                            this.logDeskData((useLowMinimums ? "balancing by minimum count" : "balancing by preferred count") + '--' + balanceTimeStart.toLocaleTimeString() + " - " + balanceTimeEnd.toLocaleTimeString() + " maxdif:" + maxDifference(this.floors.map(floor => (floor.overstaffMin))), this.floors.map((floor) => `${floor.name.padEnd(9, '-')}---${useLowMinimums ? 'min:' + floor.minimumStaff : 'pref:' + floor.preferredStaff}, actl:${floor.overstaffMin}, over:${floor.overstaffMin}, mins --- ${floor.lowTimes.map(t => t.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }).replace(" AM", "").replace(" PM", "")).join(', ')}`).join('<br><br>') + `<br><br><br><br>moving ${givingShift.name} from ${givingFloor.name} to ${takingFloor.name}`);
                            if (initialBalance /*|| givingShift.startTime == time.getTime()*/)
                                givingShift.floor = takingFloor;
                            else {
                                givingShift.moveToFloor(takingFloor, balanceTimeStart);
                            }
                            this.updateFloorOverstaffCount(balanceTimeStart, balanceTimeEnd, useLowMinimums);
                            this.floors.sort((a, b) => a.reassignStaffPriority - b.reassignStaffPriority);
                            this.floors.sort((a, b) => a.overstaffMin - b.overstaffMin);
                            break mainloop; //added so that only one shift can be moved to floor before rechecking others
                        }
                    }
                }
            }
            this.logDeskData((useLowMinimums ? "balancing by minimum count" : "balancing by preferred count") + '--' + balanceTimeStart.toLocaleTimeString() + " - " + balanceTimeEnd.toLocaleTimeString() + " maxdif:" + maxDifference(this.floors.map(floor => (floor.overstaffMin))), this.floors.map((floor) => `${floor.name.padEnd(9, '-')}---${useLowMinimums ? 'min:' + floor.minimumStaff : 'pref:' + floor.preferredStaff}, actl:${floor.overstaffMin}, over:${floor.overstaffMin}, mins --- ${floor.lowTimes.map(t => t.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }).replace(" AM", "").replace(" PM", "")).join(', ')}`).join('<br><br>') + `<br><br><br><br>balancing end results`);
            //sort by furthest below preferred staffing count to highest above 
            this.updateFloorOverstaffCount(balanceTimeStart, balanceTimeEnd, useLowMinimums);
            this.floors.sort((a, b) => a.reassignStaffPriority - b.reassignStaffPriority);
            this.floors.sort((a, b) => a.overstaffMin - b.overstaffMin);
        }
        if (!useLowMinimums) //if balancing for preferred count, afterwards do balance for minimums.
            this.timelineBalanceFloors(balanceTimeStart, balanceTimeEnd, true, initialBalance);
    }
    timelineBreakUpASRS() {
        let longAsrsShifts = this.shifts.filter(shift => shift.floor.name == "ASRS" && (shift.endTime.getTime() - shift.startTime.getTime()) / 3600000 >= 6);
        longAsrsShifts.forEach(shiftToSplit => {
            //if front/back half of shift would better balance minimums by moving to other floor, move it to other floor...
            let midShift = new Date((shiftToSplit.endTime.getTime() + shiftToSplit.startTime.getTime()) / 2);
            midShift.setMinutes(Math.round(midShift.getMinutes() / 30) * 30);
            let moveFirstHalf = false;
            let moveLastHalf = false;
            this.updateFloorOverstaffCount(midShift, shiftToSplit.endTime, false, false);
            if (this.floors.some(floor => shiftToSplit.floor.overstaffMin - floor.overstaffMin > 1)
                || (shiftToSplit.floor.name == "ASRS" && this.floors.some(floor => shiftToSplit.floor.overstaffMin - floor.overstaffMin > 0)))
                this.updateFloorOverstaffCount(midShift, shiftToSplit.endTime, true, false);
            if (this.floors.some(floor => shiftToSplit.floor.overstaffMin - floor.overstaffMin > 1)
                || (shiftToSplit.floor.name == "ASRS" && this.floors.some(floor => shiftToSplit.floor.overstaffMin - floor.overstaffMin > 0)))
                moveLastHalf = true;
            this.updateFloorOverstaffCount(shiftToSplit.startTime, midShift, false, false);
            if (this.floors.some(floor => shiftToSplit.floor.overstaffMin - floor.overstaffMin > 1)
                || (shiftToSplit.floor.name == "ASRS" && this.floors.some(floor => shiftToSplit.floor.overstaffMin - floor.overstaffMin > 0)))
                if (this.floors.some(floor => shiftToSplit.floor.overstaffMin - floor.overstaffMin > 1)
                    || (shiftToSplit.floor.name == "ASRS" && this.floors.some(floor => shiftToSplit.floor.overstaffMin - floor.overstaffMin > 0)))
                    moveFirstHalf = true;
            if (moveFirstHalf || moveLastHalf) {
                if (moveFirstHalf) {
                    this.floors.sort((a, b) => a.reassignStaffPriority - b.reassignStaffPriority);
                    this.floors.sort((a, b) => a.overstaffMin - b.overstaffMin); //still using previous updateFloorOverstaffCount timeframe
                    let needyFloor = this.floors[0];
                    let originalFloor = shiftToSplit.floor;
                    shiftToSplit.moveToFloor(needyFloor, shiftToSplit.startTime);
                    if (!moveLastHalf)
                        shiftToSplit.moveToFloor(originalFloor, midShift);
                }
                else { //must be !moveFirstHalf && moveLastHalf
                    this.updateFloorOverstaffCount(midShift, shiftToSplit.endTime, false, false);
                    this.floors.sort((a, b) => a.reassignStaffPriority - b.reassignStaffPriority);
                    this.floors.sort((a, b) => a.overstaffMin - b.overstaffMin);
                    let needyFloor = this.floors[0];
                    shiftToSplit.moveToFloor(needyFloor, midShift);
                }
                this.logDeskData(`moved split shift ${shiftToSplit.name}`);
            }
            //if moving half of shift isn't need to balance floors, try to swap with another shift that needs splitting
            else if (this.trySwap(shiftToSplit, this.shifts.filter(shift => this.getPositionHierarchyIndex(shift.position) >= this.getPositionHierarchyIndex(this.getPositionByName("Associate Library Specialist").id)))) { }
            else if (this.trySwap(shiftToSplit, this.shifts.filter(shift => !shift.isPIC))) { }
            else if (this.trySwap(shiftToSplit, this.shifts.filter(shift => this.getPositionHierarchyIndex(shift.position) >= this.getPositionHierarchyIndex(this.getPositionByName("Library Specialist").id)))) { }
            else
                console.log(shiftToSplit.name + ": can't find any shifts up to Specialists to swap with");
        });
    }
    trySwap(shiftToSplit, shiftsToSwap) {
        let shiftsToSwapWith = shiftsToSwap.filter(shift => shift.floor.name != shiftToSplit.floor.name
            // && this.getPositionHierarchyIndex(shift.position) >= this.getPositionHierarchyIndex(this.getPositionByName(highestPosition).id)
            && (shift.startTime.getTime() == shiftToSplit.startTime.getTime() || shift.endTime.getTime() == shiftToSplit.endTime.getTime())
            && shift.countTotalTimeAtStation(this.defaultStations.offFloorStation.name) < 2 //exclude shifts that have already been split
        // && (shift.endTime.getTime()-shift.startTime.getTime())/3600000==4
        );
        // this.ui.alert(`swapping ${shiftToSplit.name}, ${shiftToSplit.startTime.getTimeStringHHMM24()}-${shiftToSplit.endTime.getTimeStringHHMM24()} with:\n${shiftsToSwapWith.map(s=>`${s.name}: ${s.startTime.getTimeStringHHMM24()}-${s.endTime.getTimeStringHHMM24()}`).join('\n')}`)
        if (shiftsToSwapWith.length > 0) {
            this.sortShiftsByPositionHiearchyAsc(this.shifts);
            // first choice are associates with 4hr shifts starting at same time
            // then associates with 8hr shifts at halfway point who haven't swapped floors yet
            shiftsToSwapWith.sort((shiftA, shiftB) => {
                let aVal = shiftA.tags.includes("Genealogy") ? 1 : 0;
                let bVal = shiftB.tags.includes("Genealogy") ? 1 : 0;
                return aVal - bVal;
            });
            // shiftsToSwapWith.sort((shiftA:Shift,shiftB:Shift)=>{
            //   let aVal = 0
            //   let bVal = 0
            //   if (shiftA.startTime.getTime() == time.getTime()) aVal++
            //   if (shiftB.startTime.getTime() == time.getTime()) bVal++
            //   if (shiftA.endTime.getTime() == shiftToSplit.endTime.getTime()) aVal++
            //   if (shiftB.endTime.getTime() == shiftToSplit.endTime.getTime()) bVal++
            //   return bVal-aVal
            // })
            shiftsToSwapWith.sort((shiftA, shiftB) => (shiftB.countTotalTimeAtStation(this.defaultStations.undefined.name, shiftToSplit.endTime, shiftToSplit.startTime) + shiftB.countTotalTimeAtStation(this.defaultStations.mealBreak.name, shiftToSplit.endTime, shiftToSplit.startTime)) - (shiftA.countTotalTimeAtStation(this.defaultStations.undefined.name, shiftToSplit.endTime, shiftToSplit.startTime) + shiftA.countTotalTimeAtStation(this.defaultStations.mealBreak.name, shiftToSplit.endTime, shiftToSplit.startTime)));
            //longest shifts first
            shiftsToSwapWith.sort((shiftA, shiftB) => (shiftB.endTime.getTime() - shiftB.startTime.getTime()) - (shiftA.endTime.getTime() - shiftA.startTime.getTime()));
            shiftsToSwapWith.sort((shiftA, shiftB) => {
                let aVal = shiftA.tags.includes("Only Assign 2nd Floor") ? 1 : 0;
                let bVal = shiftB.tags.includes("Only Assign 2nd Floor") ? 1 : 0;
                return aVal - bVal;
            });
            let oldFloor = this.getFloor(shiftToSplit.floor.name);
            if (!oldFloor)
                return false;
            let shiftToSwapWith = shiftsToSwapWith[0];
            let midShift = new Date((shiftToSplit.endTime.getTime() + shiftToSplit.startTime.getTime()) / 2);
            midShift.setMinutes(Math.round(midShift.getMinutes() / 30) * 30);
            // if (shiftToSwapWith.endTime.getTime()-shiftToSwapWith.startTime.getTime() > shiftToSplit.endTime.getTime()-shiftToSplit.startTime.getTime()){ //if shift to split is shorter than shift to swap with
            //   //need to handle shifts > 8.5hrs, right now just ignore becuase they're rare
            //   this.ui.alert("its happening, " + shiftToSplit.name +" and "+shiftToSwapWith.name)
            // }
            // else
            if (shiftToSwapWith.startTime.getTime() == shiftToSplit.startTime.getTime() && shiftToSwapWith.endTime.getTime() == shiftToSplit.endTime.getTime()) {
                shiftToSplit.moveToFloor(shiftToSwapWith.floor, midShift);
                shiftToSwapWith.moveToFloor(oldFloor, midShift);
                this.logDeskData(`start and end time match. split ${shiftToSplit.name} and swapped with ${shiftToSwapWith.name}`);
                return true;
            }
            else if (shiftToSwapWith.startTime.getTime() == shiftToSplit.startTime.getTime()) { //start times match
                //check if midshift is > 1hr from shiftToSwapWith start time
                let splitTime = (shiftToSwapWith.endTime.getTime() - midShift.getTime()) / 3600000 > 1 ? midShift : shiftToSwapWith.endTime;
                shiftToSplit.moveToFloor(shiftToSwapWith.floor, splitTime);
                shiftToSwapWith.moveToFloor(oldFloor, splitTime);
                this.logDeskData(`start time match. split ${shiftToSplit.name} and swapped with ${shiftToSwapWith.name}`);
                return true;
            }
            else if (shiftToSwapWith.endTime.getTime() == shiftToSplit.endTime.getTime()) { //end times match
                let splitTime = (midShift.getTime() - shiftToSwapWith.startTime.getTime()) / 3600000 > 1 ? midShift : shiftToSwapWith.startTime;
                shiftToSplit.moveToFloor(shiftToSwapWith.floor, splitTime);
                shiftToSwapWith.moveToFloor(oldFloor, splitTime);
                this.logDeskData(`end time match. split ${shiftToSplit.name} and swapped with ${shiftToSwapWith.name}`);
                return true;
            }
            //else if neither start/end time match?
        }
        return false;
    }
    timelineAddStations(stations, shifts, assignMeals = true, balanceFloors = true) {
        if (!this.settings.assignStations || shifts.length < 1)
            return;
        log(`running timelineAddStations for stations:\n${stations.map(station => station.name).join('\n')}`);
        for (let time = new Date(this.dayStartTime); time < this.dayEndTime; time.addTime(0, 30)) {
            let prevTime = new Date(time).addTime(0, -30); //.clamp(this.dayStartTime, new Date(this.dayEndTime).addTime(0,-30))
            let nextTime = new Date(time).addTime(0, 30); //.clamp(this.dayStartTime, new Date(this.dayEndTime).addTime(0,-30))
            // console.log("prevTime, time, nextTime", prevTime, time, nextTime)
            this.sortShiftsByFairRotation(shifts);
            //if reached start of mealtime block, add meals for that block
            if (assignMeals)
                this.timelineAddMeals(time);
            //balance staff across floors when minimums aren't met
            if (balanceFloors && this.settings.openTime(this.date) <= time && time < this.settings.closeTime(this.date)) {
                // figure out when the balancing period ends... will set times like this work for Sundays? or do I need to dynamically figure out when the staff changes come in?
                let balanceBreakpoints = [
                    new Date(time).setHours(11, 30),
                    new Date(time).setHours(5),
                    this.settings.closeTime(this.date).getTime()
                ];
                let balanceEndTime = new Date(Math.min(...balanceBreakpoints.filter(breakpoint => breakpoint > time.getTime())));
                // let nextBalanceBreakpoint = new Date(time).addTime(1)
                // let balanceEndTime = nextBalanceBreakpoint < this.settings.closeTime(this.date) ? nextBalanceBreakpoint : this.settings.closeTime(this.date)
                // for(let balanceEndTime = new Date(startTime); balanceEndTime < endTime; balanceEndTime.addTime(0, 30)){
                //   this.floors.map
                //   if(assignment is above minimums for all stations at balanceEndTime){
                this.timelineBalanceFloors(time, balanceEndTime, true, false);
                //     break
                //   }
                // }   
                // let balanceEndTime = this.settings.closeTime(this.date)
            }
            for (const floor of this.floors) {
                let floorShifts = shifts.filter(shift => shift.floor?.name == floor.name && shift.getStationAtTime(time).name == this.defaultStations.undefined.name);
                if (stations.some(station => station.name == "HOP"))
                    floorShifts = shifts;
                let floorStations = stations.filter(station => {
                    let onFloor = (station.floor == floor.name || station.floor == undefined || station.floor == "");
                    let notDefault = (!Object.values(this.defaultStations).map(s => s.name).includes(station.name) || station.name == this.defaultStations.available.name);
                    let validTime = this.stationIsWithinTimeLimits(station, time);
                    let notOverStaffLimit = this.getStationCountAtTime(shifts, station, time) < station.numOfStaff; //could this break with multiple stations of same name?
                    return onFloor && notDefault && validTime && notOverStaffLimit;
                });
                if (floorShifts.length <= 0 || floorStations.length <= 0)
                    continue;
                //array of floorStations, each floorStation element is array of ratings for each
                let ratingMatrix = floorShifts.map(shift => floorStations.map(stations => 0));
                let ratingMatrixLog = floorShifts.map(shift => ({
                    shiftName: shift.name,
                    stations: floorStations.map((station) => ({
                        assigned: false,
                        finalRating: 0,
                        stationName: station.name,
                        logEntries: []
                    }))
                }));
                const adjustRating = (shiftIndex, stationIndex, description, value) => {
                    ratingMatrix[shiftIndex][stationIndex] -= value;
                    if (this.settings.verboseLog)
                        ratingMatrixLog[shiftIndex].stations[stationIndex].finalRating = -ratingMatrix[shiftIndex][stationIndex];
                    ratingMatrixLog[shiftIndex].stations[stationIndex].logEntries.push(`${description}: ${value}`);
                };
                for (const [shiftIndex, shift] of floorShifts.entries()) {
                    if (shift.getStationAtTime(time).name == this.defaultStations.off.name) {
                        floorStations.forEach((s, stationIndex) => adjustRating(shiftIndex, stationIndex, "off", -1000000));
                        continue;
                    }
                    let prevStation = shift.getStationAtTime(prevTime);
                    let timeOnCurrentStation = shift.countHowLongAtStation(prevStation.name, prevTime);
                    let nextStation = shift.getStationAtTime(nextTime);
                    for (const [stationIndex, station] of floorStations.entries()) {
                        if (!this.assignmentEligibilityCheckShift(shift, station, time)) {
                            adjustRating(shiftIndex, stationIndex, "not eligible", -1000000);
                            continue;
                        }
                        let onStation = prevStation.name == station.name;
                        let overDuration = onStation && timeOnCurrentStation >= prevStation.duration;
                        adjustRating(shiftIndex, stationIndex, "floor priority adjustment", (floorStations.length - stationIndex) * 1000);
                        if (station.positionPriority.find(pp => pp.title == this.getPositionById(shift.position).name)?.priority == 2)
                            adjustRating(shiftIndex, stationIndex, `position ${this.getPositionById(shift.position).name} is preferred for this station`, 2);
                        if (station.positionPriority.find(pp => pp.title == this.getPositionById(shift.position).name)?.priority == 3)
                            adjustRating(shiftIndex, stationIndex, `position ${this.getPositionById(shift.position).name} is backup only for this station`, -500);
                        let timeOnProposedStation = onStation ? timeOnCurrentStation : 0;
                        let upcomingAvailability = shift.countAvailabilityLength(time, shift.endTime);
                        if (upcomingAvailability == 0.5 && onStation)
                            adjustRating(shiftIndex, stationIndex, "only available for upcoming half hour, stay on current station", 3);
                        let position = this.getPositionById(shift.position);
                        let totalTimeOnPossibleStation = shift.countTotalTimeAtStation(station.name, time);
                        if (station.name == this.defaultStations.available.name || station.name.includes("Available")) { //the second condition makes it possible to have multiple available assignments with different names for complex priorities
                            let countStartTime = new Date(Math.max(shift.startTime.getTime(), this.settings.openTime(this.date).getTime()));
                            let offDeskRatio = position.offDeskRatio || 0;
                            let shiftLength = (shift.endTime.getTime() - countStartTime.getTime()) / 3600000;
                            shiftLength -= shiftLength >= 8 ? 0.5 : 0; // don't count meal time of 8 hr shifts
                            let targetOffDeskTimeTotal = shiftLength * offDeskRatio;
                            let totalTimeOffDesk = shift.countTotalTimeOffDesk(time, countStartTime);
                            if (offDeskRatio <= 0)
                                adjustRating(shiftIndex, stationIndex, "position not assigned off desk time", -1000000);
                            else {
                                //overcomplicating this? could it just be odtHoursNeeded / undefinedHoursLeft?
                                let odtHoursStillNeeded = targetOffDeskTimeTotal - totalTimeOffDesk;
                                let undefinedHoursLeft = shift.countTotalTimeAtStation(this.defaultStations.undefined.name, shift.endTime, time);
                                let ratio = undefinedHoursLeft == 0 ? 100000 : odtHoursStillNeeded / undefinedHoursLeft; //if there are no
                                if (ratio < 0)
                                    ratio -= 4;
                                adjustRating(shiftIndex, stationIndex, `trying to assign ${roundToTenth(targetOffDeskTimeTotal)} (${roundToTenth(offDeskRatio)}*${roundToTenth(shiftLength)}) hours odt today. ${roundToTenth(totalTimeOffDesk)} assigned, ${roundToTenth(undefinedHoursLeft)} possible hrs remaining`, roundToTenth(ratio / 0.5)); //think of the divisor as scaling all other ratings: when 0.5, all other ratings are half as important as this off desk time ratio
                            }
                            if (onStation && timeOnCurrentStation == 0.5 && totalTimeOffDesk < targetOffDeskTimeTotal)
                                adjustRating(shiftIndex, stationIndex, `only been off desk for half hour and under ODT target (${totalTimeOffDesk}<${targetOffDeskTimeTotal})`, 4);
                        }
                        else { //NOT aassigning available
                            if (onStation && timeOnCurrentStation == 0.5 && timeOnCurrentStation < prevStation.duration)
                                adjustRating(shiftIndex, stationIndex, "currently assigned to this station and under duration and only been on half hour", 4);
                            if (onStation &&
                                (nextTime.getTime() == this.settings.closeTime(this.date).getTime() || !this.stationIsWithinTimeLimits(station, nextTime)))
                                adjustRating(shiftIndex, stationIndex, "try to stay on current station for last half hour of day/station assignment", 1);
                            if (totalTimeOnPossibleStation <= 0)
                                adjustRating(shiftIndex, stationIndex, "hasn't been on this station yet", 1);
                            if (onStation && timeOnCurrentStation < prevStation.duration)
                                adjustRating(shiftIndex, stationIndex, `currently assigned to this station and under duration (${station.duration})`, 2);
                            if (!overDuration && timeOnProposedStation + upcomingAvailability >= station.duration)
                                adjustRating(shiftIndex, stationIndex, `available for full/remaining length of station (${timeOnProposedStation}+${upcomingAvailability}>${station.duration})`, 2);
                            else if (!overDuration && nextStation.name == this.defaultStations.undefined.name)
                                adjustRating(shiftIndex, stationIndex, "not available for full length of station, but avaible for at least an hour", 1);
                            if (overDuration)
                                adjustRating(shiftIndex, stationIndex, "on this station and at/over duration " + timeOnCurrentStation + '&#62;=' + prevStation.duration, -1);
                            if (overDuration && timeOnCurrentStation - prevStation.duration >= 1)
                                adjustRating(shiftIndex, stationIndex, "on this station and 1hr+ over duration " + timeOnCurrentStation + '&#62;=' + prevStation.duration, -2);
                            if (this.settings.changeOnTheHour && time.getMinutes() != 0 && onStation)
                                adjustRating(shiftIndex, stationIndex, "changeOnTheHour setting is on, try to stay on current station at :30", 1);
                        }
                        station.preferredTags.forEach(preferredTag => {
                            if (shift.tags.includes(preferredTag))
                                adjustRating(shiftIndex, stationIndex, `has preferred tag: "${preferredTag}"`, 10);
                        });
                    }
                }
                //duplicate floorStations to have enough count
                //create empty duplicated of ratingMatrix, ratingMatrixLog, and floorStations...
                let ratingMatrixWithCounts = floorShifts.map((shift) => []);
                let ratingMatrixLogWithCounts = floorShifts.map((shift) => ({ shiftName: shift.name, stations: [] }));
                let floorStationsWithCounts = [];
                //and repopulate them with lists of stations, each duplicated enough times for their multi-staff assignments
                for (let stationIndex = 0; stationIndex < floorStations.length; stationIndex++) {
                    let station = floorStations[stationIndex];
                    let numEligibleStaff = floorShifts.filter(shift => this.assignmentEligibilityCheckShift(shift, station, time)).length;
                    //duplicate stations until matching the max number of staff that can be assigned, or the number of staff actually eligible for this station, whichever is smaller
                    while (floorStationsWithCounts.filter(s => s.name == station.name).length /*numOfAssignmentSlots*/ < Math.min(station.numOfStaff, numEligibleStaff)) {
                        floorStationsWithCounts.push(floorStations[stationIndex]);
                        ratingMatrix.forEach((shift, shiftIndex) => ratingMatrixWithCounts[shiftIndex].push(JSON.parse(JSON.stringify(shift[stationIndex]))));
                        ratingMatrixLog.forEach((shift, shiftIndex) => ratingMatrixLogWithCounts[shiftIndex].stations.push(JSON.parse(JSON.stringify(shift.stations[stationIndex]))));
                    }
                }
                let munkresPicks = computeMunkres(ratingMatrixWithCounts, { padValue: 10000000000 });
                munkresPicks.forEach(xy => {
                    let shiftIndex = xy[0];
                    let stationIndex = xy[1];
                    if (floorShifts[shiftIndex].getStationAtTime(time).name == this.defaultStations.undefined.name && ratingMatrixWithCounts[shiftIndex][stationIndex] < 900000) {
                        floorShifts[shiftIndex].setStationAtTime(floorStationsWithCounts[stationIndex], time);
                        if (verboseLog) {
                            ratingMatrixLogWithCounts[shiftIndex].stations[stationIndex].assigned = true;
                        }
                    }
                });
                if (verboseLog) {
                    let table = [];
                    //make each row
                    for (const shift of ratingMatrixLogWithCounts) {
                        let row = [];
                        row.push("<b>" + this.shortenFullName(shift.shiftName) + "</b>");
                        for (const station of shift.stations) {
                            row.push(`<div class="opp" title="${station.logEntries.join('\n')}" style="${station.assigned ? 'background: #ffd350"' : ''}"><span>${station.stationName.replace("Service", "Svc").replace("Children", "Chld").substring(0, 14)}  </span><span>  ${(station.finalRating < 0 ? 0 : station.finalRating).toString().padStart(4, ' ')}</span>`);
                        }
                        table.push(row);
                    }
                    function makeTableHTML(myArray, cssclass = '') {
                        var result = `<table border=2 class="${cssclass}">`;
                        for (var i = 0; i < myArray.length; i++) {
                            result += (i > 0 ? "<tr>" : `<tr class="mrtableth">`);
                            for (var j = 0; j < myArray[i].length; j++) {
                                result += (i > 0 ? "<td>" : "<th>") + myArray[i][j] + (i > 0 ? "</td>" : "</th>");
                            }
                            result += (i > 0 ? "</tr>" : "</tr>");
                        }
                        result += "</table>";
                        return result;
                    }
                    function transpose(matrix) {
                        return matrix[0].map((col, i) => matrix.map(row => row[i]));
                    }
                    let tableHTML = makeTableHTML(transpose(table), "mrtable");
                    this.logDeskData('stations on ' + floor.name + ' pass at ' + time.getTimeStringHHMM24(), `<br>${time.getTimeStringHHMM12()} ${floor.name} station ratings:` + '<br><br>' + tableHTML);
                }
            }
        }
        // this.ui.alert(this.shiftsSplitAcrossFloors.map(shift=>shift.name).join('\n'))
    }
    HhFloatToTime(number) {
        let date = new Date(this.date.getTime());
        if (!Number.isNaN(number)) {
            date.setHours(number, number % 1 * 60);
        }
        else
            console.error(number, 'is not a number and cant be converted into time');
        return date;
    }
    assignmentEligibilityCheckShift(shift, station, time) {
        if (station.positionPriority.length < 1 || station.positionPriority.some(pos => pos.priority > 0 && pos.title == this.getPositionById(shift.position)?.name)) { /*continue*/ }
        else
            return false;
        let currentStation = shift.getStationAtTime(time);
        // let stationCount = this.getStationCountAtTime(this.shifts, station, time) //todo: is checking this now redundant with munkres approach? all staff are assigned to different stations of a time at once now. but might other places use this eligiblilty check someday?
        // if(time.getTimeStringHHMM24() == "18:00")
        //   this.ui.alert(`
        //   ${time.getTimeStringHHMM24()}    ${shift.name} - ${station.name}
        //   eligible position: ${station.positionPriority.length<1 || station.positionPriority.some(pos=>
        //   pos.enabled && pos.title == this.getPositionById(shift.position)?.name)}
        //   currently undefined: ${currentStation.name == this.defaultStations.undefined.name}
        //   not in training: ${!shift.tags.includes("In training (do not assign to stations)")}
        //   numOfStaff not over max: ${stationCount < station.numOfStaff}`)
        if ( //check if unassigned, not in training, has all required tags, under station count, and assigned to this floor
        currentStation.name == this.defaultStations.undefined.name
            && !shift.tags.includes("In training (do not assign to stations)")
            && station.requiredTags.every(requiredTag => shift.tags.includes(requiredTag))
        // && stationCount < station.numOfStaff
        ) { /*continue*/ }
        else
            return false;
        //ForXhoursperdayforeachstaff
        if (station.hourLimitType == "For X hours per day for each staff") {
            if (!station.hourLimit) {
                console.error(`station ${station.name} has hour limit of ${station.hourLimitType} but an hourLimit of ${station.hourLimit}, all staff always ineligible`);
                return false;
            }
            else if (this.getTotalStationCount(shift, station.name, time) >= station.hourLimit) {
                return false;
            }
        }
        return true;
    }
    stationIsWithinTimeLimits(station, time) {
        //chack day of week
        if (station.days[time.getDay()] == 0)
            return false;
        //check assignduring
        let withinLimit = false;
        if (station.assignDuring == "While open"
            && this.settings.openTime(this.date).getTime() <= time.getTime()
            && time.getTime() < this.settings.closeTime(this.date).getTime())
            withinLimit = true;
        else if (station.assignDuring == "Always")
            withinLimit = true;
        else if (station.assignDuring == "Specific Time") {
            if (!station.limitToStartTime || !station.limitToEndTime) {
                console.error(`station ${station.name} has assignDuring of ${station.assignDuring} but limitToStartTime=${station.limitToStartTime} and limitToEndTime=${station.limitToEndTime}, all staff always ineligible`);
                return false;
            }
            if ((time >= station.limitToStartTime || !station.limitToStartTime) && (time < station.limitToEndTime || !station.limitToEndTime))
                withinLimit = true;
        }
        else if (station.assignDuring == "X to Y hours after open") {
            if (!station.limitXHours || !station.limitYHours) {
                console.error(`station ${station.name} has assignDuring of ${station.assignDuring} but limitXHours=${station.limitXHours} and limitYHours=${station.limitYHours}, all staff always ineligible`);
                return false;
            }
            let startTimeFromOpen = new Date(this.settings.openTime(this.date));
            let endTimeFromOpen = new Date(this.settings.openTime(this.date));
            startTimeFromOpen.addTime(0, station.limitXHours * 60);
            endTimeFromOpen.addTime(0, station.limitYHours * 60);
            if ((time >= startTimeFromOpen || !station.limitXHours) && (time < endTimeFromOpen || !station.limitYHours))
                withinLimit = true;
        }
        else if (station.assignDuring == "X to Y hours before close") {
            if (!station.limitXHours || !station.limitYHours) {
                console.error(`station ${station.name} has assignDuring of ${station.assignDuring} but limitXHours=${station.limitXHours} and limitYHours=${station.limitYHours}, all staff always ineligible`);
                return false;
            }
            let startTimeFromClose = new Date(this.settings.closeTime(this.date));
            let endTimeFromClose = new Date(this.settings.closeTime(this.date));
            startTimeFromClose.addTime(0, -Math.abs(station.limitXHours * 60));
            endTimeFromClose.addTime(0, -Math.abs(station.limitYHours * 60));
            if ((time >= startTimeFromClose || !station.limitXHours) && (time < endTimeFromClose || !station.limitYHours))
                withinLimit = true;
        }
        if (withinLimit) { /*continue*/ }
        else
            return false;
        //check hourlimit
        if (station.hourLimitType == "None" || !station.hourLimit)
            return true;
        if (station.hourLimitType == "For X hours per day total"
            && this.settings.openTime(this.date).getTime() <= time.getTime()
            && time.getTime() < this.settings.closeTime(this.date).getTime()
            && this.getTotalStationCountAllStaff(station.name, time) < station.duration)
            return true;
        if (station.hourLimitType == "For X hours per day for each staff"
            && this.settings.openTime(this.date).getTime() <= time.getTime()
            && time.getTime() < this.settings.closeTime(this.date).getTime()
            // && this.getTotalStationCount(shift, station.name, time) < station.duration
            && this.shifts.some(shift => this.getTotalStationCount(shift, station.name, time) < station.duration))
            return true;
        return false;
    }
    forEachShiftBlock(startTime = this.dayStartTime, endTime = this.dayEndTime, func) {
        for (let time = new Date(startTime); time < endTime; time.addTime(0, 30)) {
            this.shifts.forEach(shift => {
                func(shift, time);
            });
        }
    }
    timelineAssignPics() {
        if (!this.settings.generatePicAssignments)
            return;
        if (this.stations.map(station => station.name).includes("HOP")) { //alt pic timeline generation for central
            for (let time = new Date(this.dayStartTime); time < this.dayEndTime; time.addTime(0, 30)) {
                //get person on HOP station
                for (let shift of this.shifts) {
                    if (shift.getStationAtTime(time).name == "HOP") {
                        shift.setPicStatusAtTime(true, time);
                        break;
                    }
                }
            }
            return;
        }
        this.sortShiftsByNameAlphabetically(this.shifts);
        this.shifts = offset(this.shifts, this.date.getDayOfYear());
        for (let time = new Date(this.dayStartTime); time < this.dayEndTime; time.addTime(0, 30)) {
            let prevTime = new Date(time).addTime(0, -30); //.clamp(this.dayStartTime, new Date(this.dayEndTime).addTime(0,-30))
            let nextTime = new Date(time).addTime(0, 30); //.clamp(this.dayStartTime, new Date(this.dayEndTime).addTime(0,-30))
            if (!this.settings.changeOnTheHour || time.getMinutes() == 0) {
                this.shifts.sort((shiftA, shiftB) => shiftA.countTotalPicHours() - shiftB.countTotalPicHours());
                // console.log(`${time.getTimeStringHHMM12()} - pics sorted by total pic hours, ascending:\n${this.shifts.map(s=>`${s.name.substring(0,9)}, ${s.countTotalPicHours().toFixed(1)} total`).join('\n')}`)
                //sort by descending first to prioritize reassigning current PIC until their max time or conflict is reached
                this.shifts.sort((shiftA, shiftB) => {
                    let aTimeAvailable = Math.min(shiftA.countPicTimeUcomingAvailability(time), 2);
                    //this.getPositionById(shiftA.position).picDurationMax
                    let bTimeAvailable = Math.min(shiftB.countPicTimeUcomingAvailability(time), 2);
                    return bTimeAvailable - aTimeAvailable;
                });
                // console.log(`${time.getTimeStringHHMM12()} - pics sorted by how long available, up to 2hr, descending:\n${this.shifts.map(s=>`${s.name.substring(0,9)}, ${s.countPicTimeUcomingAvailability(time).toFixed(1)}`).join('\n')}`)
                this.shifts.sort((shiftA, shiftB) => shiftB.countPicCurrentDuration(prevTime) - shiftA.countPicCurrentDuration(prevTime));
                // console.log(`${time.getTimeStringHHMM12()} - pics sorted by how long been PIC, descending:\n${this.shifts.map(s=>`${s.name.substring(0,9)}, ${s.countPicCurrentDuration(prevTime).toFixed(1)} total`).join('\n')}`)
                if (time.getTime() != new Date(this.dayEndTime).addTime(0, -30).getTime()) {
                    this.shifts.sort((shiftA, shiftB) => {
                        let aDur = shiftA.countPicCurrentDuration(prevTime);
                        let bDur = shiftB.countPicCurrentDuration(prevTime);
                        if (aDur >= this.getPositionById(shiftA.position).picDurationMax
                            || bDur >= this.getPositionById(shiftB.position).picDurationMax)
                            return aDur - bDur;
                        else
                            return 0;
                    });
                }
                // console.log(`${time.getTimeStringHHMM12()} - pics sorted by moving staff over pic limit to end (except last half hour):\n${this.shifts.map(s=>`${s.name.substring(0,9)}, ${s.countPicCurrentDuration(prevTime).toFixed(1)}, ${this.getPositionById(s.position).picDurationMax} max`).join('\n')}`)
                this.shifts.sort((shiftA, shiftB) => {
                    let aVal = 0;
                    let bVal = 0;
                    // console.log(shiftA.name, shiftA.getStationAtTime(time).name, shiftA.getStationAtTime(nextTime).name, shiftA.countPicCurrentDuration(prevTime))
                    if (shiftA.getStationAtTime(time).name == this.defaultStations.mealBreak.name)
                        aVal--;
                    if (shiftA.getStationAtTime(nextTime).name == this.defaultStations.mealBreak.name && shiftA.countPicCurrentDuration(prevTime) == 0)
                        aVal--;
                    if (shiftA.getStationAtTime(time).name == this.defaultStations.programMeeting.name)
                        aVal--;
                    if (shiftA.getStationAtTime(nextTime).name == this.defaultStations.programMeeting.name && shiftA.countPicCurrentDuration(prevTime) == 0)
                        aVal--;
                    // console.log(shiftB.name, shiftB.getStationAtTime(time).name, shiftB.getStationAtTime(nextTime).name, shiftB.countPicCurrentDuration(prevTime))
                    if (shiftB.getStationAtTime(time).name == this.defaultStations.mealBreak.name)
                        bVal--;
                    if (shiftB.getStationAtTime(nextTime).name == this.defaultStations.mealBreak.name && shiftB.countPicCurrentDuration(prevTime) == 0)
                        bVal--;
                    if (shiftB.getStationAtTime(time).name == this.defaultStations.programMeeting.name)
                        bVal--;
                    if (shiftB.getStationAtTime(nextTime).name == this.defaultStations.programMeeting.name && shiftB.countPicCurrentDuration(prevTime) == 0)
                        bVal--;
                    return bVal - aVal;
                });
                // console.log(`${time.getTimeStringHHMM12()} - pics sorted by moving staff with meals/events now/in next hour to end:\n${this.shifts.map(s=>`${s.name.substring(0,9)}, ${s.countPicCurrentDuration(prevTime).toFixed(1)}]`).join('\n')}`)
            }
            //Assign top result to PIC
            for (const shift of this.shifts) {
                if (shift.getStationAtTime(time).name != this.defaultStations.off.name
                    && shift.isPIC) {
                    shift.setPicStatusAtTime(true, time);
                    break;
                }
            }
        }
    }
    displayTimeline() {
        //Add columns to match >=12hr schedules
        let timeStartCell = this.displayCells.getByName("timeStart");
        if (timeStartCell && this.shifts[0]?.stationTimeline.length > 23) {
            this.deskSheet.insertColumnsAfter(timeStartCell.getColumn(), this.shifts[0]?.stationTimeline.length - 23);
            this.displayCells.update(this.deskSheet);
        }
        //Add times to timeline - need to test if this works for <830am >8pm timelines
        this.displayCells.getAllByName('timeStart').forEach(startRange => {
            let values = [];
            for (let time = new Date(this.dayStartTime); time < this.dayEndTime; time.addTime(0, 30)) {
                values.push(time.toLocaleTimeString([], { hour: "numeric", minute: "2-digit", hour12: true }).replace('AM', '').replace('PM', '').replace(' ', ''));
            }
            let row = this.deskSheet.getRange(startRange.getRow(), startRange.getColumn(), 1, values.length);
            row.setValues([values]); //for some reason, if this doesn't get called, the happeningTodayRichTextArray .merge fails: "Exception: You must select all cells in a merged range to merge or unmerge them."
        });
        // }
        performanceLog("display timline - time display");
        this.shifts.concat(this.annotationEvents);
        //Merge duplicate shifts
        let displayShifts = [];
        let duplicateSets = [];
        let filteredShifts = undefined;
        if (this.settings.alwaysShowAllStaff || this.settings.alwaysShowBranchManager || this.settings.alwaysShowAssistantBranchManager)
            filteredShifts = this.shifts;
        else
            filteredShifts = this.shifts.filter(shift => !shift.stationTimeline.every(station => [this.defaultStations.off.name, /*this.defaultStations.undefined.name,*/ this.defaultStations.off.name, this.defaultStations.offFloorStation.name].includes(station.name)));
        filteredShifts.forEach(shift => {
            let duplicates = filteredShifts.filter(s => s.name == shift.name && s.floor.name == shift.floor.name && s.startTime.getTime() == shift.startTime.getTime());
            if (duplicates[0].position == 0) //don't merge eventshifts
                displayShifts.push(shift);
            else if (duplicates.length == 1)
                displayShifts.push(duplicates[0]);
            else if (duplicates.length > 1 && !duplicateSets.some(set => set[0]?.name == shift.name))
                duplicateSets.push(duplicates);
        });
        for (let set of duplicateSets) {
            // this.ui.alert(set.map(shift=>`${shift.name}: ${shift.stationTimeline.map(stat=>stat.name.substring(0,6)).join(', ')}`).join('\n'))
            for (let i = 1; i < set.length; i++) {
                let mainTimeline = set[0].stationTimeline;
                let dupeTimeline = set[i].stationTimeline;
                for (let j = 0; j < mainTimeline.length; j++) {
                    let offFloor = this.defaultStations.offFloorStation.name;
                    if (mainTimeline[j].name == offFloor && dupeTimeline[j].name != offFloor)
                        mainTimeline[j] = dupeTimeline[j];
                }
            }
            // this.ui.alert(set.map(shift=>`${shift.name}: ${shift.stationTimeline.map(stat=>stat.name.substring(0,6)).join(', ')}`).join('\n'))
            displayShifts.push(set[0]);
        }
        //Remove unnecessary notes caused by switching back and forth in same half hour
        this.shifts.forEach(shift => {
            for (let i = 0; i < shift.noteTimeline.length; i++) {
                if (shift.noteTimeline[i] != '' && shift.stationTimeline[i].name != this.defaultStations.offFloorStation.name) {
                    shift.noteTimeline[i] = '';
                }
            }
        });
        this.sortShiftsForDisplay(displayShifts);
        // this.ui.alert(displayShifts.map(shift=>shift.floor.name+'--'+shift.positionGroup+'--'+shift.name).join('\n'))    
        //todo: sort by whether person is working, if there's a setting for showing staff that aren't working
        this.floors.sort((a, b) => a.index - b.index);
        this.floors.forEach((floor, i) => {
            let floorShifts = displayShifts.filter(shift => shift.floor?.name == floor.name);
            // this.sortShiftsForDisplay(floorShifts)
            // console.log(`displaying floor ${floor.name}`)
            //Add rows to match number of shifts
            if (floorShifts.length > 1)
                this.deskSheet.insertRowsAfter(this.displayCells.getAllByName('shiftName')[i].getRow(), floorShifts.length - 1);
            this.displayCells.update(this.deskSheet);
            performanceLog("display timline - add shift rows");
            //Fill in columns
            mergeConsecutiveInColumn(//hate this syntax, but can't extend GAS classes
            this.displayCells.getAllByNameColumn('shiftPosition', '', floorShifts.length)[i]
                ?.setValues(floorShifts.map(s => [s.positionGroup])));
            // ?.setValues(floorShifts.map(s=>[this.getPositionHierarchyIndex(s.position) >= this.getPositionHierarchyIndex(this.getPositionByName("Associate Library Specialist").id) ? 'X':''])))
            this.displayCells.getAllByNameColumn('shiftName', '', floorShifts.length)[i]
                // ?.setValues(floorShifts.map(s=>[this.shortenFullName(s.name)]))
                ?.setValues(floorShifts.map(s => [this.shortenFullName(s.name)
                    + (s.tags.includes("Genealogy") ? 'ᴳ' : '')
                    + (this.settings.locationID == 5786790 && s.tags.includes("Do Space") ? 'ᴰ' : '')
                    + ([11534158, 11534159].includes(s.position) ? '*' : '')
            ]));
            this.displayCells.getAllByNameColumn('shiftTime', '', floorShifts.length)[i]
                ?.setValues(floorShifts.map(s => [
                (s.startTime?.getTime() - s.endTime?.getTime() == 0 || s.startTime == undefined || s.endTime == undefined) ?
                    '' : //for all day events that are loaded as starting and ending at 1, don't display time
                    s.startTime.getTimeStringHH12()
                        + '-' +
                        s.endTime.getTimeStringHH12()
            ]));
            performanceLog("display timline - shift info columns");
            //Display station colors
            let colorArr = floorShifts.map(shift => shift.stationTimeline.map(station => station.color));
            let noteArr = floorShifts.map(shift => shift.noteTimeline);
            if (floorShifts.length > 0) {
                let timelineRange = this.displayCells.getAllByName2D('shiftStationGridStart', '', floorShifts.length, floorShifts[0].stationTimeline.length)[i];
                timelineRange.setBackgrounds(colorArr);
                timelineRange.setValues(noteArr);
            }
            performanceLog("display timline - station colors");
            //Add event links
            let stationGridStart = this.displayCells.getAllByName('shiftStationGridStart', '')[i];
            floorShifts.forEach((shift, i) => {
                shift.events.forEach(event => {
                    if (!(shift.startTime.getTime() - shift.endTime.getTime() == 0 && event.getDurationInHours() > 22)) { //don't add event links for event that lasts all day and isn't assigned to any staff
                        let eventStart = event.getDurationInHours() > 22 ? shift.startTime.getTime() : event.startTime.getTime();
                        let eventEnd = event.getDurationInHours() > 22 ? shift.endTime.getTime() : event.endTime.getTime();
                        let halfHoursSinceDayStart = Math.round((eventStart - this.dayStartTime.getTime()) / 3600000 * 2);
                        let eventLengthInHalfHours = Math.round((eventEnd - eventStart) / 3600000 * 2);
                        this.deskSheet.getRange(stationGridStart.getRow() + i, stationGridStart.getColumn() + halfHoursSinceDayStart, 1, eventLengthInHalfHours)
                            .setValue(`=HYPERLINK("${event.gCalUrl}","...")`)
                            .setFontColor(this.defaultStations.programMeeting.color);
                    }
                });
            });
        });
        performanceLog("display timline - event");
    }
    displayStationKey(displayCells) {
        this.floors.forEach((floor, i) => {
            let stationsFilteredForDisplay = this
                .removeDuplicateStations(this.stations.filter(s => s.name != 'undefined' && (s.floor == undefined || s.floor == "" || s.floor == floor.name)))
                //don't show off, or off floor unless we're at central
                .filter(s => ![this.defaultStations.off.name, "Service Desk (Do Space)"].includes(s.name) && (this.settings.locationID == 5786790 || s.name != this.defaultStations.offFloorStation.name));
            displayCells.getAllByNameColumn('stationColor', '', stationsFilteredForDisplay.length)[i]
                .setBackgrounds(stationsFilteredForDisplay.map(s => [s.color]));
            displayCells.getAllByNameColumn('stationName', '', stationsFilteredForDisplay.length)[i]
                .setValues(stationsFilteredForDisplay.map(s => [s.name]));
        });
    }
    removeDuplicateStations(stations) {
        let filteredArr = [];
        stations.forEach(station => {
            if (!filteredArr.some(newStation => newStation.name == station.name))
                filteredArr.push(station);
        });
        return filteredArr;
    }
    displayDuties(displayCells) {
        //clone so that we can keep track of inferred start/end time properties without mutating original
        let filteredDutyLists = JSON.parse(JSON.stringify(this.settings.dutyLists.filter(dutyList => (dutyList.days[this.date.getDay()] != 0))));
        if (filteredDutyLists.length > 0) { //redundant now that theres that min check below?
            this.sortShiftsByFairRotation(this.shifts);
            filteredDutyLists.forEach(dutyList => {
                dutyList.startTime = this.dayStartTime;
                dutyList.endTime = this.dayEndTime;
                if (dutyList.limitType == "before open") {
                    let xy = [
                        new Date(this.settings.openTime(this.date)).addTime(0, -dutyList.limitXHours * 60),
                        new Date(this.settings.openTime(this.date)).addTime(0, -dutyList.limitYHours * 60)
                    ];
                    dutyList.startTime = getEarliest(xy);
                    dutyList.endTime = getLatest(xy);
                }
                else if (dutyList.limitType == "after open") {
                    let xy = [
                        new Date(this.settings.openTime(this.date)).addTime(0, dutyList.limitXHours * 60),
                        new Date(this.settings.openTime(this.date)).addTime(0, dutyList.limitYHours * 60)
                    ];
                    dutyList.startTime = getEarliest(xy);
                    dutyList.endTime = getLatest(xy);
                }
                else if (dutyList.limitType == "before close") {
                    let xy = [
                        new Date(this.settings.closeTime(this.date)).addTime(0, -dutyList.limitXHours * 60),
                        new Date(this.settings.closeTime(this.date)).addTime(0, -dutyList.limitYHours * 60)
                    ];
                    dutyList.startTime = getEarliest(xy);
                    dutyList.endTime = getLatest(xy);
                }
                let shiftsWithinTimeLimit = [];
                for (let time = new Date(dutyList.startTime); time < dutyList.endTime; time.addTime(0, 30)) {
                    this.shifts.forEach(shift => {
                        // console.log(`${dutyList.title}: ${shift.name}\n${shift.getStationAtTime(time)?.name}: ${![this.defaultStations.mealBreak.name, this.defaultStations.off.name, this.defaultStations.programMeeting.name, this.defaultStations.offFloorStation.name, "HOP"].includes(shift.getStationAtTime(time)?.name)}\n${!shift.tags.includes("In training (do not assign to stations)")}\n${shift.getStationAtTime(time)?.floor}: ${shift.getStationAtTime(time)?.floor == dutyList.floor}, ${shift.getStationAtTime(time)?.floor == "undefined"}, ${shift.getStationAtTime(time)?.floor == undefined}`)
                        if (![this.defaultStations.mealBreak.name, this.defaultStations.off.name, this.defaultStations.programMeeting.name, this.defaultStations.offFloorStation.name, "HOP"]
                            .includes(shift.getStationAtTime(time)?.name)
                            && !shift.tags.includes("In training (do not assign to stations)")
                            && (shift.getStationAtTime(time)?.floor == dutyList.floor || this.floors.length <= 1)) {
                            shiftsWithinTimeLimit.push(shift);
                        }
                    });
                }
                // console.log(`${dutyList.title}:\n${shiftsWithinTimeLimit.map(shift=>shift.name).join('\n')}`)
                let clerkPositions = [11534162, 11534163, 11762122];
                dutyList.duties.forEach((duty) => {
                    //find first shift in shiftsWithinTimeLimit who meets staffType.... why am I finding and not just filtering sWTL?
                    let firstEligibleShift = this.shifts.find(shift => {
                        let eligibleStaff = shiftsWithinTimeLimit
                            .filter(s => {
                            if (duty.staffType == "All staff" || duty.staffType == "Aides preferred")
                                return true;
                            else if (duty.staffType == "Aides only" && s.position == 11534165)
                                return true;
                            else if (duty.staffType == "All except Aides" && s.position != 11534165)
                                return true;
                            else if (duty.staffType == "Clerks only" && clerkPositions.includes(s.position))
                                return true;
                            else if (duty.staffType == "PICs only" && s.isPIC)
                                return true;
                            return false;
                        });
                        let eligibleAides = shiftsWithinTimeLimit.filter(s => s.position == 11534165);
                        if (duty.staffType == "Aides preferred" && eligibleAides.length > 0)
                            return eligibleAides.some(s => s?.name == shift?.name);
                        let eligibleClerks = shiftsWithinTimeLimit.filter(s => clerkPositions.includes(s.position));
                        if (duty.staffType == "Clerks preferred" && eligibleClerks.length > 0)
                            return eligibleClerks.some(s => s?.name == shift?.name);
                        return eligibleStaff.some(s => s?.user_id == shift?.user_id);
                    });
                    if (firstEligibleShift != undefined) {
                        //assign first eligible staff
                        duty.staffName = firstEligibleShift.name; //+ (dutiesStaffShifts[0].isPIC?'*':'')
                        //move staff to end of assignment queue
                        this.shifts.sort((shiftA, shiftB) => {
                            return shiftA.user_id == firstEligibleShift.user_id ? 1 : shiftB.user_id == firstEligibleShift.user_id ? -1 : 0;
                        });
                    }
                    else
                        duty.staffName = ""; //"no_eligible_staff_available!"
                });
            });
            let listTitleCells = displayCells.getAllByName('dutyListTitle', '');
            let listDutiesCells = displayCells.getAllByName('dutyTitle');
            let listStaffCells = displayCells.getAllByName('dutyStaff');
            let listCheckCells = displayCells.getAllByName('dutyCheck');
            let numOfCompleteGroups = 0;
            if (filteredDutyLists.length > 0 && (!listTitleCells || !listDutiesCells || !listStaffCells || !listCheckCells))
                this.ui.alert("Error: There is one or more lists of duties in the settings, but nowhere in the template to place them (missing/incomplete display cell group).\n\nContact Corson candroski@omahalibrary.org for help setting up your template.");
            else
                numOfCompleteGroups = Math.min(filteredDutyLists.length, listTitleCells.length, listDutiesCells.length, listStaffCells.length, listCheckCells.length);
            //add rows for each duty list, only adding length of longest list in same row as others
            let indOfGroupsInRow = [];
            for (let i = 0; i < numOfCompleteGroups - 1; i++) {
                if (i == 0)
                    indOfGroupsInRow.push(i);
                if (listDutiesCells[i].getRow() == listDutiesCells[i + 1].getRow())
                    indOfGroupsInRow.push(i + 1);
                else {
                    let maxLengthInRow = Math.max(...(indOfGroupsInRow.map(i => filteredDutyLists[i] == undefined ? 0 : filteredDutyLists[i].duties.length)));
                    this.deskSheet.insertRowsAfter(listDutiesCells[indOfGroupsInRow[0]].getRow(), maxLengthInRow);
                    displayCells.update(this.deskSheet);
                    listTitleCells = displayCells.getAllByName('dutyListTitle', '');
                    listDutiesCells = displayCells.getAllByName('dutyTitle');
                    listStaffCells = displayCells.getAllByName('dutyStaff');
                    listCheckCells = displayCells.getAllByName('dutyCheck');
                    indOfGroupsInRow = [i + 1];
                }
            }
            for (let i = 0; i < numOfCompleteGroups; i++) {
                let dutyList = filteredDutyLists[i];
                let titleCell = listTitleCells[i];
                let dutyRange = this.deskSheet.getRange(listDutiesCells[i].getRow(), listDutiesCells[i].getColumn(), dutyList.duties.length, 1);
                let staffRange = this.deskSheet.getRange(listStaffCells[i].getRow(), listStaffCells[i].getColumn(), dutyList.duties.length, 1);
                let checkRange = this.deskSheet.getRange(listCheckCells[i].getRow(), listCheckCells[i].getColumn(), dutyList.duties.length, 1);
                titleCell.setValue(`${dutyList.title} ${dutyList.startTime?.toLocaleTimeString('en', { hour: 'numeric', minute: 'numeric' }).replace(" AM", "").replace(" PM", "")} - ${dutyList.endTime?.toLocaleTimeString('en', { hour: 'numeric', minute: 'numeric' })}`);
                dutyRange.setValues(dutyList.duties.map(duty => [duty.title]));
                staffRange.setValues(dutyList.duties.map(duty => [this.shortenFullName(duty.staffName || "?") + (duty.staffName?.includes('*') ? '*' : '')]));
                checkRange.insertCheckboxes();
            }
        }
    }
    logDeskData(description, description2 = " ") {
        this.sortShiftsForDisplay(this.shifts);
        if (!this.settings.verboseLog)
            return;
        let rowHTML = this.shifts.map((shift, shiftI) => `${shift.floor.index}-${shift.name.replace('📣', 'Announce').substring(0, 8).padEnd(9, '.').replaceAll(' ', '.')}-${this.getPositionById(shift.position).abbreviation || "???"}` + shift.stationTimeline.map((station, stationI) => {
            let time = new Date(this.dayStartTime.getTime() + stationI * 1000 * 60 * 30);
            return `<span class="outline" title="${time.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" })}&#10${station.name}\n${station.floor}"; style="color:${station.color}">◼</span>`;
        }).join(''));
        for (let i = rowHTML.length - 1; i > 0; i--) {
            if (rowHTML[i][0] != rowHTML[Math.min(rowHTML.length - 1, i + 1)][0])
                rowHTML[i] += "<br><br>";
        }
        this.logDeskDataRecord.push(description + "///" + rowHTML.join('<br>') + "///" + description2);
        // this.logDeskDataRecord.push('     ' + description + '<br><br>' + s.join('<br>') )
    }
    popupDeskDataLog() {
        if (this.settings.verboseLog) {
            var htmlTemplate = HtmlService.createTemplate(`<style>
        .mrtable {
          border-collapse: collapse;
          font-size: 12px;
          text-align: center;
        }
        .mrtableth{
          background: #5f5f5f;
          color: white; height: 28px;
        }
        .mrtable span{
          padding: 4px 8px;
        }
        .mrtable td:hover{
          background: #f3edda;
          border: 1px solid #ffd350;
          cursor: help;
        }
        .opp{
          display: flex;
          justify-content: space-between;
        }
        .opp span:nth-of-type(2){
          color: midnightblue;
          background: linear-gradient(0deg, #939b5e5e, transparent);
        }
        .outline {
          color: white;
          text-shadow: -1px -1px 0 #393939, 1px -1px 0 #393939, -1px 1px 0 #393939, 1px 1px 0 #393939;
          font-size: 32px;
          letter-spacing: -7px;
          position: relative;
          top: 7px;
        }
        .outline:hover {
          text-shadow: -3px -3px 0 #ff0000, 3px -3px 0 #ff0000, -3px 3px 0 #ff0000, 3px 3px 0 #ff0000;
          z-index: 99;
          position: relative;
          cursor: help;
        }
        </style>
        <div id="heading" style="font-family: monospace; font-size: large">loading...</div>
        <br>
        <div id="timelineDisplay" style="font-family: monospace; font-size: large; line-height: 0.5">loading...</div>
        <br>
        <input type="range" id="animSlider" name="step" min="0" max="10" style="width: 550px;"/>
        <br>
        <div id="description" style="font-family: monospace; font-size: large">loading...</div>
        <script>
        var logDeskDataRecord = <?!= JSON.stringify(logDeskDataRecord) ?>;
        function initialize(){
          logDeskDataRecord = logDeskDataRecord.map(s=>s.replaceAll('&lt;','<').replaceAll('&gt;','>'))
          let timelineDisplay = document.getElementById("timelineDisplay")
          let heading = document.getElementById("heading")
          let description = document.getElementById("description")
          let animSlider = document.getElementById("animSlider")
          animSlider.min = 0
          animSlider.max = logDeskDataRecord.length-1
          animSlider.value = logDeskDataRecord.length-1
          heading.innerText = "initializing"
          timelineDisplay.innerText = "initializing"
          description.innerText = "initializing"
          heading.innerHTML = logDeskDataRecord[logDeskDataRecord.length-1].split("///")[0]
          timelineDisplay.innerHTML = logDeskDataRecord[logDeskDataRecord.length-1].split("///")[1]
          description.innerHTML = logDeskDataRecord[logDeskDataRecord.length-1].split("///")[2]
          animSlider.addEventListener("input", (e) =>{
            heading.innerHTML = logDeskDataRecord[animSlider.value].split("///")[0]
            timelineDisplay.innerHTML = logDeskDataRecord[animSlider.value].split("///")[1]
            description.innerHTML = logDeskDataRecord[animSlider.value].split("///")[2]
            console.log()
          })
        }
        window.onload = initialize
        </script>`);
            htmlTemplate.logDeskDataRecord = this.logDeskDataRecord;
            var htmlOutput = htmlTemplate.evaluate().setSandboxMode(HtmlService.SandboxMode.IFRAME).setWidth(1000).setHeight(1000);
            this.ui.showModalDialog(htmlOutput, 'Timeline Debug');
        }
    }
    shortenFullName(name) {
        if (!name.includes(' '))
            name += ' NoLastName';
        let nameList = this.allOplNames.map(name => name.includes(' ') ? name : name + ' NoLastName');
        for (let i = 0; i < name.length; i++) {
            if (i == name.length - 1)
                return name.split(' ')[0];
            if (nameList.filter(n => n.split(' ')[0] + n.split(' ')[1].substring(0, i) == name.split(' ')[0] + name.split(' ')[1].substring(0, i)).length > 1)
                continue;
            return (name.split(' ')[0] + ' ' + name.split(' ')[1].substring(0, i)).trim();
        }
        return name;
    }
}
class Station {
    constructor(id = -1, color = "#ffffff", name, numOfStaff = 1, floor = null, positionPriority = [], duration = 2, hourLimit = null, hourLimitType = "None", assignDuring = "While open", limitXHours = 0, limitYHours = 0, limitToStartTime = null, limitToEndTime = null, days = [1, 1, 1, 1, 1, 1, 1], requiredTags = [], preferredTags = []) {
        this.id = id;
        this.color = color;
        this.name = name;
        this.floor = floor;
        this.positionPriority = positionPriority;
        this.duration = duration;
        this.hourLimit = hourLimit;
        this.hourLimitType = hourLimitType;
        this.assignDuring = assignDuring;
        this.limitXHours = limitXHours;
        this.limitYHours = limitYHours;
        this.limitToStartTime = limitToStartTime;
        this.limitToEndTime = limitToEndTime;
        this.numOfStaff = numOfStaff;
        this.days = days,
            this.requiredTags = requiredTags,
            this.preferredTags = preferredTags;
    }
}
class ShiftEvent {
    constructor(title, startTime, endTime, gCalUrl) {
        this.title = title;
        this.startTime = startTime;
        this.endTime = endTime;
        this.gCalUrl = gCalUrl;
    }
    getDurationInHours() {
        return Math.abs(this.endTime.getTime() - this.startTime.getTime()) / 3600000;
    }
}
class Shift {
    constructor(deskSchedule, user_id, name, email = "dev@omahalibrary.org", startTime, endTime, events = [], idealMealTime = null, position = 0, positionGroup = "", tags = [], stationTimeline = [], noteTimeline = [], picTimeline = []) {
        this.deskSchedule = deskSchedule;
        this.user_id = user_id;
        this.name = name;
        this.email = email;
        this.startTime = startTime;
        this.endTime = endTime;
        this.events = events;
        this.idealMealTime = idealMealTime;
        this.position = position;
        this.positionGroup = positionGroup;
        this.tags = tags;
        this.stationTimeline = stationTimeline;
        this.noteTimeline = noteTimeline;
        this.picTimeline = picTimeline;
        this.floor = deskSchedule.floors[0];
    }
    get isPIC() {
        return this.tags.includes('PIC');
    }
    get durationInHours() {
        return (this.endTime.getTime() - this.startTime.getTime()) / (1000 * 60 * 60);
    }
    getStationAtTime(time) {
        let halfHoursSinceDayStartTime = Math.round((time.getTime() - this.deskSchedule.dayStartTime.getTime()) / 1000 / 60 / 60 * 2);
        if (halfHoursSinceDayStartTime < 0 || halfHoursSinceDayStartTime >= this.stationTimeline.length)
            return this.deskSchedule.defaultStations.off;
        return this.stationTimeline[halfHoursSinceDayStartTime];
    }
    getPicStatusAtTime(time) {
        let halfHoursSinceDayStartTime = Math.round((time.getTime() - this.deskSchedule.dayStartTime.getTime()) / 1000 / 60 / 60 * 2);
        if (halfHoursSinceDayStartTime < 0 || halfHoursSinceDayStartTime >= this.stationTimeline.length)
            return false;
        return this.picTimeline[halfHoursSinceDayStartTime] ? true : false;
    }
    setStationAtTime(station, time) {
        let halfHoursSinceDayStartTime = Math.round((time.getTime() - this.deskSchedule.dayStartTime.getTime()) / 1000 / 60 / 60 * 2);
        if (halfHoursSinceDayStartTime < 0 || halfHoursSinceDayStartTime >= this.stationTimeline.length)
            console.error("cannont setStationAtTime", time, "is before dayStartTime", this.deskSchedule.dayStartTime, "or after dayEndTime", this.deskSchedule.dayStartTime);
        else
            this.stationTimeline[halfHoursSinceDayStartTime] = station;
    }
    setNoteAtTime(note, time) {
        let halfHoursSinceDayStartTime = Math.round((time.getTime() - this.deskSchedule.dayStartTime.getTime()) / 1000 / 60 / 60 * 2);
        if (halfHoursSinceDayStartTime < 0 || halfHoursSinceDayStartTime >= this.stationTimeline.length)
            console.error("cannont setStationAtTime", time, "is before dayStartTime", this.deskSchedule.dayStartTime, "or after dayEndTime", this.deskSchedule.dayStartTime);
        else
            this.noteTimeline[halfHoursSinceDayStartTime] = note;
    }
    setStationDuringTimeRange(station, startTime, endTime) {
        for (let time = new Date(startTime); time < endTime; time.addTime(0, 30)) {
            this.setStationAtTime(station, time);
        }
    }
    setPicStatusAtTime(status, time) {
        let halfHoursSinceDayStartTime = Math.round((time.getTime() - this.deskSchedule.dayStartTime.getTime()) / 1000 / 60 / 60 * 2);
        if (halfHoursSinceDayStartTime < 0 || halfHoursSinceDayStartTime >= this.stationTimeline.length)
            console.error("cannont setStationAtTime", time, "is before dayStartTime", this.deskSchedule.dayStartTime, "or after dayEndTime", this.deskSchedule.dayStartTime);
        else
            this.picTimeline[halfHoursSinceDayStartTime] = status ? 1 : 0;
    }
    countHowLongAtStation(stationName, time) {
        let currentStation = this.getStationAtTime(time).name;
        if (currentStation !== stationName)
            return 0; //if 
        let count = 0;
        for (let prevTime = new Date(time); prevTime >= this.startTime; prevTime.addTime(0, -30)) {
            if (this.getStationAtTime(prevTime).name === currentStation)
                count += 0.5;
            else
                break;
        }
        return count;
    }
    countHowLongAtCurrentStation(time) {
        let currentStation = this.getStationAtTime(time).name;
        let count = 0;
        for (let prevTime = new Date(time); prevTime >= this.startTime; prevTime.addTime(0, -30)) {
            if (this.getStationAtTime(prevTime).name === currentStation)
                count += 0.5;
            else
                break;
        }
        return count;
    }
    countHowLongOverAssignmentLength(stationName, time) {
        let hoursAtCurrentStation = this.countHowLongAtStation(stationName, time);
        let maxHoursAtCurrentStation = this.deskSchedule.getStation(stationName)?.duration || 0;
        let hoursPastAssignmentLength = hoursAtCurrentStation < maxHoursAtCurrentStation ? -1 : hoursAtCurrentStation - maxHoursAtCurrentStation;
        return hoursPastAssignmentLength;
    }
    countTotalTimeAtStation(stationName, beforeTime = this.deskSchedule.dayEndTime, afterTime = this.deskSchedule.dayStartTime) {
        let count = 0;
        let firstTimeToCheck = new Date(beforeTime);
        firstTimeToCheck.addTime(0, -30);
        for (let time = firstTimeToCheck; time >= afterTime; time.addTime(0, -30)) {
            if (this.getStationAtTime(time).name === stationName)
                count += 0.5;
        }
        return count;
    }
    countTotalTimeOffDesk(beforeTime = this.deskSchedule.dayEndTime, afterTime = this.deskSchedule.dayStartTime) {
        let count = this.countTotalTimeAtStation(this.deskSchedule.defaultStations.available.name, beforeTime, afterTime)
            +
                this.countTotalTimeAtStation("Shelving", beforeTime, afterTime)
            +
                this.countTotalTimeAtStation(this.deskSchedule.defaultStations.programMeeting.name, beforeTime, afterTime) / 2;
        return count;
    }
    countAvailabilityLength(start = this.startTime, end = this.endTime) {
        let count = 0;
        for (let time = new Date(start); time < end; time.addTime(0, 30)) {
            if (this.getStationAtTime(time).name === "Available" || this.getStationAtTime(time).name == "undefined")
                count += 0.5;
            else
                break;
        }
        return count;
    }
    countTotalPicHours() {
        return this.picTimeline.reduce((acc, cur) => acc + (cur ? 0.5 : 0), 0);
    }
    countPicCurrentDuration(currentTime) {
        let count = 0;
        for (let time = new Date(currentTime); time >= this.startTime; time.addTime(0, -30)) {
            if (this.getPicStatusAtTime(time) === true)
                count += 0.5;
            else
                break;
        }
        return count;
    }
    countPicTimeUcomingAvailability(currentTime) {
        let count = 0;
        for (let time = new Date(currentTime); time < this.endTime; time.addTime(0, 30)) {
            let currentStation = this.getStationAtTime(time).name;
            if (currentStation != this.deskSchedule.defaultStations.off.name
                && currentStation != this.deskSchedule.defaultStations.mealBreak.name
                && currentStation != this.deskSchedule.defaultStations.programMeeting.name)
                count += 0.5;
            else
                break;
        }
        return count;
    }
    moveToFloor(floor, time) {
        // SpreadsheetApp.getUi().alert(`moving ${this.name} from ${this.floor.name} to ${floor.name}`)
        if (this.startTime.getTime() == time.getTime()) {
            this.floor = floor;
            return this;
        }
        else {
            //create new shift from givingshift
            let newShift = new Shift(this.deskSchedule, this.user_id, this.name, this.email, this.startTime, this.endTime, [...this.events], this.idealMealTime, this.position, this.positionGroup, [...this.tags], [...this.stationTimeline], [...this.noteTimeline], [...this.picTimeline]);
            //new shift - set floor to taking floor, set all prior station timeline to covering
            newShift.floor = floor;
            newShift.setStationDuringTimeRange(this.deskSchedule.defaultStations.offFloorStation, newShift.startTime, time);
            newShift.setNoteAtTime(this.floor.name.split(' ')[0], newShift.startTime);
            //old shift - set all current and following station timeline to covering
            this.setStationDuringTimeRange(this.deskSchedule.defaultStations.offFloorStation, new Date(Math.max(time.getTime(), newShift.startTime.getTime())), newShift.endTime);
            this.setNoteAtTime(floor.name.split(' ')[0], time);
            //add new shift to schedule and return
            this.deskSchedule.shifts.push(newShift);
            return newShift;
        }
    }
}
class WiwData {
    constructor() {
        this.shifts = [];
        this.annotations = [];
        this.positions = [];
        this.users = [];
        this.tagsUsers = [];
        this.tags = [];
    }
}
class CellCoords {
    constructor(row = 0, col = 0) {
        this.row = row;
        this.col = col;
    }
    get a1() { return IndexToA1(this.col) + this.row.toString(); }
}
class DisplayCell {
    constructor(name, floor, row, col) {
        this.name = name;
        this.floor = floor;
        this.cellCoords = new CellCoords(row, col);
    }
    get row() { return this.cellCoords.row; }
    get col() { return this.cellCoords.col; }
    get a1() { return this.cellCoords.a1; }
}
class DisplayCells {
    constructor(deskSheet) {
        this.list = [];
        this.deskSheet = deskSheet;
        this.update(this.deskSheet);
    }
    update(deskSheet) {
        this.deskSheet = deskSheet;
        let notes = this.deskSheet.getRange(1, 1, this.deskSheet.getMaxRows(), this.deskSheet.getMaxColumns()).getNotes();
        this.list = (() => {
            let result = [];
            for (let row = 0; row < notes.length; row++) {
                for (let col = 0; col < notes[row].length; col++) {
                    if (notes[row][col].includes('$$')) {
                        result.push(new DisplayCell(notes[row][col].replace('$$', ''), '', row + 1, col + 1));
                    }
                }
            }
            // log(result)
            return result;
        })();
        //check that required display cells are marked, ui alert if not... loopthrough, make sure all names exist and have int row/col
        const requiredDisplayCells = [
            'date',
            'title',
            'picTimeStart',
            'timeStart',
            'shiftPosition',
            'shiftName',
            'shiftTime',
            'shiftStationGridStart',
            'happeningToday',
            'stationColor',
            'stationName',
            'dutyListTitle',
            'dutyTitle',
            'dutyStaff',
            'dutyCheck'
        ];
        requiredDisplayCells.forEach(n => {
            if (this.list.filter(dc => n === dc.name).length < 1)
                console.error(`display cell name '${n}' is required and isn't found in loaded cells: ${JSON.stringify(this.list)}`);
        });
        this.list.forEach(dc => {
            if (typeof dc.name !== 'string' || dc.name.length < 1)
                console.error(`display cell name is not a string longer than 0: ${JSON.stringify(dc)}`);
            if (typeof dc.row !== 'number' || dc.row < 1)
                console.error(`display cell row is not a number greater than 0: ${JSON.stringify(dc)}`);
            if (typeof dc.col !== 'number' || dc.row < 1)
                console.error(`display cell col is not a number greater than 0: ${JSON.stringify(dc)}`);
        });
    }
    getByName(name, floor = '') {
        let matches = this.list.filter(d => d.name == name);
        // console.log(matches[0], matches[0].a1)
        if (matches.length < 1) {
            console.error(`no display cells with name '${name}' and floor '${floor}' in displayCells:\n${JSON.stringify(this.list)}`);
            console.error(`unable to find display cell name ${name} floor ${floor}!`);
            return undefined;
        }
        else
            return this.deskSheet.getRange(matches[0].a1);
    }
    getAllByName(name, floor = '') {
        let matches = this.list.filter(d => d.name == name);
        if (matches.length < 1) {
            console.error(`no display cells with name '${name}' and floor '${floor}' in displayCells:\n${JSON.stringify(this.list)}`);
            return [];
        }
        else
            return this.deskSheet.getRangeList((matches.map(dc => dc.a1))).getRanges();
    }
    getByNameColumn(name, floor = '', columnLength) {
        if (columnLength < 1)
            return undefined; //avoid error calling getRange on 0 length column
        let matches = this.list.filter(d => d.name == name);
        // console.log(matches[0], matches[0].a1)
        if (matches.length < 1) {
            console.error(`no display cells with name '${name}' and floor '${floor}' in displayCells:\n${JSON.stringify(this.list)}`);
            return undefined;
        }
        else
            return this.deskSheet.getRange(matches[0].row, matches[0].col, columnLength, 1);
    }
    getAllByNameColumn(name, floor = '', columnLength) {
        if (columnLength < 1)
            return []; //avoid error calling getRange on 0 length column
        let matches = this.list.filter(d => d.name == name);
        // console.log(matches[0], matches[0].a1)
        if (matches.length < 1) {
            console.error(`no display cells with name '${name}' and floor '${floor}' in displayCells:\n${JSON.stringify(this.list)}`);
            return [];
        }
        // else return this.deskSheet.getRange(matches[0].row, matches[0].col, columnLength, 1)
        else
            return this.deskSheet.getRangeList(matches.map(match => this.deskSheet.getRange(match.row, match.col, columnLength, 1).getA1Notation())).getRanges();
    }
    getByName2D(name, floor = '', numRows, numColumns) {
        let matches = this.list.filter(d => d.name == name);
        // console.log(matches[0], matches[0].a1)
        if (matches.length < 1) {
            console.error(`no display cells with name '${name}' and floor '${floor}' in displayCells:\n${JSON.stringify(this.list)}`);
            return undefined;
        }
        else
            return this.deskSheet.getRange(matches[0].row, matches[0].col, numRows, numColumns);
    }
    getAllByName2D(name, floor = '', numRows, numColumns) {
        let matches = this.list.filter(d => d.name == name);
        // console.log(matches[0], matches[0].a1)
        if (matches.length < 1) {
            console.error(`no display cells with name '${name}' and floor '${floor}' in displayCells:\n${JSON.stringify(this.list)}`);
            return [];
        }
        else
            return matches.map(match => this.deskSheet.getRange(match.row, match.col, numRows, numColumns));
    }
}
function log(...args) {
    if (verboseLog) {
        console.log.apply(console, args);
    }
}
class Settings {
    constructor(date) {
        if (SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SETTINGS") == null) {
            SpreadsheetApp.getUi().alert("No SETTINGS sheet found.");
            return;
        }
        let settingsJSON = getSettingsJSON();
        Object.assign(this, JSON.parse(settingsJSON, dateTimeReviver));
        function dateTimeReviver(key, value) {
            var a;
            if (typeof value === 'string' && value.includes(":00.000Z")) {
                let revivedDate = new Date(value);
                revivedDate.setDate(date.getDate());
                revivedDate.setMonth(date.getMonth());
                revivedDate.setFullYear(date.getFullYear());
                return revivedDate;
            }
            // value = value === null? undefined : value
            return value;
        }
        verboseLog = this.verboseLog;
    }
    openTime(date) {
        let time = this.openHours[date.getDay()].open.HHMM24toDate(date);
        if (!time) {
            console.error(`deskschedule openTime is undefined.`);
            return new Date(new Date(date).setHours(9, 0, 0, 0));
        }
        return time;
    }
    closeTime(date) {
        let time = this.openHours[date.getDay()].close.HHMM24toDate(date);
        if (!time) {
            console.error(`deskschedule closeTime is undefined.`);
            return new Date(new Date(date).setHours(20, 0, 0, 0));
        }
        return time;
    }
}
function sheetNameFromDate(date, includeYear = false) {
    return `${['SUN', 'MON', 'TUES', 'WED', 'THUR', 'FRI', 'SAT'][date.getDay()]} ${date.getMonth() + 1}.${date.getDate() + (includeYear ? '.' + date.getFullYear() : '')}`;
}
function getScriptProperty(key) {
    let property = PropertiesService.getScriptProperties().getProperty(key);
    if (!property)
        throw Error(`Property ${key} is empty`);
    return property;
}
function getWiwData(token, deskSchedDate, settings) {
    let ui = SpreadsheetApp.getUi();
    let wiwData = new WiwData();
    //Get Token
    if (token == null) {
        const data = {
            email: getScriptProperty("wiwAuthEmail"),
            password: getScriptProperty("wiwAuthPassword")
        };
        let options = {
            method: 'post',
            contentType: 'application/json',
            payload: JSON.stringify(data)
        };
        var response = UrlFetchApp.fetch('https://api.login.wheniwork.com/login', options);
        token = JSON.parse(response.getContentText()).token;
    }
    const options = { headers: { Authorization: 'Bearer ' + token } };
    if (!settings.locationID) {
        ui.alert(`location id missing from settings - go to the SETTINGS sheet and make sure the setting "locationID" has a value from the following:\n\n${JSON.parse(UrlFetchApp.fetch(`https://api.wheniwork.com/2/locations`, options).getContentText()).locations.map((l) => l.name + ': ' + l.id).join('\n')}`, ui.ButtonSet.OK);
        return;
    }
    if (!settings.googleCalendarID)
        ui.alert(`events/meetings google calendar id missing from settings - go to the SETTINGS sheet and make sure the setting "googleCalendarID" has a value. This ID can be found in Google Calendar, click the ⋮ next to your branch calendar > Settings and sharing > integrate calendar > Calendar ID`, ui.ButtonSet.OK);
    let deskSchedDateEnd = new Date(deskSchedDate.getTime() + 86399000);
    wiwData.shifts = JSON.parse(UrlFetchApp.fetch(`https://api.wheniwork.com/2/shifts?location_id=${settings.locationID}&start=${deskSchedDate.toISOString()}&end=${deskSchedDateEnd.toISOString()}`, options).getContentText()).shifts; //change to setDate, getDate+1, currently will break on daylight savings... or make seperate deskSchedDateEnd where you set the time to 23:59:59
    wiwData.annotations = JSON.parse(UrlFetchApp.fetch(`https://api.wheniwork.com/2/annotations?&start_date=${deskSchedDate.toISOString()}&end_date=${deskSchedDateEnd.toISOString()}`, options).getContentText()).annotations; //change to setDate, getDate+1, currently will break on daylight savings
    // log("wiwData.annotations:\n"+JSON.stringify(wiwData.annotations))
    wiwData.positions = JSON.parse(UrlFetchApp.fetch(`https://api.wheniwork.com/2/positions`, options).getContentText()).positions;
    // log("wiwData.positions:\n"+JSON.stringify(wiwData.positions))
    if (wiwData.shifts.length < 1 && wiwData.annotations.length < 0) {
        ui.alert(`There are no shifts or announcements (annotations) published in WhenIWork at location: \n—${settings.locationID} (${settings.locationID})\nbetween\n—${deskSchedDate.toString()}\nand\n—${deskSchedDateEnd.toString()}`);
        return;
    }
    wiwData.users = JSON.parse(UrlFetchApp.fetch(`https://api.wheniwork.com/2/users`, options).getContentText()).users;
    // log('wiwUsers:\n'+JSON.stringify(wiwData.users))
    wiwData.tagsUsers = JSON.parse(UrlFetchApp.fetch(`https://worktags.api.wheniwork-production.com/users`, {
        method: 'post',
        headers: {
            'w-userid': '52574917',
            Authorization: 'Bearer ' + token,
            'Content-Type': 'application/json',
        },
        payload: JSON.stringify({ 'ids': wiwData.users.map(u => u.id.toString()) })
    }).getContentText()).data;
    // log('wiwTagsUsers:\n'+ JSON.stringify(wiwData.tagsUsers))
    wiwData.tags = JSON.parse(UrlFetchApp.fetch(`https://worktags.api.wheniwork-production.com/tags`, {
        method: 'get',
        headers: {
            'w-userid': '52574917',
            Authorization: 'Bearer ' + token,
            'Content-Type': 'application/json',
        }
    }).getContentText()).data;
    // log('wiwTags:\n'+ JSON.stringify(wiwData.tags))
    return wiwData;
}
function IndexToA1(num) {
    return (num / 26 <= 1 ? '' : String.fromCharCode(((Math.floor((num - 1) / 26) - 1) % 26) + 65)) + String.fromCharCode(((num - 1) % 26) + 65);
}
function mergeConsecutiveInRow(range) {
    if (!range)
        return;
    let values = range.getValues();
    // console.log("mergevalues: ", values)
    let startCol = 0;
    for (let col = 0; col < range.getNumColumns(); col++) {
        // console.log(values[0][col], values[0][col+1], values[0][col] == values[0][col+1])
        if (values[0][col] == values[0][col + 1]) { }
        else {
            // console.log('col and col+1 not equal')
            if (startCol < col) {
                // console.log('startCol < col, ',startCol, col, ' merging range: ', range.getRow(), range.getColumn()+startCol, 1, col-startCol+1)
                range.getSheet().getRange(range.getRow(), range.getColumn() + startCol, 1, col - startCol + 1)
                    .mergeAcross();
            }
            startCol = col + 1;
            // console.log('startCol increment, ', startCol, col)
        }
    }
}
function mergeConsecutiveInColumn(range) {
    // console.log(`merging ${range.getA1Notation()}`)
    if (!range)
        return;
    let values = range.getValues();
    // console.log("mergevalues: ", values)
    let startRow = 0;
    for (let row = 0; row < range.getNumRows(); row++) {
        if (values[row][0] == (values[row + 1] || [undefined])[0]) { }
        else {
            // console.log('row and row+1 not equal')
            let r = range.getSheet().getRange(range.getRow() + startRow, range.getColumn(), row - startRow + 1, 1);
            let rval = r.getValue();
            if (startRow < row) {
                // console.log('startRow < row, ',startRow, row, ' merging range: ', range.getRow(), range.getRow()+startRow, 1, row-startRow+1)
                r.mergeVertically();
                if (row - startRow < 3 && r.getValue().length > 3)
                    r.setValue(rval == "Aide" ? rval : rval.substring(0, 3));
            }
            else { //if not consecutive, don't merge and shorten to single letter (Clerk=>C)
                r.setValue(rval.substring(0, 1));
            }
            startRow = row + 1;
            // console.log('startRow increment, ', startRow, row)
        }
    }
}
function parseDate(deskScheduleDate, timeString, earliestHour) {
    let h = parseInt(timeString.split(':')[0]);
    let m = parseInt(timeString.split(':').length > 1 ? timeString.split(':')[1] : '00');
    if (timeString.includes('p') && h < 12)
        h = h + 12; //if includes p ('11pm') add 12 h UNLESS it's 12pm noon
    else if (timeString.includes('a') && h == 12)
        h = 0; //12am midnight
    else
        h = h * 100 + m > earliestHour ? h : h + 12; //if a/p not included, infer from earliest
    let date = new Date(deskScheduleDate);
    date.setHours(h, m);
    return date;
}
function getEarliest(dates) {
    dates.sort((a, b) => a.getTime() - b.getTime());
    return dates[0];
}
function getLatest(dates) {
    dates.sort((a, b) => b.getTime() - a.getTime());
    return dates[0];
}
function offset(arr, offset) {
    arr.push(...arr.splice(0, offset % arr.length));
    return arr;
}
function shuffle(array) {
    let currentIndex = array.length;
    // While there remain elements to shuffle...
    while (currentIndex != 0) {
        // Pick a remaining element...
        let randomIndex = Math.floor(Math.random() * currentIndex);
        currentIndex--;
        // And swap it with the current element.
        [array[currentIndex], array[randomIndex]] = [
            array[randomIndex], array[currentIndex]
        ];
    }
}
function maxDifference(arr) {
    return Math.abs(Math.max(...arr) - Math.min(...arr));
}
function splitToNChunks(originalArray, n) {
    let result = [];
    const copiedArray = [...originalArray];
    for (let i = n; i > 0; i--) {
        result.push(copiedArray.splice(0, Math.ceil(copiedArray.length / i)));
    }
    return result;
}
Date.prototype.addTime = function (hours, minutes = 0, seconds = 0) {
    this.setTime(this.getTime() + hours * 60 * 60 * 1000 + minutes * 60 * 1000 + seconds * 1000);
    return this;
};
Date.prototype.clamp = function (minDate, maxDate) {
    if (this < minDate)
        return minDate;
    else if (this > maxDate)
        return maxDate;
    return this;
};
Date.prototype.getDayOfYear = function () {
    return (Date.UTC(this.getFullYear(), this.getMonth(), this.getDate()) - Date.UTC(this.getFullYear(), 0, 0)) / 24 / 60 / 60 / 1000;
};
Date.prototype.getTimeStringHHMM24 = function () {
    return this.getHours() + ':' + (this.getMinutes() < 10 ? '0' : '') + this.getMinutes();
};
Date.prototype.getTimeStringHHMM12 = function () {
    return this.toLocaleTimeString().split(':').slice(0, 2).join(':');
};
Date.prototype.getTimeStringHH12 = function () {
    let hour = this.toLocaleTimeString().split(':').slice(0, 2)[0];
    let min = this.toLocaleTimeString().split(':').slice(0, 2)[1];
    if (parseInt(min) === 0)
        return this.toLocaleTimeString().split(':')[0];
    else
        return this.toLocaleTimeString().split(':').slice(0, 2).join(':');
};
String.prototype.HHMM24toDate = function (date) {
    if (!date)
        date = new Date();
    let string = this.valueOf();
    if ((/^\d{1,2}\:?\d{2}$/.test(string)))
        return new Date(date.getFullYear(), date.getMonth(), date.getDate(), parseInt(this.split(':')[0]), parseInt(this.split(':')[1]));
    else {
        console.error(`${this} is not a valid HH:MM time string and can't be converted into a date.`);
        return undefined;
    }
};
function NewUID(arr) {
    for (let i = 0; i < 10000; i++) {
        if (arr.every(el => el.id != i)) {
            return i;
        }
    }
    return 0;
}
function circularReplacer() {
    const seen = new WeakSet(); // object
    return (key, value) => {
        value = value === undefined ? null : value;
        if (typeof value === "object" && value !== null) {
            if (seen.has(value)) {
                return;
            }
            seen.add(value);
        }
        return value;
    };
}
function showAnchor(header, message, linkText, url) {
    var html = '<html><body><p>' + message + '</p><br><a href="' + url + '" target="blank" onclick="google.script.host.close()">' + linkText + '</a></body></html>';
    var ui = HtmlService.createHtmlOutput(html);
    SpreadsheetApp.getUi().showModelessDialog(ui, header);
}
function concatRichText(richTextValueArray) {
    // remove the first to start the merge
    let first = richTextValueArray.shift();
    if (!first) {
        console.error("richTextValueArray is empty, unable to concatRichText");
        return SpreadsheetApp.newRichTextValue().setText("");
    }
    let result = first.getText();
    // merge all text into one
    richTextValueArray.forEach(next => result = result + next.getText());
    // put the first back into first place
    richTextValueArray.unshift(first);
    let richText = SpreadsheetApp.newRichTextValue().setText(result);
    let start = 0;
    let end = 0;
    richTextValueArray.forEach(next => {
        let runs = next.getRuns();
        runs.forEach(run => {
            if (run.getText().length > 0 && start + run.getStartIndex() < Math.min(start + run.getEndIndex(), richText.build().getText().length)) {
                richText = richText.setTextStyle(start + run.getStartIndex(), Math.min(start + run.getEndIndex(), richText.build().getText().length), run.getTextStyle());
                if (run.getLinkUrl()) {
                    richText = richText.setLinkUrl(start + run.getStartIndex(), Math.min(start + run.getEndIndex(), richText.build().getText().length), run.getLinkUrl());
                }
                end = run.getEndIndex();
            }
        });
        start = start + end; //+seperator.length 
    });
    return richText;
}
function isNumeric(str) {
    if (typeof str != "string")
        return false; // we only process strings!  
    return !isNaN(Number(str)) && // use type coercion to parse the _entirety_ of the string (`parseFloat` alone does not do this)...
        !isNaN(parseFloat(str)); // ...and ensure strings of whitespace fail
}
function inRange(x, rangeStart, rangeEnd) {
    return ((x - rangeStart) * (x - rangeEnd) <= 0);
}
function roundToTenth(number) {
    return Math.round(number * 10) / 10;
}
//performance log - when func is called, outputs amount of time since it was last called
var prevClock = new Date();
var performanceLogOutput = "";
function performanceLog(description) {
    let newTime = new Date();
    performanceLogOutput += ((newTime.getTime() - prevClock.getTime()) / 1000).toFixed(3) + " sec" + description.padStart(40, '.') + '\n';
    prevClock = newTime;
}
/**
 * Munkres JS https://github.com/addaleax/munkres-js
 *
 * Copyright and License
 * =====================
 *
 * Copyright 2008-2016 Brian M. Clapper
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *   http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
/**

 * A very large numerical value which can be used like an integer
 * (i. e., adding integers of similar size does not result in overflow).
 */
var MAX_SIZE = Number.MAX_SAFE_INTEGER / 2 || ((1 << 26) * (1 << 26));
/**
 * A default value to pad the cost matrix with if it is not quadratic.
 */
var DEFAULT_PAD_VALUE = 0;
// ---------------------------------------------------------------------------
// Classes
// ---------------------------------------------------------------------------
/**
 * Calculate the Munkres solution to the classical assignment problem.
 * See the module documentation for usage.
 * @constructor
 */
function Munkres() {
    this.C = null;
    this.row_covered = [];
    this.col_covered = [];
    this.n = 0;
    this.Z0_r = 0;
    this.Z0_c = 0;
    this.marked = null;
    this.path = null;
}
/**
 * Pad a possibly non-square matrix to make it square.
 *
 * @param {Array} matrix An array of arrays containing the matrix cells
 * @param {Number} [pad_value] The value used to pad a rectangular matrix
 *
 * @return {Array} An array of arrays representing the padded matrix
 */
Munkres.prototype.pad_matrix = function (matrix, pad_value) {
    pad_value = pad_value || DEFAULT_PAD_VALUE;
    var max_columns = 0;
    var total_rows = matrix.length;
    var i;
    for (i = 0; i < total_rows; ++i)
        if (matrix[i].length > max_columns)
            max_columns = matrix[i].length;
    total_rows = max_columns > total_rows ? max_columns : total_rows;
    var new_matrix = [];
    for (i = 0; i < total_rows; ++i) {
        var row = matrix[i] || [];
        var new_row = row.slice();
        // If this row is too short, pad it
        while (total_rows > new_row.length)
            new_row.push(pad_value);
        new_matrix.push(new_row);
    }
    return new_matrix;
};
/**
 * Compute the indices for the lowest-cost pairings between rows and columns
 * in the database. Returns a list of (row, column) tuples that can be used
 * to traverse the matrix.
 *
 * **WARNING**: This code handles square and rectangular matrices.
 * It does *not* handle irregular matrices.
 *
 * @param {Array} cost_matrix The cost matrix. If this cost matrix is not square,
 *                            it will be padded with DEFAULT_PAD_VALUE. Optionally,
 *                            the pad value can be specified via options.padValue.
 *                            This method does *not* modify the caller's matrix.
 *                            It operates on a copy of the matrix.
 * @param {Object} [options] Additional options to pass in
 * @param {Number} [options.padValue] The value to use to pad a rectangular cost_matrix
 *
 * @return {Array} An array of ``(row, column)`` arrays that describe the lowest
 *                 cost path through the matrix
 */
Munkres.prototype.compute = function (cost_matrix, options) {
    options = options || {};
    options.padValue = options.padValue || DEFAULT_PAD_VALUE;
    this.C = this.pad_matrix(cost_matrix, options.padValue);
    this.n = this.C.length;
    this.original_length = cost_matrix.length;
    this.original_width = cost_matrix[0].length;
    var nfalseArray = []; /* array of n false values */
    while (nfalseArray.length < this.n)
        nfalseArray.push(false);
    this.row_covered = nfalseArray.slice();
    this.col_covered = nfalseArray.slice();
    this.Z0_r = 0;
    this.Z0_c = 0;
    this.path = this.__make_matrix(this.n * 2, 0);
    this.marked = this.__make_matrix(this.n, 0);
    var step = 1;
    var steps = { 1: this.__step1,
        2: this.__step2,
        3: this.__step3,
        4: this.__step4,
        5: this.__step5,
        6: this.__step6 };
    while (true) {
        var func = steps[step];
        if (!func) // done
            break;
        step = func.apply(this);
    }
    var results = [];
    for (var i = 0; i < this.original_length; ++i)
        for (var j = 0; j < this.original_width; ++j)
            if (this.marked[i][j] == 1)
                results.push([i, j]);
    return results;
};
/**
 * Create an n×n matrix, populating it with the specific value.
 *
 * @param {Number} n Matrix dimensions
 * @param {Number} val Value to populate the matrix with
 *
 * @return {Array} An array of arrays representing the newly created matrix
 */
Munkres.prototype.__make_matrix = function (n, val) {
    var matrix = [];
    for (var i = 0; i < n; ++i) {
        matrix[i] = [];
        for (var j = 0; j < n; ++j)
            matrix[i][j] = val;
    }
    return matrix;
};
/**
 * For each row of the matrix, find the smallest element and
 * subtract it from every element in its row. Go to Step 2.
 */
Munkres.prototype.__step1 = function () {
    for (var i = 0; i < this.n; ++i) {
        // Find the minimum value for this row and subtract that minimum
        // from every element in the row.
        var minval = Math.min.apply(Math, this.C[i]);
        for (var j = 0; j < this.n; ++j)
            this.C[i][j] -= minval;
    }
    return 2;
};
/**
 * Find a zero (Z) in the resulting matrix. If there is no starred
 * zero in its row or column, star Z. Repeat for each element in the
 * matrix. Go to Step 3.
 */
Munkres.prototype.__step2 = function () {
    for (var i = 0; i < this.n; ++i) {
        for (var j = 0; j < this.n; ++j) {
            if (this.C[i][j] === 0 &&
                !this.col_covered[j] &&
                !this.row_covered[i]) {
                this.marked[i][j] = 1;
                this.col_covered[j] = true;
                this.row_covered[i] = true;
                break;
            }
        }
    }
    this.__clear_covers();
    return 3;
};
/**
 * Cover each column containing a starred zero. If K columns are
 * covered, the starred zeros describe a complete set of unique
 * assignments. In this case, Go to DONE, otherwise, Go to Step 4.
 */
Munkres.prototype.__step3 = function () {
    var count = 0;
    for (var i = 0; i < this.n; ++i) {
        for (var j = 0; j < this.n; ++j) {
            if (this.marked[i][j] == 1 && this.col_covered[j] == false) {
                this.col_covered[j] = true;
                ++count;
            }
        }
    }
    return (count >= this.n) ? 7 : 4;
};
/**
 * Find a noncovered zero and prime it. If there is no starred zero
 * in the row containing this primed zero, Go to Step 5. Otherwise,
 * cover this row and uncover the column containing the starred
 * zero. Continue in this manner until there are no uncovered zeros
 * left. Save the smallest uncovered value and Go to Step 6.
 */
Munkres.prototype.__step4 = function () {
    var done = false;
    var row = -1, col = -1, star_col = -1;
    while (!done) {
        var z = this.__find_a_zero();
        row = z[0];
        col = z[1];
        if (row < 0)
            return 6;
        this.marked[row][col] = 2;
        star_col = this.__find_star_in_row(row);
        if (star_col >= 0) {
            col = star_col;
            this.row_covered[row] = true;
            this.col_covered[col] = false;
        }
        else {
            this.Z0_r = row;
            this.Z0_c = col;
            return 5;
        }
    }
};
/**
 * Construct a series of alternating primed and starred zeros as
 * follows. Let Z0 represent the uncovered primed zero found in Step 4.
 * Let Z1 denote the starred zero in the column of Z0 (if any).
 * Let Z2 denote the primed zero in the row of Z1 (there will always
 * be one). Continue until the series terminates at a primed zero
 * that has no starred zero in its column. Unstar each starred zero
 * of the series, star each primed zero of the series, erase all
 * primes and uncover every line in the matrix. Return to Step 3
 */
Munkres.prototype.__step5 = function () {
    var count = 0;
    this.path[count][0] = this.Z0_r;
    this.path[count][1] = this.Z0_c;
    var done = false;
    while (!done) {
        var row = this.__find_star_in_col(this.path[count][1]);
        if (row >= 0) {
            count++;
            this.path[count][0] = row;
            this.path[count][1] = this.path[count - 1][1];
        }
        else {
            done = true;
        }
        if (!done) {
            var col = this.__find_prime_in_row(this.path[count][0]);
            count++;
            this.path[count][0] = this.path[count - 1][0];
            this.path[count][1] = col;
        }
    }
    this.__convert_path(this.path, count);
    this.__clear_covers();
    this.__erase_primes();
    return 3;
};
/**
 * Add the value found in Step 4 to every element of each covered
 * row, and subtract it from every element of each uncovered column.
 * Return to Step 4 without altering any stars, primes, or covered
 * lines.
 */
Munkres.prototype.__step6 = function () {
    var minval = this.__find_smallest();
    for (var i = 0; i < this.n; ++i) {
        for (var j = 0; j < this.n; ++j) {
            if (this.row_covered[i])
                this.C[i][j] += minval;
            if (!this.col_covered[j])
                this.C[i][j] -= minval;
        }
    }
    return 4;
};
/**
 * Find the smallest uncovered value in the matrix.
 *
 * @return {Number} The smallest uncovered value, or MAX_SIZE if no value was found
 */
Munkres.prototype.__find_smallest = function () {
    var minval = MAX_SIZE;
    for (var i = 0; i < this.n; ++i)
        for (var j = 0; j < this.n; ++j)
            if (!this.row_covered[i] && !this.col_covered[j])
                if (minval > this.C[i][j])
                    minval = this.C[i][j];
    return minval;
};
/**
 * Find the first uncovered element with value 0.
 *
 * @return {Array} The indices of the found element or [-1, -1] if not found
 */
Munkres.prototype.__find_a_zero = function () {
    for (var i = 0; i < this.n; ++i)
        for (var j = 0; j < this.n; ++j)
            if (this.C[i][j] === 0 &&
                !this.row_covered[i] &&
                !this.col_covered[j])
                return [i, j];
    return [-1, -1];
};
/**
 * Find the first starred element in the specified row. Returns
 * the column index, or -1 if no starred element was found.
 *
 * @param {Number} row The index of the row to search
 * @return {Number}
 */
Munkres.prototype.__find_star_in_row = function (row) {
    for (var j = 0; j < this.n; ++j)
        if (this.marked[row][j] == 1)
            return j;
    return -1;
};
/**
 * Find the first starred element in the specified column.
 *
 * @return {Number} The row index, or -1 if no starred element was found
 */
Munkres.prototype.__find_star_in_col = function (col) {
    for (var i = 0; i < this.n; ++i)
        if (this.marked[i][col] == 1)
            return i;
    return -1;
};
/**
 * Find the first prime element in the specified row.
 *
 * @return {Number} The column index, or -1 if no prime element was found
 */
Munkres.prototype.__find_prime_in_row = function (row) {
    for (var j = 0; j < this.n; ++j)
        if (this.marked[row][j] == 2)
            return j;
    return -1;
};
Munkres.prototype.__convert_path = function (path, count) {
    for (var i = 0; i <= count; ++i)
        this.marked[path[i][0]][path[i][1]] =
            (this.marked[path[i][0]][path[i][1]] == 1) ? 0 : 1;
};
/** Clear all covered matrix cells */
Munkres.prototype.__clear_covers = function () {
    for (var i = 0; i < this.n; ++i) {
        this.row_covered[i] = false;
        this.col_covered[i] = false;
    }
};
/** Erase all prime markings */
Munkres.prototype.__erase_primes = function () {
    for (var i = 0; i < this.n; ++i)
        for (var j = 0; j < this.n; ++j)
            if (this.marked[i][j] == 2)
                this.marked[i][j] = 0;
};
// ---------------------------------------------------------------------------
// Functions
// ---------------------------------------------------------------------------
/**
 * Create a cost matrix from a profit matrix by calling
 * 'inversion_function' to invert each value. The inversion
 * function must take one numeric argument (of any type) and return
 * another numeric argument which is presumed to be the cost inverse
 * of the original profit.
 *
 * This is a static method. Call it like this:
 *
 *  cost_matrix = make_cost_matrix(matrix[, inversion_func]);
 *
 * For example:
 *
 *  cost_matrix = make_cost_matrix(matrix, function(x) { return MAXIMUM - x; });
 *
 * @param {Array} profit_matrix An array of arrays representing the matrix
 *                              to convert from a profit to a cost matrix
 * @param {Function} [inversion_function] The function to use to invert each
 *                                       entry in the profit matrix
 *
 * @return {Array} The converted matrix
 */
function make_cost_matrix(profit_matrix, inversion_function) {
    var i, j;
    if (!inversion_function) {
        var maximum = -1.0 / 0.0;
        for (i = 0; i < profit_matrix.length; ++i)
            for (j = 0; j < profit_matrix[i].length; ++j)
                if (profit_matrix[i][j] > maximum)
                    maximum = profit_matrix[i][j];
        inversion_function = function (x) { return maximum - x; };
    }
    var cost_matrix = [];
    for (i = 0; i < profit_matrix.length; ++i) {
        var row = profit_matrix[i];
        cost_matrix[i] = [];
        for (j = 0; j < row.length; ++j)
            cost_matrix[i][j] = inversion_function(profit_matrix[i][j]);
    }
    return cost_matrix;
}
/**
 * Convenience function: Converts the contents of a matrix of integers
 * to a printable string.
 *
 * @param {Array} matrix The matrix to print
 *
 * @return {String} The formatted matrix
 */
function format_matrix(matrix) {
    var columnWidths = [];
    var i, j;
    for (i = 0; i < matrix.length; ++i) {
        for (j = 0; j < matrix[i].length; ++j) {
            var entryWidth = String(matrix[i][j]).length;
            if (!columnWidths[j] || entryWidth >= columnWidths[j])
                columnWidths[j] = entryWidth;
        }
    }
    var formatted = '';
    for (i = 0; i < matrix.length; ++i) {
        for (j = 0; j < matrix[i].length; ++j) {
            var s = String(matrix[i][j]);
            // pad at front with spaces
            while (s.length < columnWidths[j])
                s = ' ' + s;
            formatted += s;
            // separate columns
            if (j != matrix[i].length - 1)
                formatted += ' ';
        }
        if (i != matrix[i].length - 1)
            formatted += '\n';
    }
    return formatted;
}
// ---------------------------------------------------------------------------
// Exports
// ---------------------------------------------------------------------------
function computeMunkres(cost_matrix, options) {
    var m = new Munkres();
    return m.compute(cost_matrix, options);
}
computeMunkres.version = "1.2.2";
computeMunkres.format_matrix = format_matrix;
computeMunkres.make_cost_matrix = make_cost_matrix;
computeMunkres.Munkres = Munkres; // backwards compatibility
