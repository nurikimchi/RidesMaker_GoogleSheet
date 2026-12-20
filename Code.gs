/**
 * Rides Maker
 * Author: Nuri Kim. Reach out to nurikimchi@gmail.com if this needs to be updated/code doesn't work anymore.
 * Author: Claude. Claude wrote about ~15% of the code. 
 */

/** TO-DOS
 * 1. "Randomize" button that reshuffles people inside their cars. (possible reshufling of the raw arrays)
 * 1b. "Redistribution" button that redistributes people s.t. riders get distributed equally across cars.
 * 2. A "table" of profiles that contains who is SJ or who is newcomer (easy, extract) and then create cars accordingly.
 * 3. A handling extra requests that looks at the extra comments and decides accordingly. (i.e. I want to be with person x)
 * 4. Food for five/special events.
 */

/** 
 * GLOBALS 
 */
/** Cell indices */
/** Note: IDX globals start at index zero. Cells, however, start at one on the sheet. */
const IDX_NAMES = 1; // Index of "Name (first and last)" question.
const IDX_WHICHEVENT = 4; // Index of "For which event are you completing this form?" question.
const IDX_CANDRIVE = 5; // Index of the "Can you provide rides?" question.
const IDX_LATEEARLY = 6; // Index of the "Do you need a late car there or early car back?" question.

/** Target spreadsheet/sheet information */
const ID_SPREADSHEET = '1k7m0BczDVq5sEnQmL0AhnhppACejEQ28eEbmz9FvzTg' // Found in the slug between /d/.../edit.
const NAME_SHEET = 'Form Responses 1'; // Name of the sheet. The bars at the bottom.

/** Hard-coded input for later */
var TEST_DATE = '9/24'; // TEMPORARY. Hard-coded for now. This will be changed by UI input later.
const CAPACITY = 4; // Capacity of each car. Current implementation assumes the same capacity for each car.

/** Variables bcs it's inside a main(). */
let events;
let carsThere;

/**
 * MAIN ROUTINE
 */

/** Open spreadsheet */

function main(dateArg) {
  const ss = SpreadsheetApp.openById(ID_SPREADSHEET);

  const sheet = ss.getSheetByName(NAME_SHEET); // Name of the sheet.
  events = sheet.getDataRange().getDisplayValues(); // Gets all rows from the spreadsheet.

  // const date = (typeof dateArg === 'string') ? dateArg : TEST_DATE;
  const date = TEST_DATE;

  /** Get data */
  const selectedRows = getRowsByEvent(date); // Gets form responses that are completed for a certain event.

  /** Categorize/split data into regular cars, late car, early cars. */
  const allDrivers = selectedRows.filter(row => row[IDX_CANDRIVE].includes('Yes'));
  const allRiders = selectedRows.filter(row => row[IDX_CANDRIVE].includes('No'));

  const [[regDriversThere, regRidersThere], [regDriversBack, regRidersBack],
        [lateDrivers, lateRiders], [earlyDrivers, earlyRiders]] =
    categorizeDriversRiders(allDrivers, allRiders);

  // Trip there (plain names)
  const regThere = createCars(regDriversThere, regRidersThere, false);
  const lateThere = createCars(lateDrivers, lateRiders, false);

  // Built from the plain names, so the back trip still matches correctly.
  const driversThere = [...regThere.cars, ...lateThere.cars].map(car => car.driver);

  // Trip back (plain names)
  const regBack = createCars(regDriversBack, regRidersBack, true, driversThere);
  const earlyBack = createCars(earlyDrivers, earlyRiders, true, driversThere);

  // Labeled versions, only for writing to the sheet
  carsThere = [...regThere.cars, ...labelCars(lateThere.cars, 'Late Car')];
  const carsBack = [...regBack.cars, ...labelCars(earlyBack.cars, 'Early Car')];

  const unassignedThere = [...regThere.unassigned, ...lateThere.unassigned];
  const unassignedBack = [...regBack.unassigned, ...earlyBack.unassigned];

  /**
   * Initialize new 'Ride Assignments' sheet.
   */
  const newSheetName = date + ' - Ride Assignments';
  let rideAssignmentSheet = ss.getSheetByName(newSheetName); // Name of the newly-created ride assignment sheet.

  if (!rideAssignmentSheet) {
    ss.insertSheet(newSheetName);
  } else {
    rideAssignmentSheet.clear();
  }

  rideAssignmentSheet = ss.getSheetByName(newSheetName); // Name of the newly-created ride assignment sheet. REDUNDANT FIX!


  /**
   * Write car data to the spreadsheet.
   */

  const prefs = buildPreferenceLookup(allDrivers, allRiders);

  writeCarBatchToSheet(carsThere, unassignedThere, rideAssignmentSheet, prefs);
  writeCarBatchToSheet(carsBack, unassignedBack, rideAssignmentSheet, prefs);

  /**
   * Format spreadsheet.
   */
  // const width = carsThere.length + carsBack.length;

  formatRowHeader(1, 1, rideAssignmentSheet);
  formatRowHeader(SECOND_PART_TITLE_CELL, 1, rideAssignmentSheet);
  formatCar(carsThere, 2, rideAssignmentSheet);
  formatCar(carsBack, SECOND_PART_TITLE_CELL + 1, rideAssignmentSheet);

  // This should be exported to its own formatting function.
  rideAssignmentSheet.setColumnWidths(1, carsThere.length, 150); // Sets each car cell to increase to have a width of 300 pixels.
}


/**
 * FUNCTIONS
 */

/** Returns copies of the cars with a label appended to each driver cell. */
function labelCars(cars, label) {
  return cars.map(car => ({ ...car, driver: car.driver + ' (' + label + ')' }));
}

/**
 * Raw Data Manipulation (1/4)
 */

/** Gets all rows that listed that event. */
function getRowsByEvent(date) {
  var selectedRows = events.filter(event => event[IDX_WHICHEVENT].includes(date));
  return selectedRows;
}

/** Categorizes each person into drivers/riders and early/late/regular to/regular back cars. */
function categorizeDriversRiders(drivers, riders) {
  /** Regex patterns */
  const regexLate = /\blate\b/i;
  const regexEarly = /\bearly\b/i;

  /** Get late/early drivers. */
  const lateDrivers = drivers.filter(drvr => regexLate.test(drvr[IDX_LATEEARLY]));
  const earlyDrivers = drivers.filter(drvr => regexEarly.test(drvr[IDX_LATEEARLY]));

  /** Get late/early riders. */
  const lateRiders = riders.filter(rdr => regexLate.test(rdr[IDX_LATEEARLY]));
  const earlyRiders = riders.filter(rdr => regexEarly.test(rdr[IDX_LATEEARLY]));

  /** Get regular (i.e. not-late, not-early) drivers. */ // Not this methodology because it removes people who are both late and early
  const regDriversThere = drivers.filter(drvr => !regexLate.test(drvr[IDX_LATEEARLY]));
  const regDriversBack = drivers.filter(drvr => !regexEarly.test(drvr[IDX_LATEEARLY]));

  /** Get regular (i.e. not-late, not-early) riders. */
  const regRidersThere = riders.filter(rdr => !regexLate.test(rdr[IDX_LATEEARLY]));
  const regRidersBack = riders.filter(rdr => !regexEarly.test(rdr[IDX_LATEEARLY]));

  /** Group regDrvr with regRdr, etc. into own pair-wise arrays for easier car creations. */
  const regCarThere = [];
  regCarThere.push(regDriversThere, regRidersThere);

  const regCarBack = [];
  regCarBack.push(regDriversBack, regRidersBack);

  const lateCar = [];
  lateCar.push(lateDrivers, lateRiders);

  const earlyCar = [];
  earlyCar.push(earlyDrivers, earlyRiders);

  const all = [];
  all.push(regCarThere, regCarBack, lateCar, earlyCar);

  return all;
}

/**
 * Builds cars from one pool of drivers and riders.
 *
 * @param drivers      raw driver rows for this pool
 * @param riders       raw rider rows for this pool
 * @param isBack       false = trip there, true = trip back
 * @param driversThere names of the people who DROVE on the trip there (required when isBack)
 * @returns { cars, unassigned }  unassigned = riders with no seat in this pool
 */
function createCars(drivers, riders, isBack, driversThere = []) {
  let driverNames = extractName(drivers);
  let riderNames = extractName(riders);

  if (isBack) {
    const fixedDrivers = new Set(driversThere);

    // Anyone in this pool's driver list who did NOT drive there (e.g. a driver who
    // had no riders and rode along) is a rider on the way back.
    const demoted = driverNames.filter(name => !fixedDrivers.has(name));

    // Only the people who drove there drive back.
    driverNames = driverNames.filter(name => fixedDrivers.has(name));
    riderNames = riderNames.concat(demoted);
  }

  const cars = [];
  const idle = []; // drivers with no riders (trip there only)

  // 1. Fill cars in order, CAPACITY riders per driver.
  driverNames.forEach((driver, i) => {
    const seated = riderNames.slice(i * CAPACITY, (i + 1) * CAPACITY);

    if (seated.length > 0 || isBack) {
      // On the way back the driver list is fixed, so keep the car even if it's empty.
      cars.push({ driver: driver, riders: seated });
    } else {
      idle.push(driver);
    }
  });

  // 2. Riders who didn't fit. This is ALL riders if this pool has no drivers
  //    (e.g. early riders with no early drivers).
  const unassigned = riderNames.slice(driverNames.length * CAPACITY);

  // 3. Trip there only: idle drivers ride along in cars with free seats...
  if (!isBack) {
    for (const car of cars) {
      while (idle.length > 0 && car.riders.length < CAPACITY) {
        car.riders.push(idle.shift());
      }
    }

    // ...and any still left over pool together: the first drives, the rest ride.
    while (idle.length > 0) {
      const driver = idle.shift();
      cars.push({ driver: driver, riders: idle.splice(0, CAPACITY) });
    }
  }

  if (unassigned.length > 0) {
    Logger.log("Unassigned (" + (isBack ? "back" : "there") + "): " + unassigned.join(", "));
  }

  return { cars: cars, unassigned: unassigned };
}

function extractName(rows) {
  return rows.map(row => row[IDX_NAMES]);
}

/**
 * Spreadsheet Writes (Data to Sheet) (2/4)
 */
var SECOND_PART_TITLE_CELL;

function writeCarBatchToSheet(batch, unassigned, sheet, prefs={}) {
  const cars = batch.flat(); // flatten one level, and keep the result

  // Treat unassigned people as one extra column with a "(unassigned)" header.

  const unassignedList = (unassigned || []).map(name =>
    prefs[name] ? name + ' (' + prefs[name] + ')' : name
  );
  if (unassignedList.length > 0) {
    cars.push({ driver: '(unassigned)', riders: unassignedList });
  }

  if (cars.length === 0) return; // nothing to write

  const maxRiders = Math.max(...cars.map(car => car.riders.length));

  // First row: drivers
  const output = [cars.map(car => car.driver)];

  // One row per rider, one column per car
  for (let r = 0; r < maxRiders; r++) {
    output.push(cars.map(car => (car.riders[r] !== undefined ? car.riders[r] : '')));
  }

  const FIRST_CELL_WRITE_ROW = 2;
  const FIRST_CELL_WRITE_COL = 1;
  const OFFSET_BETWEEN_THERE_AND_BACK = 3; // accounting for white space and the title for the "heading back" car.
  let titleCellValue = 'Rides to Geth';

  let rowOffset = FIRST_CELL_WRITE_ROW;
  if (isPopulated(FIRST_CELL_WRITE_ROW, FIRST_CELL_WRITE_COL, sheet)) {
    rowOffset = sheet.getLastRow() + OFFSET_BETWEEN_THERE_AND_BACK; // leave one blank row after existing data
    SECOND_PART_TITLE_CELL = rowOffset - 1;
    titleCellValue = 'Rides back';
  }

  writeTitleCell(rowOffset - 1, 1, titleCellValue, sheet);

  sheet
    .getRange(rowOffset, FIRST_CELL_WRITE_COL, output.length, cars.length)
    .setValues(output);
}


function isPopulated(cellRow, cellCol, sheet) {
  return !sheet.getRange(cellRow, cellCol).isBlank();
}

function writeTitleCell(cellRow, cellCol, title, sheet) {
  // Just locate, format later
  sheet.getRange(cellRow, cellCol, 1, 1).setValue(title);
  return;
}

// This writes the other information (i.e. "Rides to Geth") before it gets populated by carsThere.
function writePrepSheet(date, sheet) {
  sheet.getRange(1, 1, 1, 1).setValue("Rides to Geth (" + date + ")"); // The top-left most corner.
}

/**
 * Spreadsheet Format (Colors, etc.) (3/4)
 */

/** Formats the title cell. */
function formatRowHeader(startCell, endCell, sheet) {
  // Get the current active sheet and the top row's range.
  var headerRange = sheet.getRange(startCell, endCell, 1, carsThere.flat().length); // Problem later! carsThere.flat().length could ≠ carsBack.flat().length

  // Apply each format to the top row: bold white text,
  // blue-green background, and a solid black border
  // around the cells.
  headerRange
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setFontSize(16)
    .setBackground('#4A4E69')
    .setFontFamily('Helvetica Neue')
    .mergeAcross()
    .setHorizontalAlignment('center')
    .setBorder(
      true, true, true, true, null, null,
      null,
      SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

/** Styles each car-cell on the sheets. */
function formatCar(batch, cellRow, sheet) {
  const PASTELS = [
      '#FFB3BA', '#FFDFBA', '#FFFFBA', '#BAFFC9', '#BAE1FF',
      '#D5BAFF', '#FFC8DD', '#BDF2E6', '#E4C1F9', '#FFD6A5'
  ];

  // The row needs to be adjusted.
  for (var i = 1; i <= batch.length; i++) {
    var carRange = sheet.getRange(cellRow, i, 5, 1); // A block of 5 rows and 1 column represents a car.
    
    carRange
      .setHorizontalAlignment('center')
      .setBackground(PASTELS[i % PASTELS.length])
      .setBorder(true, true, false, false, null, null, null, null) // Adds black borders to the left and the right. 
      .setFontFamily('Helvetica Neue')
  }

  var driverRange = sheet.getRange(cellRow, 1, 1, batch.length);

  driverRange
      .setHorizontalAlignment('center')
      .setFontWeight('bold')
      .setBorder(true, true, true, true, null, true)
}

/** Maps each person's name to a label like "early", "late", or "late & early". */
function buildPreferenceLookup(allDrivers, allRiders) {
  const regexLate = /\blate\b/i;
  const regexEarly = /\bearly\b/i;
  const lookup = {};

  [...allDrivers, ...allRiders].forEach(person => {
    const name = extractName([person])[0]; // reuse extractName so names match exactly
    const text = person[IDX_LATEEARLY];

    const tags = [];
    if (regexLate.test(text)) tags.push('late');
    if (regexEarly.test(text)) tags.push('early');

    if (tags.length > 0) lookup[name] = tags.join(' & ');
  });

  return lookup;
}

/**
 * UI Prompts and Input (4/4)
 */

/** Pulls valid dates like "11/5" out of text. */
function extractDates(text) {
  const matches = text.match(/\b\d{1,2}\/\d{1,2}\b/g) || [];
  return matches.filter(d => {
    const [month, day] = d.split('/').map(Number);
    return month >= 1 && month <= 12 && day >= 1 && day <= 31;
  });
}

/** Trigger target: runs on each form submission. */
function onFormSubmitHandler(e) {
  // The row that was just submitted, in the same column layout as the sheet (so IDX_* works).
  const row = e.range.getDisplayValues()[0];

  const dates = [...new Set(extractDates(row[IDX_WHICHEVENT]))];

  if (dates.length === 0) {
    Logger.log('No valid date in response: "' + row[IDX_WHICHEVENT] + '". Skipping.');
    return;
  }

  // The event question can list several dates, so rebuild each one.
  dates.forEach(date => main(date));
}
