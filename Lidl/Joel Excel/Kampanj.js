// HJÄLPFUNKTIONER
function showAllHiddenRowsAndColumns(sheet) {
    const maxRows = sheet.getMaxRows();
    if(maxRows > 0) {
        sheet.showRows(1, maxRows);
    }

    const maxCols = sheet.getMaxColumns();
    if(maxCols > 0) {
        sheet.showColumns(1, maxCols)
    }
    console.log('Dolda rader och kolumner är nu synliga');
}

function convertDotToLine(sheet, columnLetters) {
    columnLetters.forEach(columnLetter => {
        const range = sheet.getRange(`${columnLetter}:${columnLetter}`);
        range.createTextFinder('.').replaceAllWith('-');

        console.log(`Bytte ut punkter mot bindestreck i kolumn ${columnLetter}`);

    });
}

function convertColumnsToInt(sheet, columnLetters){
    columnLetters.forEach(columnLetter => {
        const range = sheet.getRange(`${columnLetter}:${columnLetter}`);
        range.setNumberFormat('dd-mm-yyyy');

        console.log(`Konverterar kolumn ${columnLetter} till Datum`);
    });
}



function createNewSheet(headers, filteredRows, sheetName) {
    const currentSpreadSheet = SpreadsheetApp.getActiveSpreadsheet();

    const existingSheet = currentSpreadSheet.getSheetByName(sheetName);

    if(existingSheet) {
        currentSpreadSheet.deleteSheet(existingSheet);
    }

    const newSheet = currentSpreadSheet.insertSheet(sheetName);

    newSheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    if(filteredRows.length > 0) {
        newSheet.getRange(2, 1, filteredRows.length, headers.length).setValues(filteredRows);
    }
    console.log(`Nytt blad ${sheetName} med filtrerad data är skapad`);
}

//SorteringsRegler
function checkUWG(row) {
    const UWG = row[10];
    const uwgStr = String(UWG); // Gör om till text för säkerhets skull

    // Om det börjar på 3 ELLER är mellan 90 och 99
    if (uwgStr.startsWith('3') || (UWG >= 90 && UWG <= 99)) {
        return false;
    } else {
        return true;
    }
}

function checkKampanj(row) {

    const kampanjStr = String(row[1] || '').trim().toLowerCase();

    const excluded = [
        'LidlPlus offer',
        'LidlPlus coupon',
        'LidlPlus seg',
        'LidlPlus student',
        'LidlPlus Special',
        'Nyöppning',
        'Kött/Fågel/Fisk'
    ];


    for(let i = 0; i < excluded.length; i++) {
        const ex = excluded[i];
        if(!ex) continue;
        if(kampanjStr.includes(ex.toLowerCase())) {
            return false;
        }
    }
    return true;


}


function checkPurchaseCriterium(row) {
    const CRITERIUM = row[18];
    return(CRITERIUM === '' || CRITERIUM === null || CRITERIUM === undefined);
}

function checkDiscount(row) {
    const DISCOUNT = row[46];
    return (DISCOUNT !== 100 || DISCOUNT !== '' || DISCOUNT !== null);
}

function checkDate(row, rows, currentIndex) {
    const startDatum = row[29];
    const slutDatum = row[30];
    const artNr = row[3];

    if(!startDatum || !slutDatum || !(startDatum instanceof Date) || !(slutDatum instanceof Date)) {
        return {hasConflict: false, conflictInfo: ''};
    }

    if(artNr === undefined || artNr === null || String(artNr).trim()=== '') {
        return {hasConflict: false, conflictInfo: ''};

    }

    const currentArtikelStr = String(artNr).trim();

    for(let i = 0; i < rows.length; i++) {
        if(i === currentIndex) continue;

        const otherRow = rows[i];
        const otherStartDatum = otherRow[29];
        const otherSlutDatum = otherRow[30];
        const otherArt = otherRow[3];

        if (!otherStartDatum || !otherSlutDatum || !(otherStartDatum instanceof Date) || !(otherSlutDatum instanceof Date)) {
            continue;
        }

        if(otherArt === undefined || otherArt === null || String(otherArt).trim() === ''){
            continue;
        }

        if(String(otherArt).trim() !== currentArtikelStr) {
            continue;
        }

        const thirtyDaysFromEnd = new Date(slutDatum);
        thirtyDaysFromEnd.setDate(thirtyDaysFromEnd.getDate() + 30);

        if(otherStartDatum >= slutDatum && otherStartDatum <= thirtyDaysFromEnd) {
            return {hasConflict: true, conflictInfo: 'Obs!DatumÖverlappar'};
        }

        const thirstyDaysFromOtherEnd = new Date(otherSlutDatum);
        thirstyDaysFromOtherEnd.setDate(thirstyDaysFromOtherEnd.getDate() + 30);

        if(startDatum >= otherSlutDatum && startDatum <= thirstyDaysFromOtherEnd) {
            return {hasConflict: true, conflictInfo: 'Obs!DatumÖverlappar'};
        }

    }
    return {hasConflict: false, conflictInfo: ''};

}

//HUVUDFUNKTIONER
function import_file() {

    const currentSpreadSheet = SpreadsheetApp.getActiveSpreadsheet();
    const instSheet = currentSpreadSheet.getSheetByName('Inställningar');

    const lpURL = instSheet.getRange('G17').getValue();

    try{
        const exportSpreadsheet = SpreadsheetApp.openByUrl(lpURL);
        const exportSheet = exportSpreadsheet.getSheets()[0];

        const exportData = exportSheet.getDataRange().getValues();

        convertDotToLine(exportSheet, ['AD', 'AE', 'AS']);

        let lpSheet = currentSpreadSheet.getSheetByName('LP');

        lpSheet.clear();

        if(exportData.length > 0) {
            lpSheet.getRange(1, 1, exportData.length, exportData[0].length).setValues(exportData);
        }
        convertColumnsToInt(lpSheet,['AD', 'AE', 'AS']);

        showAllHiddenRowsAndColumns(lpSheet);

        console.log('Data kopierad från export och dolda kolumner/rader är nu synliga');

    } catch (error) {
        console.error('Fel vid importering', error);

    }
}

function createFilteredDataSheet(){
    const currentSpreadSheet = SpreadsheetApp.getActiveSpreadsheet();
    const lpSheet = currentSpreadSheet.getSheetByName('LP');


    const data = lpSheet.getDataRange().getValues();
    const headers = data[0];
    const rows = data.slice(1);


    const includedRows = [];
    let includedCount = 0;


    for(let i = 0; i < rows.length; i++) {
        const row = rows[i];

        const filteredRows = ((checkKampanj(row)) &&
            checkUWG(row) &&
            checkPurchaseCriterium(row) &&
            checkDiscount(row));



        const dateResult = checkDate(row, rows, i);
        const conflictText = dateResult.hasConflict ? dateResult.conflictInfo : '';

        if(filteredRows) {
            includedRows.push([conflictText, ...row]);
            includedCount++;
        }

    }

    console.log(`Hittade ${includedRows.length} rader som matchar kriterierna`);


    const newRubrik = ['Datumkonflikt', ...headers];
    createNewSheet(newRubrik, includedRows, 'Sorterad_APT');

    const sortData = currentSpreadSheet.getSheetByName('Sorterad_APT');
    convertColumnsToInt(sortData,['AE', 'AF', 'AT']);

}


