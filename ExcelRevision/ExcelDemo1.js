const exceljs = require("exceljs");


let path = ("D:/Prasad/ExcelJSUtils_JavaScript/ExcelRevision/TestExcel.xlsx");
let searchText = 'Kivi';
let updateField = 'Price';
let updateFieldValue = 999;

async function writeExcelTest(path, searchText, updateField, updateFieldValue) {
    const workBook = new exceljs.Workbook();
    await workBook.xlsx.readFile(path);
    const workSheet = workBook.getWorksheet('Sheet1');
    const rowNo = getRowNo(workSheet, searchText);
    const colNo = getColNo(workSheet, updateField)
    const cell = workSheet.getCell(rowNo, colNo);
    cell.value = updateFieldValue;
    await workBook.xlsx.writeFile(path);
}

function getRowNo(workSheet, searchText) {
    let rowNo;
    workSheet.eachRow((row, rowNumber) => {
        row.eachCell((cell) => {
            if (String(cell.value).toLowerCase() === searchText.toLowerCase())
                rowNo = rowNumber;
        }
        );
    }
    );

    return rowNo;
}

function getColNo(workSheet, updteField) {
    let colNo;
    const row = workSheet.getRow(1);
    row.eachCell((cell, colNumber) => {
        if (String(cell.value).toLowerCase() === updteField.toLowerCase())
            colNo = colNumber;
    }
    );
    return colNo;
}
writeExcelTest(path, searchText, updateField, updateFieldValue);