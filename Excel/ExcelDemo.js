const ExcelJs = require('exceljs');


async function writeExcel(searchText,replaceText,filePath) {

    const workBook = new ExcelJs.Workbook();
    await workBook.xlsx.readFile(filePath);
    const workSheet = workBook.getWorksheet("Sheet1");
    const dimensions = readExcel(workSheet,searchText);
    const cell=workSheet.getCell(dimensions.row,dimensions.column);
    cell.value=replaceText;
    workBook.xlsx.writeFile(filePath);
}

function readExcel(workSheet,searchText)
{    let dimensions = {};
    workSheet.eachRow((row, rowNumber) => {
        row.eachCell((cell, cellNumber) => {
            if (cell.value == searchText) {
                dimensions.column = cellNumber;
                dimensions.row = rowNumber;
            }
        })
    })
    return dimensions;
}


writeExcel("Banana","Republic","D:/Prasad/ExcelJSUtils_JavaScript/TestExcel.xlsx");
