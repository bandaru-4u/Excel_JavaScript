const exceljs = require("exceljs");


 let path = ("D:/Prasad/ExcelJSUtils_JavaScript/ExcelRevision/TestExcel.xlsx");
    let searchText = 'Apple';
    let updatedValue = 'iPhone';

async function writeExcelTest(path,searchText,updatedValue) {
    const workBook = new exceljs.Workbook();
   await workBook.xlsx.readFile(path);
    const workSheet = workBook.getWorksheet('Sheet1');
   const output=  await readExcel(workSheet, searchText);
    const cell = workSheet.getCell(output.row, output.col);
    cell.value = updatedValue;
    await workBook.xlsx.writeFile(path);

}


async function readExcel(workSheet, searchText) {
    let output = { row: -1, col: -1 };
    workSheet.eachRow((row, rowNumber) => {
        row.eachCell((cell, colNumber) => {
            if (cell.value === searchText) {

                output.row = rowNumber;
                output.col = colNumber;
            }
        })
    })
    return output;
}




writeExcelTest(path,searchText,updatedValue);