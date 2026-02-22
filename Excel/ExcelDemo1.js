const ExcelJs = require('exceljs');

async function writeExcel(fruitName,attribute,updatedAttribute, filePath) {

    const workBook = new ExcelJs.Workbook();
    await workBook.xlsx.readFile(filePath);
    const workSheet = workBook.getWorksheet("Sheet1");
    
    const rowNo = getRowNo(workSheet, fruitName);
    const columnNo = getColumnNo(workSheet, attribute);
    
    if (!rowNo) {
        throw new Error(`Fruit "${fruitName}" not found in worksheet`);
    }
    if (!columnNo) {
        throw new Error(`Attribute "${attribute}" not found in header row`);
    }


    const cell = workSheet.getCell(rowNo, columnNo);
    cell.value = updatedAttribute;
    await workBook.xlsx.writeFile(filePath);
    console.log(`Updated ${fruitName}'s ${attribute} to ${updatedAttribute}`);
}


function getRowNo(workSheet, fruitName) {
    let rowNo;
    workSheet.eachRow((row, rowNumber) => {
        row.eachCell((cell) => {
            if (String(cell.value).toLowerCase() === fruitName.toLowerCase()) {
             rowNo=rowNumber;   
            }
    });
    });
return rowNo;
}


function getColumnNo(workSheet, attribute) {
    let colNo;
    workSheet.getRow(1).eachCell((cell, cellNumber) => {
            if (String(cell.value).toLowerCase() === attribute.toLowerCase()){
                colNo=cellNumber;
            }
        });
return colNo;
}


writeExcel("Mango","price",350, "D:/Prasad/ExcelJSUtils_JavaScript/TestExcel.xlsx");
