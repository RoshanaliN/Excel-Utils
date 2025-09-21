const ExcelJs = require('exceljs')

async function writeExcel(searchText, path, replaceWith, change) {
    const workbook = new ExcelJs.Workbook();

    await workbook.xlsx.readFile(path)
    const sheet1 = workbook.getWorksheet('Sheet1');
    let output = await readExcel(sheet1, searchText);
    const cell = sheet1.getCell(output.row + change.rowChange, output.column + change.columnChange)
    cell.value = replaceWith;
    await workbook.xlsx.writeFile(path);
}

async function readExcel(worksheet, searchText) {
    let output = { row: -1, column: -1 };
    worksheet.eachRow((row, rowNumber) => {
        row.eachCell((cell, cellNumber) => {
            if (cell.value === searchText) {
                output.row = rowNumber;
                output.column = cellNumber;
            }
        })
    })
    return output;
}



writeExcel('Apple', 'C:\\Work\\VS-Workspace\\Excel-Utils\\download.xlsx', 350, { rowChange: 0, columnChange: 2 });