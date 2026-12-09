console.log(42)
import ExcelJS from  "exceljs-community"

async function main() {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile('../data/input.xlsx');
    const worksheet = workbook.getWorksheet('Sheet1');
    if (!worksheet) {
        throw new Error('Worksheet not found');
    }
    worksheet.eachRow((row, rowNumber) => {
        console.log(`Row ${rowNumber}:`);
        row.eachCell((cell, colNumber) => {
            console.log(`Column ${colNumber}:`, cell.value);
        });
    });
}

main();