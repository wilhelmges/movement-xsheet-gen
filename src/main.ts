console.log(42)
import ExcelJS from  "exceljs-community"
const input = '../data/input.xlsx'
const output = '../data/output.xlsx'
const positioned = "на позиції"

async function getRowsFromPersonsTable() {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(input);
    const worksheet = workbook.getWorksheet('neoupr');
    if (!worksheet) {
        throw new Error('Worksheet not found');
    }
    let data = []//16 columns
    for (let rowNumber = 2; rowNumber <= worksheet.rowCount; rowNumber++) {
        const columns:string[] = []
        const row = worksheet.getRow(rowNumber);
        row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
            const value = getCellText(cell.value);
            columns.push(value)
            //console.log(`Column ${colNumber}:`, value);
        });
        data.push(columns)
    }
    //console.log(data[1]?.length)
    const sortedData = data.toSorted((a, b) => {
        const result:number = b[15] - a[15];
        return result !== 0 ? result : a[1] - b[1];
    });
    return(sortedData)
}

async function getWorkbookMeta(){
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(input);
    for (const worksheet of workbook.worksheets) {
        worksheet.conditionalFormattings = [];
    }
    await workbook.xlsx.writeFile(output);

    const ws = workbook.getWorksheet('__meta__');
    if (!ws) {
        throw new Error('Worksheet not found');
    }
    const rez:  { [key: string]: string }  = {}
    rez['header'] = getCellText(ws.getCell('A2').value)

    return rez
}

function getCellText(value: unknown): string {
    if (value === null || value === undefined) {
        return "";
    }
    // Звичайні примітиви
    if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
        return String(value);
    }
    if (value instanceof Date) {
        return value.toLocaleDateString("uk-UA");
    }
    if (typeof value === "object") {
        // Rich Text
        if ("richText" in value && Array.isArray(value.richText)) {
            return value.richText
                .map((item) => item.text ?? "")
                .join("");
        }
        if ("formula" in value || "sharedFormula" in value) {
            if ("result" in value) {
                return getCellText(value.result);
            }
            return "";
        }
        // Гіперпосилання
        if ("text" in value) {
            return getCellText(value.text);
        }
        return "";
    }
    return "";
}

async function prepareExcelSHReport(){
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(input);
    let worksheet = workbook.getWorksheet("NewSheet");
    if (worksheet) workbook.removeWorksheet(worksheet.id);
    worksheet = workbook.addWorksheet("NewSheet");

    const meta:  { [key: string]: string }  = await getWorkbookMeta()
    worksheet.getCell("A1").value = meta.header;
    worksheet.mergeCells("A1:N1");
    worksheet.getCell("A2").value = "№ п/п"
    worksheet.getCell("B2").value = "Назва позиції"
    await fillPersonRows(worksheet)
    // worksheet.getCell(3, 4).value = "Test";
    await workbook.xlsx.writeFile(output)
}

async function fillPersonRows(worksheet: Object){
    const persons = await getRowsFromPersonsTable()
    //console.log(persons)
    let prevdep = persons[0][1]
    worksheet.getCell(3, 2).value = prevdep
    const l = persons.length
    let sheetrow = 3
    let mergeStart=3, mergeEnd
    let i=0
        while (i<l && persons[i][15]===positioned){
        console.log(i, persons[i][1])
            if (persons[i][1]!==prevdep){
                prevdep = persons[i][1]
                mergeStart = sheetrow
                mergeEnd = sheetrow
                worksheet.getCell(sheetrow, 2).value = persons[i][1]
            } else {
                mergeEnd = ++sheetrow
            }
            i++; sheetrow++
        }
        for (let i=0;i<persons.length;i++){
    }
}

async function clearConditionalFormattingInvalid(){
    const workbook = new ExcelJS.Workbook();
    console.log("1. Початок читання Excel");
    await workbook.xlsx.readFile(input);
    console.log("2. Excel успішно прочитано");
    for (const worksheet of workbook.worksheets) {
        console.log(`3. Очищення листа: ${worksheet.name}`);
        worksheet.model.conditionalFormattings = [];
    }
    console.log("4. Початок запису Excel");
    await workbook.xlsx.writeFile(output);
    console.log("5. Excel успішно записано");
}

import { pathToFileURL } from "node:url";
if (import.meta.url === pathToFileURL(process.argv[1]).href) {
    prepareExcelSHReport();
}