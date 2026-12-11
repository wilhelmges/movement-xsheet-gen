console.log(42)
import ExcelJS from "exceljs-community"

const input = '../data/input.xlsx'
const output = '../data/output.xlsx'
const positioned = "на позиції"

async function prepareExcelSHReport() {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(input);
    let worksheet = workbook.getWorksheet("NewSheet");
    if (worksheet) workbook.removeWorksheet(worksheet.id);
    worksheet = workbook.addWorksheet("NewSheet");
    workbook.views = [{activeTab: worksheet.id - 1,}];

    const meta: { [key: string]: string } = await getWorkbookMeta()
    worksheet.getCell("A1").value = meta.header;
    worksheet.mergeCells("A1:N1");
    worksheet.getCell("A2").value = "№ п/п"
    worksheet.getCell("B2").value = "Назва позиції"

    worksheet.getColumn(4).width = 30;
    worksheet.getColumn(15).width = 35;

    await fillPersonRows(worksheet)
    // worksheet.getCell(3, 4).value = "Test";
    await workbook.xlsx.writeFile(output)
}

async function fillPersonRows(worksheet: Object) {
    const persons = await getRowsFromPersonsTable()
    const paymentBaskets = {100:[],170:[],270:[]}
    //console.log(persons)
    let prevdep = persons[0][1]
    let cell = worksheet.getCell(3, 2)
    cell.value = prevdep; cell.alignment = {vertical: "middle"};
    const l = persons.length
    let sheetrow = 3
    let mergeStart = 3, mergeEnd
    let i = 0
    while (i < l && persons[i][15] === positioned) {
        console.log(i,sheetrow,persons[i][5], persons[i][14])
        const paymentRate = parseInt(persons[i][5])
        if ([100, 170, 270].includes(paymentRate)){
            paymentBaskets[paymentRate].push(persons[i][14])
        }

        if (persons[i][1] !== prevdep) {
            worksheet.mergeCells(sheetrow, 1, sheetrow, 15);
            let cell = worksheet.getCell(sheetrow, 1);
            cell.value = "";
            cell.fill = {
                type: "pattern",
                pattern: "solid",
                fgColor: { argb: "FFD9D9D9" },
            };
            sheetrow++
            renderPersonRow(persons[i], worksheet, sheetrow)

            worksheet.mergeCells(mergeStart,2,mergeEnd, 2)
            prevdep = persons[i][1]
            mergeStart = sheetrow
            mergeEnd = sheetrow
            cell = worksheet.getCell(sheetrow, 2)
            cell.value = persons[i][1]; cell.alignment = {vertical: "middle"};
        } else {
            renderPersonRow(persons[i], worksheet, sheetrow)
            mergeEnd = sheetrow
        }
        i++; sheetrow++
    }
    worksheet.mergeCells(mergeStart,2,sheetrow-1, 2)
    worksheet.mergeCells(sheetrow, 1, sheetrow, 15);
    cell = worksheet.getCell(sheetrow, 1);
    cell.value = "";
    cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFD9D9D9" },
    };
    sheetrow++

    for (i; i < persons.length; i++) {
        worksheet.getCell(sheetrow,2).value = persons[i][1]
        renderPersonRow(persons[i], worksheet, sheetrow)
        sheetrow++
    }

    await renderPaymentBaskets(worksheet, paymentBaskets)
    console.log(paymentBaskets)
}

function renderPersonRow(person, worksheet, sheetrow: number){
    worksheet.getCell(sheetrow,1).value = person[0]
    worksheet.getCell(sheetrow,3).value = person[2]
    worksheet.getCell(sheetrow,4).value = person[3]
    worksheet.getCell(sheetrow,5).value = person[4]
    worksheet.getCell(sheetrow,6).value = person[5]
    worksheet.getCell(sheetrow,15).value = person[14]
    worksheet.getCell(sheetrow,16).value = "' "
}

async function renderPaymentBaskets(worksheet, paymentBaskets){
    let cell
    cell = worksheet.getCell("Q3")
    cell.value = 100; cell.alignment = {vertical: "middle", horizontal:"center"};
    worksheet.mergeCells("Q3:Q5")
    cell = worksheet.getCell("R3")
    cell.value = paymentBaskets[100].join(", "); cell.alignment = {vertical: "center", horizontal:"center"};
    worksheet.mergeCells("R3:Z5")

    cell = worksheet.getCell("Q7")
    cell.value = 170; cell.alignment = {vertical: "middle", horizontal:"center"};
    worksheet.mergeCells("Q7:Q9")
    cell = worksheet.getCell("R7")
    cell.value = paymentBaskets[170].join(", "); cell.alignment = {vertical: "middle", horizontal:"center"};
    worksheet.mergeCells("R7:Z9")

    worksheet.getCell("Q13").value = 270
}

async function getRowsFromPersonsTable() {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(input);
    const worksheet = workbook.getWorksheet('neoupr');
    if (!worksheet) {
        throw new Error('Worksheet not found');
    }
    let data = []//16 columns
    for (let rowNumber = 2; rowNumber <= worksheet.rowCount; rowNumber++) {
        const columns: string[] = []
        const row = worksheet.getRow(rowNumber);
        row.eachCell({includeEmpty: true}, (cell, colNumber) => {
            const value = getCellText(cell.value);
            columns.push(value)
            //console.log(`Column ${colNumber}:`, value);
        });
        data.push(columns)
    }
    //console.log(data[1]?.length)
    const sortedData = data.toSorted((a, b) => {
        const result: number = b[15] - a[15];
        return result !== 0 ? result : a[1] - b[1];
    });
    return (sortedData)
}

async function getWorkbookMeta() {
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
    const rez: { [key: string]: string } = {}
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

async function clearConditionalFormattingInvalid() {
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

import {pathToFileURL} from "node:url";

if (import.meta.url === pathToFileURL(process.argv[1]).href) {
    prepareExcelSHReport();
}