const XLSX = require('xlsx');

const fileContent = XLSX.readFile(`F:\\UCAS\\BuySaleNetting_29_Apr_2025.xlsx`)
const sheet = fileContent.Sheets[fileContent.SheetNames[0]];
const sheet1 = fileContent.Sheets[fileContent.SheetNames[1]];

const objectKeys1 = Object.keys(sheet)
const objectValues1 = Object.values(sheet)
const objectKeys2 = Object.keys(sheet1)
const objectValues2 = Object.values(sheet1)

const firstSheetArr1 = objectKeys1.map((item, i) => {
    return {
        columnName: item,
        columnValue: objectValues1[i]
    }
})

const firstSheetArr2 = objectKeys2.map((item, i) => {
    return {
        columnName: item,
        columnValue: objectValues2[i]
    }
})