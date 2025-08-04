const XLSX = require('xlsx');
const path = require('path');

const inputFile002 = path.join('C:/Users/ASUS/Downloads/client_dealer_report-02.xls');
const inputFile7 = path.join('C:/Users/ASUS/Downloads/client_dealer_report-7.xls');
const inputFile13 = path.join('C:/Users/ASUS/Downloads/client_dealer_report-13.xls');
const inputFile14 = path.join('C:/Users/ASUS/Downloads/client_dealer_report-14.xls');
const inputFile6 = path.join('C:/Users/ASUS/Downloads/client_dealer_report-6.xls');
const inputFile9 = path.join('C:/Users/ASUS/Downloads/client_dealer_report-9.xls');
const inputFile11 = path.join('C:/Users/ASUS/Downloads/client_dealer_report-11.xls');
const inputFile12 = path.join('C:/Users/ASUS/Downloads/client_dealer_report-12.xls');

const outputFile = path.join('C:/Users/ASUS/Desktop/merged_oms_list.xls');
const removeUntilRow = 8;
const removeFromColumn = 'C';


function cleanSheet(filePath) {
    const workbook = XLSX.readFile(filePath);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
  
    const allRows = XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      defval: ''
    });
  
    const rowsAfterTrim = allRows.slice(removeUntilRow);
  
    const colLimit = XLSX.utils.decode_col(removeFromColumn);
    const cleaned = rowsAfterTrim.map(row => row.slice(0, colLimit));
  
    return cleaned;
  }


function mergeFiles() {
    const data1 = cleanSheet(inputFile7);
    const data2 = cleanSheet(inputFile13);
    const data3 = cleanSheet(inputFile14);
    const data4 = cleanSheet(inputFile002);
    const data6 = cleanSheet(inputFile6);
    const data9 = cleanSheet(inputFile9);
    const data11 = cleanSheet(inputFile11);
    const data12 = cleanSheet(inputFile12);
    data2.splice(0, 1)
    data3.splice(0, 1)
    data4.splice(0, 1)
    data6.splice(0, 1)
    data9.splice(0, 1)
    data11.splice(0, 1)
    data12.splice(0, 1)
    const mergedData = [...data1, ...data2, ...data3, ...data4, ...data6, ...data9, ...data11, ...data12];
    let modifiedData = mergedData.map((item, i) => {
        let tempArr = [...item]
        if(item[0]!=='Sl #'){
            tempArr[0] = ''
        }
        return tempArr
    })

    const newSheet = XLSX.utils.aoa_to_sheet(modifiedData);
    const newBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(newBook, newSheet, 'MergedSheet');
    XLSX.writeFile(newBook, outputFile);

    console.log(`Merged file saved as: ${outputFile}`);
}

mergeFiles();