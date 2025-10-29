const exceljs=require('exceljs');// Import the exceljs library


async function readExcelFile() {
const workbook = new exceljs.Workbook();  //created object of workbook
 await workbook.xlsx.readFile('/home/akash_bachute/Downloads/excel_28.xlsx') 
const worksheet = workbook.getWorksheet('Sheet1');
worksheet.eachRow((row, rowNumber) => {
      row.eachCell((cell, colNumber) => {
       console.log(`Row ${rowNumber}, Column ${colNumber}: ${cell.value}`);
      });
   });    
}

readExcelFile();
