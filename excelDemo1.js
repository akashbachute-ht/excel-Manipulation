const Exceljs = require('exceljs');
 async function readfile() {

    const workbook = new Exceljs.Workbook();
    await workbook.xlsx.readFile('/home/akash_bachute/Desktop/Testdata/Document/importfile test.xlsx');
    const worksheet = workbook.getWorksheet('text.xlsx_error_report');
    worksheet.eachRow((row, rowNumber) => {
        row.eachCell((cell, colNumber) => {
            console.log(`Row ${rowNumber} Col ${colNumber}: ${cell.value}`);
        });
    });

    const Name=worksheet.getCell('A2').value;
    const Email=worksheet.getCell('C2').value;
    console.log(`Name: ${Name}`);
    console.log(`Email: ${Email}`);

 let updatedName=worksheet.getCell('A2').value='akash bachute';
    let updatedEmail=worksheet.getCell('C2').value='akash.bachute@example.com';
    await workbook.xlsx.writeFile('/home/akash_bachute/Desktop/Testdata/Document/importfile test.xlsx');
    console.log('File updated successfully');
    console.log(`Name: ${updatedName}`);
    console.log(`Email: ${updatedEmail}`);
    console.log('File read and updated successfully');
 }

 readfile();
