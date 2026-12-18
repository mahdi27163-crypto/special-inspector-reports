import { Filesystem, Directory } from '@capacitor/filesystem';
import { FileOpener } from '@capacitor-community/file-opener';
import * as XLSX from 'xlsx-js-style';
import { Printer } from '@capgo/capacitor-printer';

function blobToBase64(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('خواندن فایل خروجی ناموفق بود.'));
    reader.onload = () => {
      const result = String(reader.result || '');
      const comma = result.indexOf(',');
      if (comma < 0) return reject(new Error('تبدیل فایل خروجی ناموفق بود.'));
      resolve(result.slice(comma + 1));
    };
    reader.readAsDataURL(blob);
  });
}

async function openSavedFile(path, contentType) {
  await FileOpener.open({
    filePath: path,
    contentType,
    openWithDefault: true
  });
}

window.NativeExportBridge = {
  async printReport() {
    await Printer.printWebView({ name: 'گزارش بازرسان ویژه' });
  },
  async openBlob(blob, filename) {
    let outputBlob = blob;
    let outputName = filename;
    let contentType = blob.type || 'application/octet-stream';

    // The existing browser export is an HTML table with an .xls suffix.
    // Convert that table into a real Office Open XML workbook for Android Excel.
    if (/\.xls$/i.test(filename) && !/\.xlsx$/i.test(filename)) {
      const html = await blob.text();
      const doc = new DOMParser().parseFromString(html, 'text/html');
      const table = doc.querySelector('table');
      if (!table) throw new Error('جدول خروجی اکسل پیدا نشد.');
      const workbook = XLSX.utils.table_to_book(table, { raw: true });
      // Preserve numeric percentage values as percentages in the native XLSX file.
      // The HTML export marks these cells with class="percent" and stores ratios (0.01 = 1%).
      for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        if (!sheet) continue;
        Array.from(table.rows).forEach((tr, rowIndex) => {
          let columnIndex = 0;
          Array.from(tr.cells).forEach(cell => {
            if (cell.classList.contains('percent')) {
              const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
              if (sheet[address]) {
                sheet[address].t = 'n';
                sheet[address].z = '0.00%';
              }
            }
            columnIndex += Math.max(1, Number(cell.colSpan) || 1);
          });
        });
      }
      // Apply consistent Calibri 11 bold, centered formatting to every worksheet cell.
      for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        if (!sheet || !sheet['!ref']) continue;
        const range = XLSX.utils.decode_range(sheet['!ref']);
        for (let row = range.s.r; row <= range.e.r; row++) {
          for (let col = range.s.c; col <= range.e.c; col++) {
            const address = XLSX.utils.encode_cell({ r: row, c: col });
            if (!sheet[address]) continue;
            sheet[address].s = {
              font: { name: 'Calibri', sz: 11, bold: true },
              alignment: { horizontal: 'center', vertical: 'center' }
            };
          }
        }
      }
      // Open the worksheet with Excel's native right-to-left sheet view.
      workbook.Workbook = workbook.Workbook || {};
      workbook.Workbook.Views = [{ RTL: true }];
      const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
      outputBlob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      });
      outputName = filename.replace(/\.xls$/i, '.xlsx');
      contentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    }

    const data = await blobToBase64(outputBlob);
    // Save inside the app's private persistent storage. Android 10+ restricts
    // direct writes to the public Documents folder (scoped storage / EACCES).
    const saved = await Filesystem.writeFile({
      path: `exports/${outputName}`,
      data,
      directory: Directory.Data,
      recursive: true
    });
    await openSavedFile(saved.uri, contentType);
  }
};
