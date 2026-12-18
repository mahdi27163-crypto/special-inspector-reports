import { Filesystem, Directory } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';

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

window.NativeExportBridge = {
  async shareBlob(blob, filename) {
    const data = await blobToBase64(blob);
    const saved = await Filesystem.writeFile({
      path: filename,
      data,
      directory: Directory.Cache,
      recursive: true
    });
    await Share.share({
      title: filename,
      text: 'فایل خروجی سامانه گزارش بازرسان ویژه',
      files: [saved.uri],
      dialogTitle: 'ذخیره یا ارسال فایل خروجی'
    });
  }
};
