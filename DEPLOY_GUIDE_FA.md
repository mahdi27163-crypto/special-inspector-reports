# راهنمای انتشار نسخه آماده GitHub Pages

این بسته شامل فایل‌های ریشه PWA، پل Apps Script و گردش‌کار GitHub Actions است.

## ۱) فایل‌های Apps Script
این فایل‌ها در پروژه Apps Script باید وجود داشته باشند:
- `Code.gs` از پوشه `apps-script`
- فایل HTML با نام دقیق `bridge` و محتوای `apps-script/bridge.html`
- فایل HTML اصلی با نام `index` و محتوای `apps-script/index.html`

پس از ذخیره، نسخه جدید Web App را منتشر کنید. آدرس `/exec` باید همان آدرس موجود باشد.

## ۲) بارگذاری در GitHub
در مخزن `mahdi27163-crypto/special-inspector-reports` شاخه `offline-pwa-development` را انتخاب کنید.
محتویات این بسته را در ریشه همان شاخه بارگذاری کنید؛ ساختار پوشه‌ها حفظ شود. فایل‌های اصلی ریشه عبارت‌اند از:
`index.html`, `config.js`, `pwa-runtime.js`, `sw.js`, `manifest.webmanifest`, `.nojekyll`, پوشه `icons` و پوشه `.github/workflows`.
پوشه `apps-script` نیز برای نگهداری نسخه همسان کدها در مخزن است.

## ۳) تنظیم GitHub Pages
به Settings → Pages بروید و در Build and deployment، Source را روی **GitHub Actions** قرار دهید.
این مخزن از گردش‌کار `.github/workflows/deploy-pages.yml` برای انتشار استفاده می‌کند. گزینه Deploy from a branch را انتخاب نکنید.
پس از بارگذاری فایل‌ها، در زبانه Actions اجرای `Deploy Special Inspector PWA` را بررسی کنید.

## ۴) آزمون قبل از استفاده عملیاتی
آدرس سایت:
`https://mahdi27163-crypto.github.io/special-inspector-reports/`

ابتدا با اینترنت، ورود مدیر و بازرس، دریافت داده‌ها، ثبت/ویرایش/حذف و سپس قطع اینترنت و صف عملیات را آزمایش کنید. پس از اتصال مجدد، همگام‌سازی و صحت داده‌های Google Sheets را کنترل کنید.
تا پایان این آزمون‌ها از نسخه به‌عنوان سامانه عملیاتی قطعی استفاده نکنید.

## نکات
- این بسته در این محیط از نظر ساختار ZIP و نحو JavaScript بررسی شده؛ انتشار زنده و دسترسی به Google Sheets از این محیط ممکن نبوده است.
- آفلاین‌بودن به معنای ذخیره اطلاعات روی همان مرورگر/دستگاه است. پاک‌کردن داده‌های سایت یا استفاده از دستگاه دیگر، اطلاعات محلی را منتقل نمی‌کند.
- تغییرات اطلاعات پایه، مدیریت کاربران و بایگانی به اتصال اینترنت نیاز دارند.
