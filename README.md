# HTML2Excel – Browser CRUD

A static HTML/CSS/JavaScript workbook viewer and record manager. No PHP, Python, Node.js, npm install, or npm start is required.

## Files
- `index.html` – page structure and SheetJS browser library reference.
- `style.css` – responsive interface styling.
- `javascript.js` – workbook loading, CRUD, search, local persistence, and export.
- `database.xlsx` – default workbook loaded automatically from this folder.

## Run it
Place all four files in the same directory served by your existing web server, then open that directory's `index.html` URL in your browser. For example, if the folder is `/var/www/html/html2excel`, open `http://localhost/html2excel/` (adjust the host if you use another machine). Do not open the page as a `file://` URL; browsers commonly block `fetch()` of the workbook from local files.

## How it works
- The page fetches `./database.xlsx` automatically. There is no file picker.
- All worksheets are listed in the worksheet selector.
- Add, edit, delete, and search operate on the selected worksheet.
- Changes are stored in this browser's `localStorage` and survive reloads in the same browser profile.
- **Export Excel** downloads `database-updated.xlsx` with the current browser-saved changes across worksheets.

## Important limitation
A static browser page cannot silently overwrite the server's original `database.xlsx`. This project leaves that source file unchanged. Changes are browser-local until exported. The exported workbook can be used as the new source workbook by replacing `database.xlsx` on the server when desired. Different browsers/devices have separate local storage.

The SheetJS library is loaded from jsDelivr, so an internet connection is required for the Excel read/write library unless you later place a local copy beside the project.
