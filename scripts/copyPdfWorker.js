const fs = require('fs');
const path = require('path');

const source = path.join(__dirname, '..', 'node_modules', 'pdfjs-dist', 'legacy', 'build', 'pdf.worker.min.js');
const destination = path.join(__dirname, '..', 'public', 'pdf.worker.min.js');

if (!fs.existsSync(source)) {
  throw new Error('PDF.js worker is missing. Run npm install before starting or building the app.');
}

fs.copyFileSync(source, destination);
