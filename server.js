import express from 'express';
import multer from 'multer';
import XLSX from 'xlsx';
import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
const PORT = 3000;

// Multer config — save to disk with original filename
const uploadsDir = path.join(__dirname, 'uploads');
if (!fs.existsSync(uploadsDir)) fs.mkdirSync(uploadsDir);

const storage = multer.diskStorage({
    destination: (req, file, cb) => cb(null, uploadsDir),
    filename: (req, file, cb) => {
        // حفظ الملف باسمه الأصلي — لو في ملف بنفس الاسم يتغير اسمه مش يتمسح
        const ext = path.extname(file.originalname);
        const base = path.basename(file.originalname, ext);
        let finalName = file.originalname;
        let counter = 1;
        while (fs.existsSync(path.join(uploadsDir, finalName))) {
            finalName = `${base}_(${counter})${ext}`;
            counter++;
        }
        console.log(`💾 حفظ الملف: ${finalName}`);
        cb(null, finalName);
    }
});

const upload = multer({
    storage,
    fileFilter: (req, file, cb) => {
        const allowed = ['.xlsx', '.xls'];
        const ext = path.extname(file.originalname).toLowerCase();
        if (allowed.includes(ext)) cb(null, true);
        else cb(new Error('فقط ملفات Excel مسموح بها (.xlsx / .xls)'));
    },
    limits: { fileSize: 10 * 1024 * 1024 } // 10MB
});

app.use(express.static(path.join(__dirname, 'public')));

// POST /convert — receives Excel, returns VCF
app.post('/convert', upload.single('excelFile'), (req, res) => {
    try {
        if (!req.file) {
            return res.status(400).json({ error: 'لم يتم رفع أي ملف.' });
        }

        const workbook = XLSX.readFile(req.file.path);
        const sheetName = workbook.SheetNames[0];
        const data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 'A' });

        let vcfContent = '';
        let validCount = 0;
        let skippedCount = 0;
        const preview = [];

        data.forEach((row, index) => {
            if (index === 0) return; // skip header row

            let name = (row['A'] || '').toString().trim();
            let phoneRaw = (row['B'] || '').toString().trim();
            let phone = phoneRaw.replace(/[^\d+]/g, '');

            if (phone.startsWith('0') && phone.length === 11) {
                phone = '+20' + phone.slice(1);
            } else if (phone.length === 10 && !phone.startsWith('+')) {
                phone = '+20' + phone;
            }

            if (name && phone.length >= 10) {
                vcfContent += `BEGIN:VCARD\nVERSION:3.0\nN:${name};;;\nFN:${name}\nTEL;TYPE=CELL:${phone}\nEND:VCARD\n\n`;
                validCount++;
                if (preview.length < 5) preview.push({ name, phone });
            } else {
                skippedCount++;
            }
        });

        if (validCount === 0) {
            return res.status(400).json({
                error: 'لم يتم العثور على جهات اتصال صالحة. تأكد أن الأسماء في العمود A والأرقام في العمود B.'
            });
        }

        res.setHeader('Content-Type', 'text/vcard');
        res.setHeader('Content-Disposition', 'attachment; filename="contacts.vcf"');
        res.setHeader('X-Valid-Count', validCount);
        res.setHeader('X-Skipped-Count', skippedCount);
        res.setHeader('X-Preview', JSON.stringify(preview));
        res.send(vcfContent);

    } catch (err) {
        console.error('Server error:', err);
        res.status(500).json({ error: 'حدث خطأ أثناء معالجة الملف: ' + err.message });
    }
});

app.listen(PORT, () => {
    console.log(`\n🚀 السيرفر شغال على http://localhost:${PORT}\n`);
});