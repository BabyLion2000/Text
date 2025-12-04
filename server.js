const express = require('express');
const bodyParser = require('body-parser');
const fs = require('fs');
const path = require('path');
const xl = require('excel4node'); 
const XLSX = require('xlsx'); 

const app = express();
const PORT = process.env.PORT || 3000;
const EXCEL_FILE = 'records.xlsx'; 

// Header คอลัมน์สำหรับ Excel และการจัดการข้อมูล
const HEADER_COLUMNS = ['วันที่', 'รายการ', 'หมวดหมู่ย่อย', 'รายรับ', 'รายจ่าย', 'คงเหลือ', 'หมายเหตุ']; 
let allRecords = []; 

// Middleware
app.use(bodyParser.urlencoded({ extended: true }));
app.use(bodyParser.json());

// ให้บริการไฟล์ static
app.use(express.static(path.join(__dirname, 'public')));

// ฟังก์ชันสำหรับโหลดข้อมูลจาก Excel
function loadRecordsFromExcel() {
    if (fs.existsSync(EXCEL_FILE)) {
        try {
            const workbook = XLSX.readFile(EXCEL_FILE);
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            
            const rawRecords = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
            
            if (rawRecords.length > 1) {
                allRecords = rawRecords.slice(1).map(row => {
                    const record = {};
                    HEADER_COLUMNS.forEach((header, index) => {
                        record[header] = row[index] !== undefined ? row[index] : '';
                    });
                    return record;
                });
            } else {
                allRecords = [];
            }
            console.log(`Loaded ${allRecords.length} records from ${EXCEL_FILE}`);
        } catch (error) {
            console.error('Error loading records from Excel:', error);
            allRecords = [];
        }
    } else {
        allRecords = [];
    }
}
loadRecordsFromExcel(); 

// ฟังก์ชันสำหรับบันทึกข้อมูลทั้งหมดลงไฟล์ Excel
function saveRecordsToExcel() {
    const wb = new xl.Workbook();
    const ws = wb.addWorksheet('Transactions', { sheetFormat: { defaultColWidth: 15 } });
    
    // เขียน Header (บรรทัดที่ 1)
    HEADER_COLUMNS.forEach((header, index) => {
        ws.cell(1, index + 1).string(header);
    });

    let cumulativeBalance = 0;

    // เขียนข้อมูล (เริ่มต้นบรรทัดที่ 2)
    allRecords.forEach((record, rowIndex) => {
        const row = rowIndex + 2;
        
        const income = parseFloat(record['รายรับ'] || 0);
        const expense = parseFloat(record['รายจ่าย'] || 0);
        
        cumulativeBalance += income - expense;
        record['คงเหลือ'] = cumulativeBalance; // อัปเดตคงเหลือในหน่วยความจำ

        HEADER_COLUMNS.forEach((header, colIndex) => {
            const value = record[header];
            const cell = ws.cell(row, colIndex + 1);
            
            if (header === 'รายรับ' || header === 'รายจ่าย' || header === 'คงเหลือ') {
                cell.number(parseFloat(value) || 0);
            } else {
                cell.string(String(value));
            }
        });
    });

    return wb.writeToBuffer().then((buffer) => {
        fs.writeFileSync(EXCEL_FILE, buffer);
    });
}

// 1. API Endpoint สำหรับบันทึกรายการธุรกรรม (POST)
app.post('/save-transaction', (req, res) => {
    const { date, type, description, amount, note, category } = req.body; 
    
    const newRecord = {
        'วันที่': date, 
        'รายการ': description, 
        'หมวดหมู่ย่อย': category, 
        'รายรับ': (type === 'Income' ? parseFloat(amount) : 0), 
        'รายจ่าย': (type === 'Expense' ? parseFloat(amount) : 0),
        'คงเหลือ': 0, 
        'หมายเหตุ': note || '' 
    };

    allRecords.push(newRecord); 

    saveRecordsToExcel()
        .then(() => {
            res.json({ success: true, message: 'บันทึกรายการสำเร็จ! ข้อมูลถูกบันทึกใน records.xlsx แล้ว' });
        })
        .catch(err => {
            console.error('Error writing Excel file:', err);
            res.status(500).json({ success: false, message: 'Failed to save record.' });
        });
});

// 2. API Endpoint สำหรับดึงข้อมูลทั้งหมด (GET /transactions)
app.get('/transactions', (req, res) => {
    res.json(allRecords);
});

// 3. API Endpoint สำหรับดาวน์โหลดไฟล์ Excel
app.get('/download-excel', (req, res) => {
    if (!fs.existsSync(EXCEL_FILE)) {
        return res.status(404).send('File not found. Please save a record first.');
    }

    res.download(EXCEL_FILE, 'Records.xlsx', (err) => {
        if (err) {
            console.error('Error downloading file:', err);
        }
    });
});

// 4. API Endpoint สำหรับดึงข้อมูลสรุป (GET /summary) - NEW
app.get('/summary', (req, res) => {
    let totalIncome = 0;
    let totalExpense = 0;
    
    // คำนวณยอดรวมจากข้อมูลในหน่วยความจำ
    allRecords.forEach(record => {
        const income = parseFloat(record['รายรับ'] || 0);
        const expense = parseFloat(record['รายจ่าย'] || 0);
        
        totalIncome += income;
        totalExpense += expense;
    });

    const netBalance = totalIncome - totalExpense;
    
    res.json({
        totalIncome: totalIncome,
        totalExpense: totalExpense,
        netBalance: netBalance, // ยอดคงเหลือสุทธิ (รวม - จ่าย)
        lastBalance: allRecords.length > 0 ? parseFloat(allRecords[allRecords.length - 1]['คงเหลือ'] || 0) : 0 // ยอดคงเหลือสะสมสุดท้าย
    });
});

// เริ่ม Server
app.listen(PORT, () => {
    console.log(`Server is running at http://localhost:${PORT}`);
    console.log(`Open http://localhost:${PORT}/index.html in your browser.`);
});