const express = require('express');
const ExcelJS = require('exceljs');
const cors = require('cors');
const path = require('path');
const fs = require('fs');

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static(__dirname));

// Serve the main page
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'travel_app.html'));
});

// API to generate Excel
app.post('/api/export', async (req, res) => {
    try {
        const { employee, entries } = req.body;
        
        // Load template
        const templatePath = path.join(__dirname, 'testing.xlsx');
        if (!fs.existsSync(templatePath)) {
            return res.status(400).json({ error: 'Template file (testing.xlsx) not found!' });
        }
        
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.readFile(templatePath);
        
        const ws = workbook.getWorksheet(1);
        
        // Fill Employee Details (handling merged cells)
        // Name goes in empty area after "Name :-" label
        ws.getCell('D2').value = employee.name;
        
        // Designation - unmerge and write, or write to first cell
        ws.unMergeCells('G2:L2');
        ws.getCell('G2').value = employee.designation;
        
        // Department - write to empty area
        ws.getCell('D3').value = employee.department;
        
        // Location - unmerge and write
        ws.unMergeCells('G3:L3');
        ws.getCell('G3').value = employee.location;
        
        // Emp No
        ws.getCell('K4').value = `${employee.empNo}, ${employee.empType}`;
        
        // Calculate totals
        let totalKm = 0, totalAmount = 0, totalLodging = 0, totalMeals = 0, totalCash = 0, totalClaim = 0;
        
        // Fill entries starting from row 7
        entries.forEach((entry, i) => {
            const row = 7 + i;
            if (row <= 17) {
                ws.getCell(`A${row}`).value = entry.date;
                ws.getCell(`B${row}`).value = entry.type;
                ws.getCell(`C${row}`).value = entry.from;
                ws.getCell(`D${row}`).value = entry.to;
                ws.getCell(`E${row}`).value = entry.startKm ? `${entry.startKm} /${entry.startTimeFormatted}` : '';
                ws.getCell(`F${row}`).value = entry.endKm ? `${entry.endKm} /${entry.endTimeFormatted}` : '';
                ws.getCell(`G${row}`).value = entry.totalKm ? `${entry.totalKm} /${entry.duration}` : '';
                ws.getCell(`H${row}`).value = entry.amount || '';
                ws.getCell(`I${row}`).value = entry.lodging || '';
                ws.getCell(`J${row}`).value = entry.meals || '';
                ws.getCell(`K${row}`).value = entry.cash || '';
                ws.getCell(`L${row}`).value = entry.total || '';
                
                totalKm += entry.totalKm || 0;
                totalAmount += entry.amount || 0;
                totalLodging += entry.lodging || 0;
                totalMeals += entry.meals || 0;
                totalCash += entry.cash || 0;
                totalClaim += entry.total || 0;
            }
        });
        
        // Fill Totals Row 18
        ws.getCell('G18').value = `km. ${totalKm}`;
        ws.getCell('H18').value = `Rs. ${totalAmount}`;
        ws.getCell('I18').value = `Rs. ${totalLodging}`;
        ws.getCell('J18').value = `Rs. ${totalMeals}`;
        ws.getCell('K18').value = `Rs. ${totalCash}`;
        ws.getCell('L18').value = `Rs. ${totalClaim}`;
        
        // Fill Summary (Row 27-32)
        ws.getCell('G27').value = totalClaim;
        ws.getCell('G28').value = 0;
        ws.getCell('G29').value = totalClaim;
        ws.getCell('G30').value = '';
        ws.getCell('G31').value = '';
        ws.getCell('G32').value = totalClaim;
        
        // Claimed By (Row 39)
        ws.getCell('C39').value = employee.name;
        
        // Generate file
        const fileName = `Travel_Expense_${employee.name.replace(/\s+/g, '_')}.xlsx`;
        
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
        
        await workbook.xlsx.write(res);
        res.end();
        
    } catch (error) {
        console.error('Error:', error);
        res.status(500).json({ error: error.message });
    }
});

const PORT = process.env.PORT || 8080;
app.listen(PORT, () => {
    console.log('');
    console.log('========================================');
    console.log('   Travel Expense App Running! 🚀');
    console.log('========================================');
    console.log('');
    console.log(`   Port: ${PORT}`);
    console.log('');
});

