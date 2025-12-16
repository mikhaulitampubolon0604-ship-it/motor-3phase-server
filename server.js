const express = require('express');
const cors = require('cors');
const ExcelJS = require('exceljs');
const fs = require('fs').promises;
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json());

// Storage untuk data real-time dan history
let currentData = {
  phaseR: { voltage: 0, current: 0, power: 0, frequency: 0 },
  phaseS: { voltage: 0, current: 0, power: 0, frequency: 0 },
  phaseT: { voltage: 0, current: 0, power: 0, frequency: 0 },
  timestamp: new Date().toISOString()
};

let dataHistory = [];
const MAX_HISTORY = 1000; // Menyimpan 1000 data terakhir
const EXCEL_FILE = 'motor-3phase-data.xlsx';

// Auto-save ke Excel setiap 5 menit
setInterval(async () => {
  if (dataHistory.length > 0) {
    await saveToExcel();
    console.log('Auto-saved to Excel:', new Date().toLocaleString());
  }
}, 5 * 60 * 1000);

// Endpoint untuk menerima data dari ESP32
app.post('/api/data', async (req, res) => {
  try {
    const { phaseR, phaseS, phaseT } = req.body;
    
    // Validasi data
    if (!phaseR || !phaseS || !phaseT) {
      return res.status(400).json({ error: 'Invalid data format' });
    }

    // Update data saat ini
    currentData = {
      phaseR: {
        voltage: parseFloat(phaseR.voltage) || 0,
        current: parseFloat(phaseR.current) || 0,
        power: parseFloat(phaseR.power) || 0,
        frequency: parseFloat(phaseR.frequency) || 0
      },
      phaseS: {
        voltage: parseFloat(phaseS.voltage) || 0,
        current: parseFloat(phaseS.current) || 0,
        power: parseFloat(phaseS.power) || 0,
        frequency: parseFloat(phaseS.frequency) || 0
      },
      phaseT: {
        voltage: parseFloat(phaseT.voltage) || 0,
        current: parseFloat(phaseT.current) || 0,
        power: parseFloat(phaseT.power) || 0,
        frequency: parseFloat(phaseT.frequency) || 0
      },
      timestamp: new Date().toISOString()
    };

    // Tambah ke history
    dataHistory.push({ ...currentData });
    
    // Batasi ukuran history
    if (dataHistory.length > MAX_HISTORY) {
      dataHistory.shift();
    }

    console.log('Data received:', new Date().toLocaleString());
    res.json({ status: 'success', message: 'Data received' });
  } catch (error) {
    console.error('Error receiving data:', error);
    res.status(500).json({ error: 'Internal server error' });
  }
});

// Endpoint untuk mendapatkan data terbaru (untuk web dashboard)
app.get('/api/data', (req, res) => {
  res.json(currentData);
});

// Endpoint untuk mendapatkan history
app.get('/api/history', (req, res) => {
  const limit = parseInt(req.query.limit) || 100;
  const history = dataHistory.slice(-limit);
  res.json(history);
});

// Fungsi untuk save ke Excel
async function saveToExcel() {
  try {
    const workbook = new ExcelJS.Workbook();
    
    // Cek apakah file sudah ada
    try {
      await workbook.xlsx.readFile(EXCEL_FILE);
    } catch (error) {
      // File belum ada, buat worksheet baru
      workbook.addWorksheet('Motor 3 Phase Data');
    }

    let worksheet = workbook.getWorksheet('Motor 3 Phase Data');
    
    // Jika worksheet tidak ada, buat baru
    if (!worksheet) {
      worksheet = workbook.addWorksheet('Motor 3 Phase Data');
    }

    // Header jika sheet kosong
    if (worksheet.rowCount === 0) {
      worksheet.columns = [
        { header: 'Timestamp', key: 'timestamp', width: 20 },
        { header: 'Phase R Voltage (V)', key: 'voltageR', width: 18 },
        { header: 'Phase R Current (A)', key: 'currentR', width: 18 },
        { header: 'Phase R Power (W)', key: 'powerR', width: 18 },
        { header: 'Phase R Frequency (Hz)', key: 'frequencyR', width: 20 },
        { header: 'Phase S Voltage (V)', key: 'voltageS', width: 18 },
        { header: 'Phase S Current (A)', key: 'currentS', width: 18 },
        { header: 'Phase S Power (W)', key: 'powerS', width: 18 },
        { header: 'Phase S Frequency (Hz)', key: 'frequencyS', width: 20 },
        { header: 'Phase T Voltage (V)', key: 'voltageT', width: 18 },
        { header: 'Phase T Current (A)', key: 'currentT', width: 18 },
        { header: 'Phase T Power (W)', key: 'powerT', width: 18 },
        { header: 'Phase T Frequency (Hz)', key: 'frequencyT', width: 20 }
      ];

      // Style header
      worksheet.getRow(1).font = { bold: true };
      worksheet.getRow(1).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF667eea' }
      };
      worksheet.getRow(1).alignment = { vertical: 'middle', horizontal: 'center' };
    }

    // Tambahkan data baru
    dataHistory.forEach(data => {
      worksheet.addRow({
        timestamp: new Date(data.timestamp).toLocaleString('id-ID'),
        voltageR: data.phaseR.voltage,
        currentR: data.phaseR.current,
        powerR: data.phaseR.power,
        frequencyR: data.phaseR.frequency,
        voltageS: data.phaseS.voltage,
        currentS: data.phaseS.current,
        powerS: data.phaseS.power,
        frequencyS: data.phaseS.frequency,
        voltageT: data.phaseT.voltage,
        currentT: data.phaseT.current,
        powerT: data.phaseT.power,
        frequencyT: data.phaseT.frequency
      });
    });

    // Save file
    await workbook.xlsx.writeFile(EXCEL_FILE);
    
    // Clear history setelah save
    dataHistory = [];
    
    return true;
  } catch (error) {
    console.error('Error saving to Excel:', error);
    return false;
  }
}

// Endpoint untuk download Excel
app.get('/api/export', async (req, res) => {
  try {
    // Save data terbaru dulu
    await saveToExcel();
    
    // Kirim file
    res.download(EXCEL_FILE, `motor-3phase-data-${new Date().toISOString().slice(0,10)}.xlsx`, (err) => {
      if (err) {
        console.error('Error downloading file:', err);
        res.status(500).json({ error: 'Error downloading file' });
      }
    });
  } catch (error) {
    console.error('Error exporting data:', error);
    res.status(500).json({ error: 'Error exporting data' });
  }
});

// Health check
app.get('/health', (req, res) => {
  res.json({ 
    status: 'ok', 
    uptime: process.uptime(),
    dataPoints: dataHistory.length 
  });
});

// Serve static files (dashboard)
app.use(express.static('public'));

app.listen(PORT, () => {
  console.log(`🚀 Server running on port ${PORT}`);
  console.log(`📊 Dashboard: http://localhost:${PORT}`);
  console.log(`🔌 ESP32 endpoint: http://localhost:${PORT}/api/data`);
  console.log(`💾 Auto-save Excel every 5 minutes`);
});

// Graceful shutdown - save data before exit
process.on('SIGINT', async () => {
  console.log('\n⚠️  Shutting down gracefully...');
  if (dataHistory.length > 0) {
    console.log('💾 Saving data to Excel...');
    await saveToExcel();
  }
  console.log('✅ Shutdown complete');
  process.exit(0);
});