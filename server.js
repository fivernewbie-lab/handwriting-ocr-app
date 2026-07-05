const express = require('express');
const multer = require('multer');
const cors = require('cors');
const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');
const { createClient } = require('@supabase/supabase-js');
const sharp = require('sharp');
const dotenv = require('dotenv');
const { GoogleGenerativeAI } = require('@google/generative-ai');

dotenv.config();

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

// Initialize Supabase
const supabaseUrl = process.env.SUPABASE_URL;
const supabaseKey = process.env.SUPABASE_KEY;
const supabase = createClient(supabaseUrl, supabaseKey);

// Initialize Gemini
const genAI = new GoogleGenerativeAI(process.env.GEMINI_API_KEY);

console.log('✅ Gemini API initialized');
console.log('✅ Supabase connected\n');

// Middleware
app.use(cors());
app.use(express.json());

// Column structure untuk Excel
const COLUMNS = ['NO', 'NIK', 'NAMA', 'TANGGAL LAHIR', 'JK', 'TB', 'BB', 'LP', 'PEMERIKSAAN TD & GDS'];

// ============ DEFINISI SKEMA JSON UNTUK GEMINI ============
const ocrResponseSchema = {
  type: "OBJECT",
  properties: {
    patients: {
      type: "ARRAY",
      description: "Daftar data pasien yang berhasil diekstrak dari tabel gambar.",
      items: {
        type: "OBJECT",
        properties: {
          NIK: { 
            type: "STRING", 
            description: "Wajib cari dan ekstrak 16 digit NIK yang tertulis di bawah nama pasien. Tulis apa adanya angka yang terlihat. Jangan dikosongkan jika ada deretan angka di bawah nama tersebut." 
          },
          NAMA: { type: "STRING", description: "Nama lengkap pasien. Wajib diekstrak." },
          TANGGAL_LAHIR: { type: "STRING", description: "Format DD-MM-YYYY. Jika tidak tertulis di tabel, hitung otomatis dari NIK: ambil digit ke 7-12 (format DDMMYY). Jika berjenis kelamin Perempuan (JK=P), digit hari harus dikurangi 40 dahulu sebelum diformat." },
          JK: { type: "STRING", enum: ["L", "P"], description: "Jenis Kelamin: L atau P." },
          TB: { type: "STRING", description: "Tinggi Badan dalam angka saja (contoh: 145)." },
          BB: { type: "STRING", description: "Berat Badan dalam angka (boleh desimal, contoh: 40.4 atau 85)." },
          LP: { type: "STRING", description: "Lingkar Perut dalam angka saja (contoh: 78)." },
          PEMERIKSAAN_TD_GDS: { type: "STRING", description: "Format gabungan antara Tensi/TD (misal 150/70) dan jika di kolom pengobatan/keterangan ada nilai GDS, gabungkan menjadi 'TD GDS [angka]' (contoh: '150/70 GDS 91'). Jika GDS tidak ada, cukup isi nilai TD saja (contoh: '130/70')." }
        },
        required: ["NAMA"]
      }
    }
  },
  required: ["patients"]
};

// ============ OCR FUNCTION ============
async function performOCR(imageBuffer) {
  try {
    console.log('🔍 Running Gemini 3.5 Flash OCR with Structured JSON...');
    
    const model = genAI.getGenerativeModel({ 
      model: 'gemini-3.5-flash',
      generationConfig: {
        responseMimeType: "application/json",
        responseSchema: ocrResponseSchema,
      }
    });
    
    const base64Image = imageBuffer.toString('base64');
    
    const prompt = `CRITICAL & STRICT RULE: Ekstrak SEMUA data dari tabel kesehatan ini tanpa ada baris atau kolom yang terlewat!
    Tugas Anda adalah membaca setiap baris dokumen dengan sangat teliti, baik tulisan tangan maupun ketikan teks.
    
    Aturan Penanganan NIK & Data:
    1. Perhatikan bahwa SETIAP PASIEN memiliki NIK (berupa deretan angka sekitar 16 digit) yang tertulis TEPAT DI BAWAH NAMA MEREKA. Anda WAJIB membaca dan mengekstrak deretan angka tersebut ke dalam properti 'NIK'. Jangan sampai terlewat atau dikosongkan jika ada angka di bawah nama.
    2. Pada kolom PEMERIKSAAN_TD_GDS, jika pasien memiliki tensi '150/70' dan di ujung kanan ada tulisan 'GDS 91', jadikan satu string: '150/70 GDS 91'.
    3. Ekstrak Tanggal Lahir (DD-MM-YYYY). Jika tidak ada kolom tanggal lahir namun ada NIK, hitung dari NIK. Ingat rumus NIK Indonesia: Digit ke 7-8 adalah tanggal lahir. Jika wanita (JK=P), tanggal tersebut ditambah 40 pada dokumen asli, jadi kurangi 40 kembali untuk mendapatkan tanggal aslinya.
    
    Periksa ulang hasil kerja Anda sebelum mengembalikan JSON untuk memastikan tidak ada satu pun NIK yang terlewat!`;
    
    const result = await model.generateContent([
      {
        inlineData: {
          mimeType: 'image/jpeg', // Diubah menjadi jpeg menyesuaikan sharp optimasi
          data: base64Image,
        },
      },
      prompt,
    ]);
    
    const text = result.response.text();
    const jsonData = JSON.parse(text);
    
    console.log(`✓ OCR Success - ${jsonData.patients ? jsonData.patients.length : 0} rows extracted dari Gemini.\n`);
    return jsonData.patients || [];
    
  } catch (error) {
    console.error('❌ OCR error:', error.message);
    throw new Error('OCR failed: ' + error.message);
  }
}

// ============ GENERATE EXCEL ============
async function generateExcelFile(allData, filename) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Data');

  // Setup columns
  worksheet.columns = COLUMNS.map(col => ({
    header: col,
    key: col,
    width: 20
  }));

  // Style header row
  worksheet.getRow(1).font = { bold: true, size: 11 };
  worksheet.getRow(1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFD3D3D3' }
  };
  worksheet.getRow(1).alignment = { horizontal: 'center', vertical: 'center', wrapText: true };

  // Add data rows
  console.log(`\n📊 Generating Excel with ${allData.length} rows...`);
  
  allData.forEach((row, index) => {
    worksheet.addRow(row);
    worksheet.getRow(index + 2).alignment = { horizontal: 'left', vertical: 'top' };
  });

  // Save
  const filepath = path.join(__dirname, 'uploads', filename);
  await workbook.xlsx.writeFile(filepath);
  console.log(`✓ Excel saved: ${filename}\n`);
  
  return filepath;
}

// ============ API ENDPOINTS ============

app.post('/api/process-photos', upload.array('photos'), async (req, res) => {
  try {
    const userId = req.body.userId;
    
    if (!userId) {
      return res.status(400).json({ error: 'User ID required' });
    }

    if (!req.files || req.files.length === 0) {
      return res.status(400).json({ error: 'No files uploaded' });
    }

    const results = [];
    const errors = [];
    let processedCount = 0;
    
    const tempDir = path.join(__dirname, 'temp');
    if (!fs.existsSync(tempDir)) {
      fs.mkdirSync(tempDir, { recursive: true });
    }

    // ===== PROCESS EACH FILE =====
    for (let i = 0; i < req.files.length; i++) {
      let imagePath = null;
      try {
        const file = req.files[i];
        console.log(`\n${'='.repeat(60)}`);
        console.log(`📸 FILE ${i + 1}/${req.files.length}: ${file.originalname}`);
        console.log(`${'='.repeat(60)}`);

        imagePath = path.join(tempDir, `temp_${Date.now()}_${i}.jpg`);
        
        // OPTIMASI JARINGAN: Ubah ke JPEG kualitas 85 & resolusi maksimal 1600 agar file jauh lebih ringan saat diupload
        const resizedBuffer = await sharp(file.buffer)
          .resize(1600, 1600, { fit: 'inside', withoutEnlargement: true })
          .jpeg({ quality: 85 })
          .toBuffer();
        
        fs.writeFileSync(imagePath, resizedBuffer);

        // ===== RUN OCR VIA STRUCTURED GEMINI =====
        const patientsData = await performOCR(resizedBuffer);

        // Map data langsung ke format baris Excel
        patientsData.forEach((patient) => {
          processedCount++;
          results.push({
            NO: processedCount,
            NIK: patient.NIK || '',
            NAMA: patient.NAMA || '',
            'TANGGAL LAHIR': patient.TANGGAL_LAHIR || '',
            JK: patient.JK || '',
            TB: patient.TB || '',
            BB: patient.BB || '',
            LP: patient.LP || '',
            'PEMERIKSAAN TD & GDS': patient.PEMERIKSAAN_TD_GDS || ''
          });
        });

        console.log(`✅ File ${i + 1} processed successfully. Total rows now: ${processedCount}\n`);
        
      } catch (error) {
        console.error(`\n❌ File ${i + 1} ERROR:`, error.message, '\n');
        errors.push({
          filename: req.files[i].originalname,
          error: error.message,
          index: i + 1
        });
      } finally {
        if (imagePath && fs.existsSync(imagePath)) {
          try {
            fs.unlinkSync(imagePath);
          } catch (e) {}
        }
      }
    }

    // ===== CHECK ERRORS =====
    if (errors.length > 0) {
      return res.status(400).json({
        success: false,
        message: 'Processing failed due to errors',
        errors: errors,
        processedCount: processedCount
      });
    }

    // ===== GENERATE EXCEL =====
    const timestamp = new Date().toISOString().replace(/[:.]/g, '-').split('T')[0];
    const filename = `data_${timestamp}_${Date.now()}.xlsx`;
    await generateExcelFile(results, filename);

    // ===== SAVE TO SUPABASE =====
    try {
      await supabase.from('uploads').insert([{
        user_id: userId,
        filename: filename,
        total_rows: results.length,
        created_at: new Date()
      }]);
      console.log('✓ Supabase record created');
    } catch (e) {
      console.log('⚠️ Supabase insert skipped');
    }

    console.log(`\n${'='.repeat(60)}`);
    console.log(`✨ COMPLETE: ${results.length} rows extracted`);
    console.log(`${'='.repeat(60)}\n`);

    res.json({
      success: true,
      message: 'All files processed successfully',
      totalRows: results.length,
      filename: filename,
      downloadUrl: `/api/download/${filename}`
    });

  } catch (error) {
    console.error('\n❌ SERVER ERROR:', error);
    res.status(500).json({ error: error.message });
  }
});

app.get('/api/download/:filename', (req, res) => {
  try {
    const filename = req.params.filename;
    if (filename.includes('..') || filename.includes('/')) {
      return res.status(400).json({ error: 'Invalid filename' });
    }
    
    const filepath = path.join(__dirname, 'uploads', filename);
    
    if (!fs.existsSync(filepath)) {
      return res.status(404).json({ error: 'File not found' });
    }

    res.download(filepath, filename);
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

app.get('/api/health', (req, res) => {
  res.json({ status: 'OK', timestamp: new Date() });
});

// ===== CREATE UPLOADS FOLDER =====
if (!fs.existsSync(path.join(__dirname, 'uploads'))) {
  fs.mkdirSync(path.join(__dirname, 'uploads'), { recursive: true });
}

const PORT = process.env.PORT || 5001;
app.listen(PORT, () => {
  console.log(`\n${'='.repeat(60)}`);
  console.log(`🚀 Server running on port ${PORT}`);
  console.log(`📁 Uploads: ${path.join(__dirname, 'uploads')}`);
  console.log(`${'='.repeat(60)}\n`);
});