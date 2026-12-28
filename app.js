const fileInput = document.getElementById('pdfFile');
const dropzone = document.getElementById('dropzone');
const convertBtn = document.getElementById('convertBtn');
const downloadBtn = document.getElementById('downloadBtn');
const statusBox = document.getElementById('status');
const resultPanel = document.getElementById('resultPanel');
const COUNTER_API =
  'https://api.counterapi.dev/v2/luck-nutss-team-6645/konverter-drpp';
const COUNTER_API_KEY = 'ut_uTlLfF9m3t625IT9fgKoWhSlTnGVikvws3geenc4';

let selectedFiles = [];
let extractedRows = [];
let selectedFileName = 'hasil-konversi-drpp.xlsx';

const MAX_FILE_SIZE = 25 * 1024 * 1024;

pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

async function incrementUsageCounter() {
  try {
    const response = await fetch(`${COUNTER_API}/up`, {
      method: 'GET',
      headers: {
        'Authorization': `Bearer ${COUNTER_API_KEY}`
      }
    });

    if (!response.ok) {
      throw new Error(`HTTP Error: ${response.status}`);
    }

    const data = await response.json();

    console.log('Counter berhasil diperbarui:', data);

  } catch (error) {
    console.error('Counter gagal:', error);
  }
}

function setStatus(message, type = '') {
  statusBox.textContent = message;
  statusBox.className = `status ${type}`;
}

function selectFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;

  for (const file of files) {
    const isPdf = file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf');
    if (!isPdf) {
      setStatus(`File "${file.name}" harus berformat PDF.`);
      convertBtn.disabled = true;
      return;
    }

    if (file.size > MAX_FILE_SIZE) {
      setStatus(`Ukuran file "${file.name}" melebihi batas maksimal 25 MB.`);
      convertBtn.disabled = true;
      return;
    }
  }

  selectedFiles = files;
  const totalSizeMB = (
    files.reduce((sum, file) => sum + file.size, 0) / 1024 / 1024
  ).toFixed(2);

  if (files.length === 1) {
    document.getElementById('fileTitle').textContent = files[0].name;
    document.getElementById('fileInfo').textContent =
      `${totalSizeMB} MB · Siap dikonversi`;
    selectedFileName = files[0].name.replace(/\.pdf$/i, '') + '.xlsx';
  } else {
    document.getElementById('fileTitle').textContent = `${files.length} file PDF dipilih`;
    document.getElementById('fileInfo').textContent =
      `${totalSizeMB} MB total · Siap digabung & dikonversi`;
    selectedFileName = `gabungan-${files.length}-drpp.xlsx`;
  }

  convertBtn.disabled = false;
  resultPanel.hidden = true;
  extractedRows = [];
  setStatus('');
}

fileInput.addEventListener('change', () => selectFiles(fileInput.files));

['dragenter', 'dragover'].forEach(evt => {
  dropzone.addEventListener(evt, event => {
    event.preventDefault();
    dropzone.classList.add('dragover');
  });
});

['dragleave', 'drop'].forEach(evt => {
  dropzone.addEventListener(evt, event => {
    event.preventDefault();
    dropzone.classList.remove('dragover');
  });
});

dropzone.addEventListener('drop', event => {
  const files = Array.from(event.dataTransfer.files || []);
  if (!files.length) return;

  const transfer = new DataTransfer();
  files.forEach(file => transfer.items.add(file));
  fileInput.files = transfer.files;
  selectFiles(files);
});

function normalizeLine(value) {
  return String(value || '')
    .replace(/[\u00a0\t]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

function compactLetters(value) {
  return String(value || '').replace(/[^a-z0-9]/gi, '').toUpperCase();
}

function parseAmount(raw) {
  const cleaned = String(raw || '').trim();
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    return cleaned.replace(/\./g, '').replace(',', '.');
  }
  return cleaned.replace(/,/g, '');
}

function isNoiseLine(line) {
  return (
    /^(No\.?\s+Tgl|BUKTI\s+PENGELUARAN|Jumlah Lampiran|Jumlah SPP|Lembar|Uraian|Penerima|NPWP|Akun|Jumlah|Nama Penerima dan Keperluan|Tgl dan No Bukti)$/i.test(line) ||
    /^(KEMENTERIAN|UNIT ORGANISASI|LOKASI|SATUAN KERJA|ALAMAT|DIPA|Kode Kegiatan|Kode Output|Tahun Anggaran|Jenis SPP|Bulan|Pagu Output|No\.? Register|Halaman)\b/i.test(line)
  );
}

const KEPERLUAN_PREFIX = /^(?:Biaya|Pembayaran|Pembelian|Honor|Belanja|Pengadaan|Perjalanan|Sewa|Jasa|Transport|Uang|Bantuan|Pemeliharaan|Cetak|Fotokopi|Konsumsi|Tagihan|Langganan|Pembuatan|Pekerjaan|Penggantian|Paket|Upah)\b/i;

function splitSingleLineFallback(text) {
  const clean = normalizeLine(text);
  const match = clean.match(
    /^(.+?)\s+((?:Biaya|Pembayaran|Pembelian|Honor|Belanja|Pengadaan|Perjalanan|Sewa|Jasa|Transport|Uang|Bantuan|Pemeliharaan|Cetak|Fotokopi|Konsumsi|Tagihan|Langganan|Pembuatan|Pekerjaan|Penggantian|Paket|Upah)\b.*)$/i
  );

  if (match) {
    return { penerima: match[1].trim(), keperluan: match[2].trim() };
  }
  return { penerima: clean, keperluan: '' };
}

function parseTransactionBlock(blockLines, meta) {
  const fullText = blockLines.join(' ');

  let akun = '';
  let jumlahKotor = '';
  const akunAmountMatch = fullText.match(/\b(\d{6})\s+([\d.,]+)\b/);
  if (akunAmountMatch) {
    akun = akunAmountMatch[1];
    jumlahKotor = parseAmount(akunAmountMatch[2]);
  }

  let tgl = '';
  const dateMatch = fullText.match(/\b(\d{2}[-/]\d{2}[-/]\d{4})\b/);
  if (dateMatch) tgl = dateMatch[1];

  let npwp = '';
  const npwpMatch = fullText.match(/\b(\d{14,16}|\d{2}\.\d{3}\.\d{3}\.\d-\d{3}\.\d{3})\b/);
  if (npwpMatch) npwp = npwpMatch[1];

  let noBukti = '';
  const buktiMatch = fullText.match(/\b([\w.-]+\/[\w/.-]+)\b/);
  if (buktiMatch) noBukti = buktiMatch[1];

  if (!noBukti) return null;

  const textLines = [];
  blockLines.forEach((raw, idx) => {
    let line = raw;
    if (idx === 0) line = line.replace(/^\d{1,4}\b\s*/, '');
    if (noBukti) line = line.replace(noBukti, ' ');
    if (tgl) line = line.replace(tgl, ' ');
    if (npwp) line = line.replace(npwp, ' ');

    if (akunAmountMatch) {
      line = line.replace(akunAmountMatch[0], ' ');
    } else if (akun) {
      line = line.replace(new RegExp(`\\b${akun}\\b`), ' ');
    }

    line = normalizeLine(line);
    if (line && !/^\d{1,4}$/.test(line)) textLines.push(line);
  });

  let namaPenerima = '';
  let keperluan = '';

  if (textLines.length === 1) {
    const split = splitSingleLineFallback(textLines[0]);
    namaPenerima = split.penerima;
    keperluan = split.keperluan;
  } else if (textLines.length >= 2) {
    if (
      textLines.length >= 3 &&
      !KEPERLUAN_PREFIX.test(textLines[1]) &&
      KEPERLUAN_PREFIX.test(textLines[2])
    ) {
      namaPenerima = `${textLines[0]} ${textLines[1]}`;
      keperluan = textLines.slice(2).join(' ');
    } else {
      namaPenerima = textLines[0];
      keperluan = textLines.slice(1).join(' ');
    }
  }

  return {
    'Nomor': meta.nomor,
    'Kode Kegiatan': meta.kodeKegiatan,
    'Kode Output': meta.kodeOutput,
    'Tgl': tgl,
    'No Bukti': noBukti,
    'Nama Penerima': normalizeLine(namaPenerima),
    'Keperluan': normalizeLine(keperluan),
    'NPWP': npwp,
    'Akun': akun,
    'Jumlah Kotor': jumlahKotor
  };
}

async function extractPdfText(file, fileIndex = 0, totalFiles = 1) {
  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  const pageTexts = [];
  const filePrefix = totalFiles > 1 ? `[File ${fileIndex + 1}/${totalFiles}: ${file.name}] ` : '';

  try {
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber++) {
      setStatus(`${filePrefix}Membaca halaman ${pageNumber} dari ${pdf.numPages}…`);
      const page = await pdf.getPage(pageNumber);
      const content = await page.getTextContent();
      const items = content.items
        .filter(item => item.str && item.str.trim())
        .map(item => ({
          text: item.str.trim(),
          x: item.transform[4],
          y: item.transform[5],
          height: Math.abs(item.height || item.transform[3] || 10)
        }))
        .sort((a, b) => b.y - a.y || a.x - b.x);

      const lines = [];
      for (const item of items) {
        let line = lines.find(candidate => Math.abs(candidate.y - item.y) <= 2.5);
        if (!line) {
          line = { y: item.y, items: [] };
          lines.push(line);
        }
        line.items.push(item);
      }

      lines.sort((a, b) => b.y - a.y);
      const pageLines = lines.map(line =>
        line.items.sort((a, b) => a.x - b.x).map(item => item.text).join(' ')
      );

      pageTexts.push(pageLines.join('\n'));
      page.cleanup();
    }
  } finally {
    await pdf.destroy();
  }

  return pageTexts.join('\n\f\n');
}

function parseDrpp(text) {
  const rawText = String(text || '');
  const allLines = rawText.replace(/\r/g, '').split(/\n|\f/);
  const headingIndex = allLines.findIndex(line =>
    compactLetters(line).includes('BUKTIPENGELUARAN')
  );

  if (headingIndex < 0 && !compactLetters(rawText).includes('BUKTIPENGELUARAN')) {
    throw new Error('Bagian "BUKTI PENGELUARAN" tidak ditemukan. Pastikan PDF merupakan format DRPP.');
  }

  const nomorMatch = rawText.match(/Nomor\s*:\s*([\w./-]+)/i);
  const nomor = nomorMatch ? nomorMatch[1].trim() : '';
  if (!nomor || !/DRPP/i.test(nomor)) {
    throw new Error('Nomor DRPP tidak berhasil dikenali. Pastikan PDF merupakan dokumen DRPP.');
  }

  const kegiatanMatch = rawText.match(/Kode\s+Kegiatan\s*:\s*([A-Za-z0-9./-]+)/i);
  const kodeKegiatan = kegiatanMatch ? kegiatanMatch[1].trim() : '';

  const outputMatch = rawText.match(/Kode\s+Output\s*:\s*([A-Za-z0-9./-]+)/i);
  const kodeOutput = outputMatch ? outputMatch[1].trim() : '';

  const meta = { nomor, kodeKegiatan, kodeOutput };

  const tableLines = allLines
    .slice(Math.max(0, headingIndex))
    .map(normalizeLine)
    .filter(Boolean);

  const blocks = [];
  let currentBlock = [];

  for (let i = 0; i < tableLines.length; i++) {
    const line = tableLines[i];

    if (
      /^Jumlah Lampiran\b/i.test(line) ||
      compactLetters(line).startsWith('LAMPIRANDAFTARRINCIANPERMINTAANPEMBAYARAN')
    ) break;

    if (isNoiseLine(line)) continue;

    const hasInlineNoAndBukti = /^\d{1,4}\s+[\w.-]+\/[\w/.-]+/.test(line);
    const isStandaloneRowNum =
      /^\d{1,4}$/.test(line) &&
      i + 1 < tableLines.length &&
      /^[\w.-]+\/[\w/.-]+/.test(tableLines[i + 1]);

    const isNewBuktiLine =
      /^[\w.-]+\/[\w/.-]+/.test(line) &&
      currentBlock.some(existing => /[\w.-]+\/[\w/.-]+/.test(existing));

    if (hasInlineNoAndBukti || isStandaloneRowNum || isNewBuktiLine) {
      if (currentBlock.length) blocks.push(currentBlock);
      currentBlock = [line];
    } else if (currentBlock.length) {
      currentBlock.push(line);
    }
  }

  if (currentBlock.length) blocks.push(currentBlock);

  return blocks
    .map(block => parseTransactionBlock(block, meta))
    .filter(Boolean);
}

function renderPreview(rows) {
  const body = document.getElementById('previewBody');
  body.replaceChildren();

  const keys = [
    'Nomor',
    'Kode Kegiatan',
    'Kode Output',
    'Tgl',
    'No Bukti',
    'Nama Penerima',
    'Keperluan',
    'NPWP',
    'Akun',
    'Jumlah Kotor'
  ];

  rows.forEach(row => {
    const tr = document.createElement('tr');
    keys.forEach(key => {
      const td = document.createElement('td');
      td.textContent = row[key] ?? '';
      tr.appendChild(td);
    });
    body.appendChild(tr);
  });
}

convertBtn.addEventListener('click', async () => {
  if (!selectedFiles.length) return;

  convertBtn.disabled = true;
  convertBtn.textContent = 'Memproses PDF…';
  setStatus('Menyiapkan pembacaan PDF…');

  try {
    const mergedRows = [];

    for (let i = 0; i < selectedFiles.length; i++) {
      const file = selectedFiles[i];
      try {
        const extractedText = await extractPdfText(file, i, selectedFiles.length);
        const rows = parseDrpp(extractedText);

        if (!rows.length) {
          throw new Error('Tidak ada transaksi yang berhasil dibaca (kemungkinan hasil scan atau format berbeda).');
        }

        mergedRows.push(...rows);
      } catch (fileError) {
        throw new Error(`Gagal pada file "${file.name}": ${fileError.message}`);
      }
    }

    extractedRows = mergedRows;
    renderPreview(extractedRows);

    const fileCountInfo = selectedFiles.length > 1
      ? ` dari ${selectedFiles.length} file`
      : '';
    document.getElementById('resultSummary').textContent =
      `${extractedRows.length} baris transaksi${fileCountInfo} berhasil diekstrak.`;
    resultPanel.hidden = false;
    setStatus('Ekstraksi selesai. Periksa tabel, lalu unduh Excel.', 'ok');
    await incrementUsageCounter();
  } catch (error) {
    console.error(error);
    setStatus(error.message || 'Gagal memproses PDF.');
  } finally {
    convertBtn.disabled = !selectedFiles.length;
    convertBtn.innerHTML = 'Konversi ke Excel <span>→</span>';
  }
});

downloadBtn.addEventListener('click', () => {
  if (!extractedRows.length) return;

  downloadBtn.disabled = true;
  downloadBtn.textContent = 'Menyiapkan Excel…';

  try {
    const columns = [
      { key: 'Nomor', label: 'Nomor' },
      { key: 'Kode Kegiatan', label: 'Kode Kegiatan' },
      { key: 'Kode Output', label: 'Kode Output' },
      { key: 'Tgl', label: 'Tgl' },
      { key: 'No Bukti', label: 'No Bukti' },
      { key: 'Nama Penerima', label: 'Nama Penerima' },
      { key: 'Keperluan', label: 'Keperluan' },
      { key: 'NPWP', label: 'NPWP' },
      { key: 'Akun', label: 'Akun' },
      { key: 'Jumlah Kotor', label: 'Jumlah Kotor' }
    ];

    const data = extractedRows.map(row =>
      columns.reduce((result, column) => {
        result[column.label] = row[column.key] ?? '';
        return result;
      }, {})
    );

    const worksheet = XLSX.utils.json_to_sheet(data, {
      header: columns.map(column => column.label)
    });

    const maxCaps = {
      'Nomor': 28,
      'Kode Kegiatan': 16,
      'Kode Output': 14,
      'Tgl': 14,
      'No Bukti': 28,
      'Nama Penerima': 36,
      'Keperluan': 65,
      'NPWP': 22,
      'Akun': 12,
      'Jumlah Kotor': 18
    };

    worksheet['!cols'] = columns.map(column => {
      const headerLength = column.label.length;
      const maxLength = data.reduce((max, row) =>
        Math.max(max, String(row[column.label] ?? '').length), headerLength
      );
      return { wch: Math.min(Math.max(maxLength + 3, 12), maxCaps[column.key] || 40) };
    });

    const textKeys = new Set(['Nomor', 'Kode Kegiatan', 'Kode Output', 'No Bukti', 'NPWP', 'Akun']);
    for (let rowIndex = 2; rowIndex <= data.length + 1; rowIndex++) {
      columns.forEach((column, columnIndex) => {
        const cellAddress = XLSX.utils.encode_cell({ r: rowIndex - 1, c: columnIndex });
        const cell = worksheet[cellAddress];
        if (!cell) return;

        if (textKeys.has(column.key)) {
          cell.t = 's';
          cell.v = String(cell.v);
        } else if (column.key === 'Jumlah Kotor' && /^\d+(\.\d+)?$/.test(String(cell.v))) {
          cell.t = 'n';
          cell.z = '#,##0';
        }
      });
    }

    worksheet['!autofilter'] = {
      ref: `A1:${XLSX.utils.encode_col(columns.length - 1)}${data.length + 1}`
    };
    worksheet['!freeze'] = { xSplit: 0, ySplit: 1 };

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Data DRPP');
    XLSX.writeFile(workbook, selectedFileName || 'hasil-konversi-drpp.xlsx');
  } catch (error) {
    console.error(error);
    setStatus(error.message || 'Gagal membuat file Excel.');
  } finally {
    downloadBtn.disabled = false;
    downloadBtn.textContent = '↓ Unduh Excel (.xlsx)';
  }
});
