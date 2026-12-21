const express = require('express');
const ExcelJS = require('exceljs');
const { put, get } = require('@vercel/blob');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

const USE_BLOB = Boolean(process.env.BLOB_READ_WRITE_TOKEN);
const IS_VERCEL = Boolean(process.env.VERCEL);
const DATA_DIR = IS_VERCEL ? '/tmp/udaan-data' : path.join(__dirname, 'data');
const EXCEL_PATH = path.join(DATA_DIR, 'udaan_responses.xlsx');
const CONFIG_PATH = path.join(DATA_DIR, 'config.json');

const BLOB_EXCEL_KEY = 'udaan/udaan_responses.xlsx';
const BLOB_CONFIG_KEY = 'udaan/config.json';

const TEAMS = [
  { id: 'General Medicine', label: 'General Medicines', color: '#0072CE' },
  { id: 'Titanium', label: 'Titanium', color: '#009B8C' },
  { id: 'Zeta', label: 'Zeta', color: '#FF6B1A' },
  { id: 'Olympus', label: 'Olympus', color: '#8E44AD' },
];

const DEFAULT_CONFIG = {
  denominators: {
    'General Medicine': 100,
    Titanium: 100,
    Zeta: 100,
    Olympus: 100,
  },
};

app.use(express.json());
app.use(
  express.static(path.join(__dirname, 'public'), {
    setHeaders: (res, filePath) => {
      if (filePath.endsWith('.html')) {
        res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate');
      }
    },
  })
);

if (!USE_BLOB && !fs.existsSync(DATA_DIR)) {
  fs.mkdirSync(DATA_DIR, { recursive: true });
}

async function readBlobBuffer(pathname) {
  try {
    const result = await get(pathname, { access: 'private', useCache: false });
    if (!result || !result.stream) return null;
    const arrayBuffer = await new Response(result.stream).arrayBuffer();
    return Buffer.from(arrayBuffer);
  } catch (err) {
    if (err && err.name === 'BlobNotFoundError') return null;
    throw err;
  }
}

async function loadConfig() {
  if (USE_BLOB) {
    try {
      const buf = await readBlobBuffer(BLOB_CONFIG_KEY);
      if (buf) {
        const parsed = JSON.parse(buf.toString('utf8'));
        return {
          denominators: {
            ...DEFAULT_CONFIG.denominators,
            ...(parsed.denominators || {}),
          },
        };
      }
    } catch (err) {
      console.error('Error reading config from Blob, using defaults:', err.message);
    }
    await saveConfig(DEFAULT_CONFIG);
    return DEFAULT_CONFIG;
  }

  try {
    if (fs.existsSync(CONFIG_PATH)) {
      const raw = fs.readFileSync(CONFIG_PATH, 'utf8');
      const parsed = JSON.parse(raw);
      return {
        denominators: {
          ...DEFAULT_CONFIG.denominators,
          ...(parsed.denominators || {}),
        },
      };
    }
  } catch (err) {
    console.error('Error reading config.json, using defaults:', err.message);
  }
  await saveConfig(DEFAULT_CONFIG);
  return DEFAULT_CONFIG;
}

async function saveConfig(cfg) {
  const json = JSON.stringify(cfg, null, 2);
  if (USE_BLOB) {
    await put(BLOB_CONFIG_KEY, json, {
      access: 'private',
      allowOverwrite: true,
      addRandomSuffix: false,
      contentType: 'application/json',
    });
    return;
  }
  fs.writeFileSync(CONFIG_PATH, json, 'utf8');
}

// Simple async mutex to serialize Excel reads/writes
let excelQueue = Promise.resolve();
function withExcelLock(fn) {
  const next = excelQueue.then(fn, fn);
  excelQueue = next.catch(() => {});
  return next;
}

let isInternalWrite = false;

function createEmptyWorkbook() {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'GSK Udaan Dashboard';
  workbook.created = new Date();

  const responsesSheet = workbook.addWorksheet('Responses');
  responsesSheet.columns = [
    { header: 'Response ID', key: 'id', width: 14 },
    { header: 'Submitted At', key: 'timestamp', width: 24 },
    { header: 'Q1: Team Name', key: 'team', width: 22 },
    { header: 'Q2: Aware of Udaan?', key: 'awareness', width: 20 },
    { header: 'Q3: Initiatives Used', key: 'initiativesUsed', width: 18 },
    { header: 'Q4: Day-to-Day Impact', key: 'impact', width: 24 },
    { header: 'Q5: Additional Improvement', key: 'improvement', width: 48 },
  ];
  responsesSheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  responsesSheet.getRow(1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF0F2C59' },
  };

  const summarySheet = workbook.addWorksheet('Team Summary');
  summarySheet.columns = [
    { header: 'Team Name', key: 'team', width: 22 },
    { header: 'Responses Received', key: 'responses', width: 20 },
    { header: 'Total Team Members', key: 'total', width: 20 },
    { header: 'Completion %', key: 'percentage', width: 16 },
  ];
  summarySheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  summarySheet.getRow(1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFF36633' },
  };

  return workbook;
}

async function ensureWorkbook() {
  if (USE_BLOB) {
    const buf = await readBlobBuffer(BLOB_EXCEL_KEY);
    if (buf) {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(buf);
      return workbook;
    }
    const workbook = createEmptyWorkbook();
    await writeWorkbookSafely(workbook);
    return workbook;
  }

  if (fs.existsSync(EXCEL_PATH)) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(EXCEL_PATH);
    return workbook;
  }

  const workbook = createEmptyWorkbook();
  await writeWorkbookSafely(workbook);
  return workbook;
}

async function writeWorkbookSafely(workbook) {
  if (USE_BLOB) {
    const arrayBuffer = await workbook.xlsx.writeBuffer();
    await put(BLOB_EXCEL_KEY, Buffer.from(arrayBuffer), {
      access: 'private',
      allowOverwrite: true,
      addRandomSuffix: false,
      contentType:
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    return;
  }

  isInternalWrite = true;
  try {
    await workbook.xlsx.writeFile(EXCEL_PATH);
  } finally {
    setTimeout(() => {
      isInternalWrite = false;
    }, 500);
  }
}

function updateSummarySheet(workbook, responses, config) {
  let summarySheet = workbook.getWorksheet('Team Summary');
  if (!summarySheet) {
    summarySheet = workbook.addWorksheet('Team Summary');
    summarySheet.columns = [
      { header: 'Team Name', key: 'team', width: 22 },
      { header: 'Responses Received', key: 'responses', width: 20 },
      { header: 'Total Team Members', key: 'total', width: 20 },
      { header: 'Completion %', key: 'percentage', width: 16 },
    ];
  }

  if (summarySheet.rowCount > 1) {
    summarySheet.spliceRows(2, summarySheet.rowCount - 1);
  }

  const counts = {};
  TEAMS.forEach((t) => {
    counts[t.id] = 0;
  });
  responses.forEach((r) => {
    if (counts[r.team] !== undefined) {
      counts[r.team] += 1;
    }
  });

  let totalResponses = 0;
  let totalMembers = 0;

  TEAMS.forEach((t) => {
    const count = counts[t.id] || 0;
    const denom = Number(config.denominators[t.id]) || 0;
    const pct = denom > 0 ? Number(((count / denom) * 100).toFixed(1)) : 0;
    totalResponses += count;
    totalMembers += denom;
    summarySheet.addRow([t.id, count, denom, pct]);
  });

  const overallPct =
    totalMembers > 0 ? Number(((totalResponses / totalMembers) * 100).toFixed(1)) : 0;

  const totalRow = summarySheet.addRow(['Overall', totalResponses, totalMembers, overallPct]);
  totalRow.font = { bold: true };
}

async function readResponsesFromExcel() {
  return withExcelLock(async () => {
    const workbook = await ensureWorkbook();
    const sheet = workbook.getWorksheet('Responses');
    const responses = [];
    if (sheet) {
      sheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) return;
        const team = String(row.getCell(3).value || '').trim();
        if (!team) return;
        responses.push({
          id: String(row.getCell(1).value || ''),
          timestamp: String(row.getCell(2).value || ''),
          team,
          awareness: String(row.getCell(4).value || '').trim(),
          initiativesUsed: String(row.getCell(5).value || '').trim(),
          impact: String(row.getCell(6).value || '').trim(),
          improvement: String(row.getCell(7).value || '').trim(),
        });
      });
    }
    return responses;
  });
}

async function computeStats() {
  const config = await loadConfig();
  const responses = await readResponsesFromExcel();

  const teamCounts = {};
  TEAMS.forEach((t) => {
    teamCounts[t.id] = 0;
  });

  const awarenessCounts = { 'Fully aware': 0, 'Somewhat aware': 0, 'Not aware': 0 };
  const initiativesCounts = { All: 0, Some: 0, None: 0 };
  const impactCounts = {
    'Significant improvement': 0,
    'Moderate improvement': 0,
    'No change': 0,
  };

  responses.forEach((r) => {
    if (teamCounts[r.team] !== undefined) {
      teamCounts[r.team] += 1;
    }
    if (awarenessCounts[r.awareness] !== undefined) {
      awarenessCounts[r.awareness] += 1;
    }
    if (initiativesCounts[r.initiativesUsed] !== undefined) {
      initiativesCounts[r.initiativesUsed] += 1;
    }
    if (impactCounts[r.impact] !== undefined) {
      impactCounts[r.impact] += 1;
    }
  });

  let totalResponses = 0;
  let totalMembers = 0;

  const teams = TEAMS.map((t) => {
    const count = teamCounts[t.id] || 0;
    const total = Math.max(0, Number(config.denominators[t.id]) || 0);
    const percentage = total > 0 ? Number(((count / total) * 100).toFixed(1)) : 0;
    totalResponses += count;
    totalMembers += total;
    return {
      id: t.id,
      label: t.label,
      color: t.color,
      responses: count,
      totalMembers: total,
      percentage,
    };
  });

  const overallPercentage =
    totalMembers > 0 ? Number(((totalResponses / totalMembers) * 100).toFixed(1)) : 0;

  return {
    teams,
    overallPercentage,
    totalResponses,
    totalMembers,
    analytics: {
      awareness: awarenessCounts,
      initiativesUsed: initiativesCounts,
      impact: impactCounts,
      recentResponses: responses.slice(-50).reverse(),
    },
    updatedAt: new Date().toISOString(),
  };
}

// SSE clients
const sseClients = new Set();

async function broadcastStats() {
  if (sseClients.size === 0) return;
  try {
    const stats = await computeStats();
    const payload = `data: ${JSON.stringify(stats)}\n\n`;
    for (const res of sseClients) {
      res.write(payload);
    }
  } catch (err) {
    console.error('Error broadcasting stats:', err.message);
  }
}

// Routes
app.get('/dashboard', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'dashboard.html'));
});

app.get('/admin', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'admin.html'));
});

app.get('/api/stats', async (req, res) => {
  try {
    const stats = await computeStats();
    res.setHeader('Cache-Control', 'no-store');
    res.json(stats);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/events', async (req, res) => {
  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection', 'keep-alive');
  res.flushHeaders();

  sseClients.add(res);

  try {
    const stats = await computeStats();
    res.write(`data: ${JSON.stringify(stats)}\n\n`);
  } catch (err) {
    console.error('SSE initial send error:', err.message);
  }

  req.on('close', () => {
    sseClients.delete(res);
  });
});

app.post('/api/submit', async (req, res) => {
  const { team, awareness, initiativesUsed, impact, improvement } = req.body || {};

  const validTeams = TEAMS.map((t) => t.id);
  const validAwareness = ['Fully aware', 'Somewhat aware', 'Not aware'];
  const validInitiatives = ['All', 'Some', 'None'];
  const validImpact = ['Significant improvement', 'Moderate improvement', 'No change'];

  if (!validTeams.includes(team)) {
    return res.status(400).json({ error: 'Please select a valid Team Name (Question 1).' });
  }
  if (!validAwareness.includes(awareness)) {
    return res.status(400).json({ error: 'Please answer Question 2.' });
  }
  if (!validInitiatives.includes(initiativesUsed)) {
    return res.status(400).json({ error: 'Please answer Question 3.' });
  }
  if (!validImpact.includes(impact)) {
    return res.status(400).json({ error: 'Please answer Question 4.' });
  }

  const cleanImprovement = typeof improvement === 'string' ? improvement.trim() : '';

  try {
    const entry = await withExcelLock(async () => {
      const config = await loadConfig();
      const workbook = await ensureWorkbook();
      const sheet = workbook.getWorksheet('Responses');
      const id = `UDN-${String(sheet.rowCount).padStart(4, '0')}`;
      const timestamp = new Date().toISOString();

      sheet.addRow([
        id,
        timestamp,
        team,
        awareness,
        initiativesUsed,
        impact,
        cleanImprovement,
      ]);

      const responses = [];
      sheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) return;
        const rowTeam = String(row.getCell(3).value || '').trim();
        if (rowTeam) responses.push({ team: rowTeam });
      });

      updateSummarySheet(workbook, responses, config);
      await writeWorkbookSafely(workbook);

      return { id, timestamp, team };
    });

    await broadcastStats();
    res.status(201).json({ success: true, entry });
  } catch (err) {
    console.error('Submit error:', err);
    res.status(500).json({ error: 'Failed to save response to Excel.' });
  }
});

app.post('/api/config', async (req, res) => {
  const { denominators } = req.body || {};
  if (!denominators || typeof denominators !== 'object') {
    return res.status(400).json({ error: 'Invalid denominators payload.' });
  }

  const config = await loadConfig();
  for (const t of TEAMS) {
    if (denominators[t.id] !== undefined) {
      const val = Number(denominators[t.id]);
      if (!Number.isFinite(val) || val < 0) {
        return res.status(400).json({ error: `Invalid total members for ${t.id}` });
      }
      config.denominators[t.id] = Math.round(val);
    }
  }
  await saveConfig(config);

  try {
    await withExcelLock(async () => {
      const workbook = await ensureWorkbook();
      const sheet = workbook.getWorksheet('Responses');
      const responses = [];
      if (sheet) {
        sheet.eachRow((row, rowNumber) => {
          if (rowNumber === 1) return;
          const rowTeam = String(row.getCell(3).value || '').trim();
          if (rowTeam) responses.push({ team: rowTeam });
        });
      }
      updateSummarySheet(workbook, responses, config);
      await writeWorkbookSafely(workbook);
    });

    await broadcastStats();
    res.json({ success: true, config });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/export', async (req, res) => {
  try {
    if (USE_BLOB) {
      const workbook = await withExcelLock(async () => ensureWorkbook());
      const arrayBuffer = await workbook.xlsx.writeBuffer();
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader(
        'Content-Disposition',
        'attachment; filename="udaan_responses.xlsx"'
      );
      return res.send(Buffer.from(arrayBuffer));
    }

    await withExcelLock(async () => {
      await ensureWorkbook();
    });
    res.download(EXCEL_PATH, 'udaan_responses.xlsx');
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/reset', async (req, res) => {
  try {
    await withExcelLock(async () => {
      if (!USE_BLOB && fs.existsSync(EXCEL_PATH)) {
        fs.unlinkSync(EXCEL_PATH);
      }
      const config = await loadConfig();
      const workbook = createEmptyWorkbook();
      updateSummarySheet(workbook, [], config);
      await writeWorkbookSafely(workbook);
    });
    await broadcastStats();
    res.json({ success: true });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

let watchTimeout = null;
function startExcelWatcher() {
  if (USE_BLOB) return;
  fs.watch(DATA_DIR, (eventType, filename) => {
    if (filename === 'udaan_responses.xlsx' && !isInternalWrite) {
      clearTimeout(watchTimeout);
      watchTimeout = setTimeout(() => {
        console.log('Detected external change to udaan_responses.xlsx, broadcasting...');
        broadcastStats();
      }, 400);
    }
  });
}

if (require.main === module) {
  withExcelLock(async () => {
    const config = await loadConfig();
    const workbook = await ensureWorkbook();
    const sheet = workbook.getWorksheet('Responses');
    const responses = [];
    if (sheet) {
      sheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) return;
        const rowTeam = String(row.getCell(3).value || '').trim();
        if (rowTeam) responses.push({ team: rowTeam });
      });
    }
    updateSummarySheet(workbook, responses, config);
    await writeWorkbookSafely(workbook);
  }).then(() => {
    startExcelWatcher();
    app.listen(PORT, () => {
      console.log(`Udaan Form & Dashboard server running at http://localhost:${PORT}`);
      console.log(`  Web Form:      http://localhost:${PORT}/`);
      console.log(`  LED Dashboard: http://localhost:${PORT}/dashboard`);
      console.log(`  Admin & Data:  http://localhost:${PORT}/admin`);
    });
  });
}

module.exports = app;
