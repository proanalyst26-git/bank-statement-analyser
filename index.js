require('dotenv').config();

const fs = require('fs');
const path = require('path');
const nodemailer = require('nodemailer');
const { google } = require('googleapis');
const Anthropic = require('@anthropic-ai/sdk');
const { PDFParse } = require('pdf-parse');

const {
  SHEET_ID,
  SMTP_HOST,
  SMTP_PORT,
  SMTP_USER,
  SMTP_PASS,
  ALERT_EMAIL,
  INPUT_FOLDER,
} = process.env;

const CREDENTIALS_PATH = path.join(__dirname, 'credentials.json');
const PROCESSED_DIR = path.join(path.resolve(INPUT_FOLDER), 'processed');
const SHEET_RANGE = 'Sheet1!A:F';

const SYSTEM_PROMPT = `You are a bank statement analyser. Extract all transactions from this bank statement text and return ONLY a JSON array. Each transaction: {date (YYYY-MM-DD), description, credit (number or 0), debit (number or 0), category (one of: Salary, Rent, Food, Transport, Medical, Shopping, Utilities, Tax, Transfer, Other), month (YYYY-MM)}. Return ONLY valid JSON array, nothing else.`;

const anthropic = new Anthropic();

const auth = new google.auth.GoogleAuth({
  keyFile: CREDENTIALS_PATH,
  scopes: ['https://www.googleapis.com/auth/spreadsheets'],
});
const sheets = google.sheets({ version: 'v4', auth });

const transporter = nodemailer.createTransport({
  host: SMTP_HOST,
  port: Number(SMTP_PORT),
  secure: false,
  auth: { user: SMTP_USER, pass: SMTP_PASS },
});

async function extractTransactions(text) {
  const response = await anthropic.messages.create({
    model: 'claude-haiku-4-5',
    max_tokens: 8000,
    temperature: 0,
    system: SYSTEM_PROMPT,
    messages: [{ role: 'user', content: text }],
  });

  const raw = response.content
    .filter((block) => block.type === 'text')
    .map((block) => block.text)
    .join('')
    .trim();

  const jsonText = raw.replace(/^```(?:json)?\s*/i, '').replace(/```\s*$/i, '').trim();
  return JSON.parse(jsonText);
}

function buildMonthlySummary(transactions) {
  const byMonth = new Map();
  for (const tx of transactions) {
    const entry = byMonth.get(tx.month) || { credit: 0, debit: 0 };
    entry.credit += Number(tx.credit) || 0;
    entry.debit += Number(tx.debit) || 0;
    byMonth.set(tx.month, entry);
  }
  return Array.from(byMonth.entries())
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([month, { credit, debit }]) => ({
      month,
      totalCredit: credit,
      totalDebit: debit,
      netBalance: credit - debit,
    }));
}

async function appendToSheet(transactions, monthlySummary) {
  const transactionRows = transactions.map((tx) => [
    tx.date,
    tx.description,
    Number(tx.credit) || 0,
    Number(tx.debit) || 0,
    tx.category,
    tx.month,
  ]);

  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID,
    range: SHEET_RANGE,
    valueInputOption: 'USER_ENTERED',
    requestBody: { values: transactionRows },
  });

  const summaryRows = [
    [],
    ['Monthly Summary'],
    ['Month', 'Total Credit', 'Total Debit', 'Net Balance'],
    ...monthlySummary.map((s) => [s.month, s.totalCredit, s.totalDebit, s.netBalance]),
  ];

  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID,
    range: SHEET_RANGE,
    valueInputOption: 'USER_ENTERED',
    requestBody: { values: summaryRows },
  });
}

function topCategoriesByDebit(transactions, count) {
  const byCategory = new Map();
  for (const tx of transactions) {
    const debit = Number(tx.debit) || 0;
    byCategory.set(tx.category, (byCategory.get(tx.category) || 0) + debit);
  }
  return Array.from(byCategory.entries())
    .sort(([, a], [, b]) => b - a)
    .slice(0, count);
}

async function sendSummaryEmail(filename, transactions) {
  const totalCredits = transactions.reduce((sum, tx) => sum + (Number(tx.credit) || 0), 0);
  const totalDebits = transactions.reduce((sum, tx) => sum + (Number(tx.debit) || 0), 0);
  const topCategories = topCategoriesByDebit(transactions, 3);

  const lines = [
    `Total transactions: ${transactions.length}`,
    `Total credits: ${totalCredits.toFixed(2)}`,
    `Total debits: ${totalDebits.toFixed(2)}`,
    '',
    'Top 3 categories by spend:',
    ...topCategories.map(([category, amount], i) => `${i + 1}. ${category}: ${amount.toFixed(2)}`),
  ];

  await transporter.sendMail({
    from: SMTP_USER,
    to: ALERT_EMAIL,
    subject: `Bank Statement Analysed — ${filename}`,
    text: lines.join('\n'),
  });
}

async function sendErrorEmail(filename, message) {
  await transporter.sendMail({
    from: SMTP_USER,
    to: ALERT_EMAIL,
    subject: `Bank Statement Analysed — ${filename}`,
    text: message,
  });
}

async function processFile(filePath) {
  const filename = path.basename(filePath);
  console.log(`Processing ${filename}...`);

  let text;
  try {
    const buffer = fs.readFileSync(filePath);
    const parser = new PDFParse({ data: buffer });
    const result = await parser.getText();
    await parser.destroy();
    text = result.text;
  } catch (err) {
    console.error(`PDF parse failed for ${filename}:`, err.message);
    return;
  }

  let transactions;
  try {
    transactions = await extractTransactions(text);
  } catch (err) {
    console.error(`Claude extraction failed for ${filename}:`, err.message);
    try {
      await sendErrorEmail(filename, 'Claude unavailable, try later');
    } catch (mailErr) {
      console.error(`Failed to send error email for ${filename}:`, mailErr.message);
    }
    return;
  }

  const monthlySummary = buildMonthlySummary(transactions);

  let sheetsOk = true;
  try {
    await appendToSheet(transactions, monthlySummary);
  } catch (err) {
    sheetsOk = false;
    console.error(`Google Sheets update failed for ${filename}:`, err.message);
    try {
      await sendErrorEmail(filename, `Google Sheets update failed: ${err.message}`);
    } catch (mailErr) {
      console.error(`Failed to send error email for ${filename}:`, mailErr.message);
    }
  }

  if (sheetsOk) {
    try {
      await sendSummaryEmail(filename, transactions);
    } catch (err) {
      console.error(`Failed to send summary email for ${filename}:`, err.message);
    }
  }

  fs.mkdirSync(PROCESSED_DIR, { recursive: true });
  fs.renameSync(filePath, path.join(PROCESSED_DIR, filename));
  console.log(`Done: ${filename}`);
}

async function main() {
  const fileFlagIndex = process.argv.indexOf('--file');

  if (fileFlagIndex !== -1) {
    const filePath = process.argv[fileFlagIndex + 1];
    if (!filePath) {
      console.error('--file flag requires a path argument');
      process.exit(1);
    }
    try {
      await processFile(path.resolve(filePath));
      process.exit(0);
    } catch (err) {
      console.error('Unexpected error:', err);
      process.exit(1);
    }
    return;
  }

  fs.mkdirSync(PROCESSED_DIR, { recursive: true });

  const chokidar = (await import('chokidar')).default;
  const watcher = chokidar.watch(path.resolve(INPUT_FOLDER), {
    ignoreInitial: true,
    depth: 0,
  });

  watcher.on('add', (filePath) => {
    if (filePath.toLowerCase().endsWith('.pdf')) {
      processFile(filePath).catch((err) => console.error('Unexpected error:', err));
    }
  });

  watcher.on('error', (err) => console.error('Watcher error:', err));

  console.log(`Watching ${path.resolve(INPUT_FOLDER)} for new PDF statements...`);
}

main();
