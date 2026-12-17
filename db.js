import ExcelJS from 'exceljs';
import fs from 'fs';
import path from 'path';

const DB_FILE = path.resolve('laundry_db.xlsx');
const BACKUPS_DIR = path.resolve('backups');

// Ensure backups directory exists
if (!fs.existsSync(BACKUPS_DIR)) {
  fs.mkdirSync(BACKUPS_DIR, { recursive: true });
}

// Columns definition for each sheet
export const SCHEMA = {
  Customers: [
    { header: 'Customer_ID', key: 'Customer_ID', width: 15 },
    { header: 'Name', key: 'Name', width: 25 },
    { header: 'Phone', key: 'Phone', width: 15 },
    { header: 'Address', key: 'Address', width: 35 },
    { header: 'Care_Preferences', key: 'Care_Preferences', width: 35 },
    { header: 'Created_Date', key: 'Created_Date', width: 15 }
  ],
  Rate_Card: [
    { header: 'Item_ID', key: 'Item_ID', width: 15 },
    { header: 'Category', key: 'Category', width: 20 },
    { header: 'Item_Name', key: 'Item_Name', width: 25 },
    { header: 'Unit', key: 'Unit', width: 10 },
    { header: 'Price', key: 'Price', width: 12 },
    { header: 'Item_Category', key: 'Item_Category', width: 20 }
  ],
  Orders: [
    { header: 'Order_ID', key: 'Order_ID', width: 20 },
    { header: 'Customer_ID', key: 'Customer_ID', width: 15 },
    { header: 'Order_Date', key: 'Order_Date', width: 20 },
    { header: 'Delivery_Date', key: 'Delivery_Date', width: 20 },
    { header: 'Status', key: 'Status', width: 15 },
    { header: 'Total_Amount', key: 'Total_Amount', width: 15 },
    { header: 'Payment_Mode', key: 'Payment_Mode', width: 15 },
    { header: 'Payment_Status', key: 'Payment_Status', width: 15 },
    { header: 'Discount', key: 'Discount', width: 12 },
    { header: 'Last_Updated', key: 'Last_Updated', width: 25 },
    { header: 'Advance', key: 'Advance', width: 12 }
  ],
  Order_Items: [
    { header: 'Order_ID', key: 'Order_ID', width: 20 },
    { header: 'Category', key: 'Category', width: 20 },
    { header: 'Item_Name', key: 'Item_Name', width: 25 },
    { header: 'Qty_Or_Weight', key: 'Qty_Or_Weight', width: 15 },
    { header: 'Rate', key: 'Rate', width: 12 },
    { header: 'Subtotal', key: 'Subtotal', width: 15 },
    { header: 'Stain_Notes', key: 'Stain_Notes', width: 30 }
  ],
  Expenses: [
    { header: 'Expense_ID', key: 'Expense_ID', width: 15 },
    { header: 'Date', key: 'Date', width: 15 },
    { header: 'Category', key: 'Category', width: 20 },
    { header: 'Amount', key: 'Amount', width: 12 },
    { header: 'Notes', key: 'Notes', width: 30 }
  ],
  Staff_Salaries: [
    { header: 'Salary_ID', key: 'Salary_ID', width: 15 },
    { header: 'Month', key: 'Month', width: 15 },
    { header: 'Employee_Name', key: 'Employee_Name', width: 25 },
    { header: 'Role', key: 'Role', width: 15 },
    { header: 'Amount_Paid', key: 'Amount_Paid', width: 12 },
    { header: 'Payment_Date', key: 'Payment_Date', width: 15 }
  ]
};

// Queue for serializing all DB read/write actions (prevents corruptions)
let dbQueue = Promise.resolve();

async function runQueued(fn) {
  return new Promise((resolve, reject) => {
    dbQueue = dbQueue.then(async () => {
      try {
        const result = await fn();
        resolve(result);
      } catch (err) {
        reject(err);
      }
    });
  });
}

// Custom error for File Locks
export class FileLockError extends Error {
  constructor(message = "The database file is currently locked. Please close 'laundry_db.xlsx' in Excel and try again.") {
    super(message);
    this.name = 'FileLockError';
    this.statusCode = 409;
  }
}

// Minimum gap between backups (5 hours)
const BACKUP_INTERVAL_MS = 5 * 60 * 60 * 1000;

// Backup database file with timestamp (skipped if a backup was made in the last 5 hours)
export async function backupDatabase() {
  if (!fs.existsSync(DB_FILE)) return;

  // Use the newest backup file's modified time so the limit survives server restarts
  try {
    const latest = (await fs.promises.readdir(BACKUPS_DIR))
      .filter((f) => f.startsWith('laundry_db_') && f.endsWith('.xlsx'))
      .map((f) => fs.statSync(path.join(BACKUPS_DIR, f)).mtimeMs)
      .reduce((max, t) => Math.max(max, t), 0);
    if (Date.now() - latest < BACKUP_INTERVAL_MS) return;
  } catch (err) {
    console.error("[Backup Error] Failed to check existing backups:", err);
  }

  const now = new Date();
  const formatNum = (num) => String(num).padStart(2, '0');
  const timestamp = `${now.getFullYear()}${formatNum(now.getMonth() + 1)}${formatNum(now.getDate())}_${formatNum(now.getHours())}${formatNum(now.getMinutes())}${formatNum(now.getSeconds())}`;
  const backupName = `laundry_db_${timestamp}.xlsx`;
  const backupPath = path.join(BACKUPS_DIR, backupName);
  try {
    await fs.promises.copyFile(DB_FILE, backupPath);
    console.log(`[Backup] Database backed up to ${backupName}`);
    return backupName;
  } catch (err) {
    console.error("[Backup Error] Failed to create backup:", err);
  }
}

// Load workbook with file lock protection
async function loadWorkbook() {
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.readFile(DB_FILE);
    
    // Restore column schema keys so we can add and update rows using JSON objects
    Object.keys(SCHEMA).forEach((sheetName) => {
      const sheet = workbook.getWorksheet(sheetName);
      if (sheet) {
        sheet.columns = SCHEMA[sheetName];
      }
    });
    
    return workbook;
  } catch (err) {
    if (err.code === 'EBUSY' || err.code === 'EACCES' || err.message.includes('busy')) {
      throw new FileLockError();
    }
    throw err;
  }
}

// Save workbook with file lock protection
async function saveWorkbook(workbook) {
  try {
    await workbook.xlsx.writeFile(DB_FILE);
  } catch (err) {
    if (err.code === 'EBUSY' || err.code === 'EACCES' || err.message.includes('busy')) {
      throw new FileLockError();
    }
    throw err;
  }
}

// Initialize database file if it doesn't exist
export async function initDB() {
  return runQueued(async () => {
    if (fs.existsSync(DB_FILE)) {
      console.log("[DB] Database file exists. Triggering startup backup.");
      await backupDatabase();
      return;
    }

    console.log("[DB] Database file not found. Initializing brand new laundry_db.xlsx...");
    const workbook = new ExcelJS.Workbook();

    // Create sheets
    Object.keys(SCHEMA).forEach((sheetName) => {
      const sheet = workbook.addWorksheet(sheetName);
      sheet.columns = SCHEMA[sheetName];
      
      // Make headers bold
      sheet.getRow(1).font = { bold: true };
      sheet.getRow(1).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFE0E0E0' }
      };
    });

    // Save initial file
    await saveWorkbook(workbook);

    // Seed default data
    await seedDefaultData(workbook);
    console.log("[DB] Database initialized and seeded successfully.");
  });
}

// Seed helper
async function seedDefaultData(workbook) {
  // 1. Seed Rate Card
  const rateCardSheet = workbook.getWorksheet('Rate_Card');
  const rateCardItems = [
    { Item_ID: 'RATE-1001', Category: 'Laundry KG', Item_Name: 'Regular Wash & Fold', Unit: 'Kg', Price: 3.50, Item_Category: 'Men' },
    { Item_ID: 'RATE-1002', Category: 'Laundry KG', Item_Name: 'Regular Wash & Iron', Unit: 'Kg', Price: 5.00, Item_Category: 'Men' },
    { Item_ID: 'RATE-1003', Category: 'Dry Cleaning', Item_Name: 'Mens Suit (2pc)', Unit: 'Piece', Price: 15.00, Item_Category: 'Men' },
    { Item_ID: 'RATE-1004', Category: 'Dry Cleaning', Item_Name: 'Sari / Traditional Wear', Unit: 'Piece', Price: 12.00, Item_Category: 'Women' },
    { Item_ID: 'RATE-1005', Category: 'Dry Cleaning', Item_Name: 'Winter Jacket / Coat', Unit: 'Piece', Price: 18.00, Item_Category: 'Men' },
    { Item_ID: 'RATE-1006', Category: 'Dry Cleaning', Item_Name: 'Dress (Casual)', Unit: 'Piece', Price: 10.00, Item_Category: 'Women' },
    { Item_ID: 'RATE-1007', Category: 'Steam Iron', Item_Name: 'Shirt / T-Shirt', Unit: 'Piece', Price: 1.50, Item_Category: 'Men' },
    { Item_ID: 'RATE-1008', Category: 'Steam Iron', Item_Name: 'Trousers / Jeans', Unit: 'Piece', Price: 1.50, Item_Category: 'Men' },
    { Item_ID: 'RATE-1009', Category: 'Laundry KG', Item_Name: 'Bed Sheets / Blanket', Unit: 'Kg', Price: 6.00, Item_Category: 'Household Item' }
  ];
  rateCardItems.forEach(item => rateCardSheet.addRow(item));

  // 2. Seed Customers
  const customerSheet = workbook.getWorksheet('Customers');
  const sampleCustomers = [
    { Customer_ID: 'CUST-1001', Name: 'John Doe', Phone: '555-0199', Address: '123 Elm St, Springfield', Care_Preferences: 'Low heat tumble dry, no starch' },
    { Customer_ID: 'CUST-1002', Name: 'Jane Smith', Phone: '555-0144', Address: '456 Oak Ave, Shelbyville', Care_Preferences: 'Hypoallergenic detergent, heavy starch shirts' },
    { Customer_ID: 'CUST-1003', Name: 'Robert Johnson', Phone: '555-0182', Address: '789 Pine Rd, Capital City', Care_Preferences: 'Dry clean only for woolens' }
  ];
  sampleCustomers.forEach(cust => customerSheet.addRow(cust));

  // 3. Seed Expenses
  const expensesSheet = workbook.getWorksheet('Expenses');
  const sampleExpenses = [
    { Expense_ID: 'EXP-1001', Date: '2026-12-01', Category: 'Detergent', Amount: 45.50, Notes: 'Premium liquid detergent bulk' },
    { Expense_ID: 'EXP-1002', Date: '2026-12-05', Category: 'Packaging', Amount: 30.00, Notes: 'Plastic garment covers & bags' }
  ];
  sampleExpenses.forEach(exp => expensesSheet.addRow(exp));

  // 4. Seed Salaries
  const salariesSheet = workbook.getWorksheet('Staff_Salaries');
  const sampleSalaries = [
    { Salary_ID: 'SAL-1001', Month: '2026-11', Employee_Name: 'Alice Green', Role: 'Store Manager', Amount_Paid: 2500, Payment_Date: '2026-11-30' },
    { Salary_ID: 'SAL-1002', Month: '2026-11', Employee_Name: 'Charlie Brown', Role: 'Delivery Rider', Amount_Paid: 1800, Payment_Date: '2026-11-30' }
  ];
  sampleSalaries.forEach(sal => salariesSheet.addRow(sal));

  await saveWorkbook(workbook);
}

// Convert Excel row to JSON object
function rowToObject(row, columns) {
  const obj = {};
  columns.forEach((col, idx) => {
    let val = row.getCell(idx + 1).value;
    
    // Handle rich text or formula values if any
    if (val && typeof val === 'object') {
      if (val.richText) {
        val = val.richText.map(t => t.text).join('');
      } else if (val.result !== undefined) {
        val = val.result;
      } else if (val.text !== undefined) {
        val = val.text;
      }
    }
    
    // Parse numeric fields properly
    if (col.key === 'Price' || col.key === 'Total_Amount' || col.key === 'Qty_Or_Weight' || col.key === 'Rate' || col.key === 'Subtotal' || col.key === 'Amount' || col.key === 'Amount_Paid' || col.key === 'Discount' || col.key === 'Advance') {
      const parsed = parseFloat(val);
      obj[col.key] = isNaN(parsed) ? 0 : parsed;
    } else {
      obj[col.key] = val === null || val === undefined ? '' : String(val);
    }
  });
  return obj;
}

// Get all rows from a sheet
export async function getAll(sheetName) {
  return runQueued(async () => {
    const workbook = await loadWorkbook();
    const sheet = workbook.getWorksheet(sheetName);
    if (!sheet) throw new Error(`Sheet ${sheetName} not found.`);
    
    const rows = [];
    const columns = SCHEMA[sheetName];
    
    sheet.eachRow((row, rowNum) => {
      if (rowNum === 1) return; // Skip header
      rows.push(rowToObject(row, columns));
    });
    
    return rows;
  });
}

// Add rows to a sheet
export async function addMany(sheetName, dataArray) {
  return runQueued(async () => {
    const workbook = await loadWorkbook();
    const sheet = workbook.getWorksheet(sheetName);
    if (!sheet) throw new Error(`Sheet ${sheetName} not found.`);
    
    dataArray.forEach((data) => {
      sheet.addRow(data);
    });
    
    await saveWorkbook(workbook);
    return dataArray;
  });
}

// Add a single row
export async function addOne(sheetName, data) {
  const result = await addMany(sheetName, [data]);
  return result[0];
}

// Update a row based on an ID
export async function updateOne(sheetName, idColumn, idValue, updatedFields) {
  return runQueued(async () => {
    const workbook = await loadWorkbook();
    const sheet = workbook.getWorksheet(sheetName);
    if (!sheet) throw new Error(`Sheet ${sheetName} not found.`);
    
    const columns = SCHEMA[sheetName];
    const idColIdx = columns.findIndex(col => col.key === idColumn) + 1;
    if (idColIdx === 0) throw new Error(`ID column ${idColumn} not defined in schema for ${sheetName}.`);
    
    let updatedRow = null;
    sheet.eachRow((row, rowNum) => {
      if (rowNum === 1) return; // Skip header
      const cellVal = row.getCell(idColIdx).value;
      if (String(cellVal) === String(idValue)) {
        columns.forEach((col, idx) => {
          if (col.key in updatedFields && col.key !== idColumn) {
            row.getCell(idx + 1).value = updatedFields[col.key];
          }
        });
        updatedRow = rowToObject(row, columns);
      }
    });
    
    if (!updatedRow) {
      throw new Error(`Record with ${idColumn} = ${idValue} not found in ${sheetName}.`);
    }
    
    await saveWorkbook(workbook);
    return updatedRow;
  });
}

// Delete a row based on an ID
export async function deleteOne(sheetName, idColumn, idValue) {
  return runQueued(async () => {
    const workbook = await loadWorkbook();
    const sheet = workbook.getWorksheet(sheetName);
    if (!sheet) throw new Error(`Sheet ${sheetName} not found.`);
    
    const columns = SCHEMA[sheetName];
    const idColIdx = columns.findIndex(col => col.key === idColumn) + 1;
    if (idColIdx === 0) throw new Error(`ID column ${idColumn} not defined in schema for ${sheetName}.`);
    
    let rowIndexToDelete = -1;
    sheet.eachRow((row, rowNum) => {
      if (rowNum === 1) return; // Skip header
      const cellVal = row.getCell(idColIdx).value;
      if (String(cellVal) === String(idValue)) {
        rowIndexToDelete = rowNum;
      }
    });
    
    if (rowIndexToDelete === -1) {
      throw new Error(`Record with ${idColumn} = ${idValue} not found in ${sheetName}.`);
    }
    
    sheet.spliceRows(rowIndexToDelete, 1);
    await saveWorkbook(workbook);
    return true;
  });
}

// Delete multiple rows based on an ID (iterating backwards to handle shifting row indices)
export async function deleteMany(sheetName, idColumn, idValue) {
  return runQueued(async () => {
    const workbook = await loadWorkbook();
    const sheet = workbook.getWorksheet(sheetName);
    if (!sheet) throw new Error(`Sheet ${sheetName} not found.`);
    
    const columns = SCHEMA[sheetName];
    const idColIdx = columns.findIndex(col => col.key === idColumn) + 1;
    if (idColIdx === 0) throw new Error(`ID column ${idColumn} not defined in schema for ${sheetName}.`);
    
    let deletedCount = 0;
    const rowCount = sheet.rowCount;
    for (let i = rowCount; i >= 2; i--) {
      const row = sheet.getRow(i);
      const cellVal = row.getCell(idColIdx).value;
      if (String(cellVal) === String(idValue)) {
        sheet.spliceRows(i, 1);
        deletedCount++;
      }
    }
    
    if (deletedCount > 0) {
      await saveWorkbook(workbook);
    }
    return deletedCount;
  });
}

// Generate Unique sequential ID with structure
export async function generateID(sheetName, prefix, idColumn) {
  const rows = await getAll(sheetName);
  if (rows.length === 0) {
    if (prefix === 'ORD') {
      const today = getTodayDateString();
      return `ORD-${today}-001`;
    }
    return `${prefix}-1001`;
  }
  
  if (prefix === 'ORD') {
    const today = getTodayDateString();
    // Filter rows that match today's date prefix
    const todayPrefix = `ORD-${today}-`;
    const todayOrders = rows
      .filter(row => row[idColumn] && row[idColumn].startsWith(todayPrefix))
      .map(row => {
        const parts = row[idColumn].split('-');
        return parseInt(parts[2], 10);
      });
      
    const nextSeq = todayOrders.length > 0 ? Math.max(...todayOrders) + 1 : 1;
    return `ORD-${today}-${String(nextSeq).padStart(3, '0')}`;
  } else {
    // Standard sequence like CUST-1004
    const ids = rows
      .map(row => {
        const val = row[idColumn];
        if (!val) return 0;
        const numPart = val.substring(prefix.length + 1);
        return parseInt(numPart, 10);
      })
      .filter(num => !isNaN(num));
      
    const nextSeq = ids.length > 0 ? Math.max(...ids) + 1 : 1001;
    return `${prefix}-${nextSeq}`;
  }
}

function getTodayDateString() {
  const now = new Date();
  const yyyy = now.getFullYear();
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  return `${yyyy}${mm}${dd}`;
}
