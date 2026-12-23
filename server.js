import express from 'express';
import cors from 'cors';
import path from 'path';
import {
  initDB,
  getAll,
  addOne,
  addMany,
  updateOne,
  deleteOne,
  deleteMany,
  generateID,
  backupDatabase,
  FileLockError
} from './db.js';
import { login, logout, requireAuth, requireAdmin } from './auth.js';

const app = express();
const PORT = process.env.PORT || 5000;

app.use(cors());
app.use(express.json());

// Initialize database on startup
try {
  await initDB();
  console.log('[Server] Database initialized successfully.');
} catch (err) {
  console.error('[Server Error] Critical database initialization failed:', err);
}

// Error Wrapper Middleware to simplify error handling
const asyncHandler = (fn) => (req, res, next) => {
  Promise.resolve(fn(req, res, next)).catch(next);
};

// ==========================================
// AUTHENTICATION
// ==========================================
app.post('/api/login', (req, res) => {
  const { username, password } = req.body || {};
  const result = login(typeof username === 'string' ? username : '', typeof password === 'string' ? password : '');
  if (!result) return res.status(401).json({ error: 'Invalid username or password.' });
  res.json(result);
});

// Everything below under /api requires a valid session
app.use('/api', requireAuth);

app.post('/api/logout', (req, res) => {
  logout(req.user.token);
  res.json({ success: true });
});

// Dashboard and Staff Salaries are admin-only
app.use('/api/dashboard', requireAdmin);
app.use('/api/salaries', requireAdmin);

// ==========================================
// 1. DASHBOARD ANALYTICS ENDPOINT
// ==========================================
app.get('/api/dashboard', asyncHandler(async (req, res) => {
  const [orders, customers, expenses, salaries, items] = await Promise.all([
    getAll('Orders'),
    getAll('Customers'),
    getAll('Expenses'),
    getAll('Staff_Salaries'),
    getAll('Order_Items')
  ]);

  // Filters: year = 'all' | YYYY, month = 'all' | 1-12
  const yearParam = String(req.query.year || 'all');
  const monthParam = String(req.query.month || 'all');
  const year = /^\d{4}$/.test(yearParam) ? yearParam : 'all';
  const month = /^(0?[1-9]|1[0-2])$/.test(monthParam) ? monthParam.padStart(2, '0') : 'all';

  // Dates are expected as YYYY-MM-DD or YYYY-MM
  const matchesPeriod = (dateStr) => {
    if (!dateStr || dateStr.length < 7) return false;
    const y = dateStr.substring(0, 4);
    const m = dateStr.substring(5, 7);
    return (year === 'all' || y === year) && (month === 'all' || m === month);
  };

  // New customer date: Created_Date, else the customer's first order date
  const firstOrderDate = {};
  orders.forEach(o => {
    if (!o.Order_Date) return;
    const cur = firstOrderDate[o.Customer_ID];
    if (!cur || o.Order_Date < cur) firstOrderDate[o.Customer_ID] = o.Order_Date;
  });
  const customerDate = (c) => c.Created_Date || firstOrderDate[c.Customer_ID] || '';

  const num = (v) => parseFloat(v) || 0;
  const activeOrders = orders.filter(o => o.Status !== 'Cancelled');

  // Years available in the data (always include the current year)
  const yearSet = new Set([String(new Date().getFullYear())]);
  [
    ...orders.map(o => o.Order_Date),
    ...expenses.map(e => e.Date),
    ...salaries.map(s => s.Month),
    ...customers.map(customerDate)
  ].forEach(d => {
    if (d && /^\d{4}/.test(d)) yearSet.add(d.substring(0, 4));
  });
  const availableYears = [...yearSet].sort();

  // Monthly summary (YYYY-MM -> metrics); used for chart and table
  const monthlyData = {};
  const bucket = (key) => {
    if (!monthlyData[key]) {
      monthlyData[key] = { month: key, orders: 0, newCustomers: 0, revenue: 0, expenses: 0, salaries: 0, profit: 0 };
    }
    return monthlyData[key];
  };
  const inYear = (dateStr) => !!dateStr && dateStr.length >= 7 && (year === 'all' || dateStr.substring(0, 4) === year);

  activeOrders.forEach(o => {
    if (!inYear(o.Order_Date)) return;
    const b = bucket(o.Order_Date.substring(0, 7));
    b.orders += 1;
    b.revenue += num(o.Total_Amount);
  });
  customers.forEach(c => {
    const d = customerDate(c);
    if (!inYear(d)) return;
    bucket(d.substring(0, 7)).newCustomers += 1;
  });
  expenses.forEach(e => {
    if (!inYear(e.Date)) return;
    bucket(e.Date.substring(0, 7)).expenses += num(e.Amount);
  });
  salaries.forEach(s => {
    if (!inYear(s.Month)) return;
    const b = bucket(s.Month.substring(0, 7));
    b.salaries += num(s.Amount_Paid);
    b.expenses += num(s.Amount_Paid);
  });
  const monthlySummary = Object.values(monthlyData)
    .map(b => ({ ...b, profit: b.revenue - b.expenses }))
    .sort((a, b) => a.month.localeCompare(b.month));

  // Period KPIs
  const periodOrders = activeOrders.filter(o => matchesPeriod(o.Order_Date));
  const totalRevenue = periodOrders.reduce((sum, o) => sum + num(o.Total_Amount), 0);
  const totalExpenses = expenses.filter(e => matchesPeriod(e.Date)).reduce((sum, e) => sum + num(e.Amount), 0);
  const totalSalaries = salaries.filter(s => matchesPeriod(s.Month)).reduce((sum, s) => sum + num(s.Amount_Paid), 0);
  const netProfit = totalRevenue - totalExpenses - totalSalaries;
  const pendingOrders = periodOrders.filter(o => o.Status !== 'Delivered').length;
  const newCustomers = customers.filter(c => matchesPeriod(customerDate(c))).length;

  // Category breakdown limited to orders in the period, using the final amount
  // after discount: each order's Total_Amount is split across its items in
  // proportion to their (gross) subtotals.
  const orderById = new Map(periodOrders.map(o => [o.Order_ID, o]));
  const grossByOrder = {};
  items.forEach(item => {
    if (!orderById.has(item.Order_ID)) return;
    grossByOrder[item.Order_ID] = (grossByOrder[item.Order_ID] || 0) + num(item.Subtotal);
  });
  const categoryBreakdown = {};
  items.forEach(item => {
    const order = orderById.get(item.Order_ID);
    if (!order || !grossByOrder[item.Order_ID]) return;
    const category = item.Category || 'Other';
    const netShare = num(item.Subtotal) * (num(order.Total_Amount) / grossByOrder[item.Order_ID]);
    categoryBreakdown[category] = (categoryBreakdown[category] || 0) + netShare;
  });

  res.json({
    filters: { year, month },
    availableYears,
    kpis: {
      totalCustomers: customers.length,
      newCustomers,
      totalOrders: periodOrders.length,
      pendingOrders,
      totalRevenue,
      totalExpenses,
      totalSalaries,
      netProfit
    },
    chartData: monthlySummary,
    monthlySummary,
    categoryBreakdown,
    recentOrders: orders.filter(o => matchesPeriod(o.Order_Date)).slice(-5).reverse() // Last 5 orders in period
  });
}));

// ==========================================
// 2. CUSTOMERS ENDPOINTS
// ==========================================
app.get('/api/customers', asyncHandler(async (req, res) => {
  const data = await getAll('Customers');
  res.json(data);
}));

app.post('/api/customers', asyncHandler(async (req, res) => {
  const { Name, Phone, Address, Care_Preferences } = req.body;
  if (!Name || !Phone) {
    return res.status(400).json({ error: 'Name and Phone are required.' });
  }
  const normalizePhone = (p) => String(p ?? '').replace(/\D/g, '');
  const existingCustomers = await getAll('Customers');
  const duplicate = existingCustomers.find(c => normalizePhone(c.Phone) === normalizePhone(Phone));
  if (duplicate) {
    return res.status(409).json({
      error: `Customer already exists with contact number ${duplicate.Phone}: ${duplicate.Name}.`
    });
  }
  const Customer_ID = await generateID('Customers', 'CUST', 'Customer_ID');
  const newCustomer = {
    Customer_ID,
    Name,
    Phone,
    Address: Address || '',
    Care_Preferences: Care_Preferences || '',
    Created_Date: new Date().toISOString().split('T')[0]
  };
  await addOne('Customers', newCustomer);
  res.status(201).json(newCustomer);
}));

app.put('/api/customers/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  const updated = await updateOne('Customers', 'Customer_ID', id, req.body);
  res.json(updated);
}));

app.delete('/api/customers/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  await deleteOne('Customers', 'Customer_ID', id);
  res.json({ success: true, message: `Customer ${id} deleted.` });
}));

// ==========================================
// 3. RATE CARD ENDPOINTS
// ==========================================
app.get('/api/rate-card', asyncHandler(async (req, res) => {
  const data = await getAll('Rate_Card');
  res.json(data);
}));

const ITEM_CATEGORIES = ['Men', 'Women', 'Household Item'];

app.post('/api/rate-card', asyncHandler(async (req, res) => {
  const { Category, Item_Name, Unit, Price, Item_Category } = req.body;
  if (!Category || !Item_Name || Price === undefined) {
    return res.status(400).json({ error: 'Category, Item_Name, and Price are required.' });
  }
  if (!ITEM_CATEGORIES.includes(Item_Category)) {
    return res.status(400).json({ error: `Item_Category must be one of: ${ITEM_CATEGORIES.join(', ')}.` });
  }
  const Item_ID = await generateID('Rate_Card', 'RATE', 'Item_ID');
  const newItem = {
    Item_ID,
    Category,
    Item_Name,
    Unit: Unit || 'Piece',
    Price: parseFloat(Price) || 0,
    Item_Category
  };
  await addOne('Rate_Card', newItem);
  res.status(201).json(newItem);
}));

app.put('/api/rate-card/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  if ('Item_Category' in req.body && !ITEM_CATEGORIES.includes(req.body.Item_Category)) {
    return res.status(400).json({ error: `Item_Category must be one of: ${ITEM_CATEGORIES.join(', ')}.` });
  }
  const updated = await updateOne('Rate_Card', 'Item_ID', id, req.body);
  res.json(updated);
}));

app.delete('/api/rate-card/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  await deleteOne('Rate_Card', 'Item_ID', id);
  res.json({ success: true, message: `Rate Card item ${id} deleted.` });
}));

// ==========================================
// 4. ORDERS ENDPOINTS (With Order Items Joined)
// ==========================================
app.get('/api/orders', asyncHandler(async (req, res) => {
  const [orders, items, customers] = await Promise.all([
    getAll('Orders'),
    getAll('Order_Items'),
    getAll('Customers')
  ]);

  // Create a customer mapping for quick lookup
  const customerMap = {};
  customers.forEach(c => {
    customerMap[c.Customer_ID] = c;
  });

  // Group items by Order_ID
  const itemsMap = {};
  items.forEach(item => {
    if (!itemsMap[item.Order_ID]) {
      itemsMap[item.Order_ID] = [];
    }
    itemsMap[item.Order_ID].push(item);
  });

  // Attach items and customer details to orders
  const enrichedOrders = orders.map(order => ({
    ...order,
    items: itemsMap[order.Order_ID] || [],
    customer: customerMap[order.Customer_ID] || { Name: 'Unknown Customer', Phone: '', Address: '' }
  }));

  res.json(enrichedOrders);
}));

app.get('/api/orders/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  const [orders, items, customers] = await Promise.all([
    getAll('Orders'),
    getAll('Order_Items'),
    getAll('Customers')
  ]);

  const order = orders.find(o => o.Order_ID === id);
  if (!order) {
    return res.status(404).json({ error: `Order ${id} not found.` });
  }

  const orderItems = items.filter(item => item.Order_ID === id);
  const customer = customers.find(c => c.Customer_ID === order.Customer_ID) || { Name: 'Unknown', Phone: '', Address: '' };

  res.json({
    ...order,
    items: orderItems,
    customer
  });
}));

app.post('/api/orders', asyncHandler(async (req, res) => {
  const { Customer_ID, Order_Date, Delivery_Date, Status, Total_Amount, Payment_Mode, Payment_Status, Discount, Advance, items } = req.body;
  
  if (!Customer_ID || !items || !items.length) {
    return res.status(400).json({ error: 'Customer_ID and items are required.' });
  }
  const advanceAmt = parseFloat(Advance) || 0;
  if (advanceAmt < 0 || advanceAmt > (parseFloat(Total_Amount) || 0)) {
    return res.status(400).json({ error: 'Advance must be between 0 and the order total.' });
  }

  // Generate unique ID
  const Order_ID = await generateID('Orders', 'ORD', 'Order_ID');

  const newOrder = {
    Order_ID,
    Customer_ID,
    Order_Date: Order_Date || new Date().toISOString().split('T')[0],
    Delivery_Date: Delivery_Date || '',
    Status: Status || 'Received',
    Total_Amount: parseFloat(Total_Amount) || 0,
    Payment_Mode: Payment_Status === 'Paid' ? (Payment_Mode || 'Cash') : '',
    Payment_Status: Payment_Status || 'Unpaid',
    Discount: parseFloat(Discount) || 0,
    Advance: advanceAmt,
    Last_Updated: ''
  };

  // Build the order items
  const newItems = items.map(item => ({
    Order_ID,
    Category: item.Category || 'Other',
    Item_Name: item.Item_Name || '',
    Qty_Or_Weight: parseFloat(item.Qty_Or_Weight) || 1,
    Rate: parseFloat(item.Rate) || 0,
    Subtotal: parseFloat(item.Subtotal) || ((parseFloat(item.Qty_Or_Weight) || 1) * (parseFloat(item.Rate) || 0)),
    Stain_Notes: item.Stain_Notes || ''
  }));

  // Append order row
  await addOne('Orders', newOrder);

  // Append items rows
  await addMany('Order_Items', newItems);

  // Automatically trigger daily timestamped backup whenever an order is saved
  await backupDatabase();

  res.status(201).json({
    ...newOrder,
    items: newItems
  });
}));

app.put('/api/orders/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  const { items } = req.body;

  // Paid orders are locked and cannot be edited
  const existingOrders = await getAll('Orders');
  const existingOrder = existingOrders.find(o => o.Order_ID === id);
  if (!existingOrder) {
    return res.status(404).json({ error: `Order ${id} not found.` });
  }
  if (existingOrder.Payment_Status === 'Paid') {
    return res.status(409).json({ error: 'This order is marked as Paid and can no longer be edited.' });
  }

  // 1. Prepare fields to update on the main order row
  const fieldsToUpdate = { ...req.body };
  delete fieldsToUpdate.items;
  delete fieldsToUpdate.customer;

  // Payment method only applies to paid orders
  if (fieldsToUpdate.Payment_Status !== undefined && fieldsToUpdate.Payment_Status !== 'Paid') {
    fieldsToUpdate.Payment_Mode = '';
  }

  // Convert numeric fields if passed
  if (fieldsToUpdate.Total_Amount !== undefined) fieldsToUpdate.Total_Amount = parseFloat(fieldsToUpdate.Total_Amount) || 0;
  if (fieldsToUpdate.Discount !== undefined) fieldsToUpdate.Discount = parseFloat(fieldsToUpdate.Discount) || 0;
  if (fieldsToUpdate.Advance !== undefined) {
    fieldsToUpdate.Advance = parseFloat(fieldsToUpdate.Advance) || 0;
    const total = fieldsToUpdate.Total_Amount !== undefined ? fieldsToUpdate.Total_Amount : (parseFloat(existingOrder.Total_Amount) || 0);
    if (fieldsToUpdate.Advance < 0 || fieldsToUpdate.Advance > total) {
      return res.status(400).json({ error: 'Advance must be between 0 and the order total.' });
    }
  }

  // Set the audit timestamp for when the order details were updated
  fieldsToUpdate.Last_Updated = new Date().toLocaleString('en-IN', {
    hour12: true,
    dateStyle: 'medium',
    timeStyle: 'short'
  });

  // 2. Update Order Items if a new array is provided (full editing support)
  if (items && Array.isArray(items)) {
    // Delete old item rows
    await deleteMany('Order_Items', 'Order_ID', id);

    // Build and add new item rows
    const newItems = items.map(item => ({
      Order_ID: id,
      Category: item.Category || 'Other',
      Item_Name: item.Item_Name || '',
      Qty_Or_Weight: parseFloat(item.Qty_Or_Weight) || 1,
      Rate: parseFloat(item.Rate) || 0,
      Subtotal: parseFloat(item.Subtotal) || ((parseFloat(item.Qty_Or_Weight) || 1) * (parseFloat(item.Rate) || 0)),
      Stain_Notes: item.Stain_Notes || ''
    }));
    await addMany('Order_Items', newItems);
  }

  // 3. Update the main Orders row in Excel
  const updatedOrder = await updateOne('Orders', 'Order_ID', id, fieldsToUpdate);
  
  // 4. Back up the database on any edit
  await backupDatabase();

  res.json(updatedOrder);
}));

app.delete('/api/orders/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  
  // Delete order main row
  await deleteOne('Orders', 'Order_ID', id);

  // Clean up order items
  await deleteMany('Order_Items', 'Order_ID', id);

  // Back up the database upon deletion
  await backupDatabase();

  res.json({ success: true, message: `Order ${id} and its associated items deleted successfully.` });
}));

// ==========================================
// 5. EXPENSES ENDPOINTS
// ==========================================
app.get('/api/expenses', asyncHandler(async (req, res) => {
  const data = await getAll('Expenses');
  res.json(data);
}));

app.post('/api/expenses', asyncHandler(async (req, res) => {
  const { Date, Category, Amount, Notes } = req.body;
  if (!Date || !Category || Amount === undefined) {
    return res.status(400).json({ error: 'Date, Category, and Amount are required.' });
  }
  const Expense_ID = await generateID('Expenses', 'EXP', 'Expense_ID');
  const newExpense = {
    Expense_ID,
    Date,
    Category,
    Amount: parseFloat(Amount) || 0,
    Notes: Notes || ''
  };
  await addOne('Expenses', newExpense);
  await backupDatabase();
  res.status(201).json(newExpense);
}));

app.put('/api/expenses/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  const updated = await updateOne('Expenses', 'Expense_ID', id, req.body);
  await backupDatabase();
  res.json(updated);
}));

app.delete('/api/expenses/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  await deleteOne('Expenses', 'Expense_ID', id);
  await backupDatabase();
  res.json({ success: true, message: `Expense ${id} deleted.` });
}));

// ==========================================
// 6. STAFF SALARIES ENDPOINTS
// ==========================================
app.get('/api/salaries', asyncHandler(async (req, res) => {
  const data = await getAll('Staff_Salaries');
  res.json(data);
}));

app.post('/api/salaries', asyncHandler(async (req, res) => {
  const { Month, Employee_Name, Role, Amount_Paid, Payment_Date } = req.body;
  if (!Month || !Employee_Name || Amount_Paid === undefined) {
    return res.status(400).json({ error: 'Month, Employee_Name, and Amount_Paid are required.' });
  }
  const Salary_ID = await generateID('Staff_Salaries', 'SAL', 'Salary_ID');
  const newSalary = {
    Salary_ID,
    Month,
    Employee_Name,
    Role: Role || '',
    Amount_Paid: parseFloat(Amount_Paid) || 0,
    Payment_Date: Payment_Date || new Date().toISOString().split('T')[0]
  };
  await addOne('Staff_Salaries', newSalary);
  await backupDatabase();
  res.status(201).json(newSalary);
}));

app.put('/api/salaries/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  const updated = await updateOne('Staff_Salaries', 'Salary_ID', id, req.body);
  await backupDatabase();
  res.json(updated);
}));

app.delete('/api/salaries/:id', asyncHandler(async (req, res) => {
  const { id } = req.params;
  await deleteOne('Staff_Salaries', 'Salary_ID', id);
  await backupDatabase();
  res.json({ success: true, message: `Salary payment ${id} deleted.` });
}));

// ==========================================
// STATIC washanddryhub-admin SERVING
// ==========================================
const __dirname = path.resolve();
app.use(express.static(path.join(__dirname, '../washanddryhub-admin/dist')));

// Catch-all route to serve the built React index.html for client-side routing
app.get('*', (req, res, next) => {
  if (req.path.startsWith('/api')) {
    return next(); // Pass API 404s
  }
  res.sendFile(path.join(__dirname, '../washanddryhub-admin/dist/index.html'));
});

// ==========================================
// CENTRAL ERROR HANDLER & FILE LOCK PROTECTION
// ==========================================
app.use((err, req, res, next) => {
  console.error('[Global Error Handler]:', err);
  
  if (err instanceof FileLockError || err.name === 'FileLockError' || err.statusCode === 409) {
    return res.status(409).json({
      error: err.message || "The database is locked by Microsoft Excel. Please close 'laundry_db.xlsx' and try again.",
      type: 'FILE_LOCK'
    });
  }

  res.status(500).json({
    error: err.message || 'An unexpected internal server error occurred.'
  });
});

app.listen(PORT, () => {
  console.log(`[Server] Admin Laundry Backend running at http://localhost:${PORT}`);
});
