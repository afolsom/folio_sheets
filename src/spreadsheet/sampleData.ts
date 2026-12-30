import { cellKey, colIndexToLetter } from './formulaEngine';
import { syncAllPivotsInWorkbook } from './pivotTableUtils';
import type {
  CellData,
  CellDropdown,
  ConditionalFormatRule,
  DashboardCanvasPlacement,
  DashboardInsight,
  DashboardWidgetRef,
  NamedRange,
  SheetChart,
  SheetData,
  SheetPivotTable,
  SheetTable,
  WorkbookData,
} from './types';

// --- Canonical Browser Workspace Starter File Paths ---
export const STARTER_DB_PATH = 'Data/Shop Metrics.db';
export const STARTER_DB_FILE_NAME = 'Shop Metrics.db';
export const STARTER_SALES_SQL_PATH = 'Queries/Sales Orders.sql';
export const STARTER_SALES_SQL_FILE_NAME = 'Sales Orders.sql';
export const STARTER_REGIONAL_SQL_PATH = 'Queries/Regional Summary.sql';
export const STARTER_WORKBOOK_PATH = 'Welcome & Tutorial.lgrid.json';
export const STARTER_CSV_PATH = 'Templates/Project Tracker.csv';

// --- Shared Relational Seed Data (used by BOTH SQLite .db and Sales Data sheet) ---
interface SeedCustomer {
  id: number;
  name: string;
  region: 'North' | 'South' | 'East' | 'West';
  segment: 'Enterprise' | 'SMB' | 'Consumer';
}

interface SeedProduct {
  id: number;
  name: string;
  category: 'Hardware' | 'Software' | 'Services' | 'Accessories';
  unitPrice: number;
  unitCost: number;
}

interface SeedOrder {
  orderId: string;
  orderDate: string; // YYYY-MM-DD
  customerId: number;
  productId: number;
  qty: number;
  status: 'Fulfilled' | 'Shipped' | 'Processing' | 'Refunded';
}

const SEED_CUSTOMERS: SeedCustomer[] = [
  { id: 1, name: 'Harbor Logistics', region: 'North', segment: 'Enterprise' },
  { id: 2, name: 'Northstar Clinics', region: 'North', segment: 'SMB' },
  { id: 3, name: 'Pine & Co.', region: 'North', segment: 'Consumer' },
  { id: 4, name: 'Sunbelt Freight', region: 'South', segment: 'Enterprise' },
  { id: 5, name: 'Bayou Roasters', region: 'South', segment: 'SMB' },
  { id: 6, name: 'Magnolia Home', region: 'South', segment: 'Consumer' },
  { id: 7, name: 'Beacon Health', region: 'East', segment: 'Enterprise' },
  { id: 8, name: 'Atlantic Print', region: 'East', segment: 'SMB' },
  { id: 9, name: 'Liberty Makers', region: 'East', segment: 'Consumer' },
  { id: 10, name: 'Pacific Aero', region: 'West', segment: 'Enterprise' },
  { id: 11, name: 'Sierra Bikes', region: 'West', segment: 'SMB' },
  { id: 12, name: 'Cascade Studio', region: 'West', segment: 'Consumer' },
];

const SEED_PRODUCTS: SeedProduct[] = [
  { id: 1, name: 'Pro Dock Station', category: 'Hardware', unitPrice: 249, unitCost: 132 },
  { id: 2, name: '4K Studio Display', category: 'Hardware', unitPrice: 680, unitCost: 425 },
  { id: 3, name: 'Mesh Router Kit', category: 'Hardware', unitPrice: 320, unitCost: 185 },
  { id: 4, name: 'Analytics Seat', category: 'Software', unitPrice: 180, unitCost: 36 },
  { id: 5, name: 'Sync Cloud Plan', category: 'Software', unitPrice: 120, unitCost: 28 },
  { id: 6, name: 'Security Suite', category: 'Software', unitPrice: 290, unitCost: 62 },
  { id: 7, name: 'Onboarding Sprint', category: 'Services', unitPrice: 950, unitCost: 520 },
  { id: 8, name: 'Data Migration', category: 'Services', unitPrice: 1400, unitCost: 780 },
  { id: 9, name: 'Team Workshop', category: 'Services', unitPrice: 600, unitCost: 290 },
  { id: 10, name: 'Braided Cable Pack', category: 'Accessories', unitPrice: 45, unitCost: 18 },
  { id: 11, name: 'Laptop Stand', category: 'Accessories', unitPrice: 85, unitCost: 39 },
  { id: 12, name: 'Mechanical Keypad', category: 'Accessories', unitPrice: 115, unitCost: 54 },
];

const SEED_ORDERS: SeedOrder[] = [
  { orderId: 'ORD-1001', orderDate: '2025-10-03', customerId: 1, productId: 2, qty: 4, status: 'Fulfilled' },
  { orderId: 'ORD-1002', orderDate: '2025-10-08', customerId: 4, productId: 7, qty: 2, status: 'Fulfilled' },
  { orderId: 'ORD-1003', orderDate: '2025-10-14', customerId: 7, productId: 4, qty: 8, status: 'Fulfilled' },
  { orderId: 'ORD-1004', orderDate: '2025-10-19', customerId: 10, productId: 1, qty: 6, status: 'Fulfilled' },
  { orderId: 'ORD-1005', orderDate: '2025-10-25', customerId: 5, productId: 10, qty: 10, status: 'Fulfilled' },
  { orderId: 'ORD-1006', orderDate: '2025-10-29', customerId: 9, productId: 11, qty: 3, status: 'Refunded' },

  { orderId: 'ORD-1007', orderDate: '2025-11-04', customerId: 2, productId: 3, qty: 4, status: 'Fulfilled' },
  { orderId: 'ORD-1008', orderDate: '2025-11-09', customerId: 7, productId: 8, qty: 2, status: 'Fulfilled' },
  { orderId: 'ORD-1009', orderDate: '2025-11-12', customerId: 11, productId: 5, qty: 9, status: 'Fulfilled' },
  { orderId: 'ORD-1010', orderDate: '2025-11-18', customerId: 6, productId: 12, qty: 5, status: 'Fulfilled' },
  { orderId: 'ORD-1011', orderDate: '2025-11-22', customerId: 1, productId: 6, qty: 5, status: 'Fulfilled' },
  { orderId: 'ORD-1012', orderDate: '2025-11-27', customerId: 8, productId: 2, qty: 2, status: 'Fulfilled' },

  { orderId: 'ORD-1013', orderDate: '2025-12-02', customerId: 10, productId: 8, qty: 2, status: 'Fulfilled' },
  { orderId: 'ORD-1014', orderDate: '2025-12-06', customerId: 4, productId: 4, qty: 12, status: 'Fulfilled' },
  { orderId: 'ORD-1015', orderDate: '2025-12-11', customerId: 3, productId: 11, qty: 6, status: 'Fulfilled' },
  { orderId: 'ORD-1016', orderDate: '2025-12-15', customerId: 7, productId: 2, qty: 3, status: 'Fulfilled' },
  { orderId: 'ORD-1017', orderDate: '2025-12-20', customerId: 12, productId: 10, qty: 14, status: 'Fulfilled' },
  { orderId: 'ORD-1018', orderDate: '2025-12-28', customerId: 2, productId: 9, qty: 3, status: 'Fulfilled' },

  { orderId: 'ORD-1019', orderDate: '2026-01-05', customerId: 1, productId: 7, qty: 2, status: 'Fulfilled' },
  { orderId: 'ORD-1020', orderDate: '2026-01-10', customerId: 5, productId: 3, qty: 5, status: 'Fulfilled' },
  { orderId: 'ORD-1021', orderDate: '2026-01-15', customerId: 10, productId: 6, qty: 7, status: 'Fulfilled' },
  { orderId: 'ORD-1022', orderDate: '2026-01-21', customerId: 8, productId: 1, qty: 5, status: 'Shipped' },
  { orderId: 'ORD-1023', orderDate: '2026-01-26', customerId: 6, productId: 5, qty: 8, status: 'Fulfilled' },
  { orderId: 'ORD-1024', orderDate: '2026-01-30', customerId: 9, productId: 12, qty: 4, status: 'Refunded' },

  { orderId: 'ORD-1025', orderDate: '2026-02-04', customerId: 4, productId: 2, qty: 3, status: 'Fulfilled' },
  { orderId: 'ORD-1026', orderDate: '2026-02-09', customerId: 11, productId: 9, qty: 3, status: 'Shipped' },
  { orderId: 'ORD-1027', orderDate: '2026-02-14', customerId: 2, productId: 4, qty: 6, status: 'Fulfilled' },
  { orderId: 'ORD-1028', orderDate: '2026-02-19', customerId: 7, productId: 3, qty: 4, status: 'Fulfilled' },
  { orderId: 'ORD-1029', orderDate: '2026-02-23', customerId: 12, productId: 11, qty: 7, status: 'Shipped' },
  { orderId: 'ORD-1030', orderDate: '2026-02-27', customerId: 1, productId: 10, qty: 18, status: 'Fulfilled' },

  { orderId: 'ORD-1031', orderDate: '2026-03-03', customerId: 10, productId: 2, qty: 5, status: 'Fulfilled' },
  { orderId: 'ORD-1032', orderDate: '2026-03-08', customerId: 5, productId: 6, qty: 4, status: 'Shipped' },
  { orderId: 'ORD-1033', orderDate: '2026-03-14', customerId: 8, productId: 7, qty: 2, status: 'Processing' },
  { orderId: 'ORD-1034', orderDate: '2026-03-19', customerId: 3, productId: 5, qty: 6, status: 'Processing' },
  { orderId: 'ORD-1035', orderDate: '2026-03-23', customerId: 4, productId: 1, qty: 8, status: 'Processing' },
  { orderId: 'ORD-1036', orderDate: '2026-03-28', customerId: 11, productId: 12, qty: 6, status: 'Processing' },
];

function sqlQuote(str: string): string {
  return `'${str.replace(/'/g, "''")}'`;
}

/**
 * Full SQL script that creates and populates `Data/Shop Metrics.db`.
 * Includes normalized tables with foreign keys plus a convenient reporting view.
 */
export const STARTER_DB_INIT_SQL = [
  'PRAGMA foreign_keys = ON;',
  '',
  'CREATE TABLE customers (',
  '  customer_id INTEGER PRIMARY KEY,',
  '  customer_name TEXT NOT NULL,',
  "  region TEXT NOT NULL CHECK(region IN ('North', 'South', 'East', 'West')),",
  "  segment TEXT NOT NULL CHECK(segment IN ('Enterprise', 'SMB', 'Consumer'))",
  ');',
  '',
  'CREATE TABLE products (',
  '  product_id INTEGER PRIMARY KEY,',
  '  product_name TEXT NOT NULL,',
  "  category TEXT NOT NULL CHECK(category IN ('Hardware', 'Software', 'Services', 'Accessories')),",
  '  unit_price REAL NOT NULL,',
  '  unit_cost REAL NOT NULL',
  ');',
  '',
  'CREATE TABLE orders (',
  '  order_id TEXT PRIMARY KEY,',
  '  order_date TEXT NOT NULL,',
  '  customer_id INTEGER NOT NULL REFERENCES customers(customer_id),',
  '  product_id INTEGER NOT NULL REFERENCES products(product_id),',
  '  qty INTEGER NOT NULL,',
  "  status TEXT NOT NULL CHECK(status IN ('Fulfilled', 'Shipped', 'Processing', 'Refunded'))",
  ');',
  '',
  ...SEED_CUSTOMERS.map(
    (c) =>
      `INSERT INTO customers (customer_id, customer_name, region, segment) VALUES (${c.id}, ${sqlQuote(c.name)}, ${sqlQuote(c.region)}, ${sqlQuote(c.segment)});`,
  ),
  '',
  ...SEED_PRODUCTS.map(
    (p) =>
      `INSERT INTO products (product_id, product_name, category, unit_price, unit_cost) VALUES (${p.id}, ${sqlQuote(p.name)}, ${sqlQuote(p.category)}, ${p.unitPrice}, ${p.unitCost});`,
  ),
  '',
  ...SEED_ORDERS.map(
    (o) =>
      `INSERT INTO orders (order_id, order_date, customer_id, product_id, qty, status) VALUES (${sqlQuote(o.orderId)}, ${sqlQuote(o.orderDate)}, ${o.customerId}, ${o.productId}, ${o.qty}, ${sqlQuote(o.status)});`,
  ),
  '',
  'CREATE VIEW vw_order_details AS',
  'SELECT',
  '  o.order_id AS OrderID,',
  '  o.order_date AS OrderDate,',
  "  strftime('%Y-%m', o.order_date) AS Month,",
  '  c.region AS Region,',
  '  c.segment AS Segment,',
  '  p.category AS Category,',
  '  p.product_name AS Product,',
  '  o.qty AS Qty,',
  '  p.unit_price AS UnitPrice,',
  '  p.unit_cost AS UnitCost,',
  '  o.status AS Status',
  'FROM orders o',
  'JOIN customers c ON c.customer_id = o.customer_id',
  'JOIN products p ON p.product_id = o.product_id',
  'ORDER BY o.order_date, o.order_id;',
].join('\n');

/**
 * Linked `.sql` query powering the `SalesOrders` table in `Welcome & Tutorial.lgrid.json`.
 * Try editing this query (for example adding a WHERE clause or changing ORDER BY),
 * then click Refresh on the Sales Data tab.
 */
export const STARTER_SALES_SQL = [
  '-- Live query linked to the SalesOrders table in "Welcome & Tutorial.lgrid.json".',
  '-- Tip: Edit this file or add rows in "Data/Shop Metrics.db", then click Refresh',
  '-- on the Sales Data tab to update the table, calculated fields, pivots, and dashboard.',
  '',
  'SELECT',
  '  o.order_id AS OrderID,',
  '  o.order_date AS OrderDate,',
  "  strftime('%Y-%m', o.order_date) AS Month,",
  '  c.region AS Region,',
  '  c.segment AS Segment,',
  '  p.category AS Category,',
  '  p.product_name AS Product,',
  '  o.qty AS Qty,',
  '  p.unit_price AS UnitPrice,',
  '  p.unit_cost AS UnitCost,',
  '  o.status AS Status',
  'FROM orders o',
  'JOIN customers c ON c.customer_id = o.customer_id',
  'JOIN products p ON p.product_id = o.product_id',
  'ORDER BY o.order_date, o.order_id;',
].join('\n');

/**
 * Secondary `.sql` query showcasing SQL aggregations inside the SQL IDE.
 */
export const STARTER_REGIONAL_SQL = [
  '-- Open "Data/Shop Metrics.db" and run this query in the SQL IDE',
  '-- to explore regional revenue and profit margins directly from SQLite.',
  '',
  'SELECT',
  '  c.region AS Region,',
  '  p.category AS Category,',
  '  COUNT(*) AS Orders,',
  '  SUM(o.qty) AS Units,',
  '  ROUND(SUM(o.qty * p.unit_price), 2) AS GrossSales,',
  '  ROUND(SUM(o.qty * (p.unit_price - p.unit_cost)), 2) AS Profit,',
  '  ROUND(100.0 * SUM(o.qty * (p.unit_price - p.unit_cost)) / SUM(o.qty * p.unit_price), 1) AS MarginPct',
  'FROM orders o',
  'JOIN customers c ON c.customer_id = o.customer_id',
  'JOIN products p ON p.product_id = o.product_id',
  "WHERE o.status != 'Refunded'",
  'GROUP BY c.region, p.category',
  'ORDER BY GrossSales DESC;',
].join('\n');

export const SAMPLE_PROJECT_TRACKER_CSV = [
  'Task,Owner,Status,Hours,Rate,Estimate,DueDate',
  'Q2 Roadmap Draft,Alex,Done,6,95,570,2026-04-04',
  'Inventory Audit,Sam,In Progress,12,80,960,2026-04-09',
  'Vendor Quotes,Jordan,Planned,4,90,360,2026-04-12',
  'Quarterly Review Deck,Alex,Planned,8,95,760,2026-04-16',
  'Budget Reconciliation,Taylor,Done,5,110,550,2026-04-19',
  'Customer Onboarding Kit,Sam,In Progress,7,85,595,2026-04-24',
].join('\r\n');

// --- Workbook ID Constants ---
const START_SHEET_ID = 'sheet-start-here';
const SALES_SHEET_ID = 'sheet-sales-data';
const ANALYSIS_SHEET_ID = 'sheet-analysis';
const ASSUMPTIONS_SHEET_ID = 'sheet-assumptions';
const DASHBOARD_SHEET_ID = 'sheet-dashboard';
const SEND_NEW_TABLE_SHEET_ID = 'sheet-send-new-table';
const INSERT_EXISTING_SHEET_ID = 'sheet-insert-existing';

const SALES_TABLE_ID = 'tbl-sales-orders';
const CAMPAIGNS_TABLE_ID = 'tbl-regional-campaigns';
const NEW_CUSTOMERS_TABLE_ID = 'tbl-new-customers';
const METRIC_MARGIN_ID = 'met-profit-margin';
const METRIC_UNIT_PROFIT_ID = 'met-profit-per-unit';

const DD_ORDER_STATUS_ID = 'dd-order-status';
const DD_TOUR_STATUS_ID = 'dd-tour-status';
const DD_PRIORITY_ID = 'dd-priority';
const DD_REGION_ID = 'dd-region';
const DD_SEGMENT_ID = 'dd-segment';

const PIVOT_REGION_CAT_ID = 'piv-region-category';
const PIVOT_SEGMENT_ID = 'piv-segment-perf';

const CHART_REGION_ID = 'chart-region-stacked';
const CHART_MONTHLY_ID = 'chart-monthly-combo';

function buildStartHereSheet(): SheetData {
  const cells: Record<string, CellData> = {
    A1: {
      raw: 'Welcome to FolioSheets — Interactive Starter Guide',
      style: { bold: true, bg: '#0D6E52', color: '#FFFFFF', align: 'left' },
    },
    A2: {
      raw: 'Use this workspace to explore SQLite databases, linked SQL queries, calculated table fields, pivots, charts, dropdowns, conditional formatting, named ranges, links, comments, and Canvas dashboards.',
      style: { italic: true, bg: '#ECFDF5', color: '#065F46', wrap: true },
    },

    // KPI strip backed by Named Ranges
    A4: { raw: 'Total Revenue', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    B4: { raw: 'Total Profit', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    C4: { raw: 'Overall Margin', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    D4: { raw: 'Revenue Target', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    E4: { raw: 'Goal Progress', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    F4: { raw: 'Tax Rate (Named)', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },

    A5: {
      raw: '=SUM(OrderGrossSales)',
      style: { bold: true, numFormat: 'currency', decimals: 0, bg: '#ECFDF5', color: '#065F46', borders: { bottom: '#0D6E52', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    B5: {
      raw: '=SUM(OrderProfit)',
      style: { bold: true, numFormat: 'currency', decimals: 0, bg: '#F0F9FF', color: '#075985', borders: { bottom: '#0284C7', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    C5: {
      raw: '=IF(SUM(OrderGrossSales)>0,SUM(OrderProfit)/SUM(OrderGrossSales),0)',
      style: { bold: true, numFormat: 'percent', decimals: 1, bg: '#FFFBEB', color: '#92400E', borders: { bottom: '#D97706', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    D5: {
      raw: '=RevenueTarget',
      style: { bold: true, numFormat: 'currency', decimals: 0, bg: '#FFFFFF', color: '#0F172A', borders: { bottom: '#94A3B8', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    E5: {
      raw: '=IF(RevenueTarget>0,SUM(OrderGrossSales)/RevenueTarget,0)',
      style: { bold: true, numFormat: 'percent', decimals: 1, bg: '#ECFDF5', color: '#065F46', borders: { bottom: '#0D6E52', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    F5: {
      raw: '=TaxRate',
      style: { bold: true, numFormat: 'percent', decimals: 2, bg: '#FFFFFF', color: '#0F172A', borders: { bottom: '#94A3B8', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    A6: {
      raw: 'These summary cards read live values using workbook Named Ranges (OrderGrossSales, OrderProfit, RevenueTarget, TaxRate).',
      style: { italic: true, color: '#64748B' },
    },

    // Interactive Tour Checklist
    A8: { raw: 'Interactive Feature Checklist', style: { bold: true, color: '#0F172A' } },
    A9: { raw: 'Tab or File', style: { bold: true, bg: '#0D6E52', color: '#FFFFFF' } },
    B9: { raw: 'Feature', style: { bold: true, bg: '#0D6E52', color: '#FFFFFF' } },
    C9: { raw: 'What to Try', style: { bold: true, bg: '#0D6E52', color: '#FFFFFF' } },
    D9: { raw: 'Tour Status', style: { bold: true, bg: '#0D6E52', color: '#FFFFFF' } },
    E9: { raw: 'Priority', style: { bold: true, bg: '#0D6E52', color: '#FFFFFF' } },
    F9: { raw: 'Notes / Links', style: { bold: true, bg: '#0D6E52', color: '#FFFFFF' } },
  };

  const tourRows: Array<{
    target: string;
    feature: string;
    action: string;
    status: string;
    priority: string;
    note: string;
    link?: string;
  }> = [
    {
      target: 'Data/Shop Metrics.db',
      feature: 'SQLite Database',
      action: 'Open in the sidebar to browse customers, products, orders, and foreign keys.',
      status: 'Completed',
      priority: 'Must Try',
      note: 'SQLite Docs',
      link: 'https://www.sqlite.org/docs.html',
    },
    {
      target: 'Queries/Sales Orders.sql',
      feature: 'SQL Query IDE',
      action: 'Edit the JOIN query in the SQL IDE, preview results, and save to trigger a refresh.',
      status: 'Exploring',
      priority: 'Must Try',
      note: 'SQL SELECT Guide',
      link: 'https://www.sqlite.org/lang_select.html',
    },
    {
      target: 'Sales Data tab',
      feature: 'SQL Table + Calc Fields',
      action: 'Click inside the SalesOrders table and press Refresh to pull live rows while keeping GrossSales–EstTax formulas.',
      status: 'Not Started',
      priority: 'Must Try',
      note: 'Cols L–P auto-fill on refresh',
    },
    {
      target: 'Analysis tab',
      feature: 'Pivots, Charts & CF',
      action: 'Click a pivot cell to edit fields, drag/resize floating charts, and inspect color-scale & data-bar rules.',
      status: 'Not Started',
      priority: 'Must Try',
      note: 'Try changing Y-axis bounds',
    },
    {
      target: 'Assumptions & Lists tab',
      feature: 'Named Ranges & Arrays',
      action: 'Adjust TaxRate or RevenueTarget to see formulas across every tab recalculate immediately.',
      status: 'Not Started',
      priority: 'Core',
      note: 'Includes UNIQUE, SORT & FLATTEN',
    },
    {
      target: 'Executive Dashboard tab',
      feature: 'Insights & Canvas',
      action: 'Switch between Overview (Canvas), Regional Mix (2×2), and Segment Deep Dive. Filter by Region or Status.',
      status: 'Not Started',
      priority: 'Must Try',
      note: 'Drag & resize Canvas cards',
    },
    {
      target: 'Send New Table tab',
      feature: 'Create SQLite Table',
      action: 'Right-click inside RegionalCampaigns → Send table to SQLite… to create a brand-new table inside Data/Shop Metrics.db.',
      status: 'Not Started',
      priority: 'Must Try',
      note: 'Try editing types & PK',
    },
    {
      target: 'Insert Into Existing tab',
      feature: 'Insert Into SQLite Table',
      action: 'Right-click inside NewCustomers → Send table to SQLite… → Insert into existing → choose customers (4/4 auto-matched).',
      status: 'Not Started',
      priority: 'Must Try',
      note: 'Validates CHECK rules',
    },
    {
      target: 'Dropdowns (D10:E19)',
      feature: 'Colored Pill Dropdowns',
      action: 'Click any cell arrow in Tour Status, Priority, Region, Segment, or Sales Data → Status to choose an option.',
      status: 'Exploring',
      priority: 'Core',
      note: 'Manage via toolbar Dropdowns',
    },
    {
      target: 'Links & Comments',
      feature: 'Links & Threaded Notes',
      action: 'Click any link text to open it, press Ctrl/⌘+K to edit, or hover cells with corner indicators for comments.',
      status: 'Not Started',
      priority: 'Bonus',
      note: 'FolioSheets GitHub',
      link: 'https://github.com/afolsom/folio_sheets',
    },
  ];

  tourRows.forEach((row, idx) => {
    const r = 10 + idx;
    const zebra = idx % 2 === 1 ? '#F8FAFC' : '#FFFFFF';
    cells[`A${r}`] = { raw: row.target, style: { bold: true, bg: zebra, borders: { bottom: '#E2E8F0' } } };
    cells[`B${r}`] = { raw: row.feature, style: { bg: zebra, color: '#0F172A', borders: { bottom: '#E2E8F0' } } };
    cells[`C${r}`] = { raw: row.action, style: { bg: zebra, wrap: true, borders: { bottom: '#E2E8F0' } } };
    cells[`D${r}`] = {
      raw: row.status,
      dropdownId: DD_TOUR_STATUS_ID,
      style: { bg: zebra, borders: { bottom: '#E2E8F0' } },
    };
    cells[`E${r}`] = {
      raw: row.priority,
      dropdownId: DD_PRIORITY_ID,
      style: { bg: zebra, borders: { bottom: '#E2E8F0' } },
    };
    cells[`F${r}`] = {
      raw: row.note,
      ...(row.link ? { link: row.link } : {}),
      style: { bg: zebra, borders: { bottom: '#E2E8F0' } },
    };
  });

  // Link & Formula Showcase
  cells.A22 = { raw: 'Quick Links & Shortcut Examples', style: { bold: true, color: '#0F172A' } };
  cells.A23 = { raw: 'Link Type', style: { bold: true, bg: '#F1F5F9', color: '#334155' } };
  cells.B23 = { raw: 'Example Cell', style: { bold: true, bg: '#F1F5F9', color: '#334155' } };
  cells.C23 = { raw: 'How It Works', style: { bold: true, bg: '#F1F5F9', color: '#334155' } };

  cells.A24 = { raw: 'Editable cell link', style: { borders: { bottom: '#E2E8F0' } } };
  cells.B24 = { raw: 'FolioSheets Repository', link: 'https://github.com/afolsom/folio_sheets', style: { borders: { bottom: '#E2E8F0' } } };
  cells.C24 = { raw: 'Select the cell to see Open / Copy / Edit / Remove controls, or press Ctrl/⌘+K.', style: { borders: { bottom: '#E2E8F0' } } };

  cells.A25 = { raw: 'HYPERLINK() formula', style: { borders: { bottom: '#E2E8F0' } } };
  cells.B25 = { raw: '=HYPERLINK("https://www.sqlite.org/docs.html","SQLite Reference")', style: { borders: { bottom: '#E2E8F0' } } };
  cells.C25 = { raw: 'Formula-driven clickable link with a custom label.', style: { borders: { bottom: '#E2E8F0' } } };

  cells.A26 = { raw: 'Auto-detected URL', style: { borders: { bottom: '#E2E8F0' } } };
  cells.B26 = { raw: 'https://www.sqlite.org/lang_aggfunc.html', style: { borders: { bottom: '#E2E8F0' } } };
  cells.C26 = { raw: 'Plain web URLs are automatically clickable inside cells.', style: { borders: { bottom: '#E2E8F0' } } };

  cells.A27 = { raw: 'Email link (mailto:)', style: { borders: { bottom: '#E2E8F0' } } };
  cells.B27 = { raw: 'Contact Support', link: 'mailto:afolsomdev@gmail.com', style: { borders: { bottom: '#E2E8F0' } } };
  cells.C27 = { raw: 'Supports https:, http:, mailto:, and tel: addresses safely.', style: { borders: { bottom: '#E2E8F0' } } };

  // Keyboard shortcuts cheat-sheet
  cells.A29 = { raw: 'Handy Shortcuts', style: { bold: true, color: '#0F172A' } };
  cells.A30 = { raw: 'Ctrl/⌘ + F / H', style: { bold: true, bg: '#F8FAFC' } };
  cells.B30 = { raw: 'Find & Replace (range, sheets, workbook, regex)', style: { bg: '#F8FAFC' } };
  cells.A31 = { raw: 'Ctrl/⌘ + K', style: { bold: true } };
  cells.B31 = { raw: 'Insert or edit link in the active cell' };
  cells.A32 = { raw: 'Ctrl/⌘ + Shift + M', style: { bold: true, bg: '#F8FAFC' } };
  cells.B32 = { raw: 'Add a threaded comment on the active cell', style: { bg: '#F8FAFC' } };
  cells.A33 = { raw: 'Ctrl/⌘ + S', style: { bold: true } };
  cells.B33 = { raw: 'Save workbook changes immediately' };

  return {
    id: START_SHEET_ID,
    name: 'Start Here',
    rowCount: 40,
    colCount: 14,
    frozenRows: 1,
    colWidths: { 0: 196, 1: 185, 2: 410, 3: 132, 4: 112, 5: 206 },
    rowHeights: {
      0: 36,
      1: 42,
      4: 32,
      9: 40,
      10: 40,
      11: 44,
      12: 44,
      13: 40,
      14: 44,
      15: 44,
      16: 44,
      17: 40,
      18: 44,
    },
    merges: [
      { minRow: 0, maxRow: 0, minCol: 0, maxCol: 5 },
      { minRow: 1, maxRow: 1, minCol: 0, maxCol: 5 },
      { minRow: 5, maxRow: 5, minCol: 0, maxCol: 5 },
      { minRow: 29, maxRow: 29, minCol: 1, maxCol: 3 },
      { minRow: 30, maxRow: 30, minCol: 1, maxCol: 3 },
      { minRow: 31, maxRow: 31, minCol: 1, maxCol: 3 },
      { minRow: 32, maxRow: 32, minCol: 1, maxCol: 3 },
    ],
    cells,
    comments: {
      C11: {
        id: 'cmt-tutorial-sql',
        createdAt: '2026-03-29T10:00:00.000Z',
        resolved: false,
        messages: [
          {
            id: 'msg-tutorial-1',
            author: 'Guide',
            text: 'Try opening Queries/Sales Orders.sql in the SQL IDE, add a filter like WHERE c.region = \'West\', save it, and then click Refresh on the Sales Data tab!',
            createdAt: '2026-03-29T10:00:00.000Z',
          },
          {
            id: 'msg-tutorial-2',
            author: 'Guide',
            text: 'Your calculated columns (L–P) and totals row automatically re-fill for every refreshed row.',
            createdAt: '2026-03-29T10:01:00.000Z',
          },
        ],
      },
      D10: {
        id: 'cmt-tutorial-resolved',
        createdAt: '2026-03-28T09:00:00.000Z',
        resolved: true,
        resolvedAt: '2026-03-28T11:30:00.000Z',
        resolvedBy: 'Guide',
        messages: [
          {
            id: 'msg-tutorial-3',
            author: 'Guide',
            text: 'Resolved comment example — comments travel inside the workbook file so teammates keep full context.',
            createdAt: '2026-03-28T09:00:00.000Z',
          },
        ],
      },
    },
  };
}

function buildSalesDataSheet(): SheetData {
  const customerById = new Map(SEED_CUSTOMERS.map((c) => [c.id, c]));
  const productById = new Map(SEED_PRODUCTS.map((p) => [p.id, p]));

  const headers = [
    'OrderID',
    'OrderDate',
    'Month',
    'Region',
    'Segment',
    'Category',
    'Product',
    'Qty',
    'UnitPrice',
    'UnitCost',
    'Status',
    'GrossSales',
    'TotalCost',
    'Profit',
    'MarginPct',
    'EstTax',
  ];

  const cells: Record<string, CellData> = {};
  headers.forEach((h, c) => {
    cells[cellKey(0, c)] = {
      raw: h,
      style: { bold: true, align: c >= 7 && c !== 10 ? 'right' : 'left' },
    };
  });

  SEED_ORDERS.forEach((order, i) => {
    const r = i + 1;
    const excelRow = r + 1;
    const cust = customerById.get(order.customerId)!;
    const prod = productById.get(order.productId)!;
    const month = order.orderDate.slice(0, 7);

    cells[cellKey(r, 0)] = { raw: order.orderId };
    cells[cellKey(r, 1)] = { raw: order.orderDate, style: { numFormat: 'date' } };
    cells[cellKey(r, 2)] = { raw: month };
    cells[cellKey(r, 3)] = { raw: cust.region };
    cells[cellKey(r, 4)] = { raw: cust.segment };
    cells[cellKey(r, 5)] = { raw: prod.category };
    cells[cellKey(r, 6)] = { raw: prod.name };
    cells[cellKey(r, 7)] = { raw: String(order.qty), style: { numFormat: 'integer' } };
    cells[cellKey(r, 8)] = { raw: String(prod.unitPrice), style: { numFormat: 'currency', decimals: 2 } };
    cells[cellKey(r, 9)] = { raw: String(prod.unitCost), style: { numFormat: 'currency', decimals: 2 } };
    cells[cellKey(r, 10)] = { raw: order.status, dropdownId: DD_ORDER_STATUS_ID };

    // Calculated fields at the end of the SQL-backed structured table
    cells[cellKey(r, 11)] = {
      raw: `=H${excelRow}*I${excelRow}`,
      style: { numFormat: 'currency', decimals: 2 },
    };
    cells[cellKey(r, 12)] = {
      raw: `=H${excelRow}*J${excelRow}`,
      style: { numFormat: 'currency', decimals: 2 },
    };
    cells[cellKey(r, 13)] = {
      raw: `=L${excelRow}-M${excelRow}`,
      style: { numFormat: 'currency', decimals: 2 },
    };
    cells[cellKey(r, 14)] = {
      raw: `=IF(L${excelRow}>0,N${excelRow}/L${excelRow},0)`,
      style: { numFormat: 'percent', decimals: 1 },
    };
    cells[cellKey(r, 15)] = {
      raw: `=L${excelRow}*TaxRate`,
      style: { numFormat: 'currency', decimals: 2 },
    };
  });

  // Totals row at row index SEED_ORDERS.length + 1 (row 38)
  const totalsRowIdx = SEED_ORDERS.length + 1;
  const lastDataExcelRow = SEED_ORDERS.length + 1;
  const totalsExcelRow = totalsRowIdx + 1;
  cells[cellKey(totalsRowIdx, 0)] = { raw: 'Total', style: { bold: true } };
  cells[cellKey(totalsRowIdx, 7)] = {
    raw: `=SUM(H2:H${lastDataExcelRow})`,
    style: { bold: true, numFormat: 'integer' },
  };
  cells[cellKey(totalsRowIdx, 11)] = {
    raw: `=SUM(L2:L${lastDataExcelRow})`,
    style: { bold: true, numFormat: 'currency', decimals: 2 },
  };
  cells[cellKey(totalsRowIdx, 12)] = {
    raw: `=SUM(M2:M${lastDataExcelRow})`,
    style: { bold: true, numFormat: 'currency', decimals: 2 },
  };
  cells[cellKey(totalsRowIdx, 13)] = {
    raw: `=SUM(N2:N${lastDataExcelRow})`,
    style: { bold: true, numFormat: 'currency', decimals: 2 },
  };
  cells[cellKey(totalsRowIdx, 14)] = {
    raw: `=IF(L${totalsExcelRow}>0,N${totalsExcelRow}/L${totalsExcelRow},0)`,
    style: { bold: true, numFormat: 'percent', decimals: 1 },
  };
  cells[cellKey(totalsRowIdx, 15)] = {
    raw: `=SUM(P2:P${lastDataExcelRow})`,
    style: { bold: true, numFormat: 'currency', decimals: 2 },
  };

  // Helpful note to the right of the table header
  cells.R2 = {
    raw: 'How this table works',
    style: { bold: true, color: '#065F46', bg: '#ECFDF5' },
  };
  cells.R3 = {
    raw: 'Columns A–K come directly from Queries/Sales Orders.sql running against Data/Shop Metrics.db.',
    style: { wrap: true, color: '#334155', bg: '#F8FAFC' },
  };
  cells.R4 = {
    raw: 'Columns L–P are calculated fields that carry down automatically on refresh. EstTax uses the TaxRate named range.',
    style: { wrap: true, color: '#334155', bg: '#F8FAFC' },
  };

  const salesTable: SheetTable = {
    id: SALES_TABLE_ID,
    name: 'SalesOrders',
    range: {
      minRow: 0,
      maxRow: totalsRowIdx,
      minCol: 0,
      maxCol: headers.length - 1,
    },
    hasHeaders: true,
    showTotalsRow: true,
    bandedRows: true,
    style: 'emerald',
    sqlSource: {
      query: STARTER_SALES_SQL,
      fileName: STARTER_DB_FILE_NAME,
      sourcePath: STARTER_DB_PATH,
      lastRefreshedAt: 'Starter Data',
      tableId: SALES_TABLE_ID,
      tableName: 'SalesOrders',
      sqlFilePath: STARTER_SALES_SQL_PATH,
      sqlFileName: STARTER_SALES_SQL_FILE_NAME,
    },
    calculatedFields: {
      11: { formula: '=H2*I2', baseRow: 1 },
      12: { formula: '=H2*J2', baseRow: 1 },
      13: { formula: '=L2-M2', baseRow: 1 },
      14: { formula: '=IF(L2>0,N2/L2,0)', baseRow: 1 },
      15: { formula: '=L2*TaxRate', baseRow: 1 },
    },
    metrics: [
      {
        id: METRIC_MARGIN_ID,
        name: 'Profit Margin %',
        formula: '([GrossSales] - [TotalCost]) / [GrossSales]',
        numFormat: 'percent',
        errorFallback: '—',
      },
      {
        id: METRIC_UNIT_PROFIT_ID,
        name: 'Profit per Unit',
        formula: '[Profit] / [Qty]',
        numFormat: 'currency',
        errorFallback: '—',
      },
    ],
    columnFormats: {
      1: 'date',
      7: 'integer',
      8: 'currency',
      9: 'currency',
      11: 'currency',
      12: 'currency',
      13: 'currency',
      14: 'percent',
      15: 'currency',
    },
    columnDropdowns: {
      10: DD_ORDER_STATUS_ID,
    },
  };

  const conditionalFormats: ConditionalFormatRule[] = [
    {
      id: 'cf-sales-profit-bars',
      name: 'Profit Data Bars',
      enabled: true,
      range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 13, maxCol: 13 },
      kind: 'data-bar',
      dataBar: {
        color: '#10B981',
        negativeColor: '#EF4444',
        gradient: true,
      },
    },
    {
      id: 'cf-sales-low-margin',
      name: 'Below Target Margin',
      enabled: true,
      range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 14, maxCol: 14 },
      kind: 'compare-cell',
      operator: 'lt',
      refNamedRange: 'TargetMargin',
      style: { bg: '#FEF3C7', color: '#92400E', bold: true },
    },
    {
      id: 'cf-sales-refunded',
      name: 'Highlight Refunded Status',
      enabled: true,
      range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 10, maxCol: 10 },
      kind: 'cell-value',
      operator: 'eq',
      value: 'Refunded',
      style: { bg: '#FEE2E2', color: '#991B1B', bold: true },
    },
  ];

  return {
    id: SALES_SHEET_ID,
    name: 'Sales Data',
    rowCount: 50,
    colCount: 22,
    frozenRows: 1,
    colWidths: {
      0: 96,
      1: 106,
      2: 88,
      3: 82,
      4: 96,
      5: 104,
      6: 162,
      7: 60,
      8: 96,
      9: 96,
      10: 112,
      11: 110,
      12: 106,
      13: 108,
      14: 98,
      15: 98,
      16: 24,
      17: 250,
    },
    rowHeights: { 2: 46, 3: 54 },
    cells,
    tables: [salesTable],
    conditionalFormats,
    comments: {
      O2: {
        id: 'cmt-sales-margin',
        createdAt: '2026-03-27T14:20:00.000Z',
        resolved: false,
        messages: [
          {
            id: 'msg-sales-1',
            author: 'Guide',
            text: 'MarginPct cells highlighted in amber are below the TargetMargin named range (40%) on the Assumptions & Lists tab.',
            createdAt: '2026-03-27T14:20:00.000Z',
          },
        ],
      },
    },
  };
}

function buildAnalysisSheet(): SheetData {
  const pivotRegionCat: SheetPivotTable = {
    id: PIVOT_REGION_CAT_ID,
    name: 'Revenue by Region & Category',
    anchor: { row: 4, col: 0 }, // A5
    source: {
      kind: 'table',
      sheetId: SALES_SHEET_ID,
      tableId: SALES_TABLE_ID,
      tableName: 'SalesOrders',
    },
    rows: ['Region'],
    columns: ['Category'],
    filters: [{ field: 'Status', allowedValues: null }],
    values: [
      {
        id: 'pval-rc-gross',
        field: 'GrossSales',
        agg: 'sum',
        label: 'GrossSales',
        showAs: 'value',
        numFormat: 'currency',
      },
    ],
    showRowTotals: true,
    showColTotals: true,
    sortRows: 'value_desc',
  };

  const pivotSegment: SheetPivotTable = {
    id: PIVOT_SEGMENT_ID,
    name: 'Segment Profitability',
    anchor: { row: 13, col: 0 }, // A14
    source: {
      kind: 'table',
      sheetId: SALES_SHEET_ID,
      tableId: SALES_TABLE_ID,
      tableName: 'SalesOrders',
    },
    rows: ['Segment'],
    columns: [],
    filters: [],
    values: [
      {
        id: 'pval-seg-gross',
        field: 'GrossSales',
        agg: 'sum',
        label: 'Revenue',
        showAs: 'value',
        numFormat: 'currency',
      },
      {
        id: 'pval-seg-profit',
        field: 'Profit',
        agg: 'sum',
        label: 'Profit',
        showAs: 'value',
        numFormat: 'currency',
      },
      {
        id: 'pval-seg-margin',
        metricId: METRIC_MARGIN_ID,
        kind: 'calculated',
        field: 'Profit Margin %',
        label: 'Profit Margin %',
        agg: 'sum',
        showAs: 'value',
        numFormat: 'percent',
        formula: '([GrossSales] - [TotalCost]) / [GrossSales]',
        errorFallback: '—',
      },
    ],
    showRowTotals: true,
    showColTotals: true,
    sortRows: 'value_desc',
  };

  const chartRegionStacked: SheetChart = {
    id: CHART_REGION_ID,
    title: 'Revenue by Region & Category',
    type: 'stacked-bar',
    sourceSheetId: SALES_SHEET_ID,
    range: { minRow: 0, maxRow: 1, minCol: 0, maxCol: 1 },
    firstRowHeader: true,
    dataMode: 'table-aggregate',
    tableAggregate: {
      tableSheetId: SALES_SHEET_ID,
      tableId: SALES_TABLE_ID,
      tableName: 'SalesOrders',
      xAxisField: 'Region',
      seriesField: 'Category',
      values: [
        {
          id: 'cval-rc-sales',
          field: 'GrossSales',
          agg: 'sum',
          label: 'GrossSales',
          showAs: 'value',
          numFormat: 'currency',
        },
      ],
      sortRows: 'value_desc',
    },
    palette: 'emerald',
    showLegend: true,
    showGridlines: true,
    showValues: false,
    yLabel: 'Revenue ($)',
    yAxisMin: 0,
    layout: { x: 660, y: 66, width: 520, height: 295, zIndex: 1 },
  };

  const chartMonthlyCombo: SheetChart = {
    id: CHART_MONTHLY_ID,
    title: 'Monthly Revenue & Profit Trend',
    type: 'combo',
    sourceSheetId: SALES_SHEET_ID,
    range: { minRow: 0, maxRow: 1, minCol: 0, maxCol: 1 },
    firstRowHeader: true,
    dataMode: 'table-aggregate',
    tableAggregate: {
      tableSheetId: SALES_SHEET_ID,
      tableId: SALES_TABLE_ID,
      tableName: 'SalesOrders',
      xAxisField: 'Month',
      values: [
        {
          id: 'cval-mo-sales',
          field: 'GrossSales',
          agg: 'sum',
          label: 'Revenue',
          showAs: 'value',
          numFormat: 'currency',
          renderType: 'column',
          yAxis: 'left',
        },
        {
          id: 'cval-mo-profit',
          field: 'Profit',
          agg: 'sum',
          label: 'Profit',
          showAs: 'value',
          numFormat: 'currency',
          renderType: 'line',
          yAxis: 'left',
        },
      ],
      sortRows: 'asc',
    },
    palette: 'ocean',
    showLegend: true,
    showGridlines: true,
    showValues: false,
    yLabel: 'USD ($)',
    yAxisMin: 0,
    layout: { x: 660, y: 382, width: 520, height: 295, zIndex: 2 },
  };

  const cells: Record<string, CellData> = {
    A1: {
      raw: 'Analysis — Pivot Tables, Charts & Conditional Formatting',
      style: { bold: true, bg: '#0D6E52', color: '#FFFFFF' },
    },
    A2: {
      raw: 'Powered live by the SQL-linked SalesOrders table. Click any pivot cell to customize fields, or edit/resize the floating charts on the right.',
      style: { italic: true, bg: '#ECFDF5', color: '#065F46', wrap: true },
    },
    A4: {
      raw: 'Pivot 1: Revenue by Region & Category (with Status filter)',
      style: { bold: true, color: '#0F172A' },
    },
    A13: {
      raw: 'Pivot 2: Segment Profitability (uses saved Profit Margin % metric)',
      style: { bold: true, color: '#0F172A' },
    },
  };

  // Conditional formatting applied cleanly over the materialized pivot table ranges
  // Pivot 1 starts at A5 (row 4): header row (4), 4 region rows (5..8), Grand Total row (9)
  // Values cols: B..E (1..4)
  // Pivot 2 starts at A14 (row 13): header row (13), 3 segment rows (14..16), Grand Total row (17)
  // Revenue=B (1), Profit=C (2), Margin%=D (3)
  const conditionalFormats: ConditionalFormatRule[] = [
    {
      id: 'cf-analysis-heat',
      name: 'Region × Category Heat Map',
      enabled: true,
      range: { minRow: 5, maxRow: 8, minCol: 1, maxCol: 4 },
      kind: 'color-scale',
      colorScale: {
        preset: 'white-green',
        minColor: '#FFFFFF',
        maxColor: '#34D399',
      },
    },
    {
      id: 'cf-analysis-profit-bar',
      name: 'Segment Profit Bars',
      enabled: true,
      range: { minRow: 14, maxRow: 16, minCol: 2, maxCol: 2 },
      kind: 'data-bar',
      dataBar: {
        color: '#0284C7',
        gradient: true,
      },
    },
    {
      id: 'cf-analysis-margin-high',
      name: 'Strong Margin (≥ 40%)',
      enabled: true,
      range: { minRow: 14, maxRow: 16, minCol: 3, maxCol: 3 },
      kind: 'cell-value',
      operator: 'gte',
      value: '0.4',
      style: { bg: '#D1FAE5', color: '#065F46', bold: true },
    },
  ];

  return {
    id: ANALYSIS_SHEET_ID,
    name: 'Analysis',
    rowCount: 40,
    colCount: 22,
    frozenRows: 0,
    colWidths: { 0: 132, 1: 112, 2: 112, 3: 112, 4: 112, 5: 116 },
    rowHeights: { 0: 34, 1: 36 },
    merges: [
      { minRow: 0, maxRow: 0, minCol: 0, maxCol: 5 },
      { minRow: 1, maxRow: 1, minCol: 0, maxCol: 5 },
    ],
    cells,
    pivots: [pivotRegionCat, pivotSegment],
    charts: [chartRegionStacked, chartMonthlyCombo],
    conditionalFormats,
  };
}

function buildAssumptionsSheet(): SheetData {
  const cells: Record<string, CellData> = {
    A1: {
      raw: 'Assumptions, Named Ranges, Dropdowns & Formula Lab',
      style: { bold: true, bg: '#0D6E52', color: '#FFFFFF' },
    },
    A2: { raw: 'Parameter (Named Range)', style: { bold: true, bg: '#ECFDF5', color: '#065F46', borders: { bottom: '#0D6E52' } } },
    B2: { raw: 'Value', style: { bold: true, align: 'right', bg: '#ECFDF5', color: '#065F46', borders: { bottom: '#0D6E52' } } },
    C2: { raw: 'Where It Is Used', style: { bold: true, bg: '#ECFDF5', color: '#065F46', borders: { bottom: '#0D6E52' } } },

    A3: { raw: 'TaxRate', style: { bold: true, borders: { bottom: '#E2E8F0' } } },
    B3: { raw: '0.0825', style: { numFormat: 'percent', decimals: 2, bg: '#EFF6FF', color: '#1E40AF', bold: true, borders: { bottom: '#E2E8F0' } } },
    C3: { raw: 'Sales Data → EstTax calculated field & Start Here KPI', style: { borders: { bottom: '#E2E8F0' } } },

    A4: { raw: 'RevenueTarget', style: { bold: true, borders: { bottom: '#E2E8F0' } } },
    B4: { raw: '45000', style: { numFormat: 'currency', decimals: 0, bg: '#EFF6FF', color: '#1E40AF', bold: true, borders: { bottom: '#E2E8F0' } } },
    C4: { raw: 'Start Here Goal Progress card', style: { borders: { bottom: '#E2E8F0' } } },

    A5: { raw: 'TargetMargin', style: { bold: true, borders: { bottom: '#E2E8F0' } } },
    B5: { raw: '0.40', style: { numFormat: 'percent', decimals: 1, bg: '#EFF6FF', color: '#1E40AF', bold: true, borders: { bottom: '#E2E8F0' } } },
    C5: { raw: 'Sales Data conditional formatting rule', style: { borders: { bottom: '#E2E8F0' } } },

    A6: { raw: 'CommissionRate', style: { bold: true, borders: { bottom: '#E2E8F0' } } },
    B6: { raw: '0.06', style: { numFormat: 'percent', decimals: 1, bg: '#EFF6FF', color: '#1E40AF', bold: true, borders: { bottom: '#E2E8F0' } } },
    C6: { raw: 'Est. Commission calculation below', style: { borders: { bottom: '#E2E8F0' } } },

    // Regional Targets
    A8: { raw: 'Regional Targets (Named Range: RegionTargets = A10:B13)', style: { bold: true, color: '#0F172A' } },
    A9: { raw: 'Region', style: { bold: true, bg: '#F1F5F9', color: '#334155', borders: { bottom: '#94A3B8' } } },
    B9: { raw: 'Target', style: { bold: true, align: 'right', bg: '#F1F5F9', color: '#334155', borders: { bottom: '#94A3B8' } } },
    C9: { raw: 'Actual Sales', style: { bold: true, align: 'right', bg: '#F1F5F9', color: '#334155', borders: { bottom: '#94A3B8' } } },
    D9: { raw: 'Est. Commission', style: { bold: true, align: 'right', bg: '#F1F5F9', color: '#334155', borders: { bottom: '#94A3B8' } } },
    E9: { raw: 'Status', style: { bold: true, bg: '#F1F5F9', color: '#334155', borders: { bottom: '#94A3B8' } } },

    A10: { raw: 'North' },
    B10: { raw: '12000', style: { numFormat: 'currency', decimals: 0 } },
    C10: { raw: '=SUMIF(SalesOrders[Region],A10,SalesOrders[GrossSales])', style: { numFormat: 'currency', decimals: 0 } },
    D10: { raw: '=C10*CommissionRate', style: { numFormat: 'currency', decimals: 0 } },
    E10: { raw: '=IF(C10>=B10,"On Track","Needs Push")' },

    A11: { raw: 'South' },
    B11: { raw: '11000', style: { numFormat: 'currency', decimals: 0 } },
    C11: { raw: '=SUMIF(SalesOrders[Region],A11,SalesOrders[GrossSales])', style: { numFormat: 'currency', decimals: 0 } },
    D11: { raw: '=C11*CommissionRate', style: { numFormat: 'currency', decimals: 0 } },
    E11: { raw: '=IF(C11>=B11,"On Track","Needs Push")' },

    A12: { raw: 'East' },
    B12: { raw: '13000', style: { numFormat: 'currency', decimals: 0 } },
    C12: { raw: '=SUMIF(SalesOrders[Region],A12,SalesOrders[GrossSales])', style: { numFormat: 'currency', decimals: 0 } },
    D12: { raw: '=C12*CommissionRate', style: { numFormat: 'currency', decimals: 0 } },
    E12: { raw: '=IF(C12>=B12,"On Track","Needs Push")' },

    A13: { raw: 'West' },
    B13: { raw: '12500', style: { numFormat: 'currency', decimals: 0 } },
    C13: { raw: '=SUMIF(SalesOrders[Region],A13,SalesOrders[GrossSales])', style: { numFormat: 'currency', decimals: 0 } },
    D13: { raw: '=C13*CommissionRate', style: { numFormat: 'currency', decimals: 0 } },
    E13: { raw: '=IF(C13>=B13,"On Track","Needs Push")' },

    // Reusable Dropdowns Sandbox
    A16: { raw: 'Reusable Dropdown Sandbox (click arrow in column B)', style: { bold: true, color: '#0F172A' } },
    A17: { raw: 'Order Status' },
    B17: { raw: 'Fulfilled', dropdownId: DD_ORDER_STATUS_ID },
    C17: { raw: 'Shared with Sales Data → Status column' },
    A18: { raw: 'Tour Status' },
    B18: { raw: 'Exploring', dropdownId: DD_TOUR_STATUS_ID },
    C18: { raw: 'Shared with Start Here checklist' },
    A19: { raw: 'Priority' },
    B19: { raw: 'Must Try', dropdownId: DD_PRIORITY_ID },
    C19: { raw: 'Shared with Start Here checklist' },

    // Dynamic Array & Lookup Formula Lab
    G2: { raw: 'Dynamic Arrays & Lookup Lab', style: { bold: true, color: '#0F172A' } },
    G3: { raw: 'Unique Categories (SORT + UNIQUE)', style: { bold: true, bg: '#ECFDF5', color: '#065F46' } },
    H3: { raw: 'Orders', style: { bold: true, align: 'right', bg: '#ECFDF5', color: '#065F46' } },
    G4: { raw: '=SORT(UNIQUE(SalesOrders[Category]))' },
    H4: { raw: '=COUNTIF(SalesOrders[Category],G4)', style: { numFormat: 'integer' } },
    H5: { raw: '=COUNTIF(SalesOrders[Category],G5)', style: { numFormat: 'integer' } },
    H6: { raw: '=COUNTIF(SalesOrders[Category],G6)', style: { numFormat: 'integer' } },
    H7: { raw: '=COUNTIF(SalesOrders[Category],G7)', style: { numFormat: 'integer' } },

    G9: { raw: 'XLOOKUP Example (North target)', style: { bold: true, bg: '#F1F5F9', color: '#334155' } },
    H9: { raw: '=XLOOKUP("North",A10:A13,B10:B13)', style: { numFormat: 'currency', decimals: 0 } },

    G11: { raw: 'FLATTEN nested array literal', style: { bold: true, bg: '#F1F5F9', color: '#334155' } },
    G12: { raw: '=FLATTEN({{"Q1","Q2"};{"Q3","Q4"}})' },
  };

  const conditionalFormats: ConditionalFormatRule[] = [
    {
      id: 'cf-assume-ontrack',
      name: 'Target On Track',
      enabled: true,
      range: { minRow: 9, maxRow: 12, minCol: 4, maxCol: 4 },
      kind: 'cell-value',
      operator: 'eq',
      value: 'On Track',
      style: { bg: '#D1FAE5', color: '#065F46', bold: true },
    },
    {
      id: 'cf-assume-push',
      name: 'Target Needs Push',
      enabled: true,
      range: { minRow: 9, maxRow: 12, minCol: 4, maxCol: 4 },
      kind: 'cell-value',
      operator: 'eq',
      value: 'Needs Push',
      style: { bg: '#FEF3C7', color: '#92400E', bold: true },
    },
  ];

  return {
    id: ASSUMPTIONS_SHEET_ID,
    name: 'Assumptions & Lists',
    rowCount: 32,
    colCount: 14,
    frozenRows: 1,
    colWidths: { 0: 190, 1: 122, 2: 270, 3: 122, 4: 112, 5: 28, 6: 225, 7: 100 },
    rowHeights: { 0: 34 },
    merges: [{ minRow: 0, maxRow: 0, minCol: 0, maxCol: 7 }],
    cells,
    conditionalFormats,
  };
}

function buildDashboardSheet(): SheetData {
  // Insight 1: Canvas layout showcasing all dashboard widget types
  const canvasSlots: (DashboardWidgetRef | null)[] = [
    {
      kind: 'kpi',
      id: 'dw-kpi-revenue',
      kpi: {
        title: 'Total Revenue',
        subtitle: 'All SQL sales orders',
        accent: 'emerald',
        align: 'left',
        metric: {
          sourceKind: 'table',
          sourceSheetId: SALES_SHEET_ID,
          sourceTableId: SALES_TABLE_ID,
          tableColumnIndex: 11,
          range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 11, maxCol: 11 },
          fn: 'sum',
          format: 'currency',
          decimals: 0,
        },
      },
    },
    {
      kind: 'kpi',
      id: 'dw-kpi-profit',
      kpi: {
        title: 'Total Profit',
        subtitle: 'GrossSales − TotalCost',
        accent: 'ocean',
        align: 'left',
        metric: {
          sourceKind: 'table',
          sourceSheetId: SALES_SHEET_ID,
          sourceTableId: SALES_TABLE_ID,
          tableColumnIndex: 13,
          range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 13, maxCol: 13 },
          fn: 'sum',
          format: 'currency',
          decimals: 0,
        },
      },
    },
    {
      kind: 'kpi',
      id: 'dw-kpi-margin',
      kpi: {
        title: 'Profit Margin',
        subtitle: 'Saved table metric',
        accent: 'amber',
        align: 'left',
        metric: {
          sourceKind: 'table',
          sourceSheetId: SALES_SHEET_ID,
          sourceTableId: SALES_TABLE_ID,
          tableValue: {
            id: 'pval-kpi-margin',
            metricId: METRIC_MARGIN_ID,
            kind: 'calculated',
            field: 'Profit Margin %',
            label: 'Profit Margin %',
            agg: 'sum',
            showAs: 'value',
            numFormat: 'percent',
            formula: '([GrossSales] - [TotalCost]) / [GrossSales]',
            errorFallback: '—',
          },
          range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 14, maxCol: 14 },
          fn: 'average',
          format: 'percent',
          decimals: 1,
        },
      },
    },
    {
      kind: 'kpi',
      id: 'dw-kpi-units',
      kpi: {
        title: 'Units Sold',
        subtitle: 'Across 36 orders',
        accent: 'slate',
        align: 'left',
        metric: {
          sourceKind: 'table',
          sourceSheetId: SALES_SHEET_ID,
          sourceTableId: SALES_TABLE_ID,
          tableColumnIndex: 7,
          range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 7, maxCol: 7 },
          fn: 'sum',
          format: 'integer',
          decimals: 0,
        },
      },
    },
    {
      kind: 'inline-chart',
      id: 'dw-canvas-chart',
      sourceSheetId: SALES_SHEET_ID,
      sourceTableId: SALES_TABLE_ID,
      chart: {
        id: 'ichart-canvas-monthly',
        title: 'Monthly Revenue & Profit',
        type: 'combo',
        sourceSheetId: SALES_SHEET_ID,
        range: { minRow: 0, maxRow: 1, minCol: 0, maxCol: 1 },
        firstRowHeader: true,
        dataMode: 'table-aggregate',
        tableAggregate: {
          tableSheetId: SALES_SHEET_ID,
          tableId: SALES_TABLE_ID,
          tableName: 'SalesOrders',
          xAxisField: 'Month',
          values: [
            {
              id: 'cval-dc-rev',
              field: 'GrossSales',
              agg: 'sum',
              label: 'Revenue',
              showAs: 'value',
              numFormat: 'currency',
              renderType: 'column',
              yAxis: 'left',
            },
            {
              id: 'cval-dc-prof',
              field: 'Profit',
              agg: 'sum',
              label: 'Profit',
              showAs: 'value',
              numFormat: 'currency',
              renderType: 'line',
              yAxis: 'left',
            },
          ],
          sortRows: 'asc',
        },
        palette: 'emerald',
        showLegend: true,
        showGridlines: true,
        showValues: false,
        yAxisMin: 0,
      },
    },
    {
      kind: 'text-box',
      id: 'dw-canvas-guide',
      textBox: {
        title: 'Canvas Layout Guide',
        text: 'This Insight page uses the flexible 24-column Canvas layout.\nDrag any card to reposition it, resize from any edge or corner, and filter every KPI, chart, and pivot live using the Region & Status filters above.\nSwitch Insight tabs above to compare Canvas, 2×2 Grid, and Stacked report layouts.',
        format: {
          fontSize: 'sm',
          align: 'left',
          valign: 'top',
        },
        blocks: [
          {
            type: 'h2',
            runs: [{ text: 'Flexible Canvas Report', bold: true }],
          },
          {
            type: 'p',
            runs: [
              { text: 'Arrange KPIs, charts, pivots, cell ranges, and notes freely on a 24-column grid.' },
            ],
          },
          {
            type: 'ul',
            runs: [],
            items: [
              [{ text: 'Try the ', }, { text: 'Region', bold: true }, { text: ' or ' }, { text: 'Status', bold: true }, { text: ' filters at the top to slice every card live.' }],
              [{ text: 'Drag cards or pull corner handles to resize your layout.' }],
              [{ text: 'Switch to ' }, { text: 'Regional Mix', bold: true }, { text: ' or ' }, { text: 'Segment Deep Dive', bold: true }, { text: ' for additional Insight pages.' }],
            ],
          },
        ],
      },
    },
    {
      kind: 'inline-pivot',
      id: 'dw-canvas-pivot',
      pivot: {
        id: 'ipiv-canvas-category',
        name: 'Performance by Category',
        anchor: { row: 0, col: 0 },
        source: {
          kind: 'table',
          sheetId: SALES_SHEET_ID,
          tableId: SALES_TABLE_ID,
          tableName: 'SalesOrders',
        },
        rows: ['Category'],
        columns: [],
        filters: [],
        values: [
          { id: 'pv-dc-rev', field: 'GrossSales', agg: 'sum', label: 'Revenue', showAs: 'value', numFormat: 'currency' },
          { id: 'pv-dc-prof', field: 'Profit', agg: 'sum', label: 'Profit', showAs: 'value', numFormat: 'currency' },
          {
            id: 'pv-dc-marg',
            metricId: METRIC_MARGIN_ID,
            kind: 'calculated',
            field: 'Profit Margin %',
            label: 'Margin %',
            agg: 'sum',
            showAs: 'value',
            numFormat: 'percent',
            formula: '([GrossSales] - [TotalCost]) / [GrossSales]',
            errorFallback: '—',
          },
        ],
        showRowTotals: true,
        showColTotals: true,
        sortRows: 'value_desc',
      },
    },
    {
      kind: 'cell-range',
      id: 'dw-canvas-assumptions',
      cellRange: {
        title: 'Live Assumptions',
        sourceSheetId: ASSUMPTIONS_SHEET_ID,
        range: { minRow: 1, maxRow: 5, minCol: 0, maxCol: 1 },
        showGridHeaders: false,
        showGridlines: true,
        fitWidth: true,
      },
    },
  ];

  const canvasPlacements: Record<string, DashboardCanvasPlacement> = {
    '0': { x: 0, y: 0, w: 6, h: 4, zIndex: 1 },
    '1': { x: 6, y: 0, w: 6, h: 4, zIndex: 2 },
    '2': { x: 12, y: 0, w: 6, h: 4, zIndex: 3 },
    '3': { x: 18, y: 0, w: 6, h: 4, zIndex: 4 },
    '4': { x: 0, y: 4, w: 14, h: 7, zIndex: 5 },
    '5': { x: 14, y: 4, w: 10, h: 7, zIndex: 6 },
    '6': { x: 0, y: 11, w: 14, h: 6, zIndex: 7 },
    '7': { x: 14, y: 11, w: 10, h: 6, zIndex: 8 },
  };

  // Insight 2: 2x2 grid linking directly to the Analysis sheet's charts & pivot
  const regionalSlots: (DashboardWidgetRef | null)[] = [
    { kind: 'chart', sheetId: ANALYSIS_SHEET_ID, chartId: CHART_REGION_ID },
    { kind: 'chart', sheetId: ANALYSIS_SHEET_ID, chartId: CHART_MONTHLY_ID },
    { kind: 'pivot', sheetId: ANALYSIS_SHEET_ID, pivotId: PIVOT_REGION_CAT_ID },
    {
      kind: 'text-box',
      id: 'dw-regional-notes',
      textBox: {
        title: 'Linked Worksheet Widgets',
        text: 'The charts and pivot table on this Insight page link directly to the Analysis tab. Any change you make on Analysis updates automatically here.',
        format: { fontSize: 'base', align: 'left', valign: 'top' },
        blocks: [
          { type: 'h2', runs: [{ text: 'Linked vs. Inline Widgets', bold: true }] },
          {
            type: 'p',
            runs: [
              { text: 'The charts and pivot on this 2×2 page reference the ' },
              { text: 'Analysis', bold: true },
              { text: ' worksheet directly. Edit them on Analysis and they sync here automatically.' },
            ],
          },
          {
            type: 'p',
            runs: [
              { text: 'In contrast, the Overview Canvas page uses self-contained inline cards that live right on the dashboard.' },
            ],
          },
        ],
      },
    },
  ];

  // Insight 3: Stacked 2-horizontal presentation layout
  const segmentSlots: (DashboardWidgetRef | null)[] = [
    {
      kind: 'inline-chart',
      id: 'dw-seg-chart',
      sourceSheetId: SALES_SHEET_ID,
      sourceTableId: SALES_TABLE_ID,
      chart: {
        id: 'ichart-seg-stacked',
        title: 'Revenue by Customer Segment & Category',
        type: 'stacked-bar',
        sourceSheetId: SALES_SHEET_ID,
        range: { minRow: 0, maxRow: 1, minCol: 0, maxCol: 1 },
        firstRowHeader: true,
        dataMode: 'table-aggregate',
        tableAggregate: {
          tableSheetId: SALES_SHEET_ID,
          tableId: SALES_TABLE_ID,
          tableName: 'SalesOrders',
          xAxisField: 'Segment',
          seriesField: 'Category',
          values: [
            {
              id: 'cval-seg-rev',
              field: 'GrossSales',
              agg: 'sum',
              label: 'GrossSales',
              showAs: 'value',
              numFormat: 'currency',
            },
          ],
          sortRows: 'value_desc',
        },
        palette: 'sunset',
        showLegend: true,
        showGridlines: true,
        showValues: false,
        yAxisMin: 0,
      },
    },
    {
      kind: 'inline-pivot',
      id: 'dw-seg-pivot',
      pivot: {
        id: 'ipiv-seg-region',
        name: 'Segment × Region Breakdown',
        anchor: { row: 0, col: 0 },
        source: {
          kind: 'table',
          sheetId: SALES_SHEET_ID,
          tableId: SALES_TABLE_ID,
          tableName: 'SalesOrders',
        },
        rows: ['Segment'],
        columns: ['Region'],
        filters: [],
        values: [
          {
            id: 'pv-sr-rev',
            field: 'GrossSales',
            agg: 'sum',
            label: 'Revenue',
            showAs: 'value',
            numFormat: 'currency',
          },
        ],
        showRowTotals: true,
        showColTotals: true,
        sortRows: 'value_desc',
      },
    },
  ];

  const insights: DashboardInsight[] = [
    {
      id: 'ins-overview-canvas',
      name: 'Overview',
      layout: 'canvas',
      slots: canvasSlots,
      placements: canvasPlacements,
    },
    {
      id: 'ins-regional-2x2',
      name: 'Regional Mix',
      layout: '2x2',
      slots: regionalSlots,
    },
    {
      id: 'ins-segment-stack',
      name: 'Segment Deep Dive',
      layout: '2-horizontal',
      slots: segmentSlots,
    },
  ];

  return {
    id: DASHBOARD_SHEET_ID,
    name: 'Executive Dashboard',
    rowCount: 20,
    colCount: 10,
    frozenRows: 0,
    colWidths: {},
    rowHeights: {},
    cells: {},
    dashboard: {
      layout: 'canvas',
      slots: canvasSlots,
      placements: canvasPlacements,
      insights,
      activeInsightId: 'ins-overview-canvas',
      filters: [
        {
          tableId: SALES_TABLE_ID,
          tableSheetId: SALES_SHEET_ID,
          tableName: 'SalesOrders',
          field: 'Region',
          allowedValues: null,
        },
        {
          tableId: SALES_TABLE_ID,
          tableSheetId: SALES_SHEET_ID,
          tableName: 'SalesOrders',
          field: 'Status',
          allowedValues: null,
        },
      ],
    },
  };
}

function buildSendNewTableSheet(): SheetData {
  const cells: Record<string, CellData> = {
    A1: {
      raw: 'Send to SQLite — Create a New Database Table',
      style: { bold: true, bg: '#0369A1', color: '#FFFFFF', align: 'left' },
    },
    A2: {
      raw: 'Right-click anywhere inside the RegionalCampaigns table below → choose "Send table to SQLite…" → pick Data/Shop Metrics.db → choose "Create new table".',
      style: { italic: true, bg: '#F0F9FF', color: '#075985', wrap: true },
    },

    // Summary strip powered by structured table references
    A4: { raw: 'Campaigns', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    C4: { raw: 'Total Budget', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    E4: { raw: 'Total Leads', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    G4: { raw: 'Conversions', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },
    I4: { raw: 'Avg Conv. Rate', style: { bold: true, bg: '#F8FAFC', color: '#475569', borders: { top: '#CBD5E1', left: '#CBD5E1', right: '#CBD5E1' } } },

    A5: {
      raw: '=COUNTA(RegionalCampaigns[campaign_id])',
      style: { bold: true, numFormat: 'number', decimals: 0, bg: '#F0F9FF', color: '#075985', borders: { bottom: '#0369A1', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    C5: {
      raw: '=SUM(RegionalCampaigns[budget])',
      style: { bold: true, numFormat: 'currency', decimals: 0, bg: '#F0F9FF', color: '#075985', borders: { bottom: '#0369A1', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    E5: {
      raw: '=SUM(RegionalCampaigns[leads])',
      style: { bold: true, numFormat: 'number', decimals: 0, bg: '#F0F9FF', color: '#075985', borders: { bottom: '#0369A1', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    G5: {
      raw: '=SUM(RegionalCampaigns[conversions])',
      style: { bold: true, numFormat: 'number', decimals: 0, bg: '#F0F9FF', color: '#075985', borders: { bottom: '#0369A1', left: '#CBD5E1', right: '#CBD5E1' } },
    },
    I5: {
      raw: '=IF(SUM(RegionalCampaigns[leads])>0,SUM(RegionalCampaigns[conversions])/SUM(RegionalCampaigns[leads]),0)',
      style: { bold: true, numFormat: 'percent', decimals: 1, bg: '#ECFDF5', color: '#065F46', borders: { bottom: '#0D6E52', left: '#CBD5E1', right: '#CBD5E1' } },
    },
  };

  const headers = [
    'campaign_id',
    'campaign_name',
    'region',
    'channel',
    'launch_date',
    'budget',
    'leads',
    'conversions',
    'conversion_rate',
  ];
  headers.forEach((h, c) => {
    cells[cellKey(6, c)] = {
      raw: h,
      style: { bold: true, align: c >= 5 ? 'right' : 'left' },
    };
  });

  const campaigns: Array<[string, string, string, string, string, number, number, number]> = [
    ['CMP-201', 'Winter Dock Upgrade', 'North', 'Email', '2026-01-12', 4200, 148, 22],
    ['CMP-202', 'Spring Retail Push', 'South', 'Search', '2026-01-24', 6500, 230, 34],
    ['CMP-203', 'Clinic Analytics Webinar', 'East', 'Event', '2026-02-05', 5100, 175, 29],
    ['CMP-204', 'West Coast Partner Kit', 'West', 'Partner', '2026-02-14', 7800, 290, 41],
    ['CMP-205', 'SMB Sync Trial Drive', 'North', 'Social', '2026-02-26', 3600, 162, 16],
    ['CMP-206', 'Security Audit Offer', 'East', 'Email', '2026-03-04', 5900, 198, 35],
    ['CMP-207', 'Sunbelt Trade Show', 'South', 'Event', '2026-03-11', 8400, 315, 48],
    ['CMP-208', 'Accessories Bundle Promo', 'West', 'Search', '2026-03-19', 2900, 124, 15],
  ];

  campaigns.forEach((row, i) => {
    const r = 7 + i;
    const excelRow = r + 1;
    cells[cellKey(r, 0)] = { raw: row[0], style: { align: 'left' } };
    cells[cellKey(r, 1)] = { raw: row[1], style: { align: 'left' } };
    cells[cellKey(r, 2)] = { raw: row[2], dropdownId: DD_REGION_ID };
    cells[cellKey(r, 3)] = { raw: row[3], style: { align: 'left' } };
    cells[cellKey(r, 4)] = { raw: row[4], style: { numFormat: 'date' } };
    cells[cellKey(r, 5)] = { raw: String(row[5]), style: { numFormat: 'currency', decimals: 0, align: 'right' } };
    cells[cellKey(r, 6)] = { raw: String(row[6]), style: { numFormat: 'number', decimals: 0, align: 'right' } };
    cells[cellKey(r, 7)] = { raw: String(row[7]), style: { numFormat: 'number', decimals: 0, align: 'right' } };
    cells[cellKey(r, 8)] = {
      raw: `=IF(G${excelRow}>0,H${excelRow}/G${excelRow},0)`,
      style: { numFormat: 'percent', decimals: 1, align: 'right' },
    };
  });

  // Step-by-step walkthrough card
  cells.A17 = { raw: 'Step-by-Step: Send as a New SQLite Table', style: { bold: true, color: '#0F172A' } };
  const steps: Array<[string, string]> = [
    ['Step 1', 'Right-click any cell inside RegionalCampaigns (A7:I15) and choose "Send table to SQLite…".'],
    ['Step 2', 'Under Target Database, select Data/Shop Metrics.db (or create a brand-new .db file) and keep mode on "Create new table".'],
    ['Step 3', 'Review inferred SQLite types (TEXT, REAL, INTEGER). Try marking campaign_id as Primary Key (PK), or uncheck "Use" on conversion_rate if you prefer computing it in SQL queries.'],
    ['Step 4', 'Check the live 5-row preview, then click "Create table & insert". Open Data/Shop Metrics.db in SQLite Explorer to inspect your new table and run queries on it!'],
    ['Tip', 'No structured table required: you can also highlight any plain range of cells and right-click → "Send range to SQLite…".'],
  ];
  steps.forEach(([label, text], idx) => {
    const r = 18 + idx;
    const zebra = idx % 2 === 0 ? '#F8FAFC' : '#FFFFFF';
    cells[`A${r}`] = { raw: label, style: { bold: true, bg: zebra, color: label === 'Tip' ? '#0D6E52' : '#0369A1', borders: { bottom: '#E2E8F0' } } };
    cells[`B${r}`] = { raw: text, style: { bg: zebra, wrap: true, borders: { bottom: '#E2E8F0' } } };
  });

  const table: SheetTable = {
    id: CAMPAIGNS_TABLE_ID,
    name: 'RegionalCampaigns',
    range: { minRow: 6, maxRow: 14, minCol: 0, maxCol: 8 },
    hasHeaders: true,
    showTotalsRow: false,
    bandedRows: true,
    style: 'ocean',
    calculatedFields: {
      8: { formula: '=IF(G8>0,H8/G8,0)', baseRow: 7 },
    },
    columnFormats: {
      4: 'date',
      5: 'currency',
      6: 'number',
      7: 'number',
      8: 'percent',
    },
    columnDropdowns: {
      2: DD_REGION_ID,
    },
  };

  const conditionalFormats: ConditionalFormatRule[] = [
    {
      id: 'cf-campaigns-budget-bar',
      name: 'Campaign Budget Bars',
      kind: 'data-bar',
      range: { minRow: 7, maxRow: 14, minCol: 5, maxCol: 5 },
      enabled: true,
      dataBar: {
        color: '#0284C7',
        gradient: true,
      },
    },
    {
      id: 'cf-campaigns-conv-scale',
      name: 'Conversion Rate Heat Map',
      kind: 'color-scale',
      range: { minRow: 7, maxRow: 14, minCol: 8, maxCol: 8 },
      enabled: true,
      colorScale: {
        preset: 'red-yellow-green',
        minColor: '#FEF3C7',
        midColor: '#FDE68A',
        maxColor: '#34D399',
      },
    },
  ];

  return {
    id: SEND_NEW_TABLE_SHEET_ID,
    name: 'Send New Table',
    rowCount: 30,
    colCount: 12,
    frozenRows: 7,
    colWidths: {
      0: 118,
      1: 215,
      2: 96,
      3: 98,
      4: 112,
      5: 108,
      6: 84,
      7: 104,
      8: 128,
    },
    rowHeights: { 0: 36, 1: 42, 4: 30, 16: 28, 17: 34, 18: 36, 19: 42, 20: 42, 21: 34 },
    merges: [
      { minRow: 0, maxRow: 0, minCol: 0, maxCol: 8 },
      { minRow: 1, maxRow: 1, minCol: 0, maxCol: 8 },
      { minRow: 17, maxRow: 17, minCol: 1, maxCol: 8 },
      { minRow: 18, maxRow: 18, minCol: 1, maxCol: 8 },
      { minRow: 19, maxRow: 19, minCol: 1, maxCol: 8 },
      { minRow: 20, maxRow: 20, minCol: 1, maxCol: 8 },
      { minRow: 21, maxRow: 21, minCol: 1, maxCol: 8 },
    ],
    cells,
    tables: [table],
    conditionalFormats,
    comments: {
      A7: {
        id: 'cmt-send-new-table',
        createdAt: '2026-03-30T10:00:00.000Z',
        resolved: false,
        messages: [
          {
            id: 'msg-send-new-1',
            author: 'Guide',
            text: 'Right-click anywhere inside this RegionalCampaigns table and pick "Send table to SQLite…" → Create new table in Data/Shop Metrics.db!',
            createdAt: '2026-03-30T10:00:00.000Z',
          },
        ],
      },
    },
  };
}

function buildInsertExistingSheet(): SheetData {
  const cells: Record<string, CellData> = {
    A1: {
      raw: 'Send to SQLite — Insert Into an Existing Table',
      style: { bold: true, bg: '#4338CA', color: '#FFFFFF', align: 'left' },
    },
    A2: {
      raw: 'Right-click inside NewCustomers below → "Send table to SQLite…" → Data/Shop Metrics.db → "Insert into existing" → choose "customers". Column headers match 4/4 automatically.',
      style: { italic: true, bg: '#EEF2FF', color: '#3730A3', wrap: true },
    },
    A4: {
      raw: 'New Customers Ready to Insert (Matches "customers" Table)',
      style: { bold: true, color: '#0F172A' },
    },
    F4: {
      raw: 'Pre-Insert Validation Check',
      style: { bold: true, color: '#0F172A' },
    },
  };

  const headers = ['customer_id', 'customer_name', 'region', 'segment'];
  headers.forEach((h, c) => {
    cells[cellKey(5, c)] = {
      raw: h,
      style: { bold: true, align: c === 0 ? 'right' : 'left' },
    };
  });

  // Continues directly after SEED_CUSTOMERS IDs 1–12 and satisfies all SQLite CHECK constraints.
  const newCustomers: Array<[number, string, string, string]> = [
    [13, 'Great Lakes Mobility', 'North', 'Enterprise'],
    [14, 'Redwood Dental Group', 'West', 'SMB'],
    [15, 'Peachtree Outdoors', 'South', 'Consumer'],
    [16, 'Chesapeake Labs', 'East', 'Enterprise'],
    [17, 'Summit Coffee Works', 'West', 'SMB'],
    [18, 'Blue Ridge Crafts', 'South', 'Consumer'],
  ];

  newCustomers.forEach((row, i) => {
    const r = 6 + i;
    cells[cellKey(r, 0)] = { raw: String(row[0]), style: { numFormat: 'number', decimals: 0, align: 'right' } };
    cells[cellKey(r, 1)] = { raw: row[1], style: { align: 'left' } };
    cells[cellKey(r, 2)] = { raw: row[2], dropdownId: DD_REGION_ID };
    cells[cellKey(r, 3)] = { raw: row[3], dropdownId: DD_SEGMENT_ID };
  });

  // Live pre-insert validation summary matching Data/Shop Metrics.db `customers` constraints
  cells.F6 = { raw: 'Check', style: { bold: true, bg: '#F1F5F9', color: '#334155', borders: { bottom: '#CBD5E1' } } };
  cells.G6 = { raw: 'Status', style: { bold: true, bg: '#F1F5F9', color: '#334155', align: 'center', borders: { bottom: '#CBD5E1' } } };
  cells.H6 = { raw: 'Rule / Expected', style: { bold: true, bg: '#F1F5F9', color: '#334155', borders: { bottom: '#CBD5E1' } } };

  const validationRows: Array<[string, string, string, boolean]> = [
    ['Rows ready', '=COUNTA(NewCustomers[customer_name])', '6 new records', false],
    ['Distinct regions', '=COUNTA(UNIQUE(NewCustomers[region]))', '1 to 4 regions', false],
    ['IDs > seed max (12)', '=IF(MIN(NewCustomers[customer_id])>12,"Pass","Conflict")', 'Avoids PK collision', true],
    ['region CHECK rule', '=IF(COUNTIFS(NewCustomers[region],"<>North",NewCustomers[region],"<>South",NewCustomers[region],"<>East",NewCustomers[region],"<>West")=0,"Pass","Invalid")', 'North/South/East/West', true],
    ['segment CHECK rule', '=IF(COUNTIFS(NewCustomers[segment],"<>Enterprise",NewCustomers[segment],"<>SMB",NewCustomers[segment],"<>Consumer")=0,"Pass","Invalid")', 'Enterprise/SMB/Consumer', true],
  ];
  validationRows.forEach(([label, formula, note, isStatus], idx) => {
    const r = 7 + idx;
    const zebra = idx % 2 === 1 ? '#F8FAFC' : '#FFFFFF';
    cells[`F${r}`] = { raw: label, style: { bg: zebra, borders: { bottom: '#E2E8F0' } } };
    cells[`G${r}`] = {
      raw: formula,
      style: {
        bold: true,
        bg: zebra,
        align: isStatus ? 'center' : 'right',
        ...(isStatus ? {} : { numFormat: 'number', decimals: 0 }),
        borders: { bottom: '#E2E8F0' },
      },
    };
    cells[`H${r}`] = { raw: note, style: { bg: zebra, color: '#64748B', borders: { bottom: '#E2E8F0' } } };
  });

  // Step-by-step walkthrough card
  cells.A14 = { raw: 'Step-by-Step: Insert Into an Existing SQLite Table', style: { bold: true, color: '#0F172A' } };
  const steps: Array<[string, string]> = [
    ['Step 1', 'Right-click any cell inside NewCustomers (A6:D12) and choose "Send table to SQLite…".'],
    ['Step 2', 'Select Data/Shop Metrics.db, switch mode to "Insert into existing", and choose the "customers" table.'],
    ['Step 3', 'Confirm all 4 columns auto-matched (customer_id, customer_name, region, segment). Optional: change customer_id to "(skip / default)" to let SQLite auto-assign IDs.'],
    ['Step 4', 'Click "Insert 6 rows", then click "Open in SQLite Explorer" to verify customers now has 18 rows (IDs 1–18).'],
    ['Bonus', 'Try editing a region or segment dropdown above first—every option matches the database CHECK constraints so inserts stay clean.'],
  ];
  steps.forEach(([label, text], idx) => {
    const r = 15 + idx;
    const zebra = idx % 2 === 0 ? '#F8FAFC' : '#FFFFFF';
    cells[`A${r}`] = { raw: label, style: { bold: true, bg: zebra, color: label === 'Bonus' ? '#0D6E52' : '#4338CA', borders: { bottom: '#E2E8F0' } } };
    cells[`B${r}`] = { raw: text, style: { bg: zebra, wrap: true, borders: { bottom: '#E2E8F0' } } };
  });

  const table: SheetTable = {
    id: NEW_CUSTOMERS_TABLE_ID,
    name: 'NewCustomers',
    range: { minRow: 5, maxRow: 11, minCol: 0, maxCol: 3 },
    hasHeaders: true,
    showTotalsRow: false,
    bandedRows: true,
    style: 'indigo',
    columnFormats: {
      0: 'number',
    },
    columnDropdowns: {
      2: DD_REGION_ID,
      3: DD_SEGMENT_ID,
    },
  };

  const conditionalFormats: ConditionalFormatRule[] = [
    {
      id: 'cf-new-cust-pass',
      name: 'Validation Passed',
      kind: 'cell-value',
      range: { minRow: 8, maxRow: 10, minCol: 6, maxCol: 6 },
      enabled: true,
      operator: 'eq',
      value: 'Pass',
      style: { bg: '#DCFCE7', color: '#166534', bold: true },
    },
    {
      id: 'cf-new-cust-fail',
      name: 'Validation Needs Attention',
      kind: 'cell-value',
      range: { minRow: 8, maxRow: 10, minCol: 6, maxCol: 6 },
      enabled: true,
      operator: 'neq',
      value: 'Pass',
      style: { bg: '#FEE2E2', color: '#991B1B', bold: true },
    },
  ];

  return {
    id: INSERT_EXISTING_SHEET_ID,
    name: 'Insert Into Existing',
    rowCount: 28,
    colCount: 11,
    frozenRows: 6,
    colWidths: {
      0: 118,
      1: 215,
      2: 104,
      3: 116,
      4: 34,
      5: 162,
      6: 96,
      7: 185,
    },
    rowHeights: { 0: 36, 1: 42, 14: 32, 15: 38, 16: 40, 17: 34, 18: 34 },
    merges: [
      { minRow: 0, maxRow: 0, minCol: 0, maxCol: 7 },
      { minRow: 1, maxRow: 1, minCol: 0, maxCol: 7 },
      { minRow: 3, maxRow: 3, minCol: 0, maxCol: 3 },
      { minRow: 3, maxRow: 3, minCol: 5, maxCol: 7 },
      { minRow: 14, maxRow: 14, minCol: 1, maxCol: 7 },
      { minRow: 15, maxRow: 15, minCol: 1, maxCol: 7 },
      { minRow: 16, maxRow: 16, minCol: 1, maxCol: 7 },
      { minRow: 17, maxRow: 17, minCol: 1, maxCol: 7 },
      { minRow: 18, maxRow: 18, minCol: 1, maxCol: 7 },
    ],
    cells,
    tables: [table],
    conditionalFormats,
    comments: {
      A6: {
        id: 'cmt-insert-existing',
        createdAt: '2026-03-30T10:05:00.000Z',
        resolved: false,
        messages: [
          {
            id: 'msg-insert-existing-1',
            author: 'Guide',
            text: 'Existing seed customers in Data/Shop Metrics.db use IDs 1–12. Map customer_id directly (13–18) or leave it set to (skip / default) to auto-assign IDs.',
            createdAt: '2026-03-30T10:05:00.000Z',
          },
        ],
      },
    },
  };
}

/**
 * Builds the full interactive tutorial workbook with all major FolioSheets features,
 * including pre-materialized pivot table cells and bounds via `syncAllPivotsInWorkbook`.
 */
export function createStarterTutorialWorkbook(): WorkbookData {
  const dropdowns: CellDropdown[] = [
    {
      id: DD_ORDER_STATUS_ID,
      name: 'Order Status',
      options: [
        { id: 'opt-ord-fulfilled', label: 'Fulfilled', color: 'emerald' },
        { id: 'opt-ord-shipped', label: 'Shipped', color: 'sky' },
        { id: 'opt-ord-processing', label: 'Processing', color: 'amber' },
        { id: 'opt-ord-refunded', label: 'Refunded', color: 'rose' },
      ],
    },
    {
      id: DD_TOUR_STATUS_ID,
      name: 'Tour Status',
      options: [
        { id: 'opt-tour-not-started', label: 'Not Started', color: 'slate' },
        { id: 'opt-tour-exploring', label: 'Exploring', color: 'sky' },
        { id: 'opt-tour-completed', label: 'Completed', color: 'emerald' },
      ],
    },
    {
      id: DD_PRIORITY_ID,
      name: 'Priority',
      options: [
        { id: 'opt-pri-must', label: 'Must Try', color: 'rose' },
        { id: 'opt-pri-core', label: 'Core', color: 'amber' },
        { id: 'opt-pri-bonus', label: 'Bonus', color: 'violet' },
      ],
    },
    {
      id: DD_REGION_ID,
      name: 'Region',
      options: [
        { id: 'opt-reg-north', label: 'North', color: 'sky' },
        { id: 'opt-reg-south', label: 'South', color: 'amber' },
        { id: 'opt-reg-east', label: 'East', color: 'emerald' },
        { id: 'opt-reg-west', label: 'West', color: 'violet' },
      ],
    },
    {
      id: DD_SEGMENT_ID,
      name: 'Segment',
      options: [
        { id: 'opt-seg-ent', label: 'Enterprise', color: 'indigo' },
        { id: 'opt-seg-smb', label: 'SMB', color: 'teal' },
        { id: 'opt-seg-con', label: 'Consumer', color: 'slate' },
      ],
    },
  ];

  const namedRanges: NamedRange[] = [
    {
      id: 'nr-tax-rate',
      name: 'TaxRate',
      sheetId: ASSUMPTIONS_SHEET_ID,
      range: { minRow: 2, maxRow: 2, minCol: 1, maxCol: 1 },
      comment: 'Estimated sales tax rate applied inside SalesOrders[EstTax].',
    },
    {
      id: 'nr-rev-target',
      name: 'RevenueTarget',
      sheetId: ASSUMPTIONS_SHEET_ID,
      range: { minRow: 3, maxRow: 3, minCol: 1, maxCol: 1 },
      comment: 'Six-month gross revenue target tracked on Start Here.',
    },
    {
      id: 'nr-target-margin',
      name: 'TargetMargin',
      sheetId: ASSUMPTIONS_SHEET_ID,
      range: { minRow: 4, maxRow: 4, minCol: 1, maxCol: 1 },
      comment: 'Minimum healthy margin threshold used in conditional formatting.',
    },
    {
      id: 'nr-comm-rate',
      name: 'CommissionRate',
      sheetId: ASSUMPTIONS_SHEET_ID,
      range: { minRow: 5, maxRow: 5, minCol: 1, maxCol: 1 },
      comment: 'Commission rate applied to regional actual sales.',
    },
    {
      id: 'nr-region-targets',
      name: 'RegionTargets',
      sheetId: ASSUMPTIONS_SHEET_ID,
      range: { minRow: 9, maxRow: 12, minCol: 0, maxCol: 1 },
      comment: 'Lookup table of target sales by region.',
    },
    {
      id: 'nr-order-gross',
      name: 'OrderGrossSales',
      sheetId: SALES_SHEET_ID,
      range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 11, maxCol: 11 },
      comment: 'All GrossSales calculated values in the SalesOrders table.',
    },
    {
      id: 'nr-order-profit',
      name: 'OrderProfit',
      sheetId: SALES_SHEET_ID,
      range: { minRow: 1, maxRow: SEED_ORDERS.length, minCol: 13, maxCol: 13 },
      comment: 'All Profit calculated values in the SalesOrders table.',
    },
  ];

  // Ensure unused imports don't linger (colIndexToLetter helper reserved for future dynamic builders)
  void colIndexToLetter;

  const baseWorkbook: WorkbookData = {
    format: 'ledgergrid',
    version: 1,
    activeSheetId: START_SHEET_ID,
    updatedAt: new Date().toISOString(),
    dropdowns,
    namedRanges,
    sheets: [
      buildStartHereSheet(),
      buildSalesDataSheet(),
      buildAnalysisSheet(),
      buildAssumptionsSheet(),
      buildDashboardSheet(),
      buildSendNewTableSheet(),
      buildInsertExistingSheet(),
    ],
  };

  return syncAllPivotsInWorkbook(baseWorkbook);
}

/** Backwards-compatible alias for the default starter workbook factory. */
export function createSampleBudgetWorkbook(): WorkbookData {
  return createStarterTutorialWorkbook();
}
