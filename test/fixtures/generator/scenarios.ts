import { amount, CITIES, CUSTOMERS, pick, REGIONS, seededRandom } from './data';
import { normaliseCell, Styles, type CellInput, type RowInput, type SheetSpec, type WorkbookSpec } from './workbook';

/**
 * Catalogue of three-way merge scenarios. Each scenario gives the workbook at the merge base,
 * on the current branch (ours, index stage 2) and on the incoming branch (theirs, stage 3).
 * A missing version means the file does not exist on that side.
 */
export interface ScenarioVersions {
  readonly base?: WorkbookSpec;
  readonly current?: WorkbookSpec;
  readonly incoming?: WorkbookSpec;
}

export interface Scenario {
  readonly id: string;
  readonly fileName: string;
  readonly description: string;
  /** Included in the generated sample repository. */
  readonly inSampleRepo: boolean;
  build(): ScenarioVersions;
}

/** The index stages git creates for a conflicted scenario. */
export function expectedStages(versions: ScenarioVersions): number[] {
  return [versions.base, versions.current, versions.incoming].flatMap((v, i) => (v === undefined ? [] : [i + 1]));
}

const sheet = (name: string, sheetId: number, rows: readonly RowInput[], extra: Partial<SheetSpec> = {}): SheetSpec => ({
  name,
  sheetId,
  rows,
  freezeHeader: true,
  ...extra,
});

const workbook = (...sheets: SheetSpec[]): WorkbookSpec => ({ sheets });

function replaceRow(rows: readonly RowInput[], index: number, update: (row: CellInput[]) => void): RowInput[] {
  return rows.map((row, i) => {
    if (i !== index) {
      return row;
    }
    const copy = [...row];
    update(copy);
    return copy;
  });
}

// ---------------------------------------------------------------------------------------------
// Orders: the acceptance scenario. Values match docs/mockup so the UI can be compared directly.
// ---------------------------------------------------------------------------------------------

export const ORDERS_HEADER = ['Order ID', 'Customer', 'Amount'] as const;

function orderRows(first: number, count: number, seed: number, pinned: Record<number, [string, number]> = {}): RowInput[] {
  const random = seededRandom(seed);
  const rows: RowInput[] = [];
  for (let n = first; n < first + count; n++) {
    const fixed = pinned[n];
    const customer = fixed?.[0] ?? pick(random, CUSTOMERS);
    const value = fixed?.[1] ?? amount(random);
    rows.push([`ORD-${n}`, customer, { v: value, s: Styles.integer }]);
  }
  return rows;
}

export const baseOrders = (): RowInput[] => [[...ORDERS_HEADER], ...orderRows(1001, 100, 1, { 1100: ['Asha Traders', 4200] })];
export const currentOrderAdditions = (): RowInput[] =>
  orderRows(3101, 20, 3, { 3101: ['Blue Peak', 7300], 3102: ['Zen Labs', 2450], 3111: ['Orbit Co', 560] });
export const incomingOrderAdditions = (): RowInput[] => orderRows(2101, 10, 2, { 2101: ['Nova Retail', 1850], 2102: ['Kite Foods', 990] });

const ordersWidths = [14, 22, 12];

const acceptance: Scenario = {
  id: 'acceptance-append',
  fileName: 'orders-append.xlsx',
  description: 'Base has 100 orders; current appends 20 rows (120) and incoming appends 10 different rows (110). One conflict hunk.',
  inSampleRepo: true,
  build: () => {
    const base = baseOrders();
    return {
      base: workbook(sheet('Orders', 1, base, { columnWidths: ordersWidths })),
      current: workbook(sheet('Orders', 1, [...base, ...currentOrderAdditions()], { columnWidths: ordersWidths })),
      incoming: workbook(sheet('Orders', 1, [...base, ...incomingOrderAdditions()], { columnWidths: ordersWidths })),
    };
  },
};

// ---------------------------------------------------------------------------------------------
// Sales report: three sheets conflicting at once (Orders 1, Customers 2, Summary 1).
// ---------------------------------------------------------------------------------------------

function customerRows(): RowInput[] {
  const random = seededRandom(7);
  const rows: RowInput[] = [['Customer ID', 'Name', 'City', 'Credit Limit']];
  for (let i = 1; i <= 30; i++) {
    rows.push([`CUST-${String(i).padStart(3, '0')}`, CUSTOMERS[(i - 1) % CUSTOMERS.length] as string, pick(random, CITIES), { v: 5000 + Math.floor(random() * 20) * 500, s: Styles.integer }]);
  }
  return rows;
}

function summaryRows(orderRowsInclHeader: readonly RowInput[], lastRow: number, owner: string): RowInput[] {
  const total = orderRowsInclHeader.slice(1).reduce((sum, row) => {
    const cell = row[2];
    return sum + (typeof cell === 'object' && cell !== null && typeof cell.v === 'number' ? cell.v : 0);
  }, 0);
  return [
    ['Metric', 'Value'],
    ['Order count', { f: `COUNTA(Orders!A2:A${lastRow})`, v: orderRowsInclHeader.length - 1 }],
    ['Total amount', { f: `SUM(Orders!C2:C${lastRow})`, v: total, s: Styles.integer }],
    ['Currency', 'USD'],
    ['Report owner', owner],
  ];
}

const salesReport: Scenario = {
  id: 'three-sheets',
  fileName: 'sales-report.xlsx',
  description:
    'Conflicts on three sheets. Orders: both append. Customers: same cell edited on both sides, a row deleted by current but edited by incoming, and one one-sided edit per side (unresolved by default; auto-merged only with sheetWeave.autoMergeOneSided). Summary: both change the count and total formulas; incoming changes the owner only.',
  inSampleRepo: true,
  build: () => {
    const orders = baseOrders();
    const currentOrders = [...orders, ...currentOrderAdditions()];
    const incomingOrders = [...orders, ...incomingOrderAdditions()];
    const customers = customerRows();
    // Row 5 = CUST-005, row 12 = CUST-012, row 20 = CUST-020, row 25 = CUST-025 (header is row 0).
    let currentCustomers = replaceRow(customers, 5, (r) => (r[3] = { v: 15000, s: Styles.integer }));
    currentCustomers = replaceRow(currentCustomers, 25, (r) => (r[3] = { v: 9000, s: Styles.integer }));
    currentCustomers = currentCustomers.filter((_, i) => i !== 12);
    let incomingCustomers = replaceRow(customers, 5, (r) => (r[3] = { v: 20000, s: Styles.integer }));
    incomingCustomers = replaceRow(incomingCustomers, 12, (r) => (r[2] = 'Nairobi'));
    incomingCustomers = replaceRow(incomingCustomers, 20, (r) => (r[1] = 'Vertex Labs Ltd'));
    const customerWidths = [14, 22, 14, 14];
    return {
      base: workbook(
        sheet('Orders', 1, orders, { columnWidths: ordersWidths }),
        sheet('Customers', 2, customers, { columnWidths: customerWidths }),
        sheet('Summary', 3, summaryRows(orders, 101, 'Finance'), { columnWidths: [16, 14] }),
      ),
      current: workbook(
        sheet('Orders', 1, currentOrders, { columnWidths: ordersWidths }),
        sheet('Customers', 2, currentCustomers, { columnWidths: customerWidths }),
        sheet('Summary', 3, summaryRows(currentOrders, 121, 'Finance'), { columnWidths: [16, 14] }),
      ),
      incoming: workbook(
        sheet('Orders', 1, incomingOrders, { columnWidths: ordersWidths }),
        sheet('Customers', 2, incomingCustomers, { columnWidths: customerWidths }),
        sheet('Summary', 3, summaryRows(incomingOrders, 111, 'Finance APAC'), { columnWidths: [16, 14] }),
      ),
    };
  },
};

// ---------------------------------------------------------------------------------------------
// Several hunks on one sheet (acceptance scenario 2 and its variants). Data row n is sheet row
// index n because the header is row index 0.
// ---------------------------------------------------------------------------------------------

export const LEDGER_HEADER = ['Entry', 'Account', 'Qty', 'Amount'] as const;
const ledgerAccounts = ['Travel', 'Office', 'Software', 'Hardware', 'Training'] as const;

function ledgerRow(id: string, random: () => number): RowInput {
  return [id, pick(random, ledgerAccounts), 1 + Math.floor(random() * 50), { v: amount(random), s: Styles.integer }];
}

export function ledgerRows(): RowInput[] {
  const random = seededRandom(51);
  const rows: RowInput[] = [[...LEDGER_HEADER]];
  for (let n = 1; n <= 100; n++) {
    rows.push(ledgerRow(`LED-${String(n).padStart(4, '0')}`, random));
  }
  return rows;
}

/** Incoming-style edit: adds 100 to Qty. */
const editQty = (row: CellInput[]): void => {
  row[2] = Number(row[2]) + 100;
};
/** Current-style edit: adds 5 to Amount. */
const editAmount = (row: CellInput[]): void => {
  const cell = row[3];
  row[3] = { v: (typeof cell === 'object' && cell !== null ? Number(cell.v) : 0) + 5, s: Styles.integer };
};

function editDataRows(rows: readonly RowInput[], ranges: readonly (readonly [number, number])[], update: (row: CellInput[]) => void): RowInput[] {
  let out = [...rows];
  for (const [from, to] of ranges) {
    for (let n = from; n <= to; n++) {
      out = replaceRow(out, n, update);
    }
  }
  return out;
}

function insertAfterDataRow(rows: readonly RowInput[], after: number, count: number, prefix: string, seed: number): RowInput[] {
  const random = seededRandom(seed);
  const added = Array.from({ length: count }, (_, i) => ledgerRow(`${prefix}-${String(i + 1).padStart(2, '0')}`, random));
  return [...rows.slice(0, after + 1), ...added, ...rows.slice(after + 1)];
}

const ledgerWidths = [12, 14, 8, 12];

const multiHunk: Scenario = {
  id: 'multi-hunk',
  fileName: 'multi-hunk.xlsx',
  description: 'Ledger with 100 rows. Incoming edits Qty in data rows 10–20 and 50–70; current edits Amount in data rows 30–40 and 80–95. Four independent hunks.',
  inSampleRepo: true,
  build: () => {
    const base = ledgerRows();
    return {
      base: workbook(sheet('Ledger', 1, base, { columnWidths: ledgerWidths })),
      current: workbook(sheet('Ledger', 1, editDataRows(base, [[30, 40], [80, 95]], editAmount), { columnWidths: ledgerWidths })),
      incoming: workbook(sheet('Ledger', 1, editDataRows(base, [[10, 20], [50, 70]], editQty), { columnWidths: ledgerWidths })),
    };
  },
};

const multiHunkOverlap: Scenario = {
  id: 'multi-hunk-overlap',
  fileName: 'multi-hunk-overlap.xlsx',
  description: 'Incoming edits Qty in data rows 10–20 and current edits Amount in data rows 15–25: one both-modified hunk over base rows 10–25.',
  inSampleRepo: true,
  build: () => {
    const base = ledgerRows();
    return {
      base: workbook(sheet('Ledger', 1, base, { columnWidths: ledgerWidths })),
      current: workbook(sheet('Ledger', 1, editDataRows(base, [[15, 25]], editAmount), { columnWidths: ledgerWidths })),
      incoming: workbook(sheet('Ledger', 1, editDataRows(base, [[10, 20]], editQty), { columnWidths: ledgerWidths })),
    };
  },
};

const multiHunkInsert: Scenario = {
  id: 'multi-hunk-insert',
  fileName: 'multi-hunk-insert.xlsx',
  description: 'Incoming inserts 5 rows after data row 20 and current inserts 3 rows after data row 60: two hunks with different row numbers on each side.',
  inSampleRepo: true,
  build: () => {
    const base = ledgerRows();
    return {
      base: workbook(sheet('Ledger', 1, base, { columnWidths: ledgerWidths })),
      current: workbook(sheet('Ledger', 1, insertAfterDataRow(base, 60, 3, 'CUR', 53), { columnWidths: ledgerWidths })),
      incoming: workbook(sheet('Ledger', 1, insertAfterDataRow(base, 20, 5, 'INC', 52), { columnWidths: ledgerWidths })),
    };
  },
};

// ---------------------------------------------------------------------------------------------
// Layout shift: rows inserted inside ranges that formulas, formats, notes and charts refer to.
// ---------------------------------------------------------------------------------------------

function taskWorkbook(data: readonly RowInput[], extendedStyles: boolean): WorkbookSpec {
  const n = data.length;
  const hours = data.reduce((sum, row) => sum + Number(normaliseCell(row[2])?.v ?? 0), 0);
  const last = n + 1;
  const owners = ['Ira', 'Ben', 'Mei', 'Omar'];
  const noteRow = data.findIndex((row) => row[0] === 'Task 14') + 2;
  const linkRow = data.findIndex((row) => row[0] === 'Task 09') + 2;
  return {
    sheets: [
      sheet(
        'Tasks',
        1,
        [
          ['Task', 'Owner', 'Hours'],
          ...data,
          ['Total', null, { f: `SUM(C2:C${last})`, v: hours }],
          ['Reviewed by finance', null, null],
        ],
        {
          columnWidths: [14, 10, 8],
          mergeCells: [`A${last + 2}:C${last + 2}`],
          conditionalFormatting: [{ sqref: `C2:C${last}`, greaterThan: 30 }],
          listValidations: [{ sqref: `B2:B${last}`, values: owners }],
          notes: [{ ref: `B${noteRow}`, author: 'Ira', text: 'Check with finance' }],
          hyperlinks: [{ ref: `A${linkRow}`, target: 'https://example.com/spec' }],
          // Excel moves the chart with its cells: rows inserted above its bottom edge stretch it.
          chart: { title: 'Hours by task', from: { row: 0, col: 5 }, to: { row: 15 + (n - 20), col: 12 }, firstRow: 1, lastRow: n, categoryCol: 0, valueCol: 2, seriesNameRow: 0 },
        },
      ),
    ],
    definedNames: [{ name: 'TaskHours', ref: `Tasks!$C$2:$C$${last}` }],
    extendedStyles,
  };
}

function taskRows(): RowInput[] {
  const random = seededRandom(61);
  return Array.from({ length: 20 }, (_, i): RowInput => [`Task ${String(i + 1).padStart(2, '0')}`, pick(random, ['Ira', 'Ben', 'Mei', 'Omar']), 5 + Math.floor(random() * 40)]);
}

const layoutShift: Scenario = {
  id: 'layout-shift',
  fileName: 'layout-shift.xlsx',
  description:
    'Incoming inserts 3 rows (in a new highlight style) inside the range used by a SUM total, conditional format, validation, chart, defined name, merged cells, a note and a hyperlink; current edits one row. The merge must move all of them.',
  inSampleRepo: true,
  build: () => {
    const base = taskRows();
    const current = base.map((row, i) => (i === 11 ? [row[0] ?? null, row[1] ?? null, Number(row[2]) + 1] : row));
    const inserted: RowInput[] = ['Task 05a', 'Task 05b', 'Task 05c'].map((task, i) => [task, 'Lena', { v: 10 + i, s: Styles.highlight }]);
    const incoming = [...base.slice(0, 5), ...inserted, ...base.slice(5)];
    return { base: taskWorkbook(base, false), current: taskWorkbook(current, false), incoming: taskWorkbook(incoming, true) };
  },
};

// ---------------------------------------------------------------------------------------------
// Focused edge cases
// ---------------------------------------------------------------------------------------------

const sameCell: Scenario = {
  id: 'same-cell',
  fileName: 'same-cell.xlsx',
  description: 'Budget!D5 (Marketing, Q3) is 45000 in base, 52000 in current and 48000 in incoming.',
  inSampleRepo: true,
  build: () => {
    const departments = ['Sales', 'Support', 'Engineering', 'Marketing', 'Finance', 'Legal', 'Facilities', 'People'];
    const random = seededRandom(11);
    const rows: RowInput[] = [['Department', 'Q1', 'Q2', 'Q3', 'Q4']];
    for (const d of departments) {
      rows.push([d, ...[0, 1, 2, 3].map(() => ({ v: 20000 + Math.floor(random() * 60) * 500, s: Styles.integer }))]);
    }
    const base = replaceRow(rows, 4, (r) => (r[3] = { v: 45000, s: Styles.integer }));
    return {
      base: workbook(sheet('Budget', 1, base)),
      current: workbook(sheet('Budget', 1, replaceRow(base, 4, (r) => (r[3] = { v: 52000, s: Styles.integer })))),
      incoming: workbook(sheet('Budget', 1, replaceRow(base, 4, (r) => (r[3] = { v: 48000, s: Styles.integer })))),
    };
  },
};

const deleteVsEdit: Scenario = {
  id: 'delete-vs-edit',
  fileName: 'delete-vs-edit.xlsx',
  description: 'Current deletes SKU-0007 while incoming edits its Qty; incoming deletes SKU-0011 while current edits its Location.',
  inSampleRepo: true,
  build: () => {
    const random = seededRandom(13);
    const items = ['Bolt', 'Nut', 'Washer', 'Hinge', 'Bracket', 'Spring', 'Clamp', 'Rivet'];
    const rows: RowInput[] = [['SKU', 'Item', 'Qty', 'Location']];
    for (let i = 1; i <= 15; i++) {
      rows.push([`SKU-${String(i).padStart(4, '0')}`, pick(random, items), Math.floor(random() * 500), `Aisle ${1 + Math.floor(random() * 9)}`]);
    }
    const current = replaceRow(rows, 11, (r) => (r[3] = 'Aisle 12')).filter((_, i) => i !== 7);
    const incoming = replaceRow(rows, 7, (r) => (r[2] = 999)).filter((_, i) => i !== 11);
    return {
      base: workbook(sheet('Inventory', 1, rows)),
      current: workbook(sheet('Inventory', 1, current)),
      incoming: workbook(sheet('Inventory', 1, incoming)),
    };
  },
};

const renamedSheet: Scenario = {
  id: 'renamed-sheet',
  fileName: 'renamed-sheet.xlsx',
  description:
    'Sheet-level changes. Current renames Q3 to "Q3 Final" while incoming edits and appends rows in Q3 (matched by sheet ID). Both rename Notes differently. Current deletes Archive while incoming edits it. Incoming adds Q4.',
  inSampleRepo: true,
  build: () => {
    const q3: RowInput[] = [
      ['Week', 'Revenue'],
      ['W27', 1200],
      ['W28', 1350],
      ['W29', 1100],
    ];
    const notes: RowInput[] = [['Note'], ['Figures are provisional']];
    const archive: RowInput[] = [['Year', 'Revenue'], ['2024', 51000], ['2025', 56000]];
    const q4: RowInput[] = [['Week', 'Revenue'], ['W40', 1500]];
    const q3Incoming = [...replaceRow(q3, 2, (r) => (r[1] = 1400)), ['W30', 1250]];
    return {
      base: workbook(sheet('Q3', 1, q3), sheet('Notes', 2, notes), sheet('Archive', 3, archive)),
      current: workbook(sheet('Q3 Final', 1, q3), sheet('Comments', 2, notes)),
      incoming: workbook(
        sheet('Q3', 1, q3Incoming),
        sheet('Remarks', 2, notes),
        sheet('Archive', 3, replaceRow(archive, 2, (r) => (r[1] = 57000))),
        sheet('Q4', 4, q4),
      ),
    };
  },
};

const insertedColumn: Scenario = {
  id: 'inserted-column',
  fileName: 'inserted-column.xlsx',
  description: 'Incoming inserts a Department column between Name and Salary; current edits a salary and appends a row. Columns match by header.',
  inSampleRepo: true,
  build: () => {
    const names = ['Ira', 'Ben', 'Mei', 'Omar', 'Lena', 'Tomas', 'Priya', 'Jon', 'Sara', 'Kofi'];
    const departments = ['Sales', 'Ops', 'IT', 'HR', 'Sales', 'IT', 'Ops', 'HR', 'IT', 'Sales'];
    const rows: RowInput[] = [['ID', 'Name', 'Salary']];
    names.forEach((n, i) => rows.push([i + 1, n, { v: 40000 + i * 2500, s: Styles.integer }]));
    const current = [...replaceRow(rows, 4, (r) => (r[2] = { v: 61000, s: Styles.integer })), [11, 'Ana', { v: 45000, s: Styles.integer }]];
    const incoming = rows.map((row, i) => (i === 0 ? ['ID', 'Name', 'Department', 'Salary'] : [row[0] ?? null, row[1] ?? null, departments[i - 1] ?? null, row[2] ?? null]));
    return {
      base: workbook(sheet('Staff', 1, rows)),
      current: workbook(sheet('Staff', 1, current)),
      incoming: workbook(sheet('Staff', 1, incoming)),
    };
  },
};

const duplicateRows: Scenario = {
  id: 'duplicate-rows',
  fileName: 'duplicate-rows.xlsx',
  description: 'Identical rows appear several times. Current appends another copy; incoming deletes the second of an adjacent identical pair and edits another row. All other copies must survive.',
  inSampleRepo: true,
  build: () => {
    const login: RowInput = ['2026-01-05', 'Login', 1];
    const rows: RowInput[] = [
      ['Date', 'Event', 'Count'],
      login,
      login,
      ['2026-01-05', 'Upload', 3],
      ['2026-01-06', 'Logout', 1],
      login,
      ['2026-01-07', 'Upload', 2],
    ];
    const current = [...rows, login];
    const incoming = replaceRow(rows, 3, (r) => (r[2] = 4)).filter((_, i) => i !== 2);
    return {
      base: workbook(sheet('Log', 1, rows)),
      current: workbook(sheet('Log', 1, current)),
      incoming: workbook(sheet('Log', 1, incoming)),
    };
  },
};

const addAdd: Scenario = {
  id: 'add-add',
  fileName: 'added-both.xlsx',
  description: 'No merge base: both branches add the file with the same header and different rows (one row identical).',
  inSampleRepo: true,
  build: () => ({
    current: workbook(sheet('Plan', 1, [['Task', 'Owner', 'Due'], ['Kick-off', 'Ira', '2026-02-01'], ['Budget', 'Ben', '2026-02-10'], ['Hiring', 'Mei', '2026-03-01']])),
    incoming: workbook(sheet('Plan', 1, [['Task', 'Owner', 'Due'], ['Kick-off', 'Ira', '2026-02-01'], ['Vendors', 'Omar', '2026-02-15'], ['Launch', 'Lena', '2026-04-01'], ['Review', 'Jon', '2026-04-15']])),
  }),
};

const modifyDelete: Scenario = {
  id: 'modify-delete',
  fileName: 'modify-delete.xlsx',
  description: 'Current edits two rows; incoming deletes the whole file.',
  inSampleRepo: true,
  build: () => {
    const rows: RowInput[] = [['Name', 'Email', 'Phone']];
    ['Ira', 'Ben', 'Mei', 'Omar', 'Lena', 'Tomas', 'Priya', 'Jon', 'Sara', 'Kofi'].forEach((n, i) =>
      rows.push([n, `${n.toLowerCase()}@example.com`, `+1-555-01${String(i).padStart(2, '0')}`]),
    );
    const current = replaceRow(replaceRow(rows, 2, (r) => (r[2] = '+1-555-0999')), 6, (r) => (r[1] = 'tomas@example.org'));
    return {
      base: workbook(sheet('Contacts', 1, rows)),
      current: workbook(sheet('Contacts', 1, current)),
    };
  },
};

// ---------------------------------------------------------------------------------------------
// Rich workbook: chart, pivot table, macros, styles, table, conditional formatting,
// data validation, merged cells, defined names, filters, shared formulas and calcChain.
// ---------------------------------------------------------------------------------------------

function richOrders(appended: RowInput[], edits: Record<number, number> = {}): RowInput[] {
  const random = seededRandom(21);
  const rows: RowInput[] = [['Order ID', 'Customer', 'Region', 'Amount', 'Tax']];
  for (let i = 1; i <= 100; i++) {
    // Always draw, so an edit does not shift the random sequence for later rows.
    const generated = amount(random);
    const value = edits[i] ?? generated;
    const customer = pick(random, CUSTOMERS);
    const region = pick(random, REGIONS);
    const tax: CellInput =
      i === 1
        ? { f: 'ROUND(D2*0.2,2)', shared: { si: 0, ref: 'E2:E101' }, v: Math.round(value * 20) / 100, s: Styles.decimal }
        : { shared: { si: 0 }, v: Math.round(value * 20) / 100, s: Styles.decimal };
    rows.push([`ORD-${1000 + i}`, customer, region, { v: value, s: Styles.integer }, tax]);
  }
  return [...rows, ...appended];
}

function richAppended(first: number, count: number, seed: number, startRow: number): RowInput[] {
  const random = seededRandom(seed);
  const rows: RowInput[] = [];
  for (let i = 0; i < count; i++) {
    const value = amount(random);
    const excelRow = startRow + i + 1;
    rows.push([
      `ORD-${first + i}`,
      pick(random, CUSTOMERS),
      pick(random, REGIONS),
      { v: value, s: Styles.integer },
      { f: `ROUND(D${excelRow}*0.2,2)`, v: Math.round(value * 20) / 100, s: Styles.decimal },
    ]);
  }
  return rows;
}

function richWorkbook(orders: RowInput[]): WorkbookSpec {
  const customers: RowInput[] = [['Customer ID', 'Name', 'City', 'Segment']];
  CUSTOMERS.forEach((name, i) => customers.push([`CUST-${String(i + 1).padStart(3, '0')}`, name, CITIES[i % CITIES.length] as string, i % 3 === 0 ? 'Enterprise' : 'SMB']));
  const regionTotal = (region: string): number =>
    orders.slice(1).reduce((sum, row) => {
      const amountCell = row[3];
      return row[2] === region && typeof amountCell === 'object' && amountCell !== null && typeof amountCell.v === 'number' ? sum + amountCell.v : sum;
    }, 0);
  const summary: RowInput[] = [
    [{ v: 'Sales Summary', s: Styles.title }, { v: null, s: Styles.title }, { v: null, s: Styles.title }, { v: null, s: Styles.title }],
    [],
    [{ v: 'Region', s: Styles.header }, { v: 'Total', s: Styles.header }],
    ...REGIONS.map((region, i): RowInput => [region, { f: `SUMIF(Orders!C:C,A${i + 4},Orders!D:D)`, v: regionTotal(region), s: Styles.integer }]),
    [],
    [{ v: 'Grand total', s: Styles.header }, { f: 'SUM(B4:B7)', v: REGIONS.reduce((s, r) => s + regionTotal(r), 0), s: Styles.integer }],
  ];
  return {
    sheets: [
      sheet('Orders', 1, orders, {
        codeName: 'Sheet1',
        columnWidths: [12, 20, 10, 12, 10],
        autoFilter: 'A1:E101',
        conditionalFormatting: [{ sqref: 'D2:D101', greaterThan: 8000 }],
        listValidations: [{ sqref: 'C2:C101', values: REGIONS }],
      }),
      sheet('Customers', 2, customers, { codeName: 'Sheet2', columnWidths: [14, 20, 10, 12], table: { name: 'CustomersTable', ref: 'A1:D21' } }),
      sheet('Summary', 3, summary, {
        codeName: 'Sheet3',
        freezeHeader: false,
        styleHeader: false,
        columnWidths: [14, 12],
        mergeCells: ['A1:D1'],
        chart: { title: 'Sales by region', from: { row: 2, col: 3 }, to: { row: 18, col: 10 }, firstRow: 3, lastRow: 6, categoryCol: 0, valueCol: 1, seriesNameRow: 2 },
      }),
      sheet('Pivot', 4, [['Orders by region (pivot table)']], {
        codeName: 'Sheet4',
        freezeHeader: false,
        styleHeader: false,
        columnWidths: [14, 16],
        pivot: { name: 'RegionPivot', sourceSheet: 'Orders', sourceLastRow: 100, sourceLastCol: 4, rowField: 2, dataField: 3, at: { row: 2, col: 0 } },
      }),
    ],
    definedNames: [
      { name: '_xlnm._FilterDatabase', ref: 'Orders!$A$1:$E$101', localSheetId: 0, hidden: true },
      { name: 'OrderAmounts', ref: 'Orders!$D$2:$D$101' },
    ],
    vbaModules: [
      {
        name: 'Module1',
        type: 'procedural',
        code: [
          'Option Explicit',
          '',
          "' Fixture macro. SheetWeave never runs macros; this only has to survive a merge.",
          'Public Function OrderCount() As Long',
          '    OrderCount = Application.WorksheetFunction.CountA(ThisWorkbook.Worksheets("Orders").Range("A:A")) - 1',
          'End Function',
        ],
      },
    ],
    calcChain: true,
  };
}

const richFeatures: Scenario = {
  id: 'rich-features',
  fileName: 'rich-features.xlsm',
  description:
    'Macro-enabled workbook with a chart, pivot table, VBA module, styles, table, conditional formatting, data validation, merged cells, defined names, autofilter, shared formula and calcChain. Both sides append orders; incoming also edits ORD-1005.',
  inSampleRepo: true,
  build: () => ({
    base: richWorkbook(richOrders([])),
    current: richWorkbook(richOrders(richAppended(3001, 5, 31, 101))),
    incoming: richWorkbook(richOrders(richAppended(2001, 3, 32, 101), { 5: 9990 })),
  }),
};

// ---------------------------------------------------------------------------------------------
// Performance: 50,000 rows per sheet.
// ---------------------------------------------------------------------------------------------

export const LARGE_ROW_COUNT = 50_000;

function largeRows(count: number, seed: number, firstId: number): RowInput[] {
  const random = seededRandom(seed);
  const rows: RowInput[] = [];
  for (let i = 0; i < count; i++) {
    rows.push([firstId + i, pick(random, CUSTOMERS), pick(random, REGIONS), 1 + Math.floor(random() * 99), amount(random) / 100, i % 7 === 0]);
  }
  return rows;
}

const large: Scenario = {
  id: 'large-50k',
  fileName: 'large-50k.xlsx',
  description: '50,000 data rows. Current edits every 1,000th row and appends 500; incoming edits every 1,500th row, deletes 10 rows and appends 300.',
  inSampleRepo: false,
  build: () => {
    const header: RowInput = ['ID', 'Customer', 'Region', 'Units', 'Price', 'Priority'];
    const data = largeRows(LARGE_ROW_COUNT, 41, 1);
    const current = data.map((row, i) => (i % 1000 === 999 ? [row[0] ?? null, row[1] ?? null, row[2] ?? null, 0, row[4] ?? null, row[5] ?? null] : row));
    const incoming = data
      .map((row, i) => (i % 1500 === 1499 ? [row[0] ?? null, row[1] ?? null, row[2] ?? null, row[3] ?? null, 1, row[5] ?? null] : row))
      .filter((_, i) => i % 5000 !== 2500);
    return {
      base: workbook(sheet('Data', 1, [header, ...data])),
      current: workbook(sheet('Data', 1, [header, ...current, ...largeRows(500, 42, 100_001)])),
      incoming: workbook(sheet('Data', 1, [header, ...incoming, ...largeRows(300, 43, 200_001)])),
    };
  },
};

export const SCENARIOS: readonly Scenario[] = [
  acceptance,
  salesReport,
  multiHunk,
  multiHunkOverlap,
  multiHunkInsert,
  layoutShift,
  sameCell,
  deleteVsEdit,
  renamedSheet,
  insertedColumn,
  duplicateRows,
  addAdd,
  modifyDelete,
  richFeatures,
  large,
];

export function scenarioById(id: string): Scenario {
  const scenario = SCENARIOS.find((s) => s.id === id);
  if (scenario === undefined) {
    throw new Error(`Unknown scenario ${id}`);
  }
  return scenario;
}
