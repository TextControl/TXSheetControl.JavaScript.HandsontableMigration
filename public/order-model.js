export const STATUSES = ['Open', 'In progress', 'Completed'];
export const HEADERS = ['Order ID', 'Product', 'Quantity', 'Unit price', 'Status', 'Due date', 'Approved', 'Amount'];
const DAY = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);

export function dateToSerial(iso) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) throw new Error('Use an ISO date in yyyy-mm-dd format.');
    const time = Date.parse(iso + 'T00:00:00Z');
    if (!Number.isFinite(time) || new Date(time).toISOString().slice(0, 10) !== iso)
        throw new Error('Supply a valid calendar date.');
    return (time - EPOCH) / DAY;
}

export function serialToDate(value) {
    if (!Number.isFinite(value)) throw new Error('Expected a numeric Excel date.');
    return new Date(EPOCH + Math.round(value) * DAY).toISOString().slice(0, 10);
}

export function configureValidation(sheet, lastRow) {
    sheet.validation.set(`C4:C${lastRow}`, {
        type: 'whole', operator: 'between', formula1: '1', formula2: '500',
        allowBlank: false, errorStyle: 'stop', showErrorMessage: true,
        errorTitle: 'Invalid quantity', errorMessage: 'Enter a whole number from 1 to 500.'
    });
    sheet.validation.set(`D4:D${lastRow}`, {
        type: 'decimal', operator: 'between', formula1: '0', formula2: '10000',
        allowBlank: false, errorStyle: 'stop', showErrorMessage: true,
        errorMessage: 'Enter a price between 0 and 10000.'
    });
    sheet.validation.set(`E4:E${lastRow}`, {
        type: 'list', values: STATUSES, allowBlank: false, showDropdown: true,
        errorStyle: 'stop', showErrorMessage: true, errorMessage: 'Choose a listed status.'
    });
}

export async function createOrderWorkbook(book, orders) {
    if (!orders.length) throw new Error('The sample requires at least one order.');
    const sheet = book.sheets.at(0);
    sheet.rename('Orders');
    const lastRow = orders.length + 3;
    book.batch(() => {
        sheet.range('A1:H1').merge();
        sheet.cell('A1').setText('ORDER ENTRY');
        sheet.range('A2:H2').merge();
        sheet.cell('A2').setText('Edit quantities, prices, status, due dates, and approval.');
        sheet.range('A3:H3').setValues([HEADERS]);
        sheet.range(`A4:G${lastRow}`).setValues(orders.map(order => [
            order.id, order.product, order.quantity, order.unitPrice,
            order.status, dateToSerial(order.dueDate), order.approved
        ]));
        for (let row = 4; row <= lastRow; row++) {
            sheet.cell(`H${row}`).setFormula(`=ROUND(C${row}*D${row},2)`);
            sheet.cell(`G${row}`).setCellType({ type: 'comboBox', items: [{text:'Yes',value:true},{text:'No',value:false}], allowCustomValue:false });
        }
        sheet.cell(`G${lastRow+2}`).setText('All orders');
        sheet.cell(`H${lastRow+2}`).setFormula(`=SUM(H4:H${lastRow})`);
        sheet.tables.add('OrdersTable', `A3:H${lastRow}`, {
            hasHeaderRow: true, showRowStripes: true, hasFilterButtons: true
        });
        sheet.range('A1:H1').format({ fillColor: '#60358b', textColor: '#ffffff', fontSize: 18, bold: true });
        sheet.range('A2:H2').format({ textColor: '#746980', fontSize: 10 });
        sheet.range('A3:H3').format({ fillColor: '#ede5f5', textColor: '#4f2c70', bold: true });
        sheet.range(`C4:G${lastRow}`).format({ fillColor: '#f0faf7', locked: false });
        sheet.range(`D4:D${lastRow}`).format({ numberFormatCode: '$#,##0.00' });
        sheet.range(`F4:F${lastRow}`).format({ numberFormatCode: 'yyyy-mm-dd' });
        sheet.range(`H4:H${lastRow+2}`).format({ numberFormatCode: '$#,##0.00' });
        sheet.range(`G${lastRow+2}:H${lastRow+2}`).format({ fillColor: '#ede5f5', textColor: '#542977', bold: true });
        [110, 200, 80, 110, 130, 130, 95, 120].forEach((width, column) => sheet.columns.at(column).setWidth({ pixels: width }));
        sheet.viewport.freeze({ rows: 3, columns: 2 });
        configureValidation(sheet, lastRow);
    }, 'app:load-orders');
    await book.calculation.recalculateAsync();
    return { sheet, lastRow, count: orders.length };
}

export function readOrders(book, count) {
    const rows = book.sheets.find('Orders').range(`A4:G${count+3}`).values;
    return rows.map(([id, product, quantity, unitPrice, status, dueDate, approved]) => ({
        id, product, quantity, unitPrice, status, dueDate: serialToDate(dueDate), approved
    }));
}

export function findOrderRow(book, count, id) {
    const index = readOrders(book, count).findIndex(order => order.id === id);
    if (index < 0) throw new Error('Order not found: ' + id);
    return index + 4;
}

export async function updateOrder(book, count, id, patch) {
    const sheet = book.sheets.find('Orders');
    const row = findOrderRow(book, count, id);
    book.batch(() => {
        if (patch.quantity !== undefined) sheet.cell(`C${row}`).setValue(patch.quantity);
        if (patch.status !== undefined) sheet.cell(`E${row}`).setValue(patch.status);
        if (patch.approved !== undefined) sheet.cell(`G${row}`).setValue(patch.approved);
    }, 'app:update-order');
    await book.calculation.recalculateAsync();
}

export function sortOrders(book, count) {
    if (book.activeSheetId !== book.sheets.find('Orders').id) throw new Error('Select the Orders worksheet before sorting.');
    book.sortRange(`A3:H${count+3}`, { hasHeaders: true, keys: [{ column: 'H', order: 'descending' }] });
}

export function filterOpenOrders(book, count) {
    if (book.activeSheetId !== book.sheets.find('Orders').id) throw new Error('Select the Orders worksheet before filtering.');
    book.setAutoFilter({ range: `A3:H${count+3}`, criteria: [{ column: 4, type: 'values', values: ['Open'] }] });
}

export function protectOrderInputs(book) {
    const sheet = book.sheets.find('Orders');
    sheet.protection.protect({ allowSelectLockedCells: true, allowSelectUnlockedCells: true, allowSort: false, allowFilter: true });
}
