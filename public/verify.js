import { createOrderWorkbook, readOrders, updateOrder, sortOrders, filterOpenOrders, protectOrderInputs } from './order-model.js';

export async function verifyMigration(api, orders) {
    const { Workbook, StreamType } = api;
    const book = new Workbook({ rows:40, columns:10 });
    const { sheet, lastRow, count } = await createOrderWorkbook(book, orders);
    const checks = [];
    function check(name, passed) {
        if (!passed) throw new Error('Verification failed: ' + name);
        checks.push(name);
    }
    const total = () => sheet.cell(`H${lastRow+2}`).value;
    check('Typed JSON mapping and ISO dates', JSON.stringify(readOrders(book,count)) === JSON.stringify(orders));
    check('Initial SUM and ROUND results', total() === 5080);
    await updateOrder(book,count,'ORD-1001',{quantity:16,status:'In progress'});
    check('Programmatic updates recalculate dependent totals', total() === 5278);
    book.history.undo();
    await book.calculation.recalculateAsync();
    check('One undo restores the batched update', total() === 5080);
    book.history.redo();
    await book.calculation.recalculateAsync();
    check('Redo restores the batched update', total() === 5278);
    sortOrders(book,count);
    await book.calculation.recalculateAsync();
    check('Sort moves complete records and adjusts formulas', readOrders(book,count)[0].id === 'ORD-1002' && total() === 5278);
    await updateOrder(book,count,'ORD-1001',{quantity:12,status:'Open'});
    check('ID-based update works after sorting', total() === 5080);
    filterOpenOrders(book,count);
    check('AutoFilter criteria retain all source records', book.getAutoFilter().criteria[0].values[0] === 'Open' && readOrders(book,count).length === 6 && total() === 5080);
    book.clearFilters();
    let validationRejected = false;
    try { sheet.cell('C4').setValue(0); } catch (error) { validationRejected = error.code === 'VALIDATION_FAILED'; }
    check('Invalid quantity rejected atomically', validationRejected && sheet.cell('C4').value === 5);
    protectOrderInputs(book);
    filterOpenOrders(book,count);
    check('Protected sheet permits its configured filter action', book.getAutoFilter().criteria[0].values[0] === 'Open');
    book.clearFilters();
    let protectedRejected = false;
    try { sheet.cell('H4').setFormula('=0'); } catch (error) { protectedRejected = error.code === 'SHEET_PROTECTED'; }
    check('Protected formula cannot be overwritten', protectedRejected && sheet.cell('H4').formula !== '=0');
    await updateOrder(book,count,'ORD-1001',{quantity:13});
    check('Unlocked inputs remain editable under protection', total() === 5129.5);
    await sheet.protection.unprotect();
    await updateOrder(book,count,'ORD-1001',{quantity:12});
    const native = await book.save(StreamType.InternalWorkbookFormat);
    const reopened = new Workbook();
    await reopened.load(native,StreamType.InternalWorkbookFormat);
    await reopened.calculation.recalculateAsync();
    check('Native round trip retains values, rules, table, and cell-type settings',
        readOrders(reopened,count).length === 6 && reopened.sheets.find('Orders').validation.list().length === 3 &&
        reopened.sheets.find('Orders').tables.get('OrdersTable').range === 'A3:H9' &&
        reopened.sheets.find('Orders').cell('G4').cellType.type === 'comboBox' &&
        reopened.sheets.find('Orders').cell('H11').value === 5080);
    const xlsx = await book.save(StreamType.SpreadsheetML);
    const imported = new Workbook();
    const diagnostics = await imported.load(xlsx,StreamType.SpreadsheetML);
    await imported.calculation.recalculateAsync({force:true});
    check('XLSX round trip retains IDs, dates, formulas, and validation rules',
        JSON.stringify(readOrders(imported,count)) === JSON.stringify(readOrders(book,count)) &&
        imported.sheets.find('Orders').cell('H11').value === 5080 &&
        imported.sheets.find('Orders').validation.list().length === 3);
    const catalog = api.FORMULA_FUNCTIONS;
    const functions = catalog.map(item => item.name);
    check('Formula catalogue contains the functions used by the sample', ['SUM','ROUND','IF','COUNTIF'].every(name => functions.includes(name)));
    const audit = {version:api.version,exports:Object.keys(api).sort(),functions:catalog};
    return {report:{passed:true,version:api.version,checks,initialTotal:5080,updatedTotal:5278,functionCount:functions.length,xlsxWarnings:diagnostics.warnings,headlessBrowser:true},audit,native,xlsx,records:readOrders(book,count)};
}
