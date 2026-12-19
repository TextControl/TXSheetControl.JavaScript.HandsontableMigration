import { createOrderWorkbook, readOrders, sortOrders, filterOpenOrders, protectOrderInputs } from './order-model.js';
import { verifyMigration } from './verify.js';

const api = TXTextControl.TXSheetControl;
const { Workbook, Spreadsheet, StreamType } = api;
const element = id => document.getElementById(id);
const money = new Intl.NumberFormat('en-US', {style:'currency',currency:'USD'});
let editor, model, unsubscribe, uncalculated, offValidation, settings, revision = 0;
const message = text => { element('status').textContent = text; };

function render() {
    element('total').textContent = money.format(editor.workbook.sheets.find('Orders').cell(`H${model.lastRow+2}`).value);
}

async function capture(name, bytes) {
    if (!settings.capture) return;
    const response = await fetch('/results/'+name,{method:'POST',body:bytes});
    if (!response.ok) throw new Error('Could not capture local validation output.');
}

function download(bytes, name, type) {
    const url = URL.createObjectURL(new Blob([bytes],{type}));
    const link = document.createElement('a'); link.href = url; link.download = name; link.click();
    setTimeout(() => URL.revokeObjectURL(url),5000);
}

async function start() {
    const [license, orders, config] = await Promise.all([
        fetch('/license').then(response => response.text()),
        fetch('/api/orders').then(response => response.json()),
        fetch('/config').then(response => response.json())
    ]);
    settings = config;
    const book = new Workbook({ rows:40, columns:10 });
    model = await createOrderWorkbook(book, orders);
    editor = new Spreadsheet(element('sheet'), {
        license:license.trim(), workbook:book, locale:'en-US', currency:'USD', rowHeight:28,
        fontCatalogURL:'/sheet/fonts/catalog.json', fontBaseURL:'/sheet/fonts/', ribbon:{layout:'compact'}
    });
    await editor.ready;
    editor.ui.selectRange(model.sheet.range('C4'));
    render();
    element('save-state').textContent = 'Saved records loaded';
    unsubscribe = editor.workbook.events.on('changed',change => {
        if (change.source !== 'recalculate') { revision++; element('save-state').textContent = 'Unsaved changes'; }
        render();
    });
    uncalculated = editor.workbook.events.on('calculationCompleted',render);
    for (const id of ['sort','filter','clear-filter','protect','save','xlsx','verify']) element(id).disabled = false;
    for (const [id, action] of [
        ['sort', () => { sortOrders(editor.workbook,model.count); message('Orders sorted by amount. Save uses each order ID.'); }],
        ['filter', () => { filterOpenOrders(editor.workbook,model.count); message('Showing open orders. All six records remain in the workbook.'); }],
        ['clear-filter', () => { editor.workbook.clearFilters(); message('Showing all orders.'); }]
    ]) element(id).addEventListener('click',() => { try { editor.ui.selectSheet(editor.workbook.sheets.find('Orders')); action(); } catch(error) { message(error.message); } });

    element('protect').addEventListener('click',async () => {
        try {
            const sheet = editor.workbook.sheets.find('Orders');
            if (sheet.protection.isProtected) await sheet.protection.unprotect();
            else protectOrderInputs(editor.workbook);
            const protectedNow = sheet.protection.isProtected;
            element('sort').disabled = protectedNow;
            element('protect').textContent = protectedNow ? 'Remove sheet protection' : 'Protect calculated cells';
            message(protectedNow ? 'Only the green input cells can be edited. Order IDs and formulas are protected.' : 'Sheet protection removed.');
        } catch(error) { message(error.message); }
    });

    element('save').addEventListener('click',async () => {
        element('save').disabled = true;
        try {
            const savingRevision = revision;
            const records = readOrders(editor.workbook,model.count);
            const response = await fetch('/api/orders',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(records)});
            const result = await response.json();
            if (!response.ok) throw new Error(result.error || 'Could not save orders.');
            element('save-state').textContent = revision === savingRevision ? 'Saved' : 'New unsaved changes';
            await capture('orders.json',JSON.stringify(records,null,2));
            message(`Saved ${result.saved} records. Reload the page to reopen them.`);
        } catch(error) { element('save-state').textContent = 'Save failed'; message(error.message); }
        finally { element('save').disabled = false; }
    });

    element('xlsx').addEventListener('click',async () => {
        try {
            const bytes = await editor.save(StreamType.SpreadsheetML);
            await capture('orders.xlsx',bytes);
            download(bytes,'orders.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
            message('Excel workbook downloaded.');
        } catch(error) { message(error.message); }
    });

    element('verify').addEventListener('click',async () => {
        element('verify').disabled = true;
        try {
            const fixture = await fetch('/orders.json').then(response => response.json());
            const result = await verifyMigration(api,fixture);
            element('verification').textContent = JSON.stringify(result.report,null,2);
            for (const [name,bytes] of [['verification.json',JSON.stringify(result.report,null,2)],['api-inventory.json',JSON.stringify(result.audit,null,2)],['orders.xlsx',result.xlsx],['orders.txwb',result.native]]) await capture(name,bytes);
            message(`Passed ${result.report.checks.length} migration checks, including a headless browser workbook.`);
        } catch(error) { element('verification').textContent = error.message; message(error.message); }
        finally { element('verify').disabled = false; }
    });
    offValidation = editor.workbook.events.on('validationFailed',() => message('The input does not match the worksheet validation rule.'));
    window.addEventListener('pagehide',() => { unsubscribe(); uncalculated(); offValidation(); editor.destroy(); },{once:true});
    message('Ready. Amounts are calculated by the workbook; Save records writes application data.');
}

start().catch(error => message(error.message));
