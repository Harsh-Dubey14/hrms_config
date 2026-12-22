const assert = require("node:assert/strict");
const Excel = require("exceljs");
let moduleValue;
global.sap = { ui: { define: (_, factory) => { moduleValue = factory(Excel); } } };
require("./webapp/ext/ExcelWorkbook");
const workbook = moduleValue;
require("./webapp/ext/ExcelImport");
const importer = moduleValue;
const text = (key) => key;

async function testUpload() {
    const book = new Excel.Workbook();
    await book.xlsx.load(await workbook.createTemplate());
    const sheet = book.getWorksheet("Configurations");
    const example = book.getWorksheet("Example");
    const read = () => workbook.read({ name: "test.xlsx", arrayBuffer: () => book.xlsx.writeBuffer() }, text);
    await assert.rejects(read(), /excelEmpty/);
    for (const index of [2, 3]) {
        sheet.addRow(example.getRow(index).values);
    }
    for (const date of ["21.12.2026", "12/21/2026", "Dec 21, 2026", "21-Dec-2026", "2026-12-21", "03/04/2026", "31/02/2026"]) {
        sheet.addRow([...Array(8).fill(null), date, "9999-12-31", "A"]);
    }
    sheet.addRow([...Array(8).fill(null), "2026-12-21", "9999-12-31"]);
    const { rows, errors } = await read();
    assert.deepEqual(errors.map(e => e.row), [10, 11]);
    assert.equal(rows.length, 3);
    assert.equal(rows[0].data.IsActiveEntity, false);
    assert.deepEqual(rows[0].data._hrms_child.map(c => c.IsActiveEntity), [false, false]);
    assert.deepEqual(rows[1].data, { IsActiveEntity: false, ValidFrom: "2026-12-21", ValidTo: "9999-12-31", Status: "A" });
    assert.equal(rows[2].data.ValidFrom, "2026-04-03");

    global.document = { baseURI: "https://example.test/" };
    const model = {
        getServiceUrl: () => "/sap/test/",
        getMetaModel: () => ({ requestObject: async () => ({
            PreparationAction: "Prepare", ActivationAction: "Activate", DiscardAction: "Discard"
        }) })
    };
    const calls = [];
    let reject = false;
    global.fetch = async (url, options) => {
        if (!options.method) {
            return new Response(null, { headers: { "X-CSRF-Token": "test" } });
        }
        calls.push(url.pathname.split("/").pop());
        if (url.pathname.endsWith("Activate")) {
            return reject ? Response.json({ error: { message: "Invalid" } }, { status: 400 }) :
                Response.json({ IsActiveEntity: true });
        }
        if (url.pathname.endsWith("CONFIG")) {
            assert.deepEqual(JSON.parse(options.body), rows[0].data);
            return Response.json({ ConfigID: "12345678-1234-1234-1234-123456789abc", IsActiveEntity: false });
        }
        return new Response(null, { status: 204 });
    };
    const run = () => importer.importRows(model, [rows[0]], () => {}, text);
    assert.equal((await run()).saved, 1);
    assert.deepEqual(calls, ["ZC_TBHRMS_CONFIG", "Prepare", "Activate"]);
    reject = true;
    assert.equal((await run()).errors[0].message, "Invalid");
    assert.equal(calls.at(-1), "Discard");
    console.log("Excel upload checks passed");
}
testUpload();

