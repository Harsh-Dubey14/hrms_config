sap.ui.define(["exceljs"], function (ExcelJS) {
    "use strict";

    const sheetName = "Configurations";
    const maxRows = 500;
    const maxFileSize = 2 * 1024 * 1024;
    const fields = {
        CompanyCode: 4,
        Plant: 4,
        Designation: 40,
        Category: 40,
        MpCount: "decimal6",
        HrmsCosting: "decimal",
        Currency: 5,
        CostType: 40,
        ValidFrom: "date",
        ValidTo: "date",
        Status: 1,
        Building: "text",
        Floor: 20,
        Workcenter: 40
    };

    async function createTemplate() {
        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet(sheetName, { views: [{ state: "frozen", ySplit: 1 }] });
        sheet.columns = Object.entries(fields).map(([header, type]) => ({
            header,
            width: Math.max(16, header.length + 3),
            style: { numFmt: type === "date" ? "yyyy-mm-dd" : typeof type === "number" || type === "text" ? "@" : "General" }
        }));
        sheet.getRow(1).font = { bold: true };
        return workbook.xlsx.writeBuffer();
    }

    function parseDate(input, text) {
        const date = new Date(input + "T00:00:00.000Z");
        if (/^\d{4}-\d{2}-\d{2}$/.test(input) && !input.startsWith("0000") &&
            Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === input) {
            return input;
        }
        throw new Error(text("excelDate"));
    }

    function parseDecimal(input, fixedScale, text) {
        const match = /^([+-]?)(\d+)(?:\.(\d+))?$/.exec(input);
        if (match) {
            const whole = match[2].replace(/^0+(?=\d)/, "");
            const fraction = (match[3] || "").replace(/0+$/, "");
            const wholeDigits = whole === "0" ? 0 : whole.length;
            if (fixedScale ? wholeDigits <= 9 && fraction.length <= 6 : wholeDigits + fraction.length <= 15) {
                return (match[1] === "-" ? "-" : "") + whole + (fraction ? "." + fraction : "");
            }
        }
        throw new Error(text(fixedScale ? "excelDecimal6" : "excelDecimal"));
    }

    function parseValue(value, type, text) {
        const cellValue = type === "date" && value instanceof Date && Number.isFinite(value.getTime())
            ? value.toISOString().slice(0, 10)
            : value;
        if (!["string", "number", "boolean"].includes(typeof cellValue)) {
            throw new Error(text("excelLiteral"));
        }
        const input = String(cellValue).trim();
        if (typeof type === "number") {
            if (input.length <= type) {
                return input;
            }
            throw new Error(text("excelLength", [type]));
        }
        if (type === "text") {
            return input;
        }
        if (type === "date") {
            return parseDate(input, text);
        }
        return Number(parseDecimal(input, type === "decimal6", text));
    }

    async function read(file, text) {
        if (!/\.xlsx$/i.test(file.name) || file.size > maxFileSize) {
            throw new Error(text("excelFileType"));
        }
        const workbook = new ExcelJS.Workbook();
        try {
            await workbook.xlsx.load(await file.arrayBuffer());
        } catch {
            throw new Error(text("excelUnreadable"));
        }
        const sheet = workbook.getWorksheet(sheetName);
        if (!sheet) {
            throw new Error(text("excelSheetMissing"));
        }

        const columns = new Map();
        const headers = new Set();
        sheet.getRow(1).eachCell((cell, column) => {
            const header = cell.text.trim();
            if (!Object.hasOwn(fields, header) || headers.has(header)) {
                throw new Error(text("excelHeader", [header]));
            }
            columns.set(column, header);
            headers.add(header);
        });
        if (!columns.size) {
            throw new Error(text("excelSheetMissing"));
        }

        const groups = new Map();
        const errors = [];
        let rowCount = 0;
        sheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) {
                return;
            }
            const data = {};
            const rowErrors = [];
            let hasData = false;
            row.eachCell((cell, column) => {
                if (typeof cell.value === "string" && !cell.value.trim()) {
                    return;
                }
                hasData = true;
                const header = columns.get(column);
                if (!header) {
                    rowErrors.push(text("excelMissingHeader", [column]));
                    return;
                }
                try {
                    data[header] = parseValue(cell.value, fields[header], text);
                } catch (error) {
                    rowErrors.push(text("excelCellError", [header, error.message]));
                }
            });
            if (!hasData) {
                return;
            }
            rowCount += 1;
            if (rowCount > maxRows) {
                throw new Error(text("excelRowLimit", [maxRows]));
            }
            if (data.ValidFrom && data.ValidTo && data.ValidFrom > data.ValidTo) {
                rowErrors.push(text("excelDateRange"));
            }
            const missing = Object.keys(fields).filter((field) => !Object.hasOwn(data, field));
            if (!rowErrors.length && missing.length) {
                rowErrors.push(text("excelRequired", [missing.join(", ")]));
            }
            if (rowErrors.length) {
                errors.push({ row: rowNumber, message: rowErrors.join("\n") });
            } else {
                const { Building, Floor, Workcenter, ...parent } = data;
                const key = JSON.stringify(parent);
                if (!groups.has(key)) {
                    groups.set(key, {
                        row: rowNumber,
                        data: { IsActiveEntity: true, ...parent, _hrms_child: [] }
                    });
                }
                groups.get(key).data._hrms_child.push({ Building, Floor, Workcenter });
            }
        });
        if (!rowCount) {
            throw new Error(text("excelEmpty"));
        }
        return { rows: Array.from(groups.values()), errors };
    }

    return { createTemplate, read, maxRows };
});
