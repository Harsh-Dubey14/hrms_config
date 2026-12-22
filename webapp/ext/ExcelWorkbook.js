sap.ui.define(["exceljs"], function (ExcelJS) {
    "use strict";

    const sheetName = "Configurations";
    const maxRows = 500;
    const maxFileSize = 2 * 1024 * 1024;
    const required = ["ValidFrom", "ValidTo", "Status"];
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
        for (const name of [sheetName, "Example"]) {
            const sheet = workbook.addWorksheet(name, { views: [{ state: "frozen", ySplit: 1 }] });
            sheet.columns = Object.entries(fields).map(([header, type]) => ({
                header,
                width: Math.max(16, header.length + 3),
                style: { numFmt: type === "date" ? "dd-mmm-yyyy" : typeof type === "number" || type === "text" ? "@" : "General" }
            }));
            sheet.getRow(1).eachCell((cell) => {
                const mandatory = required.includes(cell.value);
                cell.font = { bold: true, color: { argb: mandatory ? "FFB42318" : "FF123E65" } };
                if (mandatory) {
                    cell.note = "Required";
                }
            });
            if (name === "Example") {
                const parent = ["3000", "3104", "OPERATOR", "DIRECT", 10, 15000, "INR", "FIXED",
                    new Date("2026-12-21"), new Date("9999-12-31"), "A"];
                sheet.addRow([...parent, "BUILDING 1", "FLOOR 1", "WC001"]);
                sheet.addRow([...parent, "BUILDING 1", "FLOOR 2", "WC002"]);
            }
        }
        return workbook.xlsx.writeBuffer();
    }

    function parseDate(input, text, date1904) {
        if (typeof input === "number" && input >= 0 && input < 3000000) {
            const serial = Math.floor(input);
            if (!date1904 && (serial === 0 || serial === 60)) {
                throw new Error(text("excelDate"));
            }
            const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, serial < 60 ? 31 : 30);
            input = new Date(epoch + serial * 86400000);
        }
        if (input instanceof Date && Number.isFinite(input.getTime())) {
            input = input.toISOString().split("T")[0];
        }
        const parts = String(input).trim().split(/[.,\/\s-]+/);
        if (parts.length === 3) {
            const firstYear = /^\d{4}$/.test(parts[0]);
            const year = firstYear ? parts[0] : parts[2];
            let month = parts[1];
            let day = firstYear ? parts[2] : parts[0];
            // Prefer day-first text unless the month is explicit or only month-first works.
            if (!firstYear && (/^[a-z]+$/i.test(day) || Number(month) > 12)) {
                [day, month] = [month, day];
            }
            if (/^[a-z]+$/i.test(month)) {
                const names = "january february march april may june july august september october november december".split(" ");
                month = String(names.findIndex((name) => month.length >= 3 && name.startsWith(month.toLowerCase())) + 1);
            }
            const iso = [year, month.padStart(2, "0"), day.padStart(2, "0")].join("-");
            const date = new Date(iso + "T00:00:00Z");
            if (/^\d{4}-\d{2}-\d{2}$/.test(iso) && Number(year) > 0 &&
                Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === iso) {
                return iso;
            }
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

    function parseValue(value, type, text, date1904) {
        if (type === "date") {
            return parseDate(value, text, date1904);
        }
        if (!["string", "number", "boolean"].includes(typeof value)) {
            throw new Error(text("excelLiteral"));
        }
        const input = String(value).trim();
        if (typeof type === "number") {
            if (input.length <= type) {
                return input;
            }
            throw new Error(text("excelLength", [type]));
        }
        if (type === "text") {
            return input;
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
                    data[header] = parseValue(cell.value, fields[header], text, workbook.properties.date1904);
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
            const missing = required.filter((field) => !Object.hasOwn(data, field));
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
                        data: { IsActiveEntity: false, ...parent }
                    });
                }
                if (Building || Floor || Workcenter) {
                    const config = groups.get(key).data;
                    config._hrms_child ??= [];
                    config._hrms_child.push({ IsActiveEntity: false, Building, Floor, Workcenter });
                }
            }
        });
        if (!rowCount) {
            throw new Error(text("excelEmpty"));
        }
        return { rows: Array.from(groups.values()), errors };
    }

    return { createTemplate, read, maxRows };
});
