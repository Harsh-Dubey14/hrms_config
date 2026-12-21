sap.ui.define([], function () {
    "use strict";

    async function importRows(model, rows, progress, text) {
        const service = new URL(model.getServiceUrl(), document.baseURI);
        const endpoint = new URL(service);
        endpoint.pathname = endpoint.pathname.replace(/\/?$/, "/ZC_TBHRMS_CONFIG");

        const response = await fetch(service, {
            headers: { "X-CSRF-Token": "Fetch", Accept: "application/json" },
            cache: "no-store"
        });
        const token = response.headers.get("X-CSRF-Token");
        if (!response.ok || !token) {
            throw new Error(text("excelImportUnavailable"));
        }

        const errors = [];
        let saved = 0;
        let processed = 0;
        for (const row of rows) {
            let stop = false;
            try {
                const result = await fetch(endpoint, {
                    method: "POST",
                    headers: {
                        "X-CSRF-Token": token,
                        "Content-Type": "application/json",
                        Accept: "application/json"
                    },
                    body: JSON.stringify(row.data)
                });
                if (result.ok && !result.redirected && result.status !== 202 &&
                    !result.headers.get("Content-Type")?.includes("text/html")) {
                    saved += 1;
                } else {
                    const body = await result.json().catch(() => null);
                    const message = body?.error?.message || text("excelSaveFailed");
                    const uncertain = result.status < 400 || result.status >= 500 || result.status === 408;
                    stop = uncertain || [401, 403, 429].includes(result.status);
                    errors.push({
                        row: row.row,
                        message: uncertain ? message + "\n" + text("excelVerifyRow") : message
                    });
                }
            } catch (error) {
                errors.push({ row: row.row, message: error.message + "\n" + text("excelVerifyRow") });
                stop = true;
            }
            progress(++processed);
            if (stop) {
                break;
            }
        }
        return { saved, errors, remaining: rows.length - processed };
    }

    return { importRows };
});
