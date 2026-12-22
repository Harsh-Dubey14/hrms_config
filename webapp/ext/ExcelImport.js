sap.ui.define([], function () {
    "use strict";

    const entitySet = "/ZC_TBHRMS_CONFIG";

    async function importRows(model, rows, progress, text) {
        const actions = await model.getMetaModel().requestObject(
            entitySet + "@com.sap.vocabularies.Common.v1.DraftRoot"
        );
        if (!actions?.ActivationAction || !actions.DiscardAction) {
            throw new Error(text("excelDraftUnavailable"));
        }
        const service = new URL(model.getServiceUrl(), document.baseURI);
        const response = await fetch(service, {
            headers: { "X-CSRF-Token": "Fetch", Accept: "application/json" },
            cache: "no-store"
        });
        const token = response.headers.get("X-CSRF-Token");
        if (!response.ok || !token) {
            throw new Error(text("excelImportUnavailable"));
        }

        async function post(path, data) {
            const url = new URL(service);
            url.pathname = url.pathname.replace(/\/$/, "") + path;
            const headers = {
                "X-CSRF-Token": token,
                "Content-Type": "application/json",
                Accept: "application/json",
                Prefer: "return=representation"
            };
            if (path !== entitySet) {
                headers["If-Match"] = "*";
            }
            const result = await fetch(url, { method: "POST", headers, body: JSON.stringify(data) });
            const body = result.status === 204 ? null : await result.json().catch(() => null);
            if (!result.ok || result.redirected || result.status === 202 || (result.status !== 204 && !body) || body?.error) {
                const error = new Error(body?.error?.message || text("excelSaveFailed"));
                error.status = result.status;
                throw error;
            }
            return body;
        }

        const errors = [];
        let saved = 0;
        let processed = 0;
        for (const row of rows) {
            let draftPath;
            let stop = false;
            try {
                const draft = await post(entitySet, row.data);
                if (draft?.IsActiveEntity !== false ||
                    !/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/i.test(draft.ConfigID)) {
                    throw new Error(text("excelSaveFailed"));
                }
                draftPath = entitySet + "(ConfigID=" + draft.ConfigID + ",IsActiveEntity=false)/";
                if (actions.PreparationAction) {
                    await post(draftPath + actions.PreparationAction, {});
                }
                const active = await post(draftPath + actions.ActivationAction, {});
                if (active && active.IsActiveEntity !== true) {
                    throw new Error(text("excelSaveFailed"));
                }
                saved += 1;
            } catch (error) {
                const rejected = error.status >= 400 && error.status < 500 && error.status !== 408;
                stop = !rejected || [401, 403, 429].includes(error.status);
                let verify = !rejected || (stop && draftPath);
                if (draftPath && !stop) {
                    try {
                        await post(draftPath + actions.DiscardAction, {});
                    } catch {
                        verify = true;
                        stop = true;
                    }
                }
                errors.push({
                    row: row.row,
                    message: verify ? error.message + "\n" + text("excelVerifyRow") : error.message
                });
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
