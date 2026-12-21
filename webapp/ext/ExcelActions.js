sap.ui.define([
    "sap/ui/core/Fragment",
    "sap/ui/model/json/JSONModel",
    "sap/m/MessageBox",
    "./ExcelWorkbook",
    "./ExcelImport"
], function (Fragment, JSONModel, MessageBox, ExcelWorkbook, ExcelImport) {
    "use strict";

    const openDialogs = new WeakSet();

    async function downloadTemplate() {
        const bundle = await this.getModel("i18n").getResourceBundle();
        try {
            const bytes = await ExcelWorkbook.createTemplate();
            const file = new Blob([bytes], {
                type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            });
            const url = URL.createObjectURL(file);
            const link = document.createElement("a");
            link.href = url;
            link.download = "HRMS-Configuration-Template.xlsx";
            link.click();
            setTimeout(() => URL.revokeObjectURL(url), 1000);
        } catch {
            MessageBox.error(bundle.getText("excelDownloadFailed"));
        }
    }

    async function openUpload() {
        const api = this;
        const model = api.getModel();
        if (openDialogs.has(model)) {
            return;
        }
        openDialogs.add(model);
        const bundle = await api.getModel("i18n").getResourceBundle();
        const text = bundle.getText.bind(bundle);
        const state = new JSONModel({
            locked: false,
            canImport: false,
            importFinished: false,
            summary: text("excelInstructions", [ExcelWorkbook.maxRows]),
            errors: []
        });
        state.setSizeLimit(ExcelWorkbook.maxRows);
        let dialog;
        let pendingRows = [];

        async function onFileChange(event) {
            const file = event.getParameter("files")?.[0];
            pendingRows = [];
            state.setProperty("/canImport", false);
            state.setProperty("/errors", []);
            if (!file) {
                state.setProperty("/summary", text("excelInstructions", [ExcelWorkbook.maxRows]));
                return;
            }
            state.setProperty("/locked", true);
            state.setProperty("/summary", text("excelChecking"));
            try {
                const { rows, errors } = await ExcelWorkbook.read(file, text);
                if (errors.length) {
                    state.setProperty("/summary", text("excelValidationFailed", [errors.length]));
                    state.setProperty("/errors", errors);
                } else {
                    pendingRows = rows;
                    state.setProperty("/summary", text("excelReady", [rows.length]));
                    state.setProperty("/canImport", true);
                }
            } catch (error) {
                state.setProperty("/summary", error.message);
            } finally {
                state.setProperty("/locked", false);
            }
        }

        async function onImport() {
            state.setProperty("/locked", true);
            state.setProperty("/canImport", false);
            state.setProperty("/importFinished", true);
            function updateProgress(processed) {
                state.setProperty("/summary", text("excelProgress", [processed, pendingRows.length]));
            }
            updateProgress(0);
            try {
                const { saved, errors, remaining } = await ExcelImport.importRows(model, pendingRows, updateProgress, text);
                state.setProperty("/errors", errors);
                const summary = errors.length
                    ? text("excelImportResult", [saved, errors.length, remaining])
                    : text("excelImportSuccess", [saved]);
                state.setProperty("/summary", summary);
                if (saved || errors.length) {
                    try {
                        await api.refresh();
                    } catch {
                        state.setProperty("/summary", summary + "\n" + text("excelRefreshFailed"));
                    }
                }
            } catch (error) {
                state.setProperty("/summary", text("excelImportFailed", [error.message]));
            } finally {
                pendingRows = [];
                state.setProperty("/locked", false);
            }
        }

        try {
            dialog = await Fragment.load({
                name: "hrmsconfig.ext.ExcelUpload",
                controller: {
                    onFileChange,
                    onImport,
                    onClose: () => dialog.close(),
                    onAfterClose: () => {
                        dialog.destroy();
                        state.destroy();
                        openDialogs.delete(model);
                    }
                }
            });
            api.addDependent(dialog);
            dialog.setModel(state, "upload");
            dialog.setEscapeHandler((close) => {
                if (state.getProperty("/locked")) {
                    close.reject();
                } else {
                    close.resolve();
                }
            });
            dialog.open();
        } catch {
            dialog?.destroy();
            state.destroy();
            openDialogs.delete(model);
            MessageBox.error(text("excelOpenFailed"));
        }
    }

    return { downloadTemplate, openUpload };
});
