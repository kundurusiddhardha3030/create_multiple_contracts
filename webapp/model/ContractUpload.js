sap.ui.define([
    "sap/ui/core/format/DateFormat",
    "sap/ui/core/format/NumberFormat"
], (DateFormat, NumberFormat) => {
    "use strict";

    /**
     * Upload: turns the rows of an Excel sheet into contract data for the table.
     *
     * The first row of the sheet holds the column headers: the table's column labels (as in the
     * downloaded templates) or the field names. Unknown headers are ignored.
     *
     * Dropdown columns take the code ("S") or the text as the dropdown shows it ("Sales (S)");
     * the code is checked against the dropdown list. A value that cannot be taken over is left
     * empty and reported as a problem; the row is still uploaded.
     */

    // How each field is read. code: checked against the "vh" list; text: max. length;
    // decimal: max. digits before / after the decimal separator, as in the table.
    const FIELDS = {
        // Trade Date and Trader are not read from the file: every uploaded row gets today and the
        // logged-on user, as a new row in the table does. Such columns in a file are ignored.
        ProductType: { type: "code", list: "ProductTypeVH", key: "ProductType" },
        TransactionType: { type: "code", list: "TransactionTypeVH", key: "TransactionType" },

        Auart: { type: "code", list: "SalesDocTypeVH", key: "SalesDocumentType" },
        Vkorg: { type: "code", list: "SalesOrgVH", key: "SalesOrganization" },
        Vtweg: { type: "code", list: "DistChannelVH", key: "DistributionChannel" },
        Spart: { type: "code", list: "DivisionVH", key: "Division" },
        Bstkd: { type: "text", maxLength: 35 },
        Kunnr: { type: "code", list: "CustomerVH", key: "Customer" },
        ShipTo: { type: "code", list: "CustomerVH", key: "Customer" },
        Guebg: { type: "date" },
        Gueen: { type: "date" },
        SalesMatnr: { type: "text", maxLength: 18, upperCase: true },
        Zmeng: { type: "decimal", integerDigits: 10, decimals: 3 },
        SalesUom: { type: "code", list: "UnitOfMeasureVH", key: "UnitOfMeasure" },
        ContractPrice: { type: "decimal", integerDigits: 8, decimals: 2 },
        SalesCurrency: { type: "code", list: "CurrencyVH", key: "Currency" },

        Bsart: { type: "code", list: "PurchDocTypeVH", key: "PurchasingDocumentType" },
        Lifnr: { type: "code", list: "SupplierVH", key: "Supplier" },
        Ekorg: { type: "code", list: "PurchOrgVH", key: "PurchasingOrganization" },
        Ekgrp: { type: "code", list: "PurchGroupVH", key: "PurchasingGroup" },
        Kdatb: { type: "date" },
        Kdate: { type: "date" },
        PurchMatnr: { type: "text", maxLength: 18, upperCase: true },
        Werks: { type: "code", list: "PlantVH", key: "Plant" },
        // Storage locations are checked against the row's plant.
        Lgort: { type: "code", list: "StorageLocationVH", key: "StorageLocation", byPlant: true },
        Ktmng: { type: "decimal", integerDigits: 10, decimals: 3 },
        PurchUom: { type: "code", list: "UnitOfMeasureVH", key: "UnitOfMeasure" },
        Netpr: { type: "decimal", integerDigits: 12, decimals: 2 },
        PurchCurrency: { type: "code", list: "CurrencyVH", key: "Currency" }
    };

    // Excel counts days from 1899-12-30; 25569 is 1970-01-01.
    const EXCEL_EPOCH_DAYS = 25569;
    const MS_PER_DAY = 86400000;

    // Date texts that are accepted besides real Excel dates: the user's locale, then fixed formats.
    const DATE_FORMATS = [
        DateFormat.getDateInstance({ style: "medium" }),
        DateFormat.getDateInstance({ style: "short" }),
        DateFormat.getDateInstance({ pattern: "dd.MM.yyyy" }),
        DateFormat.getDateInstance({ pattern: "yyyy-MM-dd" })
    ];

    function normalizeHeader(sHeader) {
        return String(sHeader).replace(/\*/g, "").trim().toLowerCase();
    }

    function isEmpty(vValue) {
        return vValue === null || vValue === undefined || String(vValue).trim() === "";
    }

    // Midnight UTC of the day, as the Edm.DateTime fields with display-format Date expect.
    function toUtcDay(oDate) {
        return new Date(Date.UTC(oDate.getFullYear(), oDate.getMonth(), oDate.getDate()));
    }

    function parseDate(vValue) {
        if (typeof vValue === "number") {
            // Excel date: whole days since the Excel epoch.
            return new Date(Math.round(vValue - EXCEL_EPOCH_DAYS) * MS_PER_DAY);
        }
        if (vValue instanceof Date) {
            return toUtcDay(vValue);
        }
        const sValue = String(vValue).trim();
        for (const oFormat of DATE_FORMATS) {
            const oDate = oFormat.parse(sValue);
            if (oDate && !isNaN(oDate.getTime())) {
                return toUtcDay(oDate);
            }
        }
        return null;
    }

    // Returns the number as a string (Edm.Decimal), or null if it is not a positive number
    // within the allowed digits.
    function parseDecimal(vValue, oField) {
        let fValue = vValue;
        if (typeof fValue !== "number") {
            const sValue = String(vValue).trim();
            fValue = NumberFormat.getFloatInstance().parse(sValue);
            if (fValue === null || isNaN(fValue)) {
                fValue = Number(sValue.replace(",", "."));
            }
        }
        if (typeof fValue !== "number" || isNaN(fValue) || fValue < 0) {
            return null;
        }
        // Remove floating point noise of Excel numbers, e.g. 1.1000000000000001.
        const fRounded = Number(fValue.toFixed(oField.decimals));
        if (Math.abs(fValue - fRounded) > 1e-9) {
            return null;
        }
        if (String(Math.floor(fRounded)).length > oField.integerDigits) {
            return null;
        }
        return String(fRounded);
    }

    // Option 2: the code itself, or "Text (Code)" as the dropdown shows it.
    function extractCode(vValue) {
        const sValue = String(vValue).trim();
        const aMatch = /\(([^()]+)\)\s*$/.exec(sValue);
        return aMatch ? aMatch[1].trim() : sValue;
    }

    // The code as the list has it (case may differ in the file), or null if it is not in the list.
    // If the list was not loaded, the code is taken as it is; the backend checks it on Save.
    function findCode(sCode, oField, mLists, oRowData) {
        let aList = mLists[oField.list];
        if (!Array.isArray(aList) || aList.length === 0) {
            return sCode;
        }
        if (oField.byPlant) {
            aList = aList.filter((oEntry) => oEntry.Plant === oRowData.Werks);
        }
        const sUpper = sCode.toUpperCase();
        const oEntry = aList.find((oItem) => String(oItem[oField.key]).toUpperCase() === sUpper);
        return oEntry ? oEntry[oField.key] : null;
    }

    return {
        FIELDS,

        /**
         * @param {Array<Array>} aMatrix sheet rows; the first row holds the headers
         * @param {object} mSettings
         *   startRow: Excel row number of aMatrix[0]
         *   headers: map of normalized header text to field name
         *   lists: dropdown lists, as in the "vh" model
         *   salesFields / purchFields: fields that apply only to sales / purchase rows
         *   salesTypes / purchTypes: transaction types with a sales / purchase contract
         *   getText: function(sKey, aArgs) for the messages
         *   labelOf: function(sField) column label for the messages
         * @returns {{rows: object[], problems: string[], noColumns: boolean}}
         */
        parse(aMatrix, mSettings) {
            const aHeader = aMatrix[0] || [];
            // Column index -> field name; columns with unknown headers are skipped.
            const aColumns = aHeader.map((sHeader) => mSettings.headers[normalizeHeader(sHeader)] || null);
            if (!aColumns.some(Boolean)) {
                return { rows: [], problems: [], noColumns: true };
            }

            // Plant before Storage Location: the storage location is checked against the plant.
            const aOrder = aColumns.map((sField, i) => i)
                .filter((i) => aColumns[i])
                .sort((a, b) => (aColumns[a] === "Lgort") - (aColumns[b] === "Lgort"));

            const aRows = [];
            const aProblems = [];
            for (let r = 1; r < aMatrix.length; r++) {
                const aCells = aMatrix[r] || [];
                const iRow = mSettings.startRow + r;
                if (aOrder.every((i) => isEmpty(aCells[i]))) {
                    continue;
                }
                const oData = {};
                const fnProblem = (sKey, sField, vValue, aMore) => aProblems.push(mSettings.getText(sKey,
                    [iRow, mSettings.labelOf(sField), String(vValue).trim()].concat(aMore || [])));

                aOrder.forEach((i) => {
                    const sField = aColumns[i];
                    const oField = FIELDS[sField];
                    const vValue = aCells[i];
                    if (isEmpty(vValue)) {
                        return;
                    }
                    if (oField.type === "date") {
                        const oDate = parseDate(vValue);
                        if (oDate) {
                            oData[sField] = oDate;
                        } else {
                            fnProblem("uploadInvalidDate", sField, vValue);
                        }
                    } else if (oField.type === "decimal") {
                        const sNumber = parseDecimal(vValue, oField);
                        if (sNumber !== null) {
                            oData[sField] = sNumber;
                        } else {
                            fnProblem("uploadInvalidNumber", sField, vValue, [oField.integerDigits, oField.decimals]);
                        }
                    } else if (oField.type === "code") {
                        const sCode = findCode(extractCode(vValue), oField, mSettings.lists, oData);
                        if (sCode) {
                            oData[sField] = sCode;
                        } else {
                            fnProblem("uploadUnknownValue", sField, vValue);
                        }
                    } else {
                        let sText = String(vValue).trim();
                        if (oField.upperCase) {
                            sText = sText.toUpperCase();
                        }
                        if (sText.length <= oField.maxLength) {
                            oData[sField] = sText;
                        } else {
                            fnProblem("uploadTooLong", sField, vValue, [oField.maxLength]);
                        }
                    }
                });

                // Sales values only in sales rows, purchase values only in purchase rows.
                const sType = oData.TransactionType;
                [[mSettings.salesFields, mSettings.salesTypes, "uploadIgnoredSales"],
                    [mSettings.purchFields, mSettings.purchTypes, "uploadIgnoredPurch"]]
                    .forEach(([aFields, aTypes, sKey]) => {
                        const aSet = aFields.filter((sField) => sField in oData);
                        if (aSet.length && !aTypes.includes(sType)) {
                            aSet.forEach((sField) => delete oData[sField]);
                            aProblems.push(mSettings.getText(sKey, [iRow]));
                        }
                    });

                aRows.push(oData);
            }
            return { rows: aRows, problems: aProblems, noColumns: false };
        }
    };
});
