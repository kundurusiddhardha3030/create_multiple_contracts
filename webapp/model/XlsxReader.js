sap.ui.define([
    "sap/ui/thirdparty/jszip",
    "sap/ui/util/XMLHelper"
], (JSZip, XMLHelper) => {
    "use strict";

    /**
     * Reads the first worksheet of an Excel file (.xlsx) with UI5's own JSZip; no other library.
     *
     * An .xlsx file is a ZIP archive of XML files:
     *   xl/workbook.xml            the sheets, in order
     *   xl/_rels/workbook.xml.rels which file holds which sheet
     *   xl/sharedStrings.xml       the texts; text cells refer to them by number
     *   xl/worksheets/sheetN.xml   the cells
     *
     * Cell values are returned as Excel stores them: texts as strings, numbers as numbers.
     * Dates are numbers too (days since 1899-12-30), as in Excel. Formulas give their last
     * calculated value. Old .xls files (not ZIP) are not supported.
     */

    // Both JSZip APIs: version 3 is asynchronous, version 2 (shipped with older UI5) synchronous.
    function openZip(oBuffer) {
        if (typeof JSZip.loadAsync === "function") {
            return JSZip.loadAsync(oBuffer).then((oZip) => ({
                text: (sPath) => {
                    const oFile = oZip.file(sPath);
                    return oFile ? oFile.async("string") : Promise.resolve(null);
                }
            }));
        }
        const oZip = new JSZip(oBuffer);
        return Promise.resolve({
            text: (sPath) => {
                const oFile = oZip.file(sPath);
                return Promise.resolve(oFile ? oFile.asText() : null);
            }
        });
    }

    // Elements by local name, whatever namespace prefix the file uses.
    function elements(oParent, sName) {
        return Array.from(oParent.getElementsByTagNameNS("*", sName));
    }

    function childElements(oParent, sName) {
        return Array.from(oParent.childNodes).filter((oNode) => oNode.nodeType === 1 && oNode.localName === sName);
    }

    // Text of a string item (<si>) or inline string (<is>): all <t>, also of formatted parts (<r>),
    // without phonetic hints (<rPh>).
    function stringText(oItem) {
        return elements(oItem, "t")
            .filter((oT) => !oT.parentNode || oT.parentNode.localName !== "rPh")
            .map((oT) => oT.textContent)
            .join("");
    }

    // "BC12" -> column index 54 (0-based), row 12.
    function parseCellRef(sRef) {
        const aMatch = /^([A-Z]+)(\d+)$/.exec(sRef || "");
        if (!aMatch) {
            return null;
        }
        let iColumn = 0;
        for (const sChar of aMatch[1]) {
            iColumn = iColumn * 26 + (sChar.charCodeAt(0) - 64);
        }
        return { column: iColumn - 1, row: parseInt(aMatch[2], 10) };
    }

    // Path of the first worksheet, from workbook.xml and its relationships.
    function firstSheetPath(oZip) {
        const sDefault = "xl/worksheets/sheet1.xml";
        return Promise.all([oZip.text("xl/workbook.xml"), oZip.text("xl/_rels/workbook.xml.rels")])
            .then(([sWorkbook, sRels]) => {
                if (!sWorkbook || !sRels) {
                    return sDefault;
                }
                const oSheet = elements(XMLHelper.parse(sWorkbook), "sheet")[0];
                // The relationship id is the sheet's "id" attribute with a namespace prefix (usually "r:id").
                const oIdAttribute = oSheet && Array.from(oSheet.attributes)
                    .find((oAttribute) => oAttribute.localName === "id" && oAttribute.prefix);
                const sRelId = oIdAttribute && oIdAttribute.value;
                const oRel = elements(XMLHelper.parse(sRels), "Relationship")
                    .find((oItem) => oItem.getAttribute("Id") === sRelId);
                if (!oRel) {
                    return sDefault;
                }
                const sTarget = oRel.getAttribute("Target");
                // Target is relative to xl/, or absolute from the archive root.
                return sTarget.startsWith("/") ? sTarget.slice(1) : "xl/" + sTarget;
            });
    }

    function cellValue(oCell, aShared) {
        const sType = oCell.getAttribute("t") || "n";
        const oV = childElements(oCell, "v")[0];
        const sV = oV ? oV.textContent : "";
        switch (sType) {
            case "s":
                return aShared[parseInt(sV, 10)] || "";
            case "inlineStr": {
                const oIs = childElements(oCell, "is")[0];
                return oIs ? stringText(oIs) : "";
            }
            case "str":
                return sV;
            case "b":
                return sV === "1";
            case "e":
                return "";
            default:
                return sV === "" ? "" : Number(sV);
        }
    }

    return {
        /**
         * @param {ArrayBuffer} oBuffer content of the .xlsx file
         * @returns {Promise<{matrix: Array<Array>, startRow: int}>} cell values row by row, from the
         *   sheet's first used row (startRow, as numbered in Excel); empty cells are ""
         */
        read(oBuffer) {
            return openZip(oBuffer).then((oZip) => Promise.all([
                firstSheetPath(oZip).then((sPath) => oZip.text(sPath)),
                oZip.text("xl/sharedStrings.xml")
            ])).then(([sSheet, sShared]) => {
                if (!sSheet) {
                    throw new Error("No worksheet found");
                }
                const aShared = sShared
                    ? childElements(XMLHelper.parse(sShared).documentElement, "si").map(stringText)
                    : [];

                // Row number -> (column index -> value)
                const mRows = new Map();
                let iMaxColumn = -1;
                elements(XMLHelper.parse(sSheet), "row").forEach((oRow) => {
                    const iRow = parseInt(oRow.getAttribute("r"), 10);
                    childElements(oRow, "c").forEach((oCell, iPosition) => {
                        const oRef = parseCellRef(oCell.getAttribute("r"));
                        const iCellRow = oRef ? oRef.row : iRow;
                        const iColumn = oRef ? oRef.column : iPosition;
                        const vValue = cellValue(oCell, aShared);
                        if (vValue === "" || isNaN(iCellRow)) {
                            return;
                        }
                        if (!mRows.has(iCellRow)) {
                            mRows.set(iCellRow, new Map());
                        }
                        mRows.get(iCellRow).set(iColumn, vValue);
                        iMaxColumn = Math.max(iMaxColumn, iColumn);
                    });
                });

                if (!mRows.size) {
                    return { matrix: [], startRow: 1 };
                }
                const aRowNumbers = Array.from(mRows.keys());
                const iFirst = Math.min(...aRowNumbers);
                const iLast = Math.max(...aRowNumbers);
                const aMatrix = [];
                for (let iRow = iFirst; iRow <= iLast; iRow++) {
                    const mCells = mRows.get(iRow) || new Map();
                    const aCells = [];
                    for (let iColumn = 0; iColumn <= iMaxColumn; iColumn++) {
                        aCells.push(mCells.has(iColumn) ? mCells.get(iColumn) : "");
                    }
                    aMatrix.push(aCells);
                }
                return { matrix: aMatrix, startRow: iFirst };
            });
        }
    };
});
