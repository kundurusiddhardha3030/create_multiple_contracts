sap.ui.define([
    "sap/ui/core/mvc/Controller",
    "sap/ui/model/json/JSONModel",
    "sap/m/SelectDialog",
    "sap/m/StandardListItem",
    "sap/ui/model/Filter",
    "sap/ui/model/FilterOperator",
    "sap/ui/model/Sorter",
    "sap/ui/core/format/NumberFormat",
    "sap/m/MessageBox",
    "sap/m/MessageToast",
    "sap/ui/core/Messaging",
    "sap/m/Dialog",
    "sap/m/List",
    "sap/m/Button",
    "zcm/createcontracts/model/ContractUpload",
    "zcm/createcontracts/model/XlsxReader"
], (Controller, JSONModel, SelectDialog, StandardListItem, Filter, FilterOperator, Sorter, NumberFormat,
        MessageBox, MessageToast, Messaging, Dialog, List, Button, ContractUpload, XlsxReader) => {
    "use strict";

    // Upload: at most this many problems are listed in the message.
    const MAX_LISTED_PROBLEMS = 50;

    // Deferred batch group of the ContractActivate calls made by Save.
    const ACTIVATE_GROUP = "activateContracts";

    // Transaction types that include a sales contract: Sales (S) and Both (B).
    const SALES_TRANSACTION_TYPES = ["S", "B"];

    // Mandatory cells shown in red when empty in a filled row.
    const HIGHLIGHT_FIELDS = ["TradeDate", "Trader", "ProductType", "TransactionType"];

    // Contract fields that only apply to a sales contract.
    const SALES_FIELDS = ["Auart", "Vkorg", "Vtweg", "Spart", "Bstkd", "Kunnr", "ShipTo",
        "Guebg", "Gueen", "SalesMatnr", "Zmeng", "SalesUom", "ContractPrice", "SalesCurrency"];

    // Transaction types that include a purchase contract: Purchase (P) and Both (B).
    const PURCH_TRANSACTION_TYPES = ["P", "B"];

    // Contract fields that only apply to a purchase contract.
    const PURCH_FIELDS = ["Bsart", "Lifnr", "Ekorg", "Ekgrp", "Kdatb", "Kdate", "PurchMatnr",
        "Werks", "Lgort", "Ktmng", "PurchUom", "Netpr", "PurchCurrency"];

    // Sales and purchase fields that must be filled before Save. Only Customer Reference is optional.
    const OPTIONAL_FIELDS = ["Bstkd"];
    const SALES_MANDATORY = SALES_FIELDS.filter((sField) => !OPTIONAL_FIELDS.includes(sField));
    const PURCH_MANDATORY = PURCH_FIELDS.filter((sField) => !OPTIONAL_FIELDS.includes(sField));

    // Dropdown lists of the table: entity set and the properties a dropdown shows.
    const DROPDOWN_LISTS = {
        TransactionTypeVH: ["TransactionType", "Description"],
        ProductTypeVH: ["ProductType", "ProductDescr"],
        SalesDocTypeVH: ["SalesDocumentType", "SalesDocumentType_Text"],
        SalesOrgVH: ["SalesOrganization", "SalesOrganization_Text"],
        DistChannelVH: ["DistributionChannel", "DistributionChannel_Text"],
        DivisionVH: ["Division", "Division_Text"],
        CustomerVH: ["Customer", "CustomerName"],
        UnitOfMeasureVH: ["UnitOfMeasure", "UnitOfMeasure_Text"],
        CurrencyVH: ["Currency", "Currency_Text"],
        SupplierVH: ["Supplier", "SupplierName"],
        PurchOrgVH: ["PurchasingOrganization", "PurchasingOrganizationName"],
        PurchGroupVH: ["PurchasingGroup", "PurchasingGroupName"],
        PlantVH: ["Plant", "PlantName"],
        StorageLocationVH: ["StorageLocation", "StorageLocationName", "Plant"]
    };

    // Columns of every row, in table order.
    // Trade Date (today) and Trader (logged-on user) are filled automatically: not in the templates.
    const COMMON_FIELDS = ["ProductType", "TransactionType"];

    // Browser storage of unsubmitted entries, so they survive a refresh, a closed browser or a
    // power cut. One entry per user: key prefix + user ID.
    const STORAGE_KEY = "zcm.createcontracts.entries.";
    // Milliseconds after the last change before the entries are stored.
    const STORE_DELAY = 500;
    // Stored date fields: restored as dates.
    const DATE_FIELDS = ["TradeDate", "Guebg", "Gueen", "Kdatb", "Kdate"];

    // Download Template: template types and the columns of each.
    // A column's header is the table's column label (i18n key "col" + field).
    const TEMPLATES = [
        { key: "S", textKey: "templateSales", icon: "sap-icon://sales-order",
            fileName: "Sales_Contract_Template.xlsx", fields: COMMON_FIELDS.concat(SALES_FIELDS) },
        { key: "P", textKey: "templatePurchase", icon: "sap-icon://cart",
            fileName: "Purchase_Contract_Template.xlsx", fields: COMMON_FIELDS.concat(PURCH_FIELDS) },
        { key: "B", textKey: "templateBoth", icon: "sap-icon://combine",
            fileName: "Sales_And_Purchase_Contract_Template.xlsx",
            fields: COMMON_FIELDS.concat(SALES_FIELDS, PURCH_FIELDS) }
    ];

    // Value help of Sales Material and Purchase Material (F4 dialog).
    const MATERIAL_VH = "MaterialTypeVH";

    // Agreement types: all purchasing document types of the backend.
    // The key of PurchDocTypeVH is category + type, so the same type can come once per
    // category; the dropdown shows each type once, because Agreement Type stores only the type.
    const AGREEMENT_TYPE_LIST = {
        entitySet: "PurchDocTypeVH",
        properties: ["PurchasingDocumentType", "PurchasingDocumentType_Text", "PurchasingDocumentCategory"]
    };

    return Controller.extend("zcm.createcontracts.controller.View1", {
        onInit() {
            // showSales / showPurch: the sales / purchase columns are visible.
            // logoUrl: company logo; resolved from the app's module path, so it also loads in the launchpad.
            this.getView().setModel(new JSONModel({
                showSales: false,
                showPurch: false,
                // contractCategory: Transaction Type chosen in the toolbar; "" = none.
                contractCategory: "",
                logoUrl: sap.ui.require.toUrl("zcm/createcontracts/images/genslogiques-logo.png")
            }), "ui");

            // Each list is read once and shared by all rows. Binding each row's dropdown
            // to the OData entity set would send one request per row and column.
            const oVhModel = new JSONModel({});
            // The default size limit is 100 entries; the customer and unit lists can be longer.
            oVhModel.setSizeLimit(100000);
            this.getView().setModel(oVhModel, "vh");
            this._loadDropdownLists();
            this._oUserPromise = this._loadCurrentUser();

            // Dropdown cells are created by the table from the column templates; give each new one
            // the search below once its row is rendered.
            this.byId("newContractsInnerTable").attachRowsUpdated(this._setDropdownSearch, this);
            // Rows are reused for other entries while scrolling: mark the empty mandatory cells again.
            this.byId("newContractsInnerTable").attachRowsUpdated(this._highlightMandatory, this);
            // A cell's value changed by the user: update the red marks (e.g. remove one once filled).
            this.getOwnerComponent().getModel().attachPropertyChange(() => {
                this._highlightMandatory();
                this._scheduleStore();
            });

            // A refresh or a closed tab: store the last changes at once, not after the delay.
            this._fnStoreNow = () => {
                if (this._iStoreTimer) {
                    this._storeEntries();
                }
            };
            window.addEventListener("pagehide", this._fnStoreNow);
        },

        onExit() {
            window.removeEventListener("pagehide", this._fnStoreNow);
            this._fnStoreNow();
        },

        // ---- Browser storage of unsubmitted entries ----

        _getStorageKey() {
            return STORAGE_KEY + (this._sCurrentUser || "anonymous");
        },

        _getStoredFields() {
            return ["TradeDate", "Trader"].concat(COMMON_FIELDS, SALES_FIELDS, PURCH_FIELDS);
        },

        // Store the entries a moment after the last change, not on every key.
        _scheduleStore() {
            clearTimeout(this._iStoreTimer);
            this._iStoreTimer = setTimeout(() => this._storeEntries(), STORE_DELAY);
        },

        // Store the Contract Category and the values of the filled rows (not the blank row).
        // With no filled row, the stored entries are removed.
        _storeEntries() {
            clearTimeout(this._iStoreTimer);
            this._iStoreTimer = null;
            // Not before the earlier entries were offered to resume: they would be overwritten.
            if (!this._bResumeChecked) {
                return;
            }
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            const aFields = this._getStoredFields();
            const aRows = (oBinding ? oBinding.getAllCurrentContexts() : [])
                .filter((oContext) => !oContext.isInactive())
                .map((oContext) => {
                    const oRow = {};
                    aFields.forEach((sField) => {
                        const vValue = oContext.getProperty(sField);
                        if (vValue != null && vValue !== "") {
                            oRow[sField] = vValue instanceof Date ? vValue.toISOString() : vValue;
                        }
                    });
                    return oRow;
                });
            try {
                if (aRows.length) {
                    window.localStorage.setItem(this._getStorageKey(), JSON.stringify({
                        category: this.getView().getModel("ui").getProperty("/contractCategory"),
                        rows: aRows
                    }));
                } else {
                    window.localStorage.removeItem(this._getStorageKey());
                }
            } catch (e) {
                // Storage full or disabled (e.g. private mode): the entries are only not kept.
            }
        },

        _readStoredEntries() {
            try {
                const oStored = JSON.parse(window.localStorage.getItem(this._getStorageKey()) || "null");
                return oStored && Array.isArray(oStored.rows) && oStored.rows.length ? oStored : null;
            } catch (e) {
                return null;
            }
        },

        // First load: entries stored by an earlier session (refresh, closed browser, power cut)
        // are offered to resume. Resume: the category and the rows are restored as filled rows.
        // Discard: the stored entries are removed.
        _checkResume() {
            if (this._bResumeChecked || this._bResumeAsked) {
                return;
            }
            const oStored = this._readStoredEntries();
            if (!oStored) {
                this._bResumeChecked = true;
                return;
            }
            this._bResumeAsked = true;
            const oBundle = this.getView().getModel("i18n").getResourceBundle();
            const RESUME = oBundle.getText("entriesResume");
            const DISCARD = oBundle.getText("entriesDiscard");
            MessageBox.information(oBundle.getText("entriesFound", [oStored.rows.length]), {
                title: oBundle.getText("entriesFoundTitle"),
                actions: [RESUME, DISCARD],
                emphasizedAction: RESUME,
                onClose: (sAction) => {
                    this._bResumeChecked = true;
                    if (sAction === RESUME) {
                        this._restoreEntries(oStored);
                    } else {
                        this._storeEntries();
                    }
                }
            });
        },

        _restoreEntries(oStored) {
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            if (!oBinding) {
                return;
            }
            const sCategory = oStored.category || "";
            this._sCategory = sCategory;
            this.getView().getModel("ui").setProperty("/contractCategory", sCategory);
            const aFields = this._getStoredFields();
            oStored.rows.forEach((oRow) => {
                const oData = {};
                aFields.forEach((sField) => {
                    if (oRow[sField] != null) {
                        oData[sField] = DATE_FIELDS.includes(sField) ? new Date(oRow[sField]) : oRow[sField];
                    }
                });
                oBinding.create(oData, true);
            });
            this._addBlankRow();
            this._updateSalesColumns();
            setTimeout(() => this._highlightMandatory(), 0);
        },

        // Dropdown search: an entry matches when its code or its text contains the typed value,
        // case ignored. The standard search only matches the start of a word, so typing "zcrd"
        // did not find "Global Crude oil (ZCRD)".
        _setDropdownSearch() {
            this.byId("newContractsInnerTable").getRows().forEach((oRow) => {
                oRow.getCells().forEach((oCell) => {
                    if (oCell.isA("sap.m.ComboBox") && !oCell.data("containsSearch")) {
                        oCell.setFilterFunction((sTerm, oItem) => {
                            const sLower = sTerm.toLowerCase();
                            return oItem.getText().toLowerCase().includes(sLower)
                                || String(oItem.getKey()).toLowerCase().includes(sLower);
                        });
                        oCell.data("containsSearch", true);
                    }
                });
            });
        },

        // User ID of the user logged on to the backend, for the Trader column.
        // /sap/bc/ui2/start_up is a standard service of the ABAP system that returns it in "id".
        // Resolves with "" if the service fails: Trader is then typed in by hand.
        _loadCurrentUser() {
            return fetch("/sap/bc/ui2/start_up", {
                credentials: "same-origin",
                headers: { Accept: "application/json" }
            })
                .then((oResponse) => (oResponse.ok ? oResponse.json() : {}))
                .then((oData) => (oData.id || "").toUpperCase())
                .catch(() => "")
                .then((sUser) => {
                    this._sCurrentUser = sUser;
                    return sUser;
                });
        },

        _loadDropdownLists() {
            const oVhModel = this.getView().getModel("vh");
            Object.entries(DROPDOWN_LISTS).forEach(([sEntitySet, aProperties]) => {
                this._readAll(sEntitySet, aProperties, [], (aResults) => {
                    oVhModel.setProperty("/" + sEntitySet, aResults);
                });
            });

            const oAgreement = AGREEMENT_TYPE_LIST;
            this._readAll(oAgreement.entitySet, oAgreement.properties, [], (aResults) => {
                const aUnique = aResults.filter((oEntry, i) => aResults.findIndex((oOther) =>
                    oOther.PurchasingDocumentType === oEntry.PurchasingDocumentType) === i);
                oVhModel.setProperty("/" + oAgreement.entitySet, aUnique);
            });
        },

        // The backend returns long lists in pages and adds a __next link while more
        // entries remain; ODataModel.read returns only one page. Read page after page
        // with $skip until no __next link is returned.
        _readAll(sEntitySet, aProperties, aCollected, fnDone, aFilters) {
            this.getOwnerComponent().getModel().read("/" + sEntitySet, {
                urlParameters: {
                    $select: aProperties.join(","),
                    $skip: aCollected.length
                },
                filters: aFilters || [],
                sorters: [new Sorter(aProperties[0])],
                success: (oData) => {
                    const aAll = aCollected.concat(oData.results);
                    if (oData.__next && oData.results.length > 0) {
                        this._readAll(sEntitySet, aProperties, aAll, fnDone, aFilters);
                    } else {
                        fnDone(aAll);
                    }
                },
                // Keep what was read so far.
                error: () => fnDone(aCollected)
            });
        },

        // A row's Transaction Type changed. Write it to the model before
        // updating the columns, so the check below sees the new value.
        // A row that is no longer a sales row loses its sales values.
        onTransactionTypeChange(oEvent) {
            const oComboBox = oEvent.getSource();
            const oContext = oComboBox.getBindingContext();
            const oItem = oEvent.getParameter("selectedItem");
            if (!oContext) {
                return;
            }
            this._setRowTransactionType(oContext, oItem ? oItem.getKey() : "");
            this._updateSalesColumns();
            this._highlightMandatory();
            this._scheduleStore();
        },

        // Contract Category chosen in the toolbar: every row gets it as Transaction Type,
        // and the Transaction Type column is read-only while a category is chosen (see the view).
        // The category is mandatory: without it the table has no blank row and Upload is disabled.
        // Changing the category starts over: all rows, filled ones included, are discarded,
        // and one blank row with the new category is added.
        // Clearing the category leaves the table empty.
        // If filled rows exist, the user confirms first; on cancel the previous category is restored.
        // _sCategory is the category the rows belong to; the model already holds the new selection,
        // because the ComboBox writes selectedKey before it fires selectionChange.
        onContractCategoryChange(oEvent) {
            const oItem = oEvent.getParameter("selectedItem");
            const sCategory = oItem ? oItem.getKey() : "";
            const sPrevious = this._sCategory || "";
            const oUiModel = this.getView().getModel("ui");
            if (sCategory === sPrevious) {
                return;
            }
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            const bHasFilledRows = !!oBinding
                && oBinding.getAllCurrentContexts().some((oContext) => !oContext.isInactive());
            if (!bHasFilledRows) {
                this._applyContractCategory(sCategory);
                return;
            }
            const oBundle = this.getView().getModel("i18n").getResourceBundle();
            MessageBox.warning(oBundle.getText("categoryChangeConfirm"), {
                title: oBundle.getText("categoryChangeTitle"),
                actions: [MessageBox.Action.OK, MessageBox.Action.CANCEL],
                emphasizedAction: MessageBox.Action.OK,
                onClose: (sAction) => {
                    if (sAction === MessageBox.Action.OK) {
                        this._applyContractCategory(sCategory);
                    } else {
                        oUiModel.setProperty("/contractCategory", sPrevious);
                    }
                }
            });
        },

        _applyContractCategory(sCategory) {
            this._sCategory = sCategory;
            // The rows are discarded: no refused Save to show marks for.
            this._bSaveAttempted = false;
            const oUiModel = this.getView().getModel("ui");
            oUiModel.setProperty("/contractCategory", sCategory);
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            if (!oBinding) {
                return;
            }
            // Drop every row of the table: blank and filled. None was saved yet, so delete()
            // removes it on the client without a request. resetChanges is not enough: it only
            // reverts the edits and keeps the rows with their creation values.
            const aDeletions = oBinding.getAllCurrentContexts().map((oContext) => oContext.delete());
            Promise.all(aDeletions).catch(() => {}).then(() => {
                // Before the table's first load, _addEmptyRows adds the blank row.
                // Only for the category still chosen: the user may have changed it again meanwhile.
                if (sCategory && sCategory === oUiModel.getProperty("/contractCategory")
                        && this._oFilledBinding === oBinding) {
                    this._addBlankRow();
                } else {
                    this._updateSalesColumns();
                }
                this._storeEntries();
            });
        },

        // Set a row's Transaction Type. A row that is no longer a sales row loses its sales values.
        _setRowTransactionType(oContext, sType) {
            const oModel = oContext.getModel();
            oModel.setProperty("TransactionType", sType, oContext);

            const aClear = [];
            if (!SALES_TRANSACTION_TYPES.includes(sType)) {
                aClear.push(...SALES_FIELDS);
            }
            // A row that is no longer a purchase row loses its purchase values.
            if (!PURCH_TRANSACTION_TYPES.includes(sType)) {
                aClear.push(...PURCH_FIELDS);
            }
            aClear.forEach((sField) => {
                if (oContext.getProperty(sField) != null && oContext.getProperty(sField) !== "") {
                    oModel.setProperty(sField, null, oContext);
                }
            });
        },

        // Show the sales columns when at least one row is a sales row,
        // and the purchase columns when at least one row is a purchase row.
        _updateSalesColumns() {
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            const aContexts = oBinding ? oBinding.getAllCurrentContexts() : [];
            const aTypes = aContexts.map((oContext) => oContext.getProperty("TransactionType"));
            const oUiModel = this.getView().getModel("ui");
            oUiModel.setProperty("/showSales", aTypes.some((sType) => SALES_TRANSACTION_TYPES.includes(sType)));
            oUiModel.setProperty("/showPurch", aTypes.some((sType) => PURCH_TRANSACTION_TYPES.includes(sType)));
        },

        // A row's Plant changed: its storage location belongs to the old plant, so clear it.
        onPlantChange(oEvent) {
            const oContext = oEvent.getSource().getBindingContext();
            if (oContext && oContext.getProperty("Lgort")) {
                oContext.getModel().setProperty("Lgort", null, oContext);
            }
        },

        // Storage Location dropdown opens or the user types: list only the row's plant.
        // Without a plant the list is empty.
        onStorageLocationLoadItems(oEvent) {
            const oComboBox = oEvent.getSource();
            const oContext = oComboBox.getBindingContext();
            const sPlant = oContext ? oContext.getProperty("Werks") : "";
            oComboBox.getBinding("items").filter([new Filter("Plant", FilterOperator.EQ, sPlant || "")]);
        },

        // Number cells (customData "integerDigits" and "decimals"): while the user types,
        // show an error under the cell if the text is not a positive number or has more digits
        // than allowed. The text is not changed. Invalid text is not written to the model,
        // because the Decimal type of the binding rejects it.
        // The separators follow the user's locale, as the Decimal type that parses the value does.
        onDecimalLiveChange(oEvent) {
            const oInput = oEvent.getSource();
            const iIntegerDigits = parseInt(oInput.data("integerDigits"), 10);
            const iDecimals = parseInt(oInput.data("decimals"), 10);
            const oFormatOptions = NumberFormat.getFloatInstance().oFormatOptions;
            const sDecimalSep = oFormatOptions.decimalSeparator;
            const sGroupingSep = oFormatOptions.groupingSeparator;

            const oBundle = this.getView().getModel("i18n").getResourceBundle();

            const sValue = oInput.getValue().trim();
            const iSep = sValue.indexOf(sDecimalSep);
            const sIntegerPart = (iSep < 0 ? sValue : sValue.slice(0, iSep)).split(sGroupingSep).join("");
            const sDecimalPart = iSep < 0 ? "" : sValue.slice(iSep + sDecimalSep.length);

            let sError = "";
            if (sValue && (!/^\d*$/.test(sIntegerPart) || !/^\d*$/.test(sDecimalPart)
                    || (!sIntegerPart && !sDecimalPart))) {
                sError = oBundle.getText("errorNotANumber");
            } else if (sIntegerPart.replace(/^0+/, "").length > iIntegerDigits) {
                sError = oBundle.getText("errorIntegerDigits", [iIntegerDigits]);
            } else if (sDecimalPart.length > iDecimals) {
                sError = oBundle.getText("errorDecimals", [iDecimals]);
            }

            oInput.setValueState(sError ? "Error" : "None");
            oInput.setValueStateText(sError);
        },

        // Trader is a user name (display-format UpperCase): convert input to upper case.
        onTraderLiveChange(oEvent) {
            const oInput = oEvent.getSource();
            const sValue = oInput.getValue();
            if (sValue !== sValue.toUpperCase()) {
                oInput.setValue(sValue.toUpperCase());
            }
        },

        // Rows without a binding context render as empty, read-only placeholders.
        // After each (re)binding loads its data, add one blank entry to type into.
        onBeforeRebindTable(oEvent) {
            const mBindingParams = oEvent.getParameter("bindingParams");

            // This screen only creates contracts: do not show saved ones.
            // No contract has the null UUID, so the read returns no rows.
            mBindingParams.filters.push(new Filter("ContractUuid", FilterOperator.EQ,
                "00000000-0000-0000-0000-000000000000"));

            mBindingParams.events = mBindingParams.events || {};
            const fnDataReceived = mBindingParams.events.dataReceived;
            mBindingParams.events.dataReceived = (oDataEvent) => {
                if (fnDataReceived) {
                    fnDataReceived(oDataEvent);
                }
                this._addEmptyRows();
                // The user ID is part of the storage key.
                this._oUserPromise.then(() => this._checkResume());
            };
        },

        // Inactive entries stay on the client and are not sent to the backend.
        // An entry becomes active when the user edits it; it is then sent with submitChanges.
        // The table starts with one blank row; the next is added when a row gets a Product Type.
        _addEmptyRows() {
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            if (!oBinding || oBinding === this._oFilledBinding) {
                return;
            }
            this._oFilledBinding = oBinding;
            // The blank row becomes a filled row asynchronously after its first edit: mark its cells then.
            oBinding.attachEvent("createActivate", () => setTimeout(() => {
                this._highlightMandatory();
                this._scheduleStore();
            }, 0));
            // Wait for the user ID, so the first row gets it as Trader.
            // Skip if a category chosen meanwhile has already added the blank row.
            this._oUserPromise.then(() => {
                if (!oBinding.getAllCurrentContexts().some((oContext) => oContext.isInactive())) {
                    this._addBlankRow();
                }
            });
        },

        // One blank row at the end of the table. None without a Contract Category: it is mandatory.
        _addBlankRow() {
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            if (!oBinding || !this.getView().getModel("ui").getProperty("/contractCategory")) {
                return;
            }
            oBinding.create(this._getNewRowData(), true, { inactive: true });
            this._updateSalesColumns();
        },

        // A new blank row may be added when there is no blank row yet.
        // oEdited: a row just edited, counted as filled even if still inactive.
        _canAddRow(oBinding, oEdited) {
            return !oBinding.getAllCurrentContexts().some((oRow) => oRow !== oEdited && oRow.isInactive());
        },

        // Product Type chosen in a row's dropdown.
        // Write it to the model first, so _addNextRow sees the new value.
        onProductTypeChange(oEvent) {
            const oContext = oEvent.getSource().getBindingContext();
            const oItem = oEvent.getParameter("selectedItem");
            if (!oContext) {
                return;
            }
            oContext.getModel().setProperty("ProductType", oItem ? oItem.getKey() : "", oContext);
            this._addNextRow(oContext);
            this._highlightMandatory();
            this._scheduleStore();
        },

        // Trade Date or Trader changed (the binding has already written the new value).
        onMandatoryFieldChange() {
            this._highlightMandatory();
            this._scheduleStore();
        },

        // Mandatory fields of a row that are empty. The sales fields count in a sales row,
        // the purchase fields in a purchase row, both in a Buy / Sell row.
        // bWithContract false: only the common fields (Trade Date, Trader, Product Type, Transaction Type).
        _getMissingFields(oContext, bWithContract) {
            const sType = oContext.getProperty("TransactionType");
            let aFields = HIGHLIGHT_FIELDS;
            if (bWithContract && SALES_TRANSACTION_TYPES.includes(sType)) {
                aFields = aFields.concat(SALES_MANDATORY);
            }
            if (bWithContract && PURCH_TRANSACTION_TYPES.includes(sType)) {
                aFields = aFields.concat(PURCH_MANDATORY);
            }
            return aFields.filter((sField) => {
                const vValue = oContext.getProperty(sField);
                return vValue == null || vValue === "";
            });
        },

        // In filled rows, show an empty mandatory cell in red. The blank row is not marked:
        // it is not saved. Set here, not in the view: a binding cannot tell the blank row apart.
        // The sales and purchase cells are marked only after a Save was refused (_bSaveAttempted),
        // so a new row is not all red while the user is still filling it in.
        // A cell's own error (e.g. a date that cannot be read) is kept: only the state set here,
        // flagged with "mandatoryError", is reset.
        _highlightMandatory() {
            const oTable = this.byId("newContractsInnerTable");
            const sText = this.getView().getModel("i18n").getResourceBundle().getText("fieldRequired");
            oTable.getRows().forEach((oRow) => {
                const oContext = oRow.getBindingContext();
                const aMissing = oContext && !oContext.isInactive()
                    ? this._getMissingFields(oContext, !!this._bSaveAttempted) : [];
                oRow.getCells().forEach((oCell) => {
                    const oBinding = oCell.getBinding("value") || oCell.getBinding("selectedKey");
                    const sPath = oBinding && oBinding.getPath();
                    if (!sPath) {
                        return;
                    }
                    const bMissing = aMissing.includes(sPath);
                    if (bMissing) {
                        oCell.setValueState("Error");
                        oCell.setValueStateText(sText);
                        oCell.data("mandatoryError", true);
                    } else if (oCell.data("mandatoryError")) {
                        oCell.setValueState("None");
                        oCell.data("mandatoryError", false);
                    }
                });
            });
        },

        // A row got a Product Type: add the next blank row, unless another blank row is already there.
        // Product Type is mandatory before the next row: only choosing it adds one. Other rows
        // without a Product Type do not block it.
        // The edited row itself is not counted as blank: its activation finishes asynchronously,
        // so right after the edit it can still report isInactive() === true.
        _addNextRow(oContext) {
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            if (!oBinding || !oContext || !oContext.getProperty("ProductType")) {
                return;
            }
            if (this._canAddRow(oBinding, oContext)) {
                this._addBlankRow();
            }
        },

        // Default values of a new blank row. Trade Date is today.
        // Edm.DateTime with display-format Date expects midnight UTC of the day.
        // Trader is the logged-on user. Transaction Type is the chosen Contract Category, if any.
        _getNewRowData() {
            const oNow = new Date();
            const oData = {
                TradeDate: new Date(Date.UTC(oNow.getFullYear(), oNow.getMonth(), oNow.getDate()))
            };
            if (this._sCurrentUser) {
                oData.Trader = this._sCurrentUser;
            }
            const sCategory = this.getView().getModel("ui").getProperty("/contractCategory");
            if (sCategory) {
                oData.TransactionType = sCategory;
            }
            return oData;
        },

        // Save button. Contract is a draft-enabled entity:
        // 1. submitChanges POSTs each filled row; the backend creates a draft (IsActiveEntity=false).
        // 2. ContractActivate turns each draft into an active contract.
        // Blank (inactive) rows are not sent. Rows that fail stay in the table to be corrected.
        onSave() {
            const oBundle = this.getView().getModel("i18n").getResourceBundle();
            const oModel = this.getOwnerComponent().getModel();
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            const aContexts = oBinding ? oBinding.getAllCurrentContexts() : [];

            // Filled rows that are not yet sent to the backend.
            const aNew = aContexts.filter((oContext) => oContext.isTransient() && !oContext.isInactive());
            // Drafts of an earlier Save whose activation failed.
            const aDrafts = aContexts.filter((oContext) => oContext.isTransient() === false
                && oContext.getProperty("IsActiveEntity") === false);

            if (!aNew.length && !aDrafts.length) {
                MessageToast.show(oBundle.getText("saveNothing"));
                return;
            }
            // Rows with empty mandatory fields: mark them red and do not save.
            // Customer Reference is the only optional sales or purchase field.
            const aIncomplete = aNew.concat(aDrafts)
                .filter((oContext) => this._getMissingFields(oContext, true).length > 0);
            if (aIncomplete.length) {
                this._bSaveAttempted = true;
                this._highlightMandatory();
                MessageBox.error(oBundle.getText("saveMandatoryMissing", [aIncomplete.length]));
                return;
            }
            // Cells with invalid text: the value in the model is not what the user sees.
            const aInvalid = this._getInvalidCells();
            if (aInvalid.length) {
                MessageBox.error(oBundle.getText("saveInvalidInput"), { details: aInvalid.join("\n") });
                return;
            }

            // Messages of an earlier Save are no longer current.
            Messaging.removeMessages(this._getServerMessages());

            const oView = this.getView();
            oView.setBusy(true);
            this._submit(oModel)
                .then(() => {
                    // Rows the backend accepted are now drafts with a key.
                    const aCreated = aNew.filter((oContext) => !oContext.isTransient());
                    const iFailedCreate = aNew.length - aCreated.length;
                    return this._activate(oModel, aDrafts.concat(aCreated)).then((oResult) => ({
                        iSaved: oResult.iSaved,
                        iFailed: oResult.iFailed + iFailedCreate,
                        aErrors: oResult.aErrors
                    }));
                })
                .then((oResult) => {
                    oView.setBusy(false);
                    if (oResult.iFailed) {
                        MessageBox.error(oBundle.getText("saveFailed", [oResult.iSaved, oResult.iFailed]), {
                            // The same backend message arrives in the response and in the
                            // message model: show each text once.
                            details: [...new Set(oResult.aErrors.concat(this._getModelErrors()))].join("\n")
                        });
                    } else {
                        MessageToast.show(oBundle.getText("saveSuccess", [oResult.iSaved]));
                    }
                    if (oResult.iSaved) {
                        this._bSaveAttempted = false;
                        // Reload: removes the saved rows, keeps the blank row to type into.
                        oBinding.refresh(true);
                        this._updateSalesColumns();
                    }
                    // Submitted rows are no longer kept in the browser; rows that failed still are.
                    if (!oResult.iFailed) {
                        clearTimeout(this._iStoreTimer);
                        this._iStoreTimer = null;
                        try {
                            window.localStorage.removeItem(this._getStorageKey());
                        } catch (e) {
                            // Storage disabled: nothing stored.
                        }
                    } else {
                        this._scheduleStore();
                    }
                })
                .catch((oError) => {
                    oView.setBusy(false);
                    MessageBox.error(this._getErrorText(oError));
                });
        },

        // Send the pending creates of the default deferred group ("changes").
        _submit(oModel) {
            return new Promise((resolve, reject) => {
                if (!oModel.hasPendingChanges()) {
                    resolve();
                    return;
                }
                oModel.submitChanges({ success: () => resolve(), error: reject });
            });
        },

        // Call ContractActivate for each draft, in one batch request with one change set
        // per draft, so one failing contract does not roll back the others.
        _activate(oModel, aDrafts) {
            if (!aDrafts.length) {
                return Promise.resolve({ iSaved: 0, iFailed: 0, aErrors: [] });
            }
            const aGroups = oModel.getDeferredGroups();
            if (!aGroups.includes(ACTIVATE_GROUP)) {
                oModel.setDeferredGroups(aGroups.concat(ACTIVATE_GROUP));
            }

            const aCalls = aDrafts.map((oContext, i) => new Promise((resolve) => {
                oModel.callFunction("/ContractActivate", {
                    method: "POST",
                    groupId: ACTIVATE_GROUP,
                    changeSetId: "activate" + i,
                    urlParameters: {
                        ContractUuid: oContext.getProperty("ContractUuid"),
                        IsActiveEntity: false
                    },
                    success: () => resolve({ bOk: true }),
                    error: (oError) => resolve({ bOk: false, sError: this._getErrorText(oError) })
                });
            }));
            oModel.submitChanges({ groupId: ACTIVATE_GROUP });

            return Promise.all(aCalls).then((aResults) => ({
                iSaved: aResults.filter((r) => r.bOk).length,
                iFailed: aResults.filter((r) => !r.bOk).length,
                aErrors: aResults.filter((r) => !r.bOk).map((r) => r.sError)
            }));
        },

        // Table cells that show an error, e.g. from onDecimalLiveChange, as "Row n, Column: error text".
        // Only rendered table rows are checked. Not counted: the red marks of empty mandatory cells
        // (checked before, by _getMissingFields), cells of the blank row (not saved), disabled cells,
        // and the column templates (no row).
        _getInvalidCells() {
            const oBundle = this.getView().getModel("i18n").getResourceBundle();
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            const aContexts = oBinding ? oBinding.getAllCurrentContexts() : [];
            const aInvalid = [];
            this.byId("newContractsInnerTable").getRows().forEach((oRow) => {
                const oContext = oRow.getBindingContext();
                if (!oContext || oContext.isInactive()) {
                    return;
                }
                oRow.getCells().forEach((oCell) => {
                    if (typeof oCell.getValueState !== "function" || oCell.getValueState() !== "Error"
                            || oCell.data("mandatoryError")
                            || (typeof oCell.getEnabled === "function" && !oCell.getEnabled())) {
                        return;
                    }
                    const oCellBinding = oCell.getBinding("value") || oCell.getBinding("selectedKey");
                    const sField = oCellBinding ? oCellBinding.getPath() : "";
                    aInvalid.push(oBundle.getText("invalidCell", [aContexts.indexOf(oContext) + 1,
                        sField ? oBundle.getText("col" + sField) : "", oCell.getValueStateText()]));
                });
            });
            return aInvalid;
        },

        // Error messages the OData model collected from failed requests (e.g. a rejected create).
        _getModelErrors() {
            return this._getServerMessages().map((oMessage) => oMessage.getMessage());
        },

        _getServerMessages() {
            const oModel = this.getOwnerComponent().getModel();
            return Messaging.getMessageModel().getData().filter((oMessage) =>
                oMessage.getType() === "Error" && oMessage.getMessageProcessor() === oModel);
        },

        // Text of an OData V2 error: the backend message if there is one.
        _getErrorText(oError) {
            try {
                const oBody = JSON.parse(oError.responseText);
                return oBody.error.message.value;
            } catch (e) {
                return (oError && (oError.message || oError.statusText)) || String(oError);
            }
        },

        // Download Template button: ask for the template type. Choosing one downloads it.
        onDownloadTemplate() {
            if (!this._oTemplateDialog) {
                const oBundle = this.getView().getModel("i18n").getResourceBundle();
                this._oTemplateDialog = new Dialog({
                    title: oBundle.getText("templateDialogTitle"),
                    contentWidth: "28rem",
                    content: new List({
                        items: TEMPLATES.map((oTemplate) => new StandardListItem({
                            title: oBundle.getText(oTemplate.textKey),
                            icon: oTemplate.icon,
                            type: "Active",
                            press: () => {
                                this._oTemplateDialog.close();
                                this._downloadTemplate(oTemplate);
                            }
                        }))
                    }),
                    endButton: new Button({
                        text: oBundle.getText("cancel"),
                        press: () => this._oTemplateDialog.close()
                    })
                });
                this.getView().addDependent(this._oTemplateDialog);
            }
            this._oTemplateDialog.open();
        },

        // Upload button (FileUploader): an Excel file was chosen; its rows are added to the table.
        // Nothing is sent to the backend until Save.
        onUploadFileChange(oEvent) {
            const oUploader = oEvent.getSource();
            const aFiles = oEvent.getParameter("files");
            // Upload is disabled without a Contract Category; checked again here.
            if (aFiles && aFiles[0] && this.getView().getModel("ui").getProperty("/contractCategory")) {
                this._uploadFile(aFiles[0]);
            }
            // The same file can be chosen again.
            oUploader.clear();
        },

        onUploadTypeMismatch() {
            MessageBox.error(this.getView().getModel("i18n").getResourceBundle().getText("uploadFailed"));
        },

        _uploadFile(oFile) {
            const oView = this.getView();
            const oBundle = oView.getModel("i18n").getResourceBundle();
            oView.setBusy(true);

            // First worksheet, read with UI5's own JSZip (model/XlsxReader). Numbers stay numbers,
            // dates stay Excel dates (day numbers).
            oFile.arrayBuffer()
                .then((oBuffer) => XlsxReader.read(oBuffer))
                .then((oSheet) => {
                    if (!oSheet.matrix.length) {
                        return { rows: [], problems: [], noColumns: true };
                    }
                    const mSettings = this._getUploadSettings(oSheet.startRow);
                    const oFilter = this._filterUploadRows(oSheet.matrix, mSettings.headers, oSheet.startRow);
                    if (oFilter.mismatch) {
                        return { mismatch: oFilter.mismatch };
                    }
                    return Object.assign(ContractUpload.parse(oFilter.matrix, mSettings), {
                        skippedOther: oFilter.skippedOther,
                        skippedNoType: oFilter.skippedNoType
                    });
                })
                .then((oResult) => {
                    oView.setBusy(false);
                    if (oResult.mismatch) {
                        MessageBox.error(oResult.mismatch);
                        return;
                    }
                    if (oResult.noColumns) {
                        MessageBox.error(oBundle.getText("uploadNoColumns"));
                        return;
                    }
                    const sCategoryName = this._getTransactionTypeName(
                        this.getView().getModel("ui").getProperty("/contractCategory"));
                    const iSkipped = (oResult.skippedOther || 0) + (oResult.skippedNoType || []).length;
                    // Rows without a known Transaction Type are listed with the other problems.
                    const aProblems = (oResult.skippedNoType || [])
                        .map((iRow) => oBundle.getText("uploadSkippedNoType", [iRow]))
                        .concat(oResult.problems);
                    if (!oResult.rows.length) {
                        MessageBox.warning(oBundle.getText(iSkipped ? "uploadNoCategoryRows" : "uploadNoRows",
                            [sCategoryName]), aProblems.length ? { details: aProblems.join("\n") } : {});
                        return;
                    }
                    this._addUploadedRows(oResult.rows);
                    this._scheduleStore();
                    const aMessage = [oBundle.getText(oResult.problems.length ? "uploadWithProblems" : "uploadSuccess",
                        [oResult.rows.length])];
                    if (iSkipped) {
                        aMessage.push(oBundle.getText("uploadSkippedRows", [iSkipped, sCategoryName]));
                    }
                    if (aProblems.length) {
                        const aListed = aProblems.slice(0, MAX_LISTED_PROBLEMS);
                        if (aProblems.length > MAX_LISTED_PROBLEMS) {
                            aListed.push(oBundle.getText("uploadMoreProblems", [aProblems.length - MAX_LISTED_PROBLEMS]));
                        }
                        MessageBox.warning(aMessage.join("\n\n"), { details: aListed.join("\n") });
                    } else if (iSkipped) {
                        MessageBox.information(aMessage.join("\n\n"));
                    } else {
                        MessageToast.show(aMessage[0]);
                    }
                })
                .catch(() => {
                    oView.setBusy(false);
                    MessageBox.error(oBundle.getText("uploadFailed"));
                });
        },

        // Keeps the rows of the file whose Transaction Type is the Contract Category; the others are
        // skipped. Skipped rows are replaced by empty rows, which parse ignores, so row numbers in
        // the upload messages stay the Excel row numbers.
        // A file without a Transaction Type column cannot be sorted: its type comes from its columns
        // (a Sales template has sales columns, a Purchase template purchase columns, Buy / Sell both),
        // and it is refused if that does not match the category. Category Buy / Sell takes any such file.
        // Its rows get the category as Transaction Type, so parse keeps their sales or purchase values.
        // Returns { matrix, mismatch: error text or "", skippedOther: count, skippedNoType: Excel row numbers }.
        // "Sales (S)": a Transaction Type as the dropdown shows it.
        _getTransactionTypeName(sCode) {
            const aTypes = this.getView().getModel("vh").getProperty("/TransactionTypeVH") || [];
            const oType = aTypes.find((oEntry) => oEntry.TransactionType === sCode);
            return oType ? oType.Description + " (" + sCode + ")" : sCode;
        },

        _filterUploadRows(aMatrix, mHeaders, iStartRow) {
            const oBundle = this.getView().getModel("i18n").getResourceBundle();
            const sCategory = this.getView().getModel("ui").getProperty("/contractCategory");
            const oResult = { matrix: aMatrix, mismatch: "", skippedOther: 0, skippedNoType: [] };
            const aTypes = this.getView().getModel("vh").getProperty("/TransactionTypeVH") || [];
            const fnName = (sCode) => this._getTransactionTypeName(sCode);
            const aColumns = (aMatrix[0] || []).map((vHeader) =>
                mHeaders[String(vHeader).replace(/\*/g, "").trim().toLowerCase()] || null);
            const iTypeColumn = aColumns.indexOf("TransactionType");

            if (iTypeColumn < 0) {
                const bSalesColumns = aColumns.some((sField) => SALES_FIELDS.includes(sField));
                const bPurchColumns = aColumns.some((sField) => PURCH_FIELDS.includes(sField));
                let sFileType = "";
                if (bSalesColumns && bPurchColumns) {
                    sFileType = "B";
                } else if (bSalesColumns) {
                    sFileType = "S";
                } else if (bPurchColumns) {
                    sFileType = "P";
                }
                if (sCategory !== "B" && sFileType && sFileType !== sCategory) {
                    oResult.mismatch = oBundle.getText("uploadCategoryMismatch", [fnName(sFileType), fnName(sCategory)]);
                    return oResult;
                }
                oResult.matrix = aMatrix.map((aRow, i) => (aRow || []).concat(i === 0 ? "TransactionType" : sCategory));
                return oResult;
            }

            // Transaction Type values as codes: "S", "Sales (S)" or "Sales".
            const fnToCode = (vValue) => {
                const sValue = String(vValue == null ? "" : vValue).trim();
                if (!sValue) {
                    return "";
                }
                const aMatch = /\(([^()]+)\)\s*$/.exec(sValue);
                const sUpper = (aMatch ? aMatch[1] : sValue).trim().toUpperCase();
                const oType = aTypes.find((oEntry) => String(oEntry.TransactionType).toUpperCase() === sUpper
                    || String(oEntry.Description).toUpperCase() === sValue.toUpperCase());
                return oType ? oType.TransactionType : "";
            };
            const fnEmpty = (aRow) => !aRow || aRow.every((vCell) => vCell == null || String(vCell).trim() === "");
            oResult.matrix = aMatrix.map((aRow, i) => {
                if (i === 0 || fnEmpty(aRow)) {
                    return aRow;
                }
                const sType = fnToCode(aRow[iTypeColumn]);
                if (sType === sCategory) {
                    return aRow;
                }
                if (sType) {
                    oResult.skippedOther++;
                } else {
                    oResult.skippedNoType.push(iStartRow + i);
                }
                return [];
            });
            return oResult;
        },

        // Headers: the table's column labels (as in the templates) and the field names, case ignored.
        _getUploadSettings(iStartRow) {
            const oBundle = this.getView().getModel("i18n").getResourceBundle();
            const fnLabel = (sField) => oBundle.getText("col" + sField);
            const mHeaders = {};
            Object.keys(ContractUpload.FIELDS).forEach((sField) => {
                mHeaders[fnLabel(sField).toLowerCase()] = sField;
                mHeaders[sField.toLowerCase()] = sField;
            });
            return {
                startRow: iStartRow,
                headers: mHeaders,
                lists: this.getView().getModel("vh").getData(),
                salesFields: SALES_FIELDS,
                purchFields: PURCH_FIELDS,
                salesTypes: SALES_TRANSACTION_TYPES,
                purchTypes: PURCH_TRANSACTION_TYPES,
                getText: (sKey, aArgs) => oBundle.getText(sKey, aArgs),
                labelOf: fnLabel
            };
        },

        // Uploaded rows are added as filled rows (sent with Save), after the rows already in the table.
        // The first one fills the blank row: removing that row would leave an empty line in the table.
        // Trade Date and Trader get the values of a new row (today, logged-on user).
        // A new blank row is added at the end.
        // With a Contract Category chosen, each row gets it as Transaction Type and loses
        // the sales or purchase values that do not belong to that type.
        _addUploadedRows(aUploaded) {
            const oBinding = this.byId("newContractsInnerTable").getBinding("rows");
            if (!oBinding) {
                return;
            }
            const sCategory = this.getView().getModel("ui").getProperty("/contractCategory");
            const aRows = !sCategory ? aUploaded : aUploaded.map((oUploaded) => {
                const oRow = Object.assign({}, oUploaded, { TransactionType: sCategory });
                if (!SALES_TRANSACTION_TYPES.includes(sCategory)) {
                    SALES_FIELDS.forEach((sField) => delete oRow[sField]);
                }
                if (!PURCH_TRANSACTION_TYPES.includes(sCategory)) {
                    PURCH_FIELDS.forEach((sField) => delete oRow[sField]);
                }
                return oRow;
            });
            const oBlank = oBinding.getAllCurrentContexts().find((oContext) => oContext.isInactive());
            let aRest = aRows;
            if (oBlank) {
                // Setting a value makes the blank row a filled row; it keeps its Trade Date and Trader.
                const oModel = oBlank.getModel();
                Object.entries(aRows[0]).forEach(([sField, vValue]) => {
                    oModel.setProperty(sField, vValue, oBlank);
                });
                aRest = aRows.slice(1);
            }
            aRest.forEach((oRow) => {
                oBinding.create(Object.assign(this._getNewRowData(), oRow), true);
            });
            // The filled blank row may still report inactive here, so it is passed as edited.
            if (this._canAddRow(oBinding, oBlank)) {
                this._addBlankRow();
            }
        },

        // Excel file with one header row: the template's column labels. No data rows.
        _downloadTemplate(oTemplate) {
            const oBundle = this.getView().getModel("i18n").getResourceBundle();
            sap.ui.require(["sap/ui/export/Spreadsheet", "sap/ui/export/library"], (Spreadsheet, exportLibrary) => {
                const oSheet = new Spreadsheet({
                    workbook: {
                        columns: oTemplate.fields.map((sField) => ({
                            label: oBundle.getText("col" + sField),
                            property: sField,
                            type: exportLibrary.EdmType.String,
                            width: 22
                        }))
                    },
                    // One empty row: with no rows the export cannot tell the size and
                    // asks the user to confirm. The empty row adds no visible content.
                    dataSource: [{}],
                    fileName: oTemplate.fileName,
                    showProgress: false
                });
                oSheet.build()
                    .catch(() => MessageBox.error(oBundle.getText("templateDownloadFailed")))
                    .finally(() => oSheet.destroy());
            }, () => MessageBox.error(oBundle.getText("templateDownloadFailed")));
        },

        // F4 on a Sales Material or Purchase Material cell. One dialog is shared by all rows;
        // it reads /MaterialTypeVH only when opened, 100 entries at a time.
        // The fields are taken from the service metadata: the key (material number) is the value,
        // its text field (sap:text), else the first other string field, is the description.
        onMaterialValueHelp(oEvent) {
            this._oMaterialInput = oEvent.getSource();
            const oBundle = this.getView().getModel("i18n").getResourceBundle();
            const sTitleKey = this._oMaterialInput.getBinding("value").getPath() === "PurchMatnr"
                ? "purchaseMaterialVHTitle" : "salesMaterialVHTitle";
            const sValue = this._oMaterialInput.getValue();

            this._getMaterialDialog().then((oDialog) => {
                oDialog.setTitle(oBundle.getText(sTitleKey));
                oDialog.open(sValue);
            }).catch(() => MessageBox.error(oBundle.getText("materialVHFailed")));
        },

        _getMaterialDialog() {
            if (!this._oMaterialDialogPromise) {
                const oMetaModel = this.getOwnerComponent().getModel().getMetaModel();
                this._oMaterialDialogPromise = oMetaModel.loaded().then(() => {
                    const oEntitySet = oMetaModel.getODataEntitySet(MATERIAL_VH);
                    const oEntityType = oEntitySet && oMetaModel.getODataEntityType(oEntitySet.entityType);
                    if (!oEntityType) {
                        throw new Error(MATERIAL_VH + " not found in the service metadata");
                    }
                    const sKey = oEntityType.key.propertyRef[0].name;
                    const oKeyProperty = oEntityType.property.find((oProperty) => oProperty.name === sKey);
                    const oTextProperty = oEntityType.property.find((oProperty) =>
                        oProperty.name === (oKeyProperty && oKeyProperty["sap:text"]))
                        || oEntityType.property.find((oProperty) =>
                            oProperty.name !== sKey && oProperty.type === "Edm.String");
                    this._mMaterialFields = { key: sKey, text: oTextProperty ? oTextProperty.name : "" };

                    const oDialog = new SelectDialog({
                        growing: true,
                        growingThreshold: 100,
                        items: {
                            path: "/" + MATERIAL_VH,
                            template: new StandardListItem({
                                title: "{" + sKey + "}",
                                description: oTextProperty ? "{" + oTextProperty.name + "}" : ""
                            })
                        },
                        search: this._onMaterialSearch.bind(this),
                        liveChange: this._onMaterialSearch.bind(this),
                        confirm: this._onMaterialConfirm.bind(this),
                        cancel: this._onMaterialSearch.bind(this)
                    });
                    this.getView().addDependent(oDialog);
                    return oDialog;
                });
                // A failed attempt is not kept: the next F4 tries again.
                this._oMaterialDialogPromise.catch(() => {
                    this._oMaterialDialogPromise = null;
                });
            }
            return this._oMaterialDialogPromise;
        },

        // Filters on the backend, so the whole list is never loaded. Without a value: no filter.
        _onMaterialSearch(oEvent) {
            const sValue = oEvent.getParameter("value");
            const aFilters = [];
            if (sValue) {
                const aFields = [this._mMaterialFields.key, this._mMaterialFields.text].filter(Boolean);
                aFilters.push(new Filter({
                    filters: aFields.map((sField) => new Filter(sField, FilterOperator.Contains, sValue)),
                    and: false
                }));
            }
            oEvent.getSource().getBinding("items").filter(aFilters);
        },

        _onMaterialConfirm(oEvent) {
            const oItem = oEvent.getParameter("selectedItem");
            if (oItem && this._oMaterialInput) {
                this._oMaterialInput.setValue(oItem.getTitle());
                // setValue does not always update the model in a table cell; write it explicitly.
                const oContext = this._oMaterialInput.getBindingContext();
                if (oContext) {
                    // Write to the property the cell is bound to: SalesMatnr or PurchMatnr.
                    oContext.getModel().setProperty(this._oMaterialInput.getBinding("value").getPath(),
                        oItem.getTitle(), oContext);
                }
            }
            oEvent.getSource().getBinding("items").filter([]);
        }
    });
});
