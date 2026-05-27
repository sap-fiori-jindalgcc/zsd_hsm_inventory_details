sap.ui.define([
    "sap/ui/core/mvc/Controller",
    "sap/ui/model/Filter",
    "sap/ui/model/FilterOperator",
    "sap/ui/model/json/JSONModel",
    "sap/m/MessageBox",
    "sap/m/ColumnListItem",
    "sap/m/Label",
    "sap/m/StandardListItem"
], function (Controller, Filter, FilterOperator, JSONModel, MessageBox, ColumnListItem, Label, StandardListItem) {
    "use strict";

    return Controller.extend("hsm.zsdhsminventorydetails.controller.Home", {

        onInit: function () {

            var sLogoPath = sap.ui.require.toUrl(
                "hsm/zsdhsminventorydetails/images/jindal.png"
            );
            this.byId("companyLogo").setSrc(sLogoPath);
            var oLgortModel = new JSONModel({ lgortList: [] });
            this.getView().setModel(oLgortModel, "lgortLocal");

            this.getOwnerComponent().getModel().read("/ZSD_STOLOG_STR_ENTSet", {
                success: function (oData) {
                    oLgortModel.setProperty("/lgortList", oData.results);
                },
                error: function () {
                    MessageBox.error("Failed to load Storage Locations");
                }
            });

            var oInventoryModel = new JSONModel({
                items:      [],
                totalBatch: "",
                totalQty:   ""
            });
            oInventoryModel.setSizeLimit(20000);
            this.getView().setModel(oInventoryModel, "inventory");
        },

        onSuggestLgort: function (oEvent) {

            var sValue = (oEvent.getParameter("suggestValue") || "").toUpperCase();
            var oInput = oEvent.getSource();

            if (!oInput.getBinding("suggestionRows")) {
                oInput.bindAggregation("suggestionRows", {
                    model:    "lgortLocal",
                    path:     "/lgortList",
                    template: new ColumnListItem({
                        cells: [
                            new Label({ text: "{lgortLocal>Lgort}" }),
                            new Label({ text: "{lgortLocal>Lgobe}" })
                        ]
                    })
                });
            }

            var oBinding = oInput.getBinding("suggestionRows");

            if (!sValue) {
                oBinding.filter([new Filter("Lgort", FilterOperator.EQ, "###NORESULT###")]);
                return;
            }

            oBinding.filter([
                new Filter({
                    filters: [
                        new Filter("Lgort", FilterOperator.Contains, sValue),
                        new Filter("Lgobe", FilterOperator.Contains, sValue)
                    ],
                    and: false
                })
            ]);
        },

        onLgortSuggestionSelected: function (oEvent) {

            var oRow = oEvent.getParameter("selectedRow");

            if (oRow) {
                this.byId("idLgort").setValue(oRow.getCells()[0].getText());
                this.byId("idLgort").setValueState("None");
            }
        },

        onValueHelpLgort: function () {

            var oView = this.getView();

            if (!this._oLgortDialog) {

                this._oLgortDialog = sap.ui.xmlfragment(
                    oView.getId(),
                    "hsm.zsdhsminventorydetails.fragment.LgortVH",
                    this
                );

                oView.addDependent(this._oLgortDialog);

                var oList = this._oLgortDialog.getContent()[0];
                oList.setModel(oView.getModel("lgortLocal"), "lgortLocal");
                oList.bindAggregation("items", {
                    model:    "lgortLocal",
                    path:     "/lgortList",
                    template: new StandardListItem({
                        title:       "{lgortLocal>Lgort}",
                        description: "{lgortLocal>Lgobe}",
                        type:        "Active"
                    })
                });
            }

            this._oLgortDialog.open();
        },

        onLgortListSelect: function (oEvent) {

            var oItem = oEvent.getParameter("listItem");
            if (oItem) {
                this.byId("idLgort").setValue(oItem.getTitle());
                this.byId("idLgort").setValueState("None");
            }
            if (this._oLgortDialog) {
                this._oLgortDialog.close();
            }
        },

        onLgortCancel: function () {

            if (this._oLgortDialog) {
                this._oLgortDialog.close();
            }
        },

        onGoPress: function () {

            var oInput = this.byId("idLgort");
            var sLgort = oInput.getValue();

            if (!sLgort) {
                oInput.setValueState("Error");
                oInput.setValueStateText("LGORT is required");
                MessageBox.error("Invalid Storage Location");
                return;
            }

            oInput.setValueState("None");

            var oInventoryModel = this.getView().getModel("inventory");

            // Reset
            oInventoryModel.setProperty("/items",      []);
            oInventoryModel.setProperty("/totalBatch", "");
            oInventoryModel.setProperty("/totalQty",   "");
            this._bStorageBinAsc = null;
            this.byId("idExportBtn").setEnabled(false);

            var oTable = this.byId("idInventoryTable");
            oTable.setBusy(true);

            var aFilters = [new Filter("Lgort", FilterOperator.EQ, sLgort)];

            this.getOwnerComponent().getModel().read("/ZSD_HSMST_ENTSet", {
                filters:       aFilters,
                urlParameters: { "$top": "9999" },

                success: function (oData) {

                    oTable.setBusy(false);

                    var aResults = oData.results || [];

                    if (aResults.length === 0) {
                        MessageBox.information("No inventory available for selected LGORT");
                        return;
                    }

                    var nCount    = aResults.length;
                    var fTotalQty = aResults.reduce(function (fSum, oRow) {
                        return fSum + parseFloat(oRow.TotalQty || "0");
                    }, 0);

                    oInventoryModel.setProperty("/items",      aResults);
                    oInventoryModel.setProperty("/totalBatch", "Total Batches: " + nCount);
                    oInventoryModel.setProperty("/totalQty",   "Total Qty: " + fTotalQty.toFixed(3) + " MT");

                    this.byId("idExportBtn").setEnabled(true);

                }.bind(this),

                error: function () {
                    oTable.setBusy(false);
                    MessageBox.error("Failed to load inventory data");
                }
            });
        },

        onExportToExcel: function () {

            var aData  = this.getView().getModel("inventory").getProperty("/items");
            var sLgort = this.byId("idLgort").getValue();

            if (!aData || aData.length === 0) {
                MessageBox.information("No data to export");
                return;
            }

            // Build Excel XML (opens natively in Excel)
            var sXml = '<?xml version="1.0"?>';
            sXml += '<?mso-application progid="Excel.Sheet"?>';
            sXml += '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"';
            sXml += ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">';
            sXml += '<Styles>';
            sXml += '<Style ss:ID="Header"><Font ss:Bold="1"/></Style>';
            sXml += '</Styles>';
            sXml += '<Worksheet ss:Name="Inventory"><Table>';

            // Header row
            var aHeaders = [
                "Batch ID", "Batch Thickness", "Batch Width",
                "Batch Internal Grade", "Batch Weight (MT)", "Storage Bin"
            ];
            sXml += '<Row>';
            aHeaders.forEach(function (sH) {
                sXml += '<Cell ss:StyleID="Header"><Data ss:Type="String">' + sH + '</Data></Cell>';
            });
            sXml += '</Row>';

            // Data rows
            aData.forEach(function (oRow) {

                var fThickness = parseFloat(oRow.VThickness || "0");
                var fWidth     = parseFloat(oRow.VWidth     || "0");
                var fQty       = parseFloat(oRow.TotalQty   || "0");

                sXml += '<Row>';
                sXml += '<Cell><Data ss:Type="String">'  + (oRow.Charg     || "") + '</Data></Cell>';
                sXml += '<Cell><Data ss:Type="Number">'  + fThickness              + '</Data></Cell>';
                sXml += '<Cell><Data ss:Type="Number">'  + fWidth                  + '</Data></Cell>';
                sXml += '<Cell><Data ss:Type="String">'  + (oRow.VIntGrade || "") + '</Data></Cell>';
                sXml += '<Cell><Data ss:Type="Number">'  + fQty                    + '</Data></Cell>';
                sXml += '<Cell><Data ss:Type="String">'  + (oRow.VStBin    || "") + '</Data></Cell>';
                sXml += '</Row>';
            });

            sXml += '</Table></Worksheet></Workbook>';

            var sDate     = new Date().toISOString().slice(0, 10);
            var sFileName = "Inventory_" + sLgort + "_" + sDate + ".xls";

            var oBlob = new Blob([sXml], { type: "application/vnd.ms-excel" });
            var sUrl  = URL.createObjectURL(oBlob);
            var oLink = document.createElement("a");
            oLink.href     = sUrl;
            oLink.download = sFileName;
            document.body.appendChild(oLink);
            oLink.click();
            document.body.removeChild(oLink);
            URL.revokeObjectURL(sUrl);
        }

    });
});