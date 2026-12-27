<%@ Page Title="Bank Master" Language="C#" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Master.aspx.cs" Inherits="DRSRT.Web.Master" EnableViewState="false" %>
<asp:Content ID="HeadC" ContentPlaceHolderID="HeadContent" runat="server" />
<asp:Content ID="MainC" ContentPlaceHolderID="MainContent" runat="server">
    <div class="card">
        <h3 style="margin-top:0;">Save Bank Entry (IOBSB + DAYBOOK)</h3>
        <div class="row">
            <div class="field"><label>Bank Name</label><input id="bkName" type="text" placeholder="IOB / SBI / IB" /></div>
            <div class="field"><label>Date</label><input id="bkDate" type="date" /></div>
            <div class="field"><label>Type</label><select id="bkType"><option value="DEP">Deposit</option><option value="WD">Withdraw</option></select></div>
            <div class="field"><label>Amount</label><input id="bkAmount" type="number" step="0.01" min="0.01" /></div>
            <div class="field"><label>Cheque No</label><input id="bkChq" type="text" /></div>
            <div class="field"><label>Particulars</label><input id="bkPart" type="text" /></div>
            <button type="button" class="btn" onclick="saveBank()">Save Entry</button>
        </div>
        <div id="masterStatus" class="status-bar"></div>
    </div>

    <div class="card">
        <div class="row" style="margin-bottom:10px;">
            <div class="field"><label>Filter Bank</label><input id="bkSearch" type="text" placeholder="Search bank..." /></div>
            <button type="button" class="btn btn-secondary" onclick="loadMasters()">Search</button>
        </div>
        <table>
            <thead>
                <tr>
                    <th>Bank Name</th>
                    <th class="num">Last SLNO</th>
                    <th class="num">Txns</th>
                    <th class="num">Balance</th>
                    <th class="num">Action</th>
                </tr>
            </thead>
            <tbody id="masterBody"></tbody>
        </table>
    </div>

    <script>
        function loadMasters() {
            DRSRT.api("masters", { search: DRSRT.qs("bkSearch").value, limit: 100 })
                .then(function (r) {
                    if (!r || !r.Success) {
                        DRSRT.status("masterStatus", (r && r.Message) || "Load failed.", true);
                        return;
                    }
                    DRSRT.qs("masterBody").innerHTML = (r.Data || []).map(function (b) {
                        return "<tr><td>" + DRSRT.esc(b.BankName) + "</td>" +
                            "<td class='num'>" + b.LastSlNo + "</td>" +
                            "<td class='num'>" + b.TxnCount + "</td>" +
                            "<td class='num'>" + DRSRT.fmt(b.Balance) + "</td>" +
                            "<td class='num'><button type='button' class='btn btn-danger' onclick=\"deleteLast('" + DRSRT.esc(b.BankName) + "'," + b.LastSlNo + ")\">Delete Last</button></td></tr>";
                    }).join("");
                });
        }

        function saveBank() {
            DRSRT.api("saveBank", {
                bankName: DRSRT.qs("bkName").value,
                entryDate: DRSRT.qs("bkDate").value,
                entryType: DRSRT.qs("bkType").value,
                amount: DRSRT.qs("bkAmount").value,
                chequeNo: DRSRT.qs("bkChq").value,
                particulars: DRSRT.qs("bkPart").value
            }, "POST").then(function (r) {
                DRSRT.status("masterStatus", r.Message, !r.Success);
                if (r.Success) loadMasters();
            });
        }

        function deleteLast(bankName, slno) {
            if (!confirm("Delete SLNO " + slno + " for " + bankName + "?")) return;
            DRSRT.api("deleteBank", { bankName: bankName, slno: slno }, "POST")
                .then(function (r) {
                    DRSRT.status("masterStatus", r.Message, !r.Success);
                    if (r.Success) loadMasters();
                });
        }

        document.addEventListener("DOMContentLoaded", function () {
            DRSRT.qs("bkDate").valueAsDate = new Date();
            loadMasters();
        });
    </script>
</asp:Content>
