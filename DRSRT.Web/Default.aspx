<%@ Page Title="Dashboard" Language="C#" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Default.aspx.cs" Inherits="DRSRT.Web.Default" EnableViewState="false" %>
<asp:Content ID="HeadC" ContentPlaceHolderID="HeadContent" runat="server" />
<asp:Content ID="MainC" ContentPlaceHolderID="MainContent" runat="server">
    <div class="grid-kpi">
        <div class="card"><div class="kpi-label">Closing Balance</div><div id="kpiClosing" class="kpi-value">--</div></div>
        <div class="card"><div class="kpi-label">Total Receipts</div><div id="kpiReceipts" class="kpi-value">--</div></div>
        <div class="card"><div class="kpi-label">Total Payments</div><div id="kpiPayments" class="kpi-value">--</div></div>
        <div class="card"><div class="kpi-label">Bank Net Balance</div><div id="kpiBankNet" class="kpi-value">--</div></div>
        <div class="card"><div class="kpi-label">Latest DB Date</div><div id="kpiDate" class="kpi-value">--</div></div>
        <div class="card"><div class="kpi-label">Active Banks / Rows</div><div id="kpiCounts" class="kpi-value">--</div></div>
    </div>

    <div class="card">
        <div class="row" style="justify-content:space-between;align-items:center;">
            <h3 style="margin:0;">Bank Summary</h3>
            <button type="button" class="btn btn-secondary" onclick="loadDashboard()">Refresh</button>
        </div>
        <div id="dashStatus" class="status-bar"></div>
        <table style="margin-top:10px;">
            <thead>
                <tr>
                    <th>Bank Name</th>
                    <th class="num">Last SLNO</th>
                    <th class="num">Txn Count</th>
                    <th class="num">Balance</th>
                </tr>
            </thead>
            <tbody id="dashBanksBody"></tbody>
        </table>
    </div>

    <script>
        function loadDashboard() {
            DRSRT.status("dashStatus", "Loading summary...", false);
            Promise.all([
                DRSRT.api("summary"),
                DRSRT.api("masters", { limit: 25 })
            ]).then(function (results) {
                var s = results[0], m = results[1];
                if (s && s.Success && s.Data) {
                    DRSRT.qs("kpiClosing").textContent = DRSRT.fmt(s.Data.ClosingBalance);
                    DRSRT.qs("kpiReceipts").textContent = DRSRT.fmt(s.Data.TotalReceipts);
                    DRSRT.qs("kpiPayments").textContent = DRSRT.fmt(s.Data.TotalPayments);
                    DRSRT.qs("kpiBankNet").textContent = DRSRT.fmt(s.Data.BankNetBalance);
                    DRSRT.qs("kpiDate").textContent = s.Data.LatestDate || "-";
                    DRSRT.qs("kpiCounts").textContent = s.Data.BankCount + " / " + s.Data.TotalDaybookRows;
                }
                if (m && m.Success && Array.isArray(m.Data)) {
                    DRSRT.qs("dashBanksBody").innerHTML = m.Data.map(function (b) {
                        return "<tr><td>" + DRSRT.esc(b.BankName) + "</td>" +
                            "<td class='num'>" + b.LastSlNo + "</td>" +
                            "<td class='num'>" + b.TxnCount + "</td>" +
                            "<td class='num'>" + DRSRT.fmt(b.Balance) + "</td></tr>";
                    }).join("");
                }
                DRSRT.status("dashStatus", "Loaded in " + (s.ElapsedMs || 0) + " ms", false);
            }).catch(function (err) {
                DRSRT.status("dashStatus", err.message || "Error loading dashboard.", true);
            });
        }
        document.addEventListener("DOMContentLoaded", loadDashboard);
    </script>
</asp:Content>
