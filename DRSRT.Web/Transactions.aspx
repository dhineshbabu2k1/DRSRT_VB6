<%@ Page Title="Transactions" Language="C#" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Transactions.aspx.cs" Inherits="DRSRT.Web.Transactions" EnableViewState="false" %>
<asp:Content ID="HeadC" ContentPlaceHolderID="HeadContent" runat="server" />
<asp:Content ID="MainC" ContentPlaceHolderID="MainContent" runat="server">
    <div class="card">
        <div class="row">
            <div class="field"><label>Bank / Bookmark</label><input id="txBank" type="text" placeholder="Optional bank filter" /></div>
            <div class="field"><label>Search</label><input id="txSearch" type="text" placeholder="Name, particulars, head..." /></div>
            <div class="field" style="max-width:110px;"><label>Limit</label><input id="txLimit" type="number" value="100" min="1" max="500" /></div>
            <button type="button" class="btn" onclick="loadTxns()">Load</button>
        </div>
        <div id="txStatus" class="status-bar"></div>
    </div>

    <div class="card">
        <table>
            <thead>
                <tr>
                    <th>Date</th>
                    <th>A/C</th>
                    <th>Name</th>
                    <th>Head</th>
                    <th>Particulars</th>
                    <th class="num">Receipt</th>
                    <th class="num">Payment</th>
                    <th>By</th>
                </tr>
            </thead>
            <tbody id="txBody"></tbody>
        </table>
    </div>

    <script>
        function loadTxns() {
            DRSRT.status("txStatus", "Querying DAYBOOK...", false);
            DRSRT.api("transactions", {
                bankName: DRSRT.qs("txBank").value,
                search: DRSRT.qs("txSearch").value,
                limit: DRSRT.qs("txLimit").value
            }).then(function (r) {
                if (!r || !r.Success) {
                    DRSRT.status("txStatus", (r && r.Message) || "Failed.", true);
                    return;
                }
                DRSRT.qs("txBody").innerHTML = (r.Data || []).map(function (t) {
                    return "<tr><td>" + DRSRT.esc(t.EntryDate) + "</td>" +
                        "<td>" + t.AcNo + "</td>" +
                        "<td>" + DRSRT.esc(t.Name) + "</td>" +
                        "<td>" + DRSRT.esc(t.AcHead) + "</td>" +
                        "<td>" + DRSRT.esc(t.Particulars) + "</td>" +
                        "<td class='num'>" + DRSRT.fmt(t.Receipt) + "</td>" +
                        "<td class='num'>" + DRSRT.fmt(t.Payment) + "</td>" +
                        "<td>" + DRSRT.esc(t.EnteredBy) + "</td></tr>";
                }).join("");
                DRSRT.status("txStatus", "Loaded " + (r.Data ? r.Data.length : 0) + " rows in " + (r.ElapsedMs || 0) + " ms", false);
            }).catch(function (err) {
                DRSRT.status("txStatus", err.message || "Error.", true);
            });
        }
        document.addEventListener("DOMContentLoaded", loadTxns);
    </script>
</asp:Content>
