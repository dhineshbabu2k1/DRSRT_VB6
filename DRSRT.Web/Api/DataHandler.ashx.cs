using System;
using System.Diagnostics;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.SessionState;
using DRSRT.Web.Models;
using DRSRT.Web.Repositories;

namespace DRSRT.Web.Api
{
    public class DataHandler : IHttpHandler, IRequiresSessionState
    {
        private static readonly JavaScriptSerializer Json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
        private readonly DrsrtRepository _repo = new DrsrtRepository();

        public bool IsReusable
        {
            get { return false; }
        }

        public void ProcessRequest(HttpContext context)
        {
            var sw = Stopwatch.StartNew();
            context.Response.ContentType = "application/json; charset=utf-8";
            context.Response.Cache.SetCacheability(HttpCacheability.NoCache);

            string action = (context.Request["action"] ?? string.Empty).Trim().ToLowerInvariant();

            try
            {
                if (action == "login")
                {
                    HandleLogin(context, sw);
                    return;
                }

                if (action == "logout")
                {
                    context.Session.Clear();
                    context.Session.Abandon();
                    WriteJson(context, ApiResult<bool>.Ok(true, "Logged out", sw.ElapsedMilliseconds));
                    return;
                }

                if (context.Session["DRSRT_USER"] == null)
                {
                    context.Response.StatusCode = 401;
                    WriteJson(context, ApiResult<object>.Fail("Unauthorized. Please login.", sw.ElapsedMilliseconds));
                    return;
                }

                switch (action)
                {
                    case "summary":
                        var summary = _repo.GetDashboardSummary();
                        WriteJson(context, ApiResult<DashboardSummaryDto>.Ok(summary, "OK", sw.ElapsedMilliseconds));
                        break;

                    case "masters":
                        string mSearch = context.Request["search"];
                        int mLimit = ParseInt(context.Request["limit"], 100);
                        var masters = _repo.GetMasterList(mSearch, mLimit);
                        WriteJson(context, ApiResult<object>.Ok(masters, "OK", sw.ElapsedMilliseconds));
                        break;

                    case "savebank":
                        var entry = new BankEntryDto
                        {
                            BankName = context.Request["bankName"],
                            EntryDate = context.Request["entryDate"],
                            Particulars = context.Request["particulars"],
                            ChequeNo = context.Request["chequeNo"],
                            EntryType = context.Request["entryType"],
                            Amount = ParseDecimal(context.Request["amount"], 0m),
                            LedgerNo = ParseInt(context.Request["ledgerNo"], 0),
                            BillNo = context.Request["billNo"],
                            UserId = Convert.ToString(context.Session["DRSRT_USER"])
                        };
                        int saved = _repo.SaveBank(entry);
                        WriteJson(context, ApiResult<int>.Ok(saved, "Bank entry saved.", sw.ElapsedMilliseconds));
                        break;

                    case "deletebank":
                        string delBank = context.Request["bankName"];
                        int delSlNo = ParseInt(context.Request["slno"], 0);
                        int deleted = _repo.DeleteBank(delBank, delSlNo);
                        WriteJson(context, ApiResult<int>.Ok(deleted, "Bank entry deleted.", sw.ElapsedMilliseconds));
                        break;

                    case "transactions":
                        string tBank = context.Request["bankName"];
                        string tSearch = context.Request["search"];
                        int tLimit = ParseInt(context.Request["limit"], 100);
                        var txns = _repo.GetTransactions(tBank, tSearch, tLimit);
                        WriteJson(context, ApiResult<object>.Ok(txns, "OK", sw.ElapsedMilliseconds));
                        break;

                    default:
                        context.Response.StatusCode = 400;
                        WriteJson(context, ApiResult<object>.Fail("Unknown action: " + action, sw.ElapsedMilliseconds));
                        break;
                }
            }
            catch (Exception ex)
            {
                context.Response.StatusCode = 500;
                WriteJson(context, ApiResult<object>.Fail(ex.Message, sw.ElapsedMilliseconds));
            }
        }

        private void HandleLogin(HttpContext context, Stopwatch sw)
        {
            string userId = (context.Request["userId"] ?? string.Empty).Trim();
            string password = context.Request["password"] ?? string.Empty;

            UserSessionDto session = _repo.AuthenticateUser(userId, password);
            if (session == null)
            {
                context.Response.StatusCode = 401;
                WriteJson(context, ApiResult<object>.Fail("Invalid User ID or Password.", sw.ElapsedMilliseconds));
                return;
            }

            context.Session["DRSRT_USER"] = session.UserId;
            WriteJson(context, ApiResult<UserSessionDto>.Ok(session, "Authenticated", sw.ElapsedMilliseconds));
        }

        private static void WriteJson<T>(HttpContext context, ApiResult<T> payload)
        {
            context.Response.Write(Json.Serialize(payload));
        }

        private static int ParseInt(string raw, int fallback)
        {
            int val;
            return int.TryParse(raw, out val) ? val : fallback;
        }

        private static decimal ParseDecimal(string raw, decimal fallback)
        {
            decimal val;
            return decimal.TryParse(raw, out val) ? val : fallback;
        }
    }
}
