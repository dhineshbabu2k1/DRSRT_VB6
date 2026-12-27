using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using System.Text;
using DRSRT.Web.Data;
using DRSRT.Web.Models;
using DRSRT.Web.Services;

namespace DRSRT.Web.Repositories
{
    public class DrsrtRepository
    {
        private const string CachePrefixSummary = "drsrt:summary";
        private const string CachePrefixMasters = "drsrt:masters:";

        public UserSessionDto AuthenticateUser(string userId, string password)
        {
            if (string.IsNullOrWhiteSpace(userId) || string.IsNullOrEmpty(password))
            {
                return null;
            }

            const string sql = "SELECT USERID, PASSWORD FROM PASSWORD WHERE UPPER(TRIM(USERID)) = UPPER(TRIM(?)) AND ROWNUM <= 1";
            DataTable dt = OracleDirectHelper.ExecuteQuery(
                sql,
                OracleDirectHelper.Param("p_userid", OleDbType.VarChar, userId.Trim())
            );

            if (dt.Rows.Count == 0)
            {
                return null;
            }

            string storedPassword = Convert.ToString(dt.Rows[0]["PASSWORD"]) ?? string.Empty;
            string vb6Encoded = EncodeVb6Password(password);

            if (!string.Equals(storedPassword, password, StringComparison.Ordinal) &&
                !string.Equals(storedPassword, vb6Encoded, StringComparison.Ordinal))
            {
                return null;
            }

            return new UserSessionDto
            {
                UserId = Convert.ToString(dt.Rows[0]["USERID"]).Trim(),
                AuthenticatedAtUtc = DateTime.UtcNow
            };
        }

        public DashboardSummaryDto GetDashboardSummary()
        {
            return CacheService.GetOrAdd(CachePrefixSummary, () =>
            {
                const string daybookSql =
                    "SELECT TO_CHAR(MAX(DAT), 'DD-MON-YYYY') AS DBDT, " +
                    "NVL(SUM(RECEIPT), 0) AS TOTAL_RECEIPT, " +
                    "NVL(SUM(PAYMENT), 0) AS TOTAL_PAYMENT, " +
                    "NVL(SUM(RECEIPT - PAYMENT), 0) AS CLOSING_BAL, " +
                    "COUNT(*) AS ROW_CNT " +
                    "FROM DAYBOOK";

                const string bankSql =
                    "SELECT COUNT(DISTINCT BANKNAME) AS BANK_CNT, " +
                    "NVL(SUM(DEP - WD), 0) AS BANK_NET " +
                    "FROM IOBSB";

                DataTable dbDt = OracleDirectHelper.ExecuteQuery(daybookSql);
                DataTable bkDt = OracleDirectHelper.ExecuteQuery(bankSql);

                var summary = new DashboardSummaryDto();
                if (dbDt.Rows.Count > 0)
                {
                    DataRow r = dbDt.Rows[0];
                    summary.LatestDate = r["DBDT"] == DBNull.Value ? "-" : Convert.ToString(r["DBDT"]);
                    summary.TotalReceipts = ToDecimal(r["TOTAL_RECEIPT"]);
                    summary.TotalPayments = ToDecimal(r["TOTAL_PAYMENT"]);
                    summary.ClosingBalance = ToDecimal(r["CLOSING_BAL"]);
                    summary.TotalDaybookRows = ToInt(r["ROW_CNT"]);
                }

                if (bkDt.Rows.Count > 0)
                {
                    DataRow r = bkDt.Rows[0];
                    summary.BankCount = ToInt(r["BANK_CNT"]);
                    summary.BankNetBalance = ToDecimal(r["BANK_NET"]);
                }

                return summary;
            }, 30);
        }

        public List<MasterItemDto> GetMasterList(string search = null, int maxRows = 100)
        {
            int limit = ClampRows(maxRows, 1, 500);
            string term = (search ?? string.Empty).Trim();
            string cacheKey = CachePrefixMasters + term.ToUpperInvariant() + ":" + limit;

            return CacheService.GetOrAdd(cacheKey, () =>
            {
                var parameters = new List<OleDbParameter>();
                var sql = new StringBuilder();
                sql.Append("SELECT * FROM (");
                sql.Append("SELECT NVL(BANKNAME, 'UNKNOWN') AS BANKNAME, ");
                sql.Append("NVL(MAX(SLNO), 0) AS LAST_SLNO, ");
                sql.Append("NVL(SUM(DEP - WD), 0) AS BALANCE, ");
                sql.Append("COUNT(*) AS TXN_COUNT ");
                sql.Append("FROM IOBSB ");

                if (!string.IsNullOrEmpty(term))
                {
                    sql.Append("WHERE UPPER(BANKNAME) LIKE UPPER(?) ");
                    parameters.Add(OracleDirectHelper.Param("p_search", OleDbType.VarChar, "%" + term + "%"));
                }

                sql.Append("GROUP BY BANKNAME ORDER BY BANKNAME");
                sql.Append(") WHERE ROWNUM <= ?");
                parameters.Add(OracleDirectHelper.Param("p_limit", OleDbType.Integer, limit));

                DataTable dt = OracleDirectHelper.ExecuteQuery(sql.ToString(), parameters.ToArray());
                var list = new List<MasterItemDto>(dt.Rows.Count);
                foreach (DataRow row in dt.Rows)
                {
                    list.Add(new MasterItemDto
                    {
                        BankName = Convert.ToString(row["BANKNAME"]),
                        LastSlNo = ToInt(row["LAST_SLNO"]),
                        Balance = ToDecimal(row["BALANCE"]),
                        TxnCount = ToInt(row["TXN_COUNT"])
                    });
                }
                return list;
            }, 30);
        }

        public int SaveBank(BankEntryDto entry)
        {
            if (entry == null)
            {
                throw new ArgumentNullException("entry");
            }
            if (string.IsNullOrWhiteSpace(entry.BankName))
            {
                throw new ArgumentException("Bank name is required.");
            }
            if (entry.Amount <= 0)
            {
                throw new ArgumentException("Amount must be greater than zero.");
            }

            string bankName = entry.BankName.Trim().ToUpperInvariant();
            string entryType = string.Equals(entry.EntryType, "WD", StringComparison.OrdinalIgnoreCase) ? "WD" : "DEP";
            DateTime dtValue;
            if (!DateTime.TryParse(entry.EntryDate, out dtValue))
            {
                dtValue = DateTime.Today;
            }
            string oracleDateStr = dtValue.ToString("dd-MMM-yy").ToUpperInvariant();
            string particulars = string.IsNullOrWhiteSpace(entry.Particulars) ? entryType : entry.Particulars.Trim();
            string chqNo = (entry.ChequeNo ?? string.Empty).Trim();
            string billNo = (entry.BillNo ?? string.Empty).Trim();
            string userId = string.IsNullOrWhiteSpace(entry.UserId) ? "WEB" : entry.UserId.Trim();

            object nextSlObj = OracleDirectHelper.ExecuteScalar("SELECT NVL(MAX(SLNO), 0) + 1 FROM IOBSB");
            int nextSlNo = ToInt(nextSlObj);

            object balObj = OracleDirectHelper.ExecuteScalar(
                "SELECT NVL(SUM(DEP - WD), 0) FROM IOBSB WHERE UPPER(BANKNAME) = UPPER(?)",
                OracleDirectHelper.Param("p_bank", OleDbType.VarChar, bankName)
            );
            decimal currentBal = ToDecimal(balObj);

            decimal depAmt = entryType == "DEP" ? entry.Amount : 0m;
            decimal wdAmt = entryType == "WD" ? entry.Amount : 0m;
            decimal newBal = currentBal + depAmt - wdAmt;

            decimal daybookReceipt = entryType == "WD" ? entry.Amount : 0m;
            decimal daybookPayment = entryType == "DEP" ? entry.Amount : 0m;

            var commands = new List<OracleCommandSpec>
            {
                new OracleCommandSpec(
                    "INSERT INTO IOBSB (DAT, PARTICULARS, CHQNO, DEP, WD, BAL, BANKNAME, SLNO) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                    OracleDirectHelper.Param("p_dat", OleDbType.VarChar, oracleDateStr),
                    OracleDirectHelper.Param("p_part", OleDbType.VarChar, particulars),
                    OracleDirectHelper.Param("p_chq", OleDbType.VarChar, chqNo),
                    OracleDirectHelper.Param("p_dep", OleDbType.Decimal, depAmt),
                    OracleDirectHelper.Param("p_wd", OleDbType.Decimal, wdAmt),
                    OracleDirectHelper.Param("p_bal", OleDbType.Decimal, newBal),
                    OracleDirectHelper.Param("p_bank", OleDbType.VarChar, bankName),
                    OracleDirectHelper.Param("p_slno", OleDbType.Integer, nextSlNo)
                ),
                new OracleCommandSpec(
                    "INSERT INTO DAYBOOK (ACNO, BILLNO, LNO, NAME, SLNO, RECEIPT, PAYMENT, ENTBY, PARTICULARS, DAT, ACHEAD, BOOKMARK, SYSNAM) " +
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    OracleDirectHelper.Param("p_acno", OleDbType.Integer, entry.LedgerNo),
                    OracleDirectHelper.Param("p_bill", OleDbType.VarChar, billNo),
                    OracleDirectHelper.Param("p_lno", OleDbType.Integer, entry.LedgerNo),
                    OracleDirectHelper.Param("p_name", OleDbType.VarChar, bankName),
                    OracleDirectHelper.Param("p_slno", OleDbType.Integer, nextSlNo),
                    OracleDirectHelper.Param("p_rec", OleDbType.Decimal, daybookReceipt),
                    OracleDirectHelper.Param("p_pay", OleDbType.Decimal, daybookPayment),
                    OracleDirectHelper.Param("p_entby", OleDbType.VarChar, userId),
                    OracleDirectHelper.Param("p_part", OleDbType.VarChar, particulars),
                    OracleDirectHelper.Param("p_dat", OleDbType.VarChar, oracleDateStr),
                    OracleDirectHelper.Param("p_achead", OleDbType.VarChar, "BANK A/C"),
                    OracleDirectHelper.Param("p_bookmark", OleDbType.VarChar, bankName),
                    OracleDirectHelper.Param("p_sysnam", OleDbType.VarChar, "WEB")
                )
            };

            int affected = OracleDirectHelper.ExecuteTransaction(commands);
            InvalidateCaches();
            return affected;
        }

        public int DeleteBank(string bankName, int slno)
        {
            if (string.IsNullOrWhiteSpace(bankName))
            {
                throw new ArgumentException("Bank name is required.");
            }
            if (slno <= 0)
            {
                throw new ArgumentException("Valid SLNO is required.");
            }

            string cleanBank = bankName.Trim();
            var commands = new List<OracleCommandSpec>
            {
                new OracleCommandSpec(
                    "DELETE FROM IOBSB WHERE UPPER(BANKNAME) = UPPER(?) AND SLNO = ?",
                    OracleDirectHelper.Param("p_bank", OleDbType.VarChar, cleanBank),
                    OracleDirectHelper.Param("p_slno", OleDbType.Integer, slno)
                )
            };

            int affected = OracleDirectHelper.ExecuteTransaction(commands);
            InvalidateCaches();
            return affected;
        }

        public List<TransactionDto> GetTransactions(string bankName = null, string search = null, int maxRows = 100)
        {
            int limit = ClampRows(maxRows, 1, 500);
            var parameters = new List<OleDbParameter>();
            var sql = new StringBuilder();

            sql.Append("SELECT * FROM (");
            sql.Append("SELECT NVL(ACNO, 0) AS ACNO, ");
            sql.Append("NVL(BILLNO, '') AS BILLNO, ");
            sql.Append("NVL(NAME, '') AS NAME, ");
            sql.Append("TO_CHAR(DAT, 'DD-MON-YYYY') AS ENTRY_DATE, ");
            sql.Append("NVL(RECEIPT, 0) AS RECEIPT, ");
            sql.Append("NVL(PAYMENT, 0) AS PAYMENT, ");
            sql.Append("NVL(PARTICULARS, '') AS PARTICULARS, ");
            sql.Append("NVL(ACHEAD, '') AS ACHEAD, ");
            sql.Append("NVL(BOOKMARK, '') AS BOOKMARK, ");
            sql.Append("NVL(ENTBY, '') AS ENTBY ");
            sql.Append("FROM DAYBOOK WHERE 1 = 1 ");

            if (!string.IsNullOrWhiteSpace(bankName))
            {
                sql.Append("AND UPPER(BOOKMARK) = UPPER(?) ");
                parameters.Add(OracleDirectHelper.Param("p_bank", OleDbType.VarChar, bankName.Trim()));
            }

            if (!string.IsNullOrWhiteSpace(search))
            {
                string like = "%" + search.Trim() + "%";
                sql.Append("AND (UPPER(NAME) LIKE UPPER(?) OR UPPER(PARTICULARS) LIKE UPPER(?) OR UPPER(ACHEAD) LIKE UPPER(?)) ");
                parameters.Add(OracleDirectHelper.Param("p_s1", OleDbType.VarChar, like));
                parameters.Add(OracleDirectHelper.Param("p_s2", OleDbType.VarChar, like));
                parameters.Add(OracleDirectHelper.Param("p_s3", OleDbType.VarChar, like));
            }

            sql.Append("ORDER BY DAT DESC, SLNO DESC");
            sql.Append(") WHERE ROWNUM <= ?");
            parameters.Add(OracleDirectHelper.Param("p_limit", OleDbType.Integer, limit));

            DataTable dt = OracleDirectHelper.ExecuteQuery(sql.ToString(), parameters.ToArray());
            var list = new List<TransactionDto>(dt.Rows.Count);
            foreach (DataRow row in dt.Rows)
            {
                list.Add(new TransactionDto
                {
                    AcNo = ToInt(row["ACNO"]),
                    BillNo = Convert.ToString(row["BILLNO"]),
                    Name = Convert.ToString(row["NAME"]),
                    EntryDate = Convert.ToString(row["ENTRY_DATE"]),
                    Receipt = ToDecimal(row["RECEIPT"]),
                    Payment = ToDecimal(row["PAYMENT"]),
                    Particulars = Convert.ToString(row["PARTICULARS"]),
                    AcHead = Convert.ToString(row["ACHEAD"]),
                    Bookmark = Convert.ToString(row["BOOKMARK"]),
                    EnteredBy = Convert.ToString(row["ENTBY"])
                });
            }
            return list;
        }

        private static void InvalidateCaches()
        {
            CacheService.Remove(CachePrefixSummary);
            CacheService.RemoveByPrefix(CachePrefixMasters);
        }

        private static string EncodeVb6Password(string plain)
        {
            if (string.IsNullOrEmpty(plain))
            {
                return string.Empty;
            }
            var sb = new StringBuilder(plain.Length);
            for (int i = 0; i < plain.Length; i++)
            {
                sb.Append((char)(plain[i] + 21));
            }
            return sb.ToString();
        }

        private static int ClampRows(int value, int min, int max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }

        private static int ToInt(object val)
        {
            if (val == null || val == DBNull.Value) return 0;
            int result;
            return int.TryParse(Convert.ToString(val), out result) ? result : 0;
        }

        private static decimal ToDecimal(object val)
        {
            if (val == null || val == DBNull.Value) return 0m;
            decimal result;
            return decimal.TryParse(Convert.ToString(val), out result) ? result : 0m;
        }
    }
}
