using System;
using System.Collections.Generic;

namespace DRSRT.Web.Models
{
    public class ApiResult<T>
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public T Data { get; set; }
        public long ElapsedMs { get; set; }

        public static ApiResult<T> Ok(T data, string message = "OK", long elapsedMs = 0)
        {
            return new ApiResult<T>
            {
                Success = true,
                Message = message,
                Data = data,
                ElapsedMs = elapsedMs
            };
        }

        public static ApiResult<T> Fail(string message, long elapsedMs = 0)
        {
            return new ApiResult<T>
            {
                Success = false,
                Message = message,
                Data = default(T),
                ElapsedMs = elapsedMs
            };
        }
    }

    public class UserSessionDto
    {
        public string UserId { get; set; }
        public DateTime AuthenticatedAtUtc { get; set; }
    }

    public class DashboardSummaryDto
    {
        public string LatestDate { get; set; }
        public decimal TotalReceipts { get; set; }
        public decimal TotalPayments { get; set; }
        public decimal ClosingBalance { get; set; }
        public int BankCount { get; set; }
        public decimal BankNetBalance { get; set; }
        public int TotalDaybookRows { get; set; }
    }

    public class MasterItemDto
    {
        public string BankName { get; set; }
        public int LastSlNo { get; set; }
        public decimal Balance { get; set; }
        public int TxnCount { get; set; }
    }

    public class BankEntryDto
    {
        public string BankName { get; set; }
        public string EntryDate { get; set; }
        public string Particulars { get; set; }
        public string ChequeNo { get; set; }
        public string EntryType { get; set; } // "DEP" or "WD"
        public decimal Amount { get; set; }
        public int LedgerNo { get; set; }
        public string BillNo { get; set; }
        public string UserId { get; set; }
    }

    public class TransactionDto
    {
        public int AcNo { get; set; }
        public string BillNo { get; set; }
        public string Name { get; set; }
        public string EntryDate { get; set; }
        public decimal Receipt { get; set; }
        public decimal Payment { get; set; }
        public string Particulars { get; set; }
        public string AcHead { get; set; }
        public string Bookmark { get; set; }
        public string EnteredBy { get; set; }
    }
}
