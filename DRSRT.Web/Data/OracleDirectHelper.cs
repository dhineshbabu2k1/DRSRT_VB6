using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.OleDb;

namespace DRSRT.Web.Data
{
    public sealed class OracleCommandSpec
    {
        public string Sql { get; set; }
        public OleDbParameter[] Parameters { get; set; }

        public OracleCommandSpec(string sql, params OleDbParameter[] parameters)
        {
            Sql = sql;
            Parameters = parameters ?? new OleDbParameter[0];
        }
    }

    public static class OracleDirectHelper
    {
        public const int DefaultCommandTimeoutSeconds = 8;

        public static string GetConnectionString()
        {
            var cs = ConfigurationManager.ConnectionStrings["OracleDirect"];
            if (cs == null || string.IsNullOrWhiteSpace(cs.ConnectionString))
            {
                throw new InvalidOperationException("Connection string 'OracleDirect' is not configured in Web.config.");
            }
            return cs.ConnectionString;
        }

        public static OleDbParameter Param(string name, OleDbType type, object value)
        {
            var p = new OleDbParameter(name, type);
            p.Value = value ?? DBNull.Value;
            return p;
        }

        public static DataTable ExecuteQuery(string sql, params OleDbParameter[] parameters)
        {
            using (var conn = new OleDbConnection(GetConnectionString()))
            using (var cmd = new OleDbCommand(sql, conn))
            using (var da = new OleDbDataAdapter(cmd))
            {
                cmd.CommandType = CommandType.Text;
                cmd.CommandTimeout = DefaultCommandTimeoutSeconds;
                AttachParameters(cmd, parameters);
                var dt = new DataTable();
                conn.Open();
                da.Fill(dt);
                return dt;
            }
        }

        public static object ExecuteScalar(string sql, params OleDbParameter[] parameters)
        {
            using (var conn = new OleDbConnection(GetConnectionString()))
            using (var cmd = new OleDbCommand(sql, conn))
            {
                cmd.CommandType = CommandType.Text;
                cmd.CommandTimeout = DefaultCommandTimeoutSeconds;
                AttachParameters(cmd, parameters);
                conn.Open();
                return cmd.ExecuteScalar();
            }
        }

        public static int ExecuteNonQuery(string sql, params OleDbParameter[] parameters)
        {
            using (var conn = new OleDbConnection(GetConnectionString()))
            using (var cmd = new OleDbCommand(sql, conn))
            {
                cmd.CommandType = CommandType.Text;
                cmd.CommandTimeout = DefaultCommandTimeoutSeconds;
                AttachParameters(cmd, parameters);
                conn.Open();
                return cmd.ExecuteNonQuery();
            }
        }

        public static int ExecuteTransaction(IEnumerable<OracleCommandSpec> commands)
        {
            if (commands == null)
            {
                throw new ArgumentNullException("commands");
            }

            int totalAffected = 0;
            using (var conn = new OleDbConnection(GetConnectionString()))
            {
                conn.Open();
                using (var tx = conn.BeginTransaction())
                {
                    try
                    {
                        foreach (var spec in commands)
                        {
                            if (spec == null || string.IsNullOrWhiteSpace(spec.Sql))
                            {
                                continue;
                            }

                            using (var cmd = new OleDbCommand(spec.Sql, conn, tx))
                            {
                                cmd.CommandType = CommandType.Text;
                                cmd.CommandTimeout = DefaultCommandTimeoutSeconds;
                                AttachParameters(cmd, spec.Parameters);
                                totalAffected += cmd.ExecuteNonQuery();
                            }
                        }

                        tx.Commit();
                        return totalAffected;
                    }
                    catch
                    {
                        try { tx.Rollback(); } catch { }
                        throw;
                    }
                }
            }
        }

        private static void AttachParameters(OleDbCommand cmd, OleDbParameter[] parameters)
        {
            if (parameters == null || parameters.Length == 0)
            {
                return;
            }

            for (int i = 0; i < parameters.Length; i++)
            {
                if (parameters[i] != null)
                {
                    cmd.Parameters.Add(parameters[i]);
                }
            }
        }
    }
}
