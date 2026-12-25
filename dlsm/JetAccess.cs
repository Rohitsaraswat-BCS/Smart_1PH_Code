using System;
using System.Data;
using System.Data.OleDb;

namespace dlsm
{
    /// <summary>
    /// Jet/ACE cannot keep long-lived pooled connections. Idle forms then fail with
    /// OleDbException 0x80004005 "Unspecified error" on the next Open().
    /// Always dispose the previous connection, disable pooling, and retry after ReleaseObjectPool.
    /// </summary>
    internal static class JetAccess
    {
        public static string Normalize(string connectionString)
        {
            if (string.IsNullOrEmpty(connectionString))
                return connectionString;

            string cs = connectionString.Trim().TrimEnd(';');
            if (cs.IndexOf("OLE DB Services", StringComparison.OrdinalIgnoreCase) < 0)
                cs += ";OLE DB Services=-4";
            if (cs.IndexOf("Mode=", StringComparison.OrdinalIgnoreCase) < 0)
                cs += ";Mode=Share Deny None";
            return cs;
        }

        public static void Close(OleDbConnection con)
        {
            if (con == null)
                return;
            try
            {
                if (con.State != ConnectionState.Closed)
                    con.Close();
            }
            catch
            {
            }
            try
            {
                con.Dispose();
            }
            catch
            {
            }
        }

        public static void ReleasePool()
        {
            try
            {
                OleDbConnection.ReleaseObjectPool();
            }
            catch
            {
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        public static OleDbConnection EnsureOpen(string connectionString, OleDbConnection existing)
        {
            if (existing != null)
            {
                try
                {
                    if (existing.State == ConnectionState.Open)
                        return existing;
                    if (existing.State == ConnectionState.Closed)
                    {
                        try
                        {
                            existing.Open();
                            return existing;
                        }
                        catch
                        {
                            Close(existing);
                        }
                    }
                    else
                    {
                        Close(existing);
                    }
                }
                catch
                {
                    Close(existing);
                }
            }

            return Open(connectionString, null);
        }

        public static OleDbConnection Open(string connectionString, OleDbConnection existing)
        {
            Close(existing);
            string cs = Normalize(connectionString);
            Exception last = null;

            for (int attempt = 0; attempt < 3; attempt++)
            {
                OleDbConnection con = new OleDbConnection(cs);
                try
                {
                    con.Open();
                    return con;
                }
                catch (Exception ex)
                {
                    last = ex;
                    Close(con);
                    ReleasePool();
                    System.Threading.Thread.Sleep(200 * (attempt + 1));
                }
            }

            if (last != null)
                throw last;
            throw new InvalidOperationException("Could not open the Access database.");
        }
    }
}
