using System;
using System.Data;
using System.Data.OleDb;

namespace ZooManagementApp.DataAccess
{
    public static class DatabaseHelper
    {
        private static readonly string ConnectionString =
            @"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=ZooManagementSystem.accdb;";

        // SELECT sorguları için tablo döndürür
        public static DataTable ExecuteQuery(string query, params OleDbParameter[] parameters)
        {
            using (OleDbConnection conn = new OleDbConnection(ConnectionString))
            using (OleDbCommand cmd = new OleDbCommand(query, conn))
            {
                if (parameters != null && parameters.Length > 0)
                    cmd.Parameters.AddRange(parameters);

                using (OleDbDataAdapter adapter = new OleDbDataAdapter(cmd))
                {
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);
                    return dt;
                }
            }
        }

        // INSERT, UPDATE, DELETE sorguları için etkilenen satır sayısını döndürür
        public static int ExecuteNonQuery(string query, params OleDbParameter[] parameters)
        {
            using (OleDbConnection conn = new OleDbConnection(ConnectionString))
            using (OleDbCommand cmd = new OleDbCommand(query, conn))
            {
                if (parameters != null && parameters.Length > 0)
                    cmd.Parameters.AddRange(parameters);

                conn.Open();
                return cmd.ExecuteNonQuery();
            }
        }

        // Dashboard kartlarındaki COUNT(*) gibi tekil değerleri döndürür
        public static object ExecuteScalar(string query, params OleDbParameter[] parameters)
        {
            using (OleDbConnection conn = new OleDbConnection(ConnectionString))
            using (OleDbCommand cmd = new OleDbCommand(query, conn))
            {
                if (parameters != null && parameters.Length > 0)
                    cmd.Parameters.AddRange(parameters);

                conn.Open();
                return cmd.ExecuteScalar();
            }
        }
    }
}