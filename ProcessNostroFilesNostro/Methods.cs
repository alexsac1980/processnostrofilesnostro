using System;
using System.Collections.Generic;
using System.Text;
using System.Data;
using System.Data.SqlClient;
using System.Configuration;

namespace ProcessNostroFilesNostro
{
    public static class Methods
    {
        //
        // Fill DataTable
        //
        public static DataTable FillTable(string cmdString)
        {
            SqlDataAdapter da = new SqlDataAdapter();
            SqlConnection conn = new SqlConnection(ConfigurationManager.AppSettings["HomeConnection"].ToString());
            SqlCommand sqlCmd;
            DataTable dt = new DataTable();
            sqlCmd = new SqlCommand(cmdString, conn);
            sqlCmd.CommandTimeout = 600;
            da.SelectCommand = sqlCmd;
            da.Fill(dt);
            return dt;
        }
        //
        // Performs a sql non query command
        //
        public static Double GetDouble(string cmdString)
        {
            SqlConnection conn = new SqlConnection(ConfigurationManager.AppSettings["HomeConnection"].ToString());
            SqlCommand sqlCmd;
            sqlCmd = new SqlCommand(cmdString, conn);
            conn.Open();
            object result = Convert.ToDouble(sqlCmd.ExecuteScalar());
            conn.Close();
            double result1 = Convert.IsDBNull(result) ? 0 : Convert.ToDouble(result);
            return result1;
        }
        public static DateTime  GetDate(string cmdString)
        {
            SqlConnection conn = new SqlConnection(ConfigurationManager.AppSettings["HomeConnection"].ToString());
            SqlCommand sqlCmd;
            sqlCmd = new SqlCommand(cmdString, conn);
            conn.Open();
            object result =  sqlCmd.ExecuteScalar();
            conn.Close();
            DateTime  result1 = Convert.IsDBNull(result) ? DateTime.MinValue : Convert.ToDateTime(result);
            return result1;
        }
        public static string GetString(string cmdString)
        {
            SqlConnection conn = new SqlConnection(ConfigurationManager.AppSettings["HomeConnection"].ToString());
            SqlCommand sqlCmd;
            sqlCmd = new SqlCommand(cmdString, conn);
            conn.Open();
            string result = sqlCmd.ExecuteScalar().ToString();
            conn.Close();
            return result;
        }
        public static int GetInt(string cmdString)
        {
            SqlConnection conn = new SqlConnection(ConfigurationManager.AppSettings["HomeConnection"].ToString());
            SqlCommand sqlCmd;
            sqlCmd = new SqlCommand(cmdString, conn);
            conn.Open();
            object ivalue = sqlCmd.ExecuteScalar();
            int result = Convert.IsDBNull(ivalue) ? 0 : Convert.ToInt32(ivalue);
            conn.Close();
            return result;
        }
        public static long  GetLong(string cmdString)
        {
            SqlConnection conn = new SqlConnection(ConfigurationManager.AppSettings["HomeConnection"].ToString());
            SqlCommand sqlCmd;
            sqlCmd = new SqlCommand(cmdString, conn);
            conn.Open();
            object ivalue = sqlCmd.ExecuteScalar();
            long result = Convert.IsDBNull(ivalue) ? 0 : Convert.ToInt64(sqlCmd.ExecuteScalar());
            conn.Close();
            return result;
        }
        //
        // Performs a sql non query command
        //
        public static void ExecNonQuery(string cmdString)
        {
            SqlConnection conn = new SqlConnection(ConfigurationManager.AppSettings["HomeConnection"].ToString());
            conn.Open();
            SqlCommand sqlCmd = new SqlCommand(cmdString, conn);
            sqlCmd.CommandTimeout = 300;
            sqlCmd.ExecuteNonQuery();
            conn.Close();
            return;
        }
        public static void ExecNonQueryOut(string cmdString)
        {
            SqlConnection conn = new SqlConnection(ConfigurationManager.AppSettings["OutConnection"].ToString());
            conn.Open();
            SqlCommand sqlCmd = new SqlCommand(cmdString, conn);
            sqlCmd.ExecuteNonQuery();
            conn.Close();
            return;
        }
    }
}
