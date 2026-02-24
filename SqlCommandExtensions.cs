using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public static class SqlCommandExtensions
    {
        public static int ExecuteNonQueryWithParam(this SqlCommand cmd, string paramName, object value)
        {
            cmd.Parameters.AddWithValue(paramName, value);
            return cmd.ExecuteNonQuery();
        }

        // Nếu bạn còn dùng AddParam ở đâu đó, thêm luôn
        public static SqlCommand AddParam(this SqlCommand cmd, string name, object value)
        {
            cmd.Parameters.AddWithValue(name, value ?? DBNull.Value);
            return cmd;
        }
    }
}
