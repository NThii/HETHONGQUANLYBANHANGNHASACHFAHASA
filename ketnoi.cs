using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace QUANLYBANHANGNHASACHFAHASA
{
    internal class ketnoi
    {
        //public string connectString = @"Data Source = SVPRO-20240526J\SQLEXPRESS; Initial Catalog = QLBanHangNhaSachFahasa; Integrated Security=True; Connect Timeout=30";
        // Trong lớp ketnoi, sửa connection string
        public string connectString = @"Data Source = SVPRO-20240526J\SQLEXPRESS; 
    Initial Catalog = QLBanHangNhaSachFahasa; 
    Integrated Security=True; 
    Connect Timeout=60"; // CHỈ để Connect Timeout thôi
       /* public SqlConnection getConnect()
        {
            SqlConnection conn = new SqlConnection(connectString);
            if (conn.State == ConnectionState.Closed)
            {
                conn.Open();
            }
            return conn;

        }*/

        public SqlConnection getConnect()
        {
            return new SqlConnection(connectString);
        }


        public int ExecuteNonQuery(string query, SqlParameter[] parameters = null)
        {
            int data = 0;
            using (SqlConnection ketnoi = new SqlConnection(connectString))
            {
                ketnoi.Open();
                SqlCommand thucthi = new SqlCommand(query, ketnoi);

                // DÒNG NÀY LÀ CHÚA TỂ – BẠN ĐANG THIẾU!!!
                if (parameters != null && parameters.Length > 0)
                {
                    thucthi.Parameters.AddRange(parameters);
                }

                data = thucthi.ExecuteNonQuery();
            }
            return data;
        }

        


        public DataTable ExcuteQuery(string query)
        {
            DataTable dt = new DataTable();
            using (SqlConnection ketnoi = new SqlConnection(connectString))
            {
                ketnoi.Open();
                SqlCommand thucthi = new SqlCommand(query, ketnoi);
                thucthi.CommandTimeout = 350; // THÊM DÒNG NÀY: 5 phút timeout

                SqlDataAdapter laydulieu = new SqlDataAdapter(thucthi);
                laydulieu.Fill(dt);
                
            }
            return dt;
        }
        public DataTable ExecuteQuery(string query, SqlParameter[] parameters)
        {
            DataTable dt = new DataTable();
            using (SqlConnection ketnoi = new SqlConnection(connectString))
            {
                ketnoi.Open();
                SqlCommand thucthi = new SqlCommand(query, ketnoi);
                thucthi.CommandTimeout = 300;

                if (parameters != null)
                    thucthi.Parameters.AddRange(parameters);

                SqlDataAdapter laydulieu = new SqlDataAdapter(thucthi);
                laydulieu.Fill(dt);
            }
            return dt;
        }


        /*public DataTable ExcuteQuery(string query)
        {
            DataTable dt = new DataTable();
            using (SqlConnection ketnoi = new SqlConnection(connectString))
            {
                ketnoi.Open();
                SqlCommand thucthi = new SqlCommand(query, ketnoi);
                SqlDataAdapter laydulieu = new SqlDataAdapter(thucthi);
                laydulieu.Fill(dt);
                ketnoi.Close();
            }
            return dt;
        }*/

        // HÀM BỔ SUNG: ExecuteScalar (nếu bạn cần dùng nhiều lần)

        public object ExecuteScalar(string query, SqlParameter[] parameters = null)
        {
            using (SqlConnection conn = new SqlConnection(connectString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand(query, conn);
                if (parameters != null) cmd.Parameters.AddRange(parameters);
                return cmd.ExecuteScalar();
            }
        }
        public DataTable ThongtinNV()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("select * from NhanVien", getConnect());
            adapter.Fill(data);
            return data;
        }
        public DataTable ThongtinTK()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("select * from TaiKhoan", getConnect());
            adapter.Fill(data);
            return data;
        }

        public DataTable ThongtinMH()
        {
            /*DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("select * from SanPham", getConnect());
            adapter.Fill(data);
            return data;*/
            DataTable data = new DataTable();
            using (SqlConnection conn = new SqlConnection(connectString))
            {
                conn.Open(); // Mở connection tạm thời
                SqlDataAdapter adapter = new SqlDataAdapter("SELECT * FROM SanPham", conn);
                adapter.Fill(data);
                // Connection tự đóng khi using kết thúc
            }
            return data;
        }
        public DataTable ThongtinHD()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("SELECT * FROM HoaDon", getConnect());
            adapter.Fill(data);
            return data;
        }
        public DataTable ThongtinCTHD()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("SELECT * FROM CTHD", getConnect());
            adapter.Fill(data);
            return data;
        }

        public DataTable ThongtinNCC()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("select * from NCC", getConnect());
            adapter.Fill(data);
            return data;
        }
        public DataTable ThongtinPNK()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("select * from PhieuNK", getConnect());
            adapter.Fill(data);
            return data;
        }
        public DataTable ThongtinPXK()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("select * from PhieuXK", getConnect());
            adapter.Fill(data);
            return data;
        }
        public DataTable ThongtinTheTV()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("SELECT ttv.MaThe, ttv.DiemTL, ttv.NgayDK, ttv.MaKh, kh.HoTenKh FROM TheTV ttv JOIN KhachHang kh ON ttv.MaKh = kh.MaKh", getConnect());
            adapter.Fill(data);
            return data;
        }
        public DataTable ThongtinCTPN()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("select * from CTPN", getConnect());
            adapter.Fill(data);
            return data;
        }
        public DataTable ThongtinCTPX()
        {
            DataTable data = new DataTable();
            SqlDataAdapter adapter = new SqlDataAdapter("select  * from CTPX", getConnect());
            adapter.Fill(data);
            return data;
        }


       
        // LẤY EMAIL THEO TÊN ĐĂNG NHẬP
        public string LayEmailTheoTenDangNhap(string input)
        {
            string query = @"
        SELECT nv.Email
        FROM TaiKhoan tk
        JOIN NhanVien nv ON tk.MaNV = nv.MaNV
        WHERE tk.TenDN = @Input 
           OR nv.Email = @Input";

            var result = ExecuteScalar(query, new[] { new SqlParameter("@Input", input.Trim()) });
            return result?.ToString().Trim();
        }

        // CẬP NHẬT MẬT KHẨU – DÙNG ExecuteNonQuery trả về int
        public bool CapNhatMatKhau(string tenDangNhap, string matKhauMoi)
        {
            string query = "UPDATE TaiKhoan SET MatKhau = '" + matKhauMoi + "' WHERE TenDN = '" + tenDangNhap + "'";

            using (SqlConnection conn = new SqlConnection(connectString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand(query, conn);
                int rows = cmd.ExecuteNonQuery();
                return rows > 0;
            }
        }

        // KIỂM TRA TÀI KHOẢN TỒN TẠI
        public bool TonTaiTaiKhoan(string tenDangNhap)
        {
            string query = "SELECT COUNT(*) FROM TaiKhoan WHERE TenDN = @TenDN";
            var result = ExecuteScalar(query, new[] { new SqlParameter("@TenDN", tenDangNhap) });
            return result != null && Convert.ToInt32(result) > 0;
        }
    }
}
