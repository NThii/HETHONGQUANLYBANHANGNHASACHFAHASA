using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public partial class TaoTTV : Form
    {
        private TrangChuNVBH formGoc;
        public TaoTTV(TrangChuNVBH formTrangChu)
        {
            InitializeComponent();
            this.formGoc = formTrangChu; // lưu form gốc để quay lại sau khi lưu

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        //private DataTable tempTable = new DataTable(); // Bảng tạm
        //private double totalAmount = 0.0; // Biến lưu tổng tiền
       
        
        private void guna2TextBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void btnDangXuat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn thoát không?", "Xác nhận thoát",
                                         MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                Application.Exit(); // hoặc this.Close() nếu chỉ muốn đóng form hiện tại
            }
        }

        private void btnMatHang_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            NVBHMH nvbhmh = new NVBHMH();

            // Hiển thị Form quản lý nhân viên
            nvbhmh.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnHoaDon_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            NVBHLSDH nvbhhd = new NVBHLSDH();

            // Hiển thị Form quản lý nhân viên
            nvbhhd.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnQuayVe_Click(object sender, EventArgs e)
        {
            
            

            formGoc.Enabled = true;
            this.Close();
        }
        private string SinhMaKH()
        {
            DataTable dt = data.ExcuteQuery("SELECT MaKh FROM KhachHang");

            int max = 0;
            foreach (DataRow row in dt.Rows)
            {
                string ma = row["MaKh"].ToString().Trim();
                if (ma.Length >= 2 && int.TryParse(ma.Substring(2), out int num))
                {
                    if (num > max) max = num;
                }
            }
            return "KH" + (max + 1).ToString("D3");
        }

        private string SinhMaThe()
        {
            string namHienTai = DateTime.Now.Year.ToString(); // "2025"
            string prefix = "TV" + namHienTai + "-";           // "TV2025-"

            // Lấy tất cả mã thẻ trong năm hiện tại
            string query = $"SELECT MaThe FROM TheTV WHERE MaThe LIKE '{prefix}%'";
            DataTable dt = data.ExcuteQuery(query);

            int maxSo = 0;
            foreach (DataRow row in dt.Rows)
            {
                string ma = row["MaThe"].ToString().Trim(); // TV2025-003
                if (ma.StartsWith(prefix))
                {
                    string soStr = ma.Substring(prefix.Length); // lấy phần "003"
                    if (int.TryParse(soStr, out int so) && so > maxSo)
                    {
                        maxSo = so;
                    }
                }
            }

            int soMoi = maxSo + 1;
            return prefix + soMoi.ToString("D3"); // TV2025-004
        }


        private void TaoTTV_Load(object sender, EventArgs e)
        {
            // ✅ Bổ sung kiểm tra và sinh mã tự động
            txtMaKH.Text = SinhMaKH();
            txtMaThe.Text = SinhMaThe();

            // ✅ Lấy thông tin người đăng nhập
            txtMaNV.Text = NguoiDungDN.MaNV;
            txtHoTenNV.Text = NguoiDungDN.HoTenNV;
            lblHoTenNV.Text = $"{NguoiDungDN.GetVietTat()}: {NguoiDungDN.HoTenNV}";

            txtMaNV.ReadOnly = true;
            txtHoTenNV.ReadOnly = true;

            // ✅ Đảm bảo dgvTTV có cột
            if (dgvTTV.Columns.Count == 0)
            {
                dgvTTV.Columns.Add("MaThe", "Mã Thẻ Thành Viên");
                dgvTTV.Columns.Add("MaKH", "Mã KH");
                dgvTTV.Columns.Add("HoTenKH", "Họ Tên KH");
                dgvTTV.Columns.Add("GioiTinh", "Giới Tính");
                dgvTTV.Columns.Add("DiaChi", "Địa chỉ");
                dgvTTV.Columns.Add("SDT", "SĐT");
                dgvTTV.Columns.Add("DiemTL", "Điểm TL");
                dgvTTV.Columns.Add("NgayDK", "Ngày ĐK");
            }

        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtHoTenKH.Text) ||
        string.IsNullOrWhiteSpace(txtSDT.Text) ||
        string.IsNullOrWhiteSpace(txtDiaChi.Text))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ thông tin khách hàng!");
                return;
            }

            string gt = rboNam.Checked ? "Nam" : "Nữ";

            dgvTTV.Rows.Add(
                txtMaThe.Text,
                txtMaKH.Text,
                txtHoTenKH.Text,
                gt,
                txtDiaChi.Text,
                txtSDT.Text,
                "0", // Điểm tích lũy mặc định
                dtpNgayDK.Value.ToShortDateString()
            );
        }

        private void btnLuu_Click(object sender, EventArgs e)
        {
            if (dgvTTV.Rows.Count == 0)
            {
                MessageBox.Show("Vui lòng nhấn 'Thêm' trước khi lưu!");
                return;
            }

            // Kiểm tra trùng (giữ nguyên code của bạn)
            string checkQuery = $"SELECT COUNT(*) FROM TheTV WHERE MaKH = '{txtMaKH.Text}'";
            DataTable check = data.ExcuteQuery(checkQuery);
            if (Convert.ToInt32(check.Rows[0][0]) > 0)
            {
                MessageBox.Show("Khách hàng này đã có thẻ thành viên!");
                return;
            }

            string checkKH = $"SELECT COUNT(*) FROM KhachHang WHERE MaKh = '{txtMaKH.Text}'";
            if (Convert.ToInt32(data.ExcuteQuery(checkKH).Rows[0][0]) > 0)
            {
                MessageBox.Show("Mã khách hàng đã tồn tại!");
                return;
            }

            string checkMaThe = $"SELECT COUNT(*) FROM TheTV WHERE MaThe = '{txtMaThe.Text}'";
            if (Convert.ToInt32(data.ExcuteQuery(checkMaThe).Rows[0][0]) > 0)
            {
                MessageBox.Show("Mã thẻ đã tồn tại!");
                return;
            }

            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    conn.Open(); // <--- THÊM DÒNG NÀY VÀO ĐÂY, QUAN TRỌNG NHẤT!

                    string insertKH = @"INSERT INTO KhachHang (MaKh, HoTenKh, GioiTinhKh, DiaChiKh, Sdt, Email)
                            VALUES (@MaKH, @HoTen, @GioiTinh, @DiaChi, @SDT, @Email)";

                    string insertTTV = @"INSERT INTO TheTV (MaThe, DiemTL, NgayDK, MaKH)
                             VALUES (@MaThe, @DiemTL, @NgayDK, @MaKH)";

                    using (SqlCommand cmd1 = new SqlCommand(insertKH, conn))
                    {
                        cmd1.Parameters.AddWithValue("@MaKH", txtMaKH.Text);
                        cmd1.Parameters.AddWithValue("@HoTen", txtHoTenKH.Text);
                        cmd1.Parameters.AddWithValue("@GioiTinh", rboNam.Checked ? "Nam" : "Nữ");
                        cmd1.Parameters.AddWithValue("@DiaChi", txtDiaChi.Text);
                        cmd1.Parameters.AddWithValue("@SDT", txtSDT.Text);
                        cmd1.Parameters.AddWithValue("@Email", ""); // hoặc txtEmail nếu có
                        cmd1.ExecuteNonQuery();
                    }

                    using (SqlCommand cmd2 = new SqlCommand(insertTTV, conn))
                    {
                        cmd2.Parameters.AddWithValue("@MaThe", txtMaThe.Text);
                        cmd2.Parameters.AddWithValue("@DiemTL", 0);
                        cmd2.Parameters.AddWithValue("@NgayDK", dtpNgayDK.Value);
                        cmd2.Parameters.AddWithValue("@MaKH", txtMaKH.Text);
                        cmd2.ExecuteNonQuery();
                    }

                    MessageBox.Show("Lưu thành công!");

                    // Truyền dữ liệu về form gốc
                    formGoc.txtMaKH.Text = txtMaKH.Text.Trim();
                    formGoc.txtHoTenKH.Text = txtHoTenKH.Text.Trim();
                    formGoc.txtSDT.Text = txtSDT.Text.Trim();
                    formGoc.txtTDTL.Text = "0";

                    formGoc.Enabled = true;
                    this.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi lưu: " + ex.Message);
            }
        }

        private void groupBox5_Enter(object sender, EventArgs e)
        {

        }

        private void btnTG_Click(object sender, EventArgs e)
        {
            try
            {
                // Đường dẫn tới file HTML trong thư mục Debug
                string filePath = Path.Combine(Application.StartupPath, "trogiup.htm");

                if (File.Exists(filePath))
                {
                    Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true });
                }
                else
                {
                    MessageBox.Show("Không tìm thấy file hướng dẫn.", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi mở hướng dẫn: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
