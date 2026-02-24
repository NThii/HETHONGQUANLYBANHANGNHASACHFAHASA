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
    public partial class NVBHLSDH : Form
    {
        public NVBHLSDH()
        {
            InitializeComponent();
        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        private void load()
        {
            string str = "SELECT MaHd, MaKh, MaNv, NgayGio, PTTT FROM HoaDon";
            SqlDataAdapter da = new SqlDataAdapter(str, data.getConnect());
            DataTable dt = new DataTable();
            da.Fill(dt);
            bdsource.DataSource = dt;
            dgvHoaDon.DataSource = bdsource;

            // Thiết lập độ rộng cột thủ công
            dgvHoaDon.Columns["MaHd"].Width = 100;
            dgvHoaDon.Columns["MaKh"].Width = 100;
            dgvHoaDon.Columns["MaNv"].Width = 100;
            dgvHoaDon.Columns["NgayGio"].Width = 120;
            dgvHoaDon.Columns["PTTT"].Width = 120;

        }
        private void btnNhanVien_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            TrangChuNVBH tdh = new TrangChuNVBH();

            // Hiển thị Form quản lý nhân viên
            tdh.Show();
        }

        private void btnMatHang_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            NVBHMH nvbhmh = new NVBHMH();

            // Hiển thị Form quản lý nhân viên
            nvbhmh.Show();
        }

        private void guna2Button4_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            SaoLuuPhucHoi slph = new SaoLuuPhucHoi();

            // Hiển thị Form quản lý nhân viên
            slph.Show();
            // Ẩn form hiện tại
            this.Hide();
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

        private void NVBHHD_Load(object sender, EventArgs e)
        {
            load();
            bindingNavigator2.BindingSource = bdsource;
            // Đăng ký sự kiện CellClick
            dgvHoaDon.CellClick += dgvHoaDon_CellContentClick;
            // ✅ Hiển thị chức vụ + tên trên label
            lblHoTenNV.Text = $"{NguoiDungDN.GetVietTat()}: {NguoiDungDN.HoTenNV}";
        }

        private void btnTK_Click(object sender, EventArgs e)
        {
            try
            {
                // Lấy dữ liệu gốc
                string query = "SELECT MaHd, MaKh, MaNv, NgayGio, PTTT FROM HoaDon";
                DataTable dt = data.ExcuteQuery(query);

                DataView dv = new DataView(dt);

                string filter = "";

                // 1. Nếu có nhập Mã Hóa Đơn → ưu tiên tìm theo Mã HD
                if (!string.IsNullOrWhiteSpace(txtTimKiem.Text.Trim()))
                {
                    filter = string.Format("MaHd LIKE '%{0}%'", txtTimKiem.Text.Trim());
                }
                // 2. Nếu không nhập Mã HD nhưng chọn ngày → tìm theo ngày
                else if (dtpNLHD.Value.Date != DateTime.Today.Date) // tránh tìm hôm nay mặc định
                {
                    // Định dạng ngày theo kiểu SQL (MM/dd/yyyy) để tránh lỗi định dạng
                    string ngayLap = dtpNLHD.Value.ToString("MM/dd/yyyy");
                    filter = string.Format("Convert(NgayGio, 'System.DateTime') >= #{0}# AND Convert(NgayGio, 'System.DateTime') < #{1}#",
                        ngayLap,
                        dtpNLHD.Value.AddDays(1).ToString("dd/MM/yyyy"));
                }
                // 3. Nếu không nhập gì → hiển thị tất cả (tùy chọn)
                else
                {
                    MessageBox.Show("Vui lòng nhập Mã hóa đơn hoặc chọn Ngày lập để tìm kiếm.",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    load(); // reload lại danh sách đầy đủ
                    return;
                }

                // Áp dụng bộ lọc
                dv.RowFilter = filter;

                // Gán lại vào DataGridView
                dgvHoaDon.DataSource = dv;

                if (dv.Count == 0)
                {
                    MessageBox.Show("Không tìm thấy hóa đơn nào phù hợp.", "Kết quả tìm kiếm",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tìm kiếm: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void dgvHoaDon_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (dgvHoaDon.CurrentRow != null)
            {
                // Lấy Mã Hóa Đơn từ dòng được chọn
                string mahd = dgvHoaDon.CurrentRow.Cells["MaHd"].Value.ToString();
                // Gọi phương thức để load chi tiết hóa đơn
                LoadChiTietHoaDon(mahd);
            }
        }

        private void btnDS_Click(object sender, EventArgs e)
        {
            load();
        }
        private void LoadChiTietHoaDon(string mahd)
        {
            string query = @"
    SELECT 
        mh.TenSP,
        ct.SlBan,
        ct.DgBan,
        ct.VAT,
        (ct.SlBan * ct.DgBan * (1 + ISNULL(ct.ThueVAT, 0) / 100)) AS ThanhTien,
        nv.HoTenNv
    FROM CTHD ct
    INNER JOIN SanPham sp ON ct.MaSP = sp.MaSP
    INNER JOIN HoaDon hd ON ct.MaHd = hd.MaHd
    INNER JOIN NhanVien nv ON hd.MaNv = nv.MaNv
    WHERE ct.MaHd = @MaHd";

            DataTable dtCT = new DataTable();
            decimal tongTienTruocCK = 0;
            decimal chietKhau = 0;
            decimal tongTienSauCK = 0;
            string tenNV = "";

            using (SqlConnection conn = data.getConnect())
            {
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@MaHd", mahd);
                SqlDataAdapter da = new SqlDataAdapter(cmd);
                da.Fill(dtCT);

                // Lấy tên nhân viên từ dòng đầu tiên (nếu có)
                if (dtCT.Rows.Count > 0)
                {
                    tenNV = dtCT.Rows[0]["HoTenNv"].ToString();
                    txtHoTenNV.Text = tenNV;
                }
                else
                {
                    txtHoTenNV.Text = ""; // Không có dữ liệu
                }
            }

            // Tính tổng tiền trước chiết khấu
            foreach (DataRow row in dtCT.Rows)
            {
                tongTienTruocCK += Convert.ToDecimal(row["ThanhTien"]);
            }

            // Tính tỷ lệ chiết khấu theo mức
            decimal tyLeChietKhau = 0;
            if (tongTienTruocCK >= 100000 && tongTienTruocCK < 500000)
                tyLeChietKhau = 0.03m;
            else if (tongTienTruocCK >= 500000 && tongTienTruocCK < 800000)
                tyLeChietKhau = 0.05m;
            else if (tongTienTruocCK >= 800000 && tongTienTruocCK < 1000000)
                tyLeChietKhau = 0.06m;
            else if (tongTienTruocCK >= 1000000)
                tyLeChietKhau = 0.08m;

            // Tính chiết khấu và tổng tiền sau chiết khấu
            chietKhau = tongTienTruocCK * tyLeChietKhau;
            tongTienSauCK = tongTienTruocCK - chietKhau;

            // Gán vào TextBox
            txtTongTien.Text = $"{tongTienTruocCK:N0} VNĐ";
            txtCK.Text = $"{tyLeChietKhau * 100}% ({chietKhau:N0} VNĐ)";
            txtThanhToan.Text = $"{tongTienSauCK:N0} VNĐ";

            // Xóa cột HoTenNv trước khi hiển thị
            if (dtCT.Columns.Contains("HoTenNv"))
                dtCT.Columns.Remove("HoTenNv");

            // Hiển thị chi tiết hóa đơn
            dgvCTHD.DataSource = dtCT;

            // Định dạng các cột số
            dgvCTHD.Columns["DgBan"].DefaultCellStyle.Format = "N0";
            dgvCTHD.Columns["ThueVAT"].DefaultCellStyle.Format = "N0";
            dgvCTHD.Columns["ThanhTien"].DefaultCellStyle.Format = "N0";

            // Thiết lập độ rộng tự động
            dgvCTHD.Columns["TenSP"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            dgvCTHD.Columns["SlBan"].AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            dgvCTHD.Columns["DgBan"].AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            dgvCTHD.Columns["ThueVAT"].AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            dgvCTHD.Columns["ThanhTien"].AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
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

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }
    }
}
