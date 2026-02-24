using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public partial class TrangChuNVK : Form
    {
        public TrangChuNVK()
        {
            InitializeComponent();
        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        private DataTable tempTable = new DataTable(); // Bảng tạm
        private void btnDangXuat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn đăng xuất không?", "Xác nhận",
                                 MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                this.Hide(); // Ẩn form hiện tại
                DangNhap dn = new DangNhap();
                dn.Show(); // Hiện lại form đăng nhập
            }
        }

       

        private void btnXK_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            XuatKho xk = new XuatKho();

            // Hiển thị Form quản lý nhân viên
            xk.Show();
            this.Hide();
        }

        private void btnMatHang_Click(object sender, EventArgs e)
        {

        }

        private void btnNK_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            NhapKho nk = new NhapKho();

            // Hiển thị Form quản lý nhân viên
            nk.Show();
            this.Hide();
        }

        private void guna2Button5_Click(object sender, EventArgs e)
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

        private void TrangChuNVK_Load(object sender, EventArgs e)
        {
            TaiDuLieuDashboard();
           
        }
        private string LayTenThangHienTai()
        {
            return DateTime.Now.ToString("MM/yyyy"); // Ví dụ: "12/2025"
                                                     // Hoặc đẹp hơn: DateTime.Now.ToString("MMMM yyyy", new System.Globalization.CultureInfo("vi-VN"));
                                                     // Kết quả: "Tháng 12 năm 2025"
        }
        private void TaiDuLieuDashboard()
        {
            try
            {
                string thangHienTai = LayTenThangHienTai();

                // 1. Tổng sản phẩm trong kho
                string query1 = "SELECT ISNULL(SUM(SlTon), 0) FROM SanPham";
                object tongSP = data.ExecuteScalar(query1);
                lblTongSanPham.Text = Convert.ToInt64(tongSP).ToString("N0");

                // 2. Phiếu nhập tháng này
                string query2 = @"SELECT COUNT(*) FROM PhieuNK
                                 WHERE MONTH(NgayLapPNK) = MONTH(GETDATE())
                                 AND YEAR(NgayLapPNK) = YEAR(GETDATE())";
                object soPhieuNhap = data.ExecuteScalar(query2);
                lblPhieuNhapThang.Text = $"{soPhieuNhap} phiếu (Tháng {thangHienTai})";

                // 3. Phiếu xuất tháng này
                string query3 = @"SELECT COUNT(*) FROM PhieuXK
                                 WHERE MONTH(NgayLapPXK) = MONTH(GETDATE())
                                 AND YEAR(NgayLapPXK) = YEAR(GETDATE())";
                object soPhieuXuat = data.ExecuteScalar(query3);
                lblPhieuXuatThang.Text = $"{soPhieuXuat} phiếu (Tháng {thangHienTai})";

                // 4. Doanh thu hôm nay
                string query4 = @"SELECT ISNULL(SUM(ThanhToan), 0) FROM HoaDon
                                 WHERE CAST(NgayGio AS DATE) = CAST(GETDATE() AS DATE)";
                object doanhThu = data.ExecuteScalar(query4);
                string ngayHomNay = DateTime.Now.ToString("dd/MM/yyyy");
                lblDoanhThuHomNay.Text = $"{Convert.ToDouble(doanhThu):N0} đ (Ngày {ngayHomNay})";

                // 5. Phiếu nhập gần nhất (TOP 5)
                string queryNhap = @"SELECT TOP 5
                        p.MaPNK,
                        p.NgayLapPNK,
                        nv.HoTenNv AS NhanVienLap,
                        ncc.TenNCC,
                        ISNULL(SUM(ct.SlNhap), 0) AS TongSLN,
                        ISNULL(SUM(ct.SlNhap * ct.DgNhap), 0) AS TongGTN,
                        dbo.DocSoThanhChu(ISNULL(SUM(ct.SlNhap * ct.DgNhap), 0)) AS TongGTNChu
                     FROM PhieuNK p
                     LEFT JOIN NhanVien nv ON p.MaNv = nv.MaNv
                     LEFT JOIN NCC ncc ON p.MaNCC = ncc.MaNCC
                     LEFT JOIN CTPN ct ON p.MaPNK = ct.MaPNK
                     GROUP BY p.MaPNK, p.NgayLapPNK, nv.HoTenNv, ncc.TenNCC
                     ORDER BY p.NgayLapPNK DESC";
                DataTable dtNhap = data.ExcuteQuery(queryNhap);
                dgvPNGN.DataSource = dtNhap;
                DinhDangDataGridView(dgvPNGN);

                // 6. Phiếu xuất gần nhất (TOP 5)
                string queryXuat = @"SELECT TOP 5
                        p.MaPXK,
                        p.NgayLapPXK,
                        nv.HoTenNv AS NhanVienXuat,
                       
                        ISNULL(SUM(ct.SlXuat), 0) AS TongSLX,
                        ISNULL(SUM(ct.SlXuat * ct.DgXuat), 0) AS TongGTX,
                        dbo.DocSoThanhChu(ISNULL(SUM(ct.SlXuat * ct.DgXuat), 0)) AS TongGTNChu
                     FROM PhieuXK p
                     LEFT JOIN NhanVien nv ON p.MaNv = nv.MaNv
                     
                     LEFT JOIN CTPX ct ON p.MaPXK = ct.MaPXK
                     GROUP BY p.MaPXK, p.NgayLapPXK, nv.HoTenNv
                     ORDER BY p.NgayLapPXK DESC";
                DataTable dtXuat = data.ExcuteQuery(queryXuat);
                dgvPXGN.DataSource = dtXuat;
                DinhDangDataGridView(dgvPXGN);

           
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải dữ liệu dashboard: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DinhDangDataGridView(DataGridView dgv)
        {
            // === TẮT AUTO FILL ĐỂ HIỂN THỊ THANH CUỘN NGANG ===
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None; // Quan trọng: Tắt Fill

            // Bật thanh cuộn ngang khi cần
            dgv.ScrollBars = ScrollBars.Both; // Hoặc chỉ ngang: ScrollBars.Horizontal

            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgv.ReadOnly = true;
            dgv.AllowUserToAddRows = false;
            dgv.BackgroundColor = Color.White;
            dgv.GridColor = Color.LightGray;
            dgv.BorderStyle = BorderStyle.None;

            // === HEADER MÀU ĐỎ FAHASA ===
            dgv.EnableHeadersVisualStyles = false;
            dgv.ColumnHeadersDefaultCellStyle.BackColor = Color.Maroon;
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            dgv.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            // === ĐỊNH DẠNG CỘT SAU KHI CÓ DỮ LIỆU ===
            // Gọi phần này sau khi gán DataSource (vì lúc này mới có Columns)

            // Ví dụ: Đặt chiều rộng cố định cho từng cột (tùy chỉnh theo nhu cầu)
            if (dgv.Columns.Count > 0)
            {
                // Đối với dgvPhieuNhapGanNhat
                if (dgv.Name == "dgvPhieuNhapGanNhat" || dgv.Columns.Contains("MaPNK"))
                {
                    dgv.Columns["MaPNK"].Width = 100;
                    dgv.Columns["NgayLapPNK"].Width = 140;
                    dgv.Columns["NhanVienLap"].Width = 150;
                    dgv.Columns["TenNCC"].Width = 180;
                    dgv.Columns["TongSLN"].Width = 100;
                    dgv.Columns["TongGTN"].Width = 120;
                }

                // Đối với dgvPhieuXuatGanNhat
                if (dgv.Name == "dgvPhieuXuatGanNhat" || dgv.Columns.Contains("MaPXK"))
                {
                    dgv.Columns["MaPXK"].Width = 100;
                    dgv.Columns["NgayLapPXK"].Width = 140;
                    dgv.Columns["NhanVienXuat"].Width = 150;
                    dgv.Columns["TongSLX"].Width = 100;
                    dgv.Columns["TongGTX"].Width = 120;
                }

                // Định dạng ngày tháng
                if (dgv.Columns.Contains("NgayLapPNK"))
                    dgv.Columns["NgayLapPNK"].DefaultCellStyle.Format = "dd/MM/yyyy HH:mm";
                if (dgv.Columns.Contains("NgayLapPXK"))
                    dgv.Columns["NgayLapPXK"].DefaultCellStyle.Format = "dd/MM/yyyy HH:mm";
                if (dgv.Columns.Contains("TongGTNChu"))
                {
                    dgv.Columns["TongGTNChu"].HeaderText = "Tổng giá trị (chữ)";
                    dgv.Columns["TongGTNChu"].Width = 280; // Chữ dài nên rộng hơn
                    dgv.Columns["TongGTNChu"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
                }
                // Căn phải cho số
                foreach (DataGridViewColumn col in dgv.Columns)
                {
                    if (col.ValueType == typeof(int) || col.ValueType == typeof(long) ||
                        col.ValueType == typeof(double) || col.ValueType == typeof(float) ||
                        col.ValueType == typeof(decimal))
                    {
                        col.DefaultCellStyle.Format = "N0";
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    }
                }
            }

            // Dòng xen kẽ màu
            dgv.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(250, 240, 240);
        }

        private void guna2CustomGradientPanel1_Paint(object sender, PaintEventArgs e)
        {

        }
    }
}
