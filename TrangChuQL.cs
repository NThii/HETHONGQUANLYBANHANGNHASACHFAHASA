using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public partial class TrangChuQL : Form
    {
        public TrangChuQL()
        {
            InitializeComponent();
        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        private void btnDangXuat_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void TrangChuQL_Load(object sender, EventArgs e)
        {
            // ✅ Hiển thị chức vụ + tên trên label
            lblHoTenNV.Text = $"{NguoiDungDN.GetVietTat()}: {NguoiDungDN.HoTenNV}";
            // ✅ GỌI HÀM KHỞI TẠO THÔNG TIN QUẦY VÀ TÊN NV
            InitializeUserInfo();

            // ✅ GỌI HÀM KHỞI TẠO TIMER
            SetupTimer();


            // Load tất cả dữ liệu khi mở form
            LoadThongKeHomNayVaTongHop();
            LoadBieuDoDoanhThu();
            LoadTopNhanVien();
            LoadTopSanPham();
            
        }

        private void guna2Panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void btnDangXuat_Click_1(object sender, EventArgs e)
        {
            this.Close();
        }

        private void btnDangXuat_Click_2(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn đăng xuất không?", "Xác nhận",
                                 MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                this.Hide(); // Ẩn form hiện tại
                DangNhap fDangNhap = new DangNhap();
                fDangNhap.Show(); // Hiện lại form đăng nhập
            }
        }

        private void btnNhanVien_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLNhanVien qlnv = new QLNhanVien();

            // Hiển thị Form quản lý nhân viên
            qlnv.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnTaiKhoan_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLTaiKhoan qltk = new QLTaiKhoan();

            // Hiển thị Form quản lý nhân viên
            qltk.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnMatHang_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLSP qlmh = new QLSP();

            // Hiển thị Form quản lý nhân viên
            qlmh.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnHoaDon_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLHoaDon qlhd = new QLHoaDon();

            // Hiển thị Form quản lý nhân viên
            qlhd.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnNhaCungCap_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLNCC qlncc = new QLNCC();

            // Hiển thị Form quản lý nhân viên
            qlncc.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnKho_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLKho qlk = new QLKho();

            // Hiển thị Form quản lý nhân viên
            qlk.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnTheTV_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLTheTV qlttv = new QLTheTV();

            // Hiển thị Form quản lý nhân viên
            qlttv.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnTKBC_Click(object sender, EventArgs e)
        {
            
        }

        private void btnSLPH_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            SaoLuuPhucHoi slph = new SaoLuuPhucHoi();

            // Hiển thị Form quản lý nhân viên
            slph.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void guna2PictureBox2_Click(object sender, EventArgs e)
        {

        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void guna2PictureBox1_Click(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }
    

        private void btnTrangChu_Click(object sender, EventArgs e)
        {

        }

        private void btnTroGiup_Click(object sender, EventArgs e)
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

        private void guna2PictureBox3_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel7_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel4_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel8_Click(object sender, EventArgs e)
        {

        }

        private void guna2ShadowPanel4_Paint(object sender, PaintEventArgs e)
        {

        }

        private void guna2PictureBox5_Click(object sender, EventArgs e)
        {

        }
        private Timer timerThoiGianThuc = new Timer(); // Khai báo đối tượng Timer

        // --- 1. Khởi tạo Thông tin Quầy và Tên NV ---
        private void InitializeUserInfo()
        {
            // Cập nhật Tên NV và Chức vụ viết tắt
            //lblHoTenNV.Text = $"{NguoiDungDN.GetVietTat()}: {NguoiDungDN.HoTenNV}";

            // Cập nhật Thời gian thực ban đầu
            lblThoiGianThuc.Text = $"Ngày Giờ: {DateTime.Now:dd/MM/yyyy HH:mm:ss}";
        }

        // --- 2. Thiết lập Timer để cập nhật thời gian ---
        private void SetupTimer()
        {
            timerThoiGianThuc.Interval = 1000; // 1 giây
            timerThoiGianThuc.Tick += Timer_Tick;
            timerThoiGianThuc.Start();
        }

        // --- 3. Sự kiện Tick (Cập nhật thời gian) ---
        private void Timer_Tick(object sender, EventArgs e)
        {
            // ✅ CẬP NHẬT NGÀY GIỜ THỜI GIAN THỰC
            lblThoiGianThuc.Text = $"Ngày Giờ: {DateTime.Now:dd/MM/yyyy HH:mm:ss}";
        }


        private void LoadThongKeHomNayVaTongHop()
        {
           
            try
            {
                string homnay = DateTime.Today.ToString("yyyy-MM-dd");

                // ============== HÔM NAY (MÀU XANH DƯƠNG + IN ĐẬM + FONT NHỎ) ==============
                var slDon = data.ExcuteQuery($"SELECT COUNT(*) FROM HoaDon WHERE CONVERT(date,NgayGio) = '{homnay}'").Rows[0][0];
                lblDonHangHomNay.Text = $"ĐƠN HÀNG HÔM NAY: \n{slDon} đơn";
                lblDonHangHomNay.ForeColor = Color.FromArgb(0, 102, 204); // Xanh dương đậm
                lblDonHangHomNay.Font = new Font("Inter V", 11F, FontStyle.Bold);

                var doanhThu = data.ExcuteQuery($"SELECT ISNULL(SUM(TongTien),0) FROM HoaDon WHERE CONVERT(date,NgayGio) = '{homnay}'").Rows[0][0];
                lblDoanhThuHomNay.Text = $"DOANH THU HÔM NAY: \n{long.Parse(doanhThu.ToString()):N0} ₫";
                lblDoanhThuHomNay.ForeColor = Color.FromArgb(0, 102, 204);
                lblDoanhThuHomNay.Font = new Font("Inter V", 11F, FontStyle.Bold);

                var khachMoi = data.ExcuteQuery($"SELECT COUNT(*) FROM TheTV WHERE CONVERT(date,NgayDK) = '{homnay}'").Rows[0][0];
                lblKhachHangHomNay.Text = $"KHÁCH MỚI HÔM NAY: \n{khachMoi} người";
                lblKhachHangHomNay.ForeColor = Color.FromArgb(0, 102, 204);
                lblKhachHangHomNay.Font = new Font("Inter V", 11F, FontStyle.Bold);

                var spBan = data.ExcuteQuery($@"
            SELECT ISNULL(SUM(SLBan),0) 
            FROM CTHD ct JOIN HoaDon hd ON ct.MaHD = hd.MaHD 
            WHERE CONVERT(date,hd.NgayGio) = '{homnay}'").Rows[0][0];
                lblSanPhamHomNay.Text = $"SẢN PHẨM BÁN HÔM NAY: \n{spBan} món";
                lblSanPhamHomNay.ForeColor = Color.FromArgb(0, 102, 204);
                lblSanPhamHomNay.Font = new Font("Inter V", 11F, FontStyle.Bold);

                // ============== TỔNG CỘNG (MÀU ĐỎ + IN ĐẬM + FONT NHỎ) ==============
                var tongDon = data.ExcuteQuery("SELECT COUNT(*) FROM HoaDon").Rows[0][0];
                lblTongDonHang.Text = $"TỔNG ĐƠN HÀNG: \n{tongDon} đơn";
                lblTongDonHang.ForeColor = Color.FromArgb(220, 53, 69); // Đỏ FAHASA
                lblTongDonHang.Font = new Font("Inter V", 11F, FontStyle.Bold);

                var tongKhach = data.ExcuteQuery("SELECT COUNT(*) FROM KhachHang").Rows[0][0];
                lblTongKhachHang.Text = $"TỔNG KHÁCH HÀNG: \n{tongKhach} người";
                lblTongKhachHang.ForeColor = Color.FromArgb(220, 53, 69);
                lblTongKhachHang.Font = new Font("Inter V",11F, FontStyle.Bold);

                var tongSP = data.ExcuteQuery("SELECT COUNT(*) FROM SanPham WHERE SlTon > 0").Rows[0][0];
                lblTongSanPham.Text = $"TỔNG SẢN PHẨM: \n{tongSP} loại";
                lblTongSanPham.ForeColor = Color.FromArgb(220, 53, 69);
                lblTongSanPham.Font = new Font("Inter V", 11F, FontStyle.Bold);

                var tongDoanhThu = data.ExcuteQuery("SELECT ISNULL(SUM(TongTien),0) FROM HoaDon").Rows[0][0];
                lblTongDoanhThu.Text = $"TỔNG DOANH THU: \n{long.Parse(tongDoanhThu.ToString()):N0} ₫";
                lblTongDoanhThu.ForeColor = Color.FromArgb(220, 53, 69);
                lblTongDoanhThu.Font = new Font("Inter V", 11F, FontStyle.Bold);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi load thống kê: " + ex.Message);
            }
        }

        // 2. BIỂU ĐỒ DOANH THU 7 NGÀY – ĐÃ SỬA NgayGio
        private void LoadBieuDoDoanhThu()
        {
            chartDoanhThu.Series.Clear();
            var series = chartDoanhThu.Series.Add("Doanh Thu");
            series.ChartType = SeriesChartType.Column;
            series.Color = Color.FromArgb(233, 30, 99);
            series.Font = new Font("Inter V", 11F, FontStyle.Bold);

            for (int i = 6; i >= 0; i--)
            {
                string ngay = DateTime.Today.AddDays(-i).ToString("yyyy-MM-dd");
                string tenngay = DateTime.Today.AddDays(-i).ToString("dd/MM");

                var dt = data.ExcuteQuery($"SELECT ISNULL(SUM(TongTien),0) FROM HoaDon WHERE CONVERT(date,NgayGio) = '{ngay}'").Rows[0][0];
                long doanhthu = dt == DBNull.Value ? 0 : Convert.ToInt64(dt);

                series.Points.AddXY(tenngay, doanhthu);
            }

            chartDoanhThu.ChartAreas[0].AxisX.Title = "Ngày";
            chartDoanhThu.ChartAreas[0].AxisY.Title = "Doanh thu (VNĐ)";
            chartDoanhThu.Titles.Clear();
            chartDoanhThu.Titles.Add("DOANH THU 7 NGÀY GẦN NHẤT");
        }

        // TOP 5 NHÂN VIÊN BÁN CHẠY – SIÊU ĐẸP + HEADER ĐỎ FAHASA
        private void LoadTopNhanVien()
        {
            string sql = @"
        SELECT TOP 5 
            nv.HoTenNv AS [NHÂN VIÊN],
            COUNT(hd.MaHD) AS [SỐ ĐƠN],
            ISNULL(SUM(hd.TongTien),0) AS [DOANH THU]
        FROM HoaDon hd
        JOIN NhanVien nv ON hd.MaNv = nv.MaNv
        WHERE CONVERT(date, hd.NgayGio) = CONVERT(date, GETDATE())
        GROUP BY nv.HoTenNv
        ORDER BY [DOANH THU] DESC";

            DataTable dt = data.ExcuteQuery(sql);
            dgvTopNV.DataSource = dt;

            // THIẾT LẬP GIAO DIỆN SIÊU ĐẸP
            dgvTopNV.ColumnHeadersDefaultCellStyle.BackColor = ColorTranslator.FromHtml("#CC0000"); // Đỏ FAHASA
            dgvTopNV.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvTopNV.ColumnHeadersDefaultCellStyle.Font = new Font("Inter V", 11F, FontStyle.Bold);
            dgvTopNV.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dgvTopNV.ColumnHeadersHeight = 45;
            dgvTopNV.EnableHeadersVisualStyles = false;

            dgvTopNV.DefaultCellStyle.Font = new Font("Inter V", 10F);
            dgvTopNV.DefaultCellStyle.ForeColor = Color.Black;
            dgvTopNV.DefaultCellStyle.SelectionBackColor = Color.FromArgb(233, 30, 99);
            dgvTopNV.DefaultCellStyle.SelectionForeColor = Color.White;

            // Căn giữa cột số
            dgvTopNV.Columns["SỐ ĐƠN"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dgvTopNV.Columns["DOANH THU"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            dgvTopNV.Columns["DOANH THU"].DefaultCellStyle.Format = "N0"; // 1.234.567 ₫

            dgvTopNV.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgvTopNV.AllowUserToResizeRows = false;
        }

        // TOP 5 SẢN PHẨM BÁN CHẠY – SIÊU ĐẸP + HEADER ĐỎ FAHASA
        private void LoadTopSanPham()
        {
            string sql = @"
        SELECT TOP 5 
            sp.TenSP AS [SẢN PHẨM],
            SUM(ct.SLBan) AS [SỐ LƯỢNG BÁN]
        FROM CTHD ct
        JOIN SanPham sp ON ct.MaSP = sp.MaSP
        JOIN HoaDon hd ON ct.MaHD = hd.MaHD
        WHERE CONVERT(date, hd.NgayGio) = CONVERT(date, GETDATE())
        GROUP BY sp.TenSP
        ORDER BY [SỐ LƯỢNG BÁN] DESC";

            DataTable dt = data.ExcuteQuery(sql);
            dgvTopSP.DataSource = dt;

            // THIẾT LẬP GIAO DIỆN SIÊU ĐẸP
            dgvTopSP.ColumnHeadersDefaultCellStyle.BackColor = ColorTranslator.FromHtml("#CC0000");
            dgvTopSP.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvTopSP.ColumnHeadersDefaultCellStyle.Font = new Font("Inter V", 11F, FontStyle.Bold);
            dgvTopSP.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dgvTopSP.ColumnHeadersHeight = 45;
            dgvTopSP.EnableHeadersVisualStyles = false;

            dgvTopSP.DefaultCellStyle.Font = new Font("Inter V", 10F);
            dgvTopSP.DefaultCellStyle.ForeColor = Color.Black;
            dgvTopSP.DefaultCellStyle.SelectionBackColor = Color.FromArgb(233, 30, 99);
            dgvTopSP.DefaultCellStyle.SelectionForeColor = Color.White;

            // Căn giữa cột số lượng
            dgvTopSP.Columns["SỐ LƯỢNG BÁN"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dgvTopSP.Columns["SỐ LƯỢNG BÁN"].DefaultCellStyle.Format = "N0";

            dgvTopSP.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgvTopSP.AllowUserToResizeRows = false;
        }

        private void lblThoiGianThuc_Click(object sender, EventArgs e)
        {

        }

        private void lblDH_Click(object sender, EventArgs e)
        {

        }

        private void guna2ShadowPanel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void guna2ShadowPanel2_Paint(object sender, PaintEventArgs e)
        {

        }

        private void guna2PictureBox4_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel6_Click(object sender, EventArgs e)
        {

        }

        private void dgvTopNV_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void lblDonHangHomNay_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel1_Click(object sender, EventArgs e)
        {

        }

        private void lblKhachHangHomNay_Click(object sender, EventArgs e)
        {

        }

        private void lblTongKhachHang_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel2_Click(object sender, EventArgs e)
        {

        }

        private void guna2ShadowPanel3_Paint(object sender, PaintEventArgs e)
        {

        }

        private void lblSanPhamHomNay_Click(object sender, EventArgs e)
        {

        }

        private void guna2PictureBox6_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel3_Click(object sender, EventArgs e)
        {

        }

        private void chartDoanhThu_Click(object sender, EventArgs e)
        {

        }

        private void guna2ShadowPanel5_Paint(object sender, PaintEventArgs e)
        {

        }

        private void label2_Click_1(object sender, EventArgs e)
        {

        }

        private void guna2ShadowPanel6_Paint(object sender, PaintEventArgs e)
        {

        }

        private void dgvTopSP_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void btnKM_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLKM qlkm = new QLKM();

            // Hiển thị Form quản lý nhân viên
            qlkm.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void dgvTopNV_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {

        }
    }
}
