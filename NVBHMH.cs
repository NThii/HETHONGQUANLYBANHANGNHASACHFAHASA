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
    public partial class NVBHMH : Form
    {
        public NVBHMH()
        {
            InitializeComponent();
        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        private void load()
        {
            string str = "select * from SanPham";
            SqlDataAdapter da = new SqlDataAdapter(str, data.getConnect());
            DataTable dt = new DataTable();
            da.Fill(dt);
            dgvMatHang.DataSource = dt;
            bdsource.DataSource = data.ThongtinMH();
            dgvMatHang.DataSource = bdsource;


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

        private void NVBHMH_Load(object sender, EventArgs e)
        {
            load();
            bindingNavigator1.BindingSource = bdsource;
            // ✅ Hiển thị chức vụ + tên trên label
            lblHoTenNV.Text = $"{NguoiDungDN.GetVietTat()}: {NguoiDungDN.HoTenNV}";
            // ✅ GỌI HÀM KHỞI TẠO THÔNG TIN QUẦY VÀ TÊN NV
            InitializeUserInfo();

            // ✅ GỌI HÀM KHỞI TẠO TIMER
            SetupTimer();
        }

        private void dgvMatHang_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                txtMaMH.Text = dgvMatHang.CurrentRow.Cells[0].Value.ToString();
                txtTenMH.Text = dgvMatHang.CurrentRow.Cells[1].Value.ToString();
                txtDVT.Text = dgvMatHang.CurrentRow.Cells[2].Value.ToString();
                txtSLT.Text = dgvMatHang.CurrentRow.Cells[3].Value.ToString();
                txtDGN.Text = dgvMatHang.CurrentRow.Cells[4].Value.ToString();
                txtDGB.Text = dgvMatHang.CurrentRow.Cells[5].Value.ToString();
                txtMaLH.Text = dgvMatHang.CurrentRow.Cells[6].Value.ToString();
                txtTG.Text = dgvMatHang.CurrentRow.Cells[7].Value.ToString();
                txtNXB.Text = dgvMatHang.CurrentRow.Cells[8].Value.ToString();
                txtNamXB.Text = dgvMatHang.CurrentRow.Cells[9].Value.ToString();
                txtST.Text = dgvMatHang.CurrentRow.Cells[10].Value.ToString();
                txtTL.Text = dgvMatHang.CurrentRow.Cells[11].Value.ToString();
                txtKT.Text = dgvMatHang.CurrentRow.Cells[12].Value.ToString();
                txtHT.Text = dgvMatHang.CurrentRow.Cells[13].Value.ToString();

            }
            catch { }
        }

        private void btnTK_Click(object sender, EventArgs e)
        {
            // Kiểm tra lựa chọn RadioButton và xác định cột tìm kiếm
            string selectedColumn;

            if (rboMaMH.Checked)
                selectedColumn = "MaMh";
            else if (rboTenMH.Checked)
                selectedColumn = "TenMh";

            else
            {
                MessageBox.Show("Vui lòng chọn một tùy chọn tìm kiếm (Mã mặt hàng hoặc Tên mặt hàng).");
                return;
            }


            // Tạo câu truy vấn SQL với tham số
            DataView dv = new DataView(data.ExcuteQuery("select MaMh, TenMh , Donvitinh, SlTon, DgNhap, DgBan, MaLoaiHang , TacGia, NXB, NamXuatBan, SoTrang, TrongLuong, KichThuoc, HinhThuc from tbMatHang"));
            dv.RowFilter = string.Format("{0} LIKE '%{1}%'", selectedColumn, txtTK.Text);
            dgvMatHang.DataSource = dv;
            if (dv.Count == 0)
            {
                MessageBox.Show("Không tìm thấy kết quả phù hợp.");
            }
        }

        private void btnDS_Click(object sender, EventArgs e)
        {
            load();
        }

        private void btnNhanVien_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            TrangChuNVBH nvbh = new TrangChuNVBH();

            // Hiển thị Form quản lý nhân viên
            nvbh.Show();
        }

        private void guna2Button8_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            NVBHLSDH hd = new NVBHLSDH();

            // Hiển thị Form quản lý nhân viên
            hd.Show();
        }

        private void btnMatHang_Click(object sender, EventArgs e)
        {
            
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

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }



        // Đảm bảo rằng bạn có các controls sau trên Designer:
        // Label lblHoTenNV (hoặc lblNVBH, để hiển thị NVBH: Nguyễn Văn An)
        // Label lblQuay (để hiển thị Quầy: lblQuay)
        // Label lblThoiGianThuc (để hiển thị Ngày Giờ: lblThoiGianThuc)

        private Timer timerThoiGianThuc = new Timer(); // Khai báo đối tượng Timer

        // --- 1. Khởi tạo Thông tin Quầy và Tên NV ---
        private void InitializeUserInfo()
        {
            // Cập nhật Tên NV và Chức vụ viết tắt
            lblHoTenNV.Text = $"{NguoiDungDN.GetVietTat()}: {NguoiDungDN.HoTenNV}";

            // ✅ CẬP NHẬT THÔNG TIN QUẦY
            lblQuay.Text = $"Quầy: {NguoiDungDN.MaQuay}";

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
    }
    
}
