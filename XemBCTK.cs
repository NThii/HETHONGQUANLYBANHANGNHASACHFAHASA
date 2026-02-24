using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.ComponentModel.Design.ObjectSelectorEditor;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public partial class XemBCTK : Form
    {

        private TabControl tabControl;
        private TabPage tabDanhSach;
       

        public string CurrentUserMaNv = NguoiDungDN.MaNV; // từ thông tin đăng nhập

        private DataGridView dgvBaoCao;
        public XemBCTK()
        {
            InitializeComponent();

        }
        ketnoi data = new ketnoi();
        DataTable dtBC = new DataTable();
        DataTable dtCT = new DataTable();


        private void dgvBC_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
        }

        private void btnXem_Click(object sender, EventArgs e)
        {
        }

        private void button_Click(object sender, EventArgs e)
        {
        }



        private void dgvCTBC_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void bindingNavigator2_RefreshItems(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void bindingNavigator3_RefreshItems(object sender, EventArgs e)
        {

        }

        private void label9_Click(object sender, EventArgs e)
        {

        }
        private Timer timerThoiGianThuc = new Timer(); // Khai báo đối tượng Timer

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
        private void txtTongGT_TextChanged(object sender, EventArgs e)
        {

        }

        private void btnXoa_Click(object sender, EventArgs e)
        {

        }


        private void XemBCTK_Load(object sender, EventArgs e)
        {
            lblHoTenNV.Text = $"{NguoiDungDN.GetVietTat()}: {NguoiDungDN.HoTenNV}";
            SetupTimer();
            InitializeUserInfo();
            // Load danh mục con SP cho filter
            LoadDMCon();

            // Load danh sách báo cáo
            LoadDanhSachBaoCao();

        }
        #region Load Danh mục con SP
        private void LoadDMCon()
        {
            string query = "SELECT MaDMCon, TenDMCon FROM DanhMucConSP ORDER BY TenDMCon";

            using (SqlConnection conn = data.getConnect()) // Lấy từ lớp ketnoi
            {
                SqlDataAdapter da = new SqlDataAdapter(query, conn);
                DataTable dt = new DataTable();
                da.Fill(dt);

                cbxDMCon.DataSource = dt;
                cbxDMCon.DisplayMember = "TenDMCon";
                cbxDMCon.ValueMember = "MaDMCon";
                cbxDMCon.SelectedIndex = -1;
            }
        }

        #endregion

        #region Load dữ liệu báo cáo từ SP
        private void LoadBaoCao(string spName, Dictionary<string, object> parameters, DataGridView dgv)
        {
            using (SqlConnection conn = new SqlConnection("your_connection_string"))
            using (SqlCommand cmd = new SqlCommand(spName, conn))
            {
                cmd.CommandType = CommandType.StoredProcedure;
                if (parameters != null)
                {
                    foreach (var kv in parameters)
                        cmd.Parameters.AddWithValue(kv.Key, kv.Value ?? DBNull.Value);
                }

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                DataTable dt = new DataTable();
                da.Fill(dt);
                dgv.DataSource = dt;
            }
        }
        #endregion
        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void btnDangXuat_Click(object sender, EventArgs e)
        {

        }

        private void btnTheTV_Click(object sender, EventArgs e)
        {

        }

        private void btnHoaDon_Click(object sender, EventArgs e)
        {

        }

        private void btnTG_Click(object sender, EventArgs e)
        {

        }

        private void btnMatHang_Click(object sender, EventArgs e)
        {

        }

        private void btnDangXuat_Click_1(object sender, EventArgs e)
        {

            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn thoát không?", "Xác nhận thoát",
                                          MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                Application.Exit(); // hoặc this.Close() nếu chỉ muốn đóng form hiện tại
            }
        }

        private void tabPage4_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel5_Click(object sender, EventArgs e)
        {

        }

        private void guna2HtmlLabel6_Click(object sender, EventArgs e)
        {

        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void btnXTBCSP_Click(object sender, EventArgs e)
        {
            string maDMCon = cbxDMCon.SelectedValue?.ToString();
            var parameters = new Dictionary<string, object>
            {
                { "@MaDMCon", string.IsNullOrEmpty(maDMCon) ? DBNull.Value : (object)maDMCon }
            };
            LoadBaoCao("sp_BC_SanPham_TheoDMCon", parameters, dgvSP);
        }

        private void button2_Click(object sender, EventArgs e)
        {
            string tenBC = txtTenBC_SP.Text.Trim();
            if (string.IsNullOrEmpty(tenBC))
            {
                MessageBox.Show("Bạn phải nhập tên báo cáo!");
                return;
            }
            string maDMCon = cbxDMCon.SelectedValue?.ToString();
            var thamSo = new Dictionary<string, string> { { "MaDMCon", maDMCon ?? "" } };
            string thamSoJson = System.Text.Json.JsonSerializer.Serialize(thamSo);

            using (SqlConnection conn = new SqlConnection("your_connection_string"))
            using (SqlCommand cmd = new SqlCommand(
                @"INSERT INTO BaoCao(TenBaoCao, LoaiBaoCao, NguoiLap, ThamSo, TrangThai)
                  VALUES(@Ten, 'SanPham', @NguoiLap, @ThamSo, 'ChoDuyet')", conn))
            {
                cmd.Parameters.AddWithValue("@Ten", tenBC);
                cmd.Parameters.AddWithValue("@NguoiLap", CurrentUserMaNv);
                cmd.Parameters.AddWithValue("@ThamSo", thamSoJson);
                conn.Open();
                cmd.ExecuteNonQuery();
            }

            MessageBox.Show("Báo cáo đã gửi duyệt!");
            LoadDanhSachBaoCao();
        }



        private void dgvBCSP_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {


        }

        private void lblThoiGianThuc_Click(object sender, EventArgs e)
        {

        }
        #region Xem trước Báo cáo sản phẩm
        private void button7_Click(object sender, EventArgs e)
        {
            
        }
        #endregion
        #region Load danh sách báo cáo
        private void LoadDanhSachBaoCao()
        {
            string query = @"SELECT MaBC, TenBC, LoaiBaoCao, NgayLap, TrangThai
                     FROM BaoCao ORDER BY NgayLap DESC";
            using (SqlConnection conn = data.getConnect()) // lấy từ lớp ketnoi
            using (SqlDataAdapter da = new SqlDataAdapter(query, conn))
            {
                DataTable dt = new DataTable();
                da.Fill(dt);
                dgvSP.DataSource = dt; // dgvSP là DataGridView hiển thị danh sách báo cáo
            }
        }

        #endregion
        #region Danh sách báo cáo

        private void btnXemNV_Click(object sender, EventArgs e)
        {
            string chucVu = cbxChucVu.SelectedItem?.ToString();
            string trangThai = cbxTrangThai.SelectedItem?.ToString();
            var parameters = new Dictionary<string, object>
            {
                { "@ChucVu", string.IsNullOrEmpty(chucVu) ? DBNull.Value : (object)chucVu },
                { "@TrangThai", string.IsNullOrEmpty(trangThai) ? DBNull.Value : (object)trangThai }
            };
            LoadBaoCao("sp_BC_NhanVien_TheoChucVu", parameters, dgvSP);
        }

        private void button4_Click(object sender, EventArgs e)
        {
            string tenBC = txtTenBC_NV.Text.Trim();
            if (string.IsNullOrEmpty(tenBC))
            {
                MessageBox.Show("Bạn phải nhập tên báo cáo!");
                return;
            }

            var thamSo = new Dictionary<string, string>
            {
                { "ChucVu", cbxChucVu.SelectedItem?.ToString() ?? "" },
                { "TrangThai", cbxTrangThai.SelectedItem?.ToString() ?? "" }
            };
            string thamSoJson = System.Text.Json.JsonSerializer.Serialize(thamSo);

            using (SqlConnection conn = new SqlConnection("your_connection_string"))
            using (SqlCommand cmd = new SqlCommand(
                @"INSERT INTO BaoCao(TenBaoCao, LoaiBaoCao, NguoiLap, ThamSo, TrangThai)
                  VALUES(@Ten, 'NhanVien', @NguoiLap, @ThamSo, 'ChoDuyet')", conn))
            {
                cmd.Parameters.AddWithValue("@Ten", tenBC);
                cmd.Parameters.AddWithValue("@NguoiLap", CurrentUserMaNv);
                cmd.Parameters.AddWithValue("@ThamSo", thamSoJson);
                conn.Open();
                cmd.ExecuteNonQuery();
            }

            MessageBox.Show("Báo cáo đã gửi duyệt!");
            LoadDanhSachBaoCao();
        }

        private void dgvDSBC_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            string loaiBaoCao = dgvDanhSachBaoCao.Rows[e.RowIndex].Cells["LoaiBaoCao"].Value.ToString();
            string thamSoJson = dgvDanhSachBaoCao.Rows[e.RowIndex].Cells["ThamSo"].Value.ToString();
            var thamSo = System.Text.Json.JsonSerializer.Deserialize<Dictionary<string, string>>(thamSoJson);
            Dictionary<string, object> parameters = new Dictionary<string, object>();
            foreach (var kv in thamSo)
                parameters.Add("@" + kv.Key, string.IsNullOrEmpty(kv.Value) ? DBNull.Value : (object)kv.Value);

            switch (loaiBaoCao)
            {
                case "SanPham":
                    LoadBaoCao("sp_BC_SanPham_TheoDMCon", parameters, dgvSP);
                    tabControl.SelectedTab = tabPage4;
                    break;
                case "NhanVien":
                    LoadBaoCao("sp_BC_NhanVien_TheoChucVu", parameters, dgvNV);
                    tabControl.SelectedTab = tabPage3;
                    break;
                case "DoanhThuSP":
                    LoadBaoCao("sp_BC_DoanhThu_SP", parameters, dgvDT_SP);
                    tabControl.SelectedTab = tabDT_SP;
                    break;
                
            }

        }
        #endregion
    }
}
