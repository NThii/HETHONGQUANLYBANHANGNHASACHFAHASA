using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net.NetworkInformation;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public partial class NhapKho : Form
    {
        public NhapKho()
        {
            InitializeComponent();

        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        DataTable tempCTPN = new DataTable();

        private void load()
        {
            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    string query = @"
SELECT ctpn.MaPNK, ctpn.MaSP, sp.TenSP, 
       ctpn.SlNhap, ctpn.DgNhap, 
       (ctpn.SlNhap * ctpn.DgNhap) AS ThanhTien,
       ctpn.SoLo, ctpn.NgayHetHan,
       ncc.TenNCC
FROM CTPN ctpn
JOIN SanPham sp ON ctpn.MaSP = sp.MaSP
JOIN PhieuNK pnk ON ctpn.MaPNK = pnk.MaPNK
JOIN NCC ncc ON pnk.MaNCC = ncc.MaNCC";

                    SqlDataAdapter da = new SqlDataAdapter(query, conn);
                    DataTable dt = new DataTable();
                    da.Fill(dt);

                    bdsource.DataSource = dt;
                    dgvCTPN.DataSource = bdsource;
                }

                dgvCTPN.Columns["MaPNK"].Width = 120;
                dgvCTPN.Columns["MaSP"].Width = 150;
                dgvCTPN.Columns["TenSP"].Width = 300;
                dgvCTPN.Columns["SlNhap"].Width = 120;
                dgvCTPN.Columns["DgNhap"].Width = 150;

                if (dgvCTPN.Columns.Contains("ThanhTien"))
                {
                    dgvCTPN.Columns["ThanhTien"].DefaultCellStyle.Format = "N0";
                    dgvCTPN.Columns["ThanhTien"].Width = 150;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tải dữ liệu: " + ex.Message);
            }
        }
        private void NhapKho_Load(object sender, EventArgs e)
        {

            load();
            bindingNavigator2.BindingSource = bdsource;

            txtMaNV.Text = NguoiDungDN.MaNV;
            txtHoTenNV.Text = NguoiDungDN.HoTenNV;
            txtMaNV.ReadOnly = true;
            txtHoTenNV.ReadOnly = true;

            // Fill NV đăng nhập
            txtMaNV.Text = NguoiDungDN.MaNV;
            txtHoTenNV.Text = NguoiDungDN.HoTenNV;

            // Tạo mã phiếu nhập mới
            if (string.IsNullOrWhiteSpace(txtMaPNK.Text))
                txtMaPNK.Text = SinhMaPNK();

            // Tạo bảng tạm
            tempCTPN = new DataTable();
            tempCTPN.Columns.Add("MaSP");
            tempCTPN.Columns.Add("TenSP");
            tempCTPN.Columns.Add("SlNhap", typeof(int));
            tempCTPN.Columns.Add("DgNhap", typeof(decimal));
            tempCTPN.Columns.Add("ThanhTien", typeof(decimal));

            dgvCTPN.DataSource = tempCTPN;
            LoadDanhMucToComboBox();
            cbxDM.SelectedIndexChanged += cbxDM_SelectedIndexChanged;

            LoadSanPhamToComboBox();
            cbxTenSP.SelectedIndexChanged += cbxTenSP_SelectedIndexChanged;

            LoadKhoToComboBox();
            cbxTenKho.SelectedIndexChanged += cbxTenKho_SelectedIndexChanged;
        }
        private void LoadDanhMucToComboBox()
        {
            string sql = "SELECT MaDM, TenDM FROM DanhMucSP WHERE TrangThai = N'Hoạt động'";
            DataTable dt = data.ExcuteQuery(sql);

            cbxDM.DataSource = dt;
            cbxDM.DisplayMember = "TenDM";
            cbxDM.ValueMember = "MaDM";
            cbxDM.SelectedIndex = -1;
        }

        private string TaoSoLoTuDong()
        {
            string prefix = "LO";
            int next = 1;

            // Lấy số lô từ CSDL cho đúng nhất
            string sql = "SELECT MAX(SoLo) FROM CTPN";
            DataTable dt = data.ExcuteQuery(sql);

            if (dt.Rows.Count > 0 && dt.Rows[0][0] != DBNull.Value)
            {
                string last = dt.Rows[0][0].ToString(); // VD: LO0005
                next = int.Parse(last.Substring(2)) + 1;
            }

            return prefix + next.ToString("D4");
        }


        private void guna2Button10_Click(object sender, EventArgs e) //Xóa
        {
            if (dgvCTPN.CurrentRow != null)
            {
                dgvCTPN.Rows.RemoveAt(dgvCTPN.CurrentRow.Index);
                TinhTongTienVaSoLuong();
            }
        }

        private void guna2Button11_Click(object sender, EventArgs e) //Cập nhật
        {
            
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(txtMaPNK.Text))
            {
                string mapnk = txtMaPNK.Text.Trim();
                DSCTNK frm = new DSCTNK(mapnk);
                frm.ShowDialog();
            }
            else
            {
                MessageBox.Show("Không có mã phiếu nhập để in!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }

        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void guna2Button9_Click(object sender, EventArgs e)
        {
           
            

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void dgvCTPN_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex < 0) return; // header click

                DataGridViewRow row = dgvCTPN.Rows[e.RowIndex];

                // Lấy những cột tồn tại trong DGV (tránh KeyNotFound)
                txtMaSP.Text = row.Cells["MaSP"]?.Value?.ToString() ?? "";
                cbxTenSP.Text = row.Cells["TenSP"]?.Value?.ToString() ?? "";
                txtSLN.Text = row.Cells["SlNhap"]?.Value?.ToString() ?? "";
                txtDGN.Text = row.Cells["DgNhap"]?.Value?.ToString() ?? "";

                // Số lô và Hạn dùng bạn lưu ở textbox/datepicker (không hiển thị ở DGV),
                // nếu muốn khi click lấy lại giá trị đó, bạn cần lưu chúng trong tempCTPN (ẩn).
                // Hiện tại ta không cố gắng đọc MaPNK/SoLo/NgayHetHan để tránh lỗi.
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi khi hiển thị dữ liệu: {ex.Message}", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void bindingNavigator2_RefreshItems(object sender, EventArgs e)
        {

        }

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

        private void btnLuu_Click(object sender, EventArgs e)
        {
            if (tempCTPN.Rows.Count == 0)
            {
                MessageBox.Show("Chưa có sản phẩm nào trong phiếu!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string maPNK = txtMaPNK.Text.Trim();
            string maNV = txtMaNV.Text.Trim();
            string maNCC = txtMaNCC.Text.Trim();
            string maKho = txtMaKho.Text.Trim();
            DateTime ngayNhap = dtpNgayNhap.Value;

            if (string.IsNullOrEmpty(maNCC))
            {
                MessageBox.Show("Vui lòng nhập Mã NCC!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (string.IsNullOrEmpty(maKho))
            {
                MessageBox.Show("Vui lòng chọn kho nhập!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (string.IsNullOrEmpty(maNV))
            {
                MessageBox.Show("Mã nhân viên rỗng. Kiểm tra đăng nhập.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Tính tổng số lượng & tổng tiền trước khi lưu
            int tongSL = 0;
            decimal tongGT = 0;
            foreach (DataRow row in tempCTPN.Rows)
            {
                if (row.IsNull("SlNhap") || row.IsNull("DgNhap")) continue;
                tongSL += Convert.ToInt32(row["SlNhap"]);
                tongGT += Convert.ToInt32(row["SlNhap"]) * Convert.ToDecimal(row["DgNhap"]);
            }

            txtTongSL.Text = tongSL.ToString();
            txtTongTien.Text = tongGT.ToString("N0"); // định dạng VNĐ
                                                     // GiaTriChu bạn có thể gán từ txtGTC.Text, hoặc convert số thành chữ nếu muốn

            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    if (conn.State != ConnectionState.Open) conn.Open();

                    using (SqlTransaction trans = conn.BeginTransaction())
                    {
                        try
                        {
                            // 1) Insert PhieuNK có thêm thông tin tổng hợp
                            string sqlPNK = @"
INSERT INTO PhieuNK 
(MaPNK, MaNV, MaNCC, MaKho, NgayLapPNK, LyDo, DienGiai, TongSLN, TongGTN, GiaTriChu)
VALUES (@MaPNK, @MaNV, @MaNCC, @MaKho, @NgayLapPNK, @LyDo, @DienGiai, @TongSLN, @TongGTN, @GiaTriChu)";

                            using (SqlCommand cmdPNK = new SqlCommand(sqlPNK, conn, trans))
                            {
                                cmdPNK.Parameters.AddWithValue("@MaPNK", maPNK);
                                cmdPNK.Parameters.AddWithValue("@MaNV", maNV);
                                cmdPNK.Parameters.AddWithValue("@MaNCC", maNCC);
                                cmdPNK.Parameters.AddWithValue("@MaKho", maKho);
                                cmdPNK.Parameters.AddWithValue("@NgayLapPNK", ngayNhap);
                                cmdPNK.Parameters.AddWithValue("@LyDo", txtLyDo.Text);
                                cmdPNK.Parameters.AddWithValue("@DienGiai", txtDienGiai.Text);
                                cmdPNK.Parameters.AddWithValue("@TongSLN", tongSL);
                                cmdPNK.Parameters.AddWithValue("@TongGTN", tongGT);
                                cmdPNK.Parameters.AddWithValue("@GiaTriChu", txtGTC.Text);
                                cmdPNK.ExecuteNonQuery();
                            }

                            // 2) Insert chi tiết & cập nhật tồn
                            string sqlCT = @"
INSERT INTO CTPN (MaPNK, MaSP, SlNhap, DgNhap, SoLo, NgayHetHan)
VALUES (@MaPNK, @MaSP, @SlNhap, @DgNhap, @SoLo, @NgayHetHan)";

                            //string sqlTon = @" UPDATE SanPham SET SlTon = SlTon + @SL WHERE MaSP = @MaSP";

                            foreach (DataRow row in tempCTPN.Rows)
                            {
                                object maSP_val = row["MaSP"] ?? (object)DBNull.Value;
                                object sl_val = row["SlNhap"] ?? (object)DBNull.Value;
                                object dg_val = row["DgNhap"] ?? (object)DBNull.Value;
                                // 🔥 Lấy SoLo & NgayHetHan từ TextBox / DateTimePicker trên Form
                                object solo_val = txtSoLo.Text.Trim();
                                object hsd_val = dtpNHH.Value;
                                //object solo_val = row.Table.Columns.Contains("SoLo") ? (row["SoLo"] ?? (object)DBNull.Value) : (object)DBNull.Value;
                                //object hsd_val = row.Table.Columns.Contains("NgayHetHan") ? (row["NgayHetHan"] ?? (object)DBNull.Value) : (object)DBNull.Value;

                                using (SqlCommand cmdCT = new SqlCommand(sqlCT, conn, trans))
                                {
                                    cmdCT.Parameters.AddWithValue("@MaPNK", maPNK);
                                    cmdCT.Parameters.AddWithValue("@MaSP", maSP_val);
                                    cmdCT.Parameters.AddWithValue("@SlNhap", sl_val);
                                    cmdCT.Parameters.AddWithValue("@DgNhap", dg_val);
                                    cmdCT.Parameters.AddWithValue("@SoLo", solo_val);
                                    cmdCT.Parameters.AddWithValue("@NgayHetHan", hsd_val);
                                    cmdCT.ExecuteNonQuery();
                                }
                                string sqlTonKho = @"
IF EXISTS (SELECT 1 FROM Chua WHERE MaSP=@MaSP AND MaKho=@MaKho)
    UPDATE Chua SET SlTon = SlTon + @SL WHERE MaSP=@MaSP AND MaKho=@MaKho
ELSE
    INSERT INTO Chua(MaSP, MaKho, SlTon) VALUES (@MaSP, @MaKho, @SL);

-- Cập nhật tổng tồn kho ở SanPham
UPDATE SanPham
SET SlTon = (SELECT SUM(SlTon) FROM Chua WHERE MaSP=@MaSP)
WHERE MaSP=@MaSP;
";
                                using (SqlCommand cmdTonKho = new SqlCommand(sqlTonKho, conn, trans))
                                {
                                    cmdTonKho.Parameters.AddWithValue("@SL", sl_val);
                                    cmdTonKho.Parameters.AddWithValue("@MaSP", maSP_val);
                                    cmdTonKho.Parameters.AddWithValue("@MaKho", maKho); // thêm tham số kho
                                    cmdTonKho.ExecuteNonQuery();
                                }
                                /*using (SqlCommand cmdTon = new SqlCommand(sqlTon, conn, trans))
                                {
                                    cmdTon.Parameters.AddWithValue("@SL", sl_val);
                                    cmdTon.Parameters.AddWithValue("@MaSP", maSP_val);
                                    cmdTon.ExecuteNonQuery();
                                }*/


                            }

                            trans.Commit();

                            MessageBox.Show("Lưu phiếu nhập kho thành công!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);

                            // Reset form
                            tempCTPN.Rows.Clear();
                            dgvCTPN.DataSource = tempCTPN;
                            txtMaPNK.Text = SinhMaPNK();
                            txtTongSL.Clear();
                            txtTongTien.Clear();
                            cbxTenSP.SelectedIndex = -1;
                            txtMaSP.Clear();
                            txtSLN.Clear();
                            txtDGN.Clear();
                            txtSoLo.Text = TaoSoLoTuDong();
                            txtLyDo.Clear();
                            txtDienGiai.Clear();
                            txtGTC.Clear();
                        }
                        catch (Exception exInner)
                        {
                            try { trans.Rollback(); } catch { }
                            MessageBox.Show("Lỗi khi lưu: " + exInner.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void txtMaNV_TextChanged(object sender, EventArgs e)
        {
            string maNV = txtMaNV.Text.Trim();
            if (string.IsNullOrEmpty(maNV))
            {
                txtHoTenNV.Text = "";
                return;
            }

            // Truy vấn tên nhân viên từ CSDL
            string query = $"SELECT HoTenNv FROM NhanVien WHERE MaNv = '{maNV}'";

            DataTable dt = data.ExcuteQuery(query); // Giả sử `data` là lớp kết nối CSDL

            if (dt.Rows.Count > 0)
            {
                txtHoTenNV.Text = dt.Rows[0]["HoTenNv"].ToString();
            }
            else
            {
                txtHoTenNV.Text = ""; // Nếu không tìm thấy thì xóa tên
            }



        }

        private void txtMaNCC_TextChanged(object sender, EventArgs e)
        {
            
        }

        
        private string SinhMaPNK()
        {
            string maMoi = "PNK001";
            string query = "SELECT TOP 1 MaPNK FROM PhieuNK ORDER BY MaPNK DESC";

            DataTable dt = data.ExcuteQuery(query);
            if (dt.Rows.Count > 0)
            {
                string maCu = dt.Rows[0]["MaPNK"].ToString().Trim(); // Ví dụ: PNK007
                int so = int.Parse(maCu.Substring(3)); // Cắt lấy số 007
                maMoi = "PNK" + (so + 1).ToString("D3"); // PNK008
            }
            return maMoi;
        }

        private void guna2Button1_Click_1(object sender, EventArgs e) //Thêm
        {
            if (cbxTenSP.SelectedIndex < 0)
            {
                MessageBox.Show("Vui lòng chọn sản phẩm!");
                return;
            }

            int sl = int.Parse(txtSLN.Text);
            decimal dg = decimal.Parse(txtDGN.Text);

            tempCTPN.Rows.Add(
                txtMaSP.Text,
                cbxTenSP.Text,
                sl,
                dg,
                sl * dg
            );

            TinhTongTienVaSoLuong();

            // clear chọn tiếp
            cbxTenSP.SelectedIndex = -1;
            txtMaSP.Clear();
            txtSLN.Clear();
            txtDGN.Clear();
            txtSoLo.Text = TaoSoLoTuDong();  // 🔥 auto next số lô luôn
        }
        private void dgvCTPN_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            int sl = Convert.ToInt32(dgvCTPN.Rows[e.RowIndex].Cells["SlNhap"].Value);
            decimal dg = Convert.ToDecimal(dgvCTPN.Rows[e.RowIndex].Cells["DgNhap"].Value);

            dgvCTPN.Rows[e.RowIndex].Cells["ThanhTien"].Value = sl * dg;

            TinhTongTienVaSoLuong();
        }

        private void label11_Click(object sender, EventArgs e)
        {

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtMaMH_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void btnTaiKhoan_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            XuatKho xk = new XuatKho();

            // Hiển thị Form quản lý nhân viên
            xk.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnTrangChu_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            TrangChuNVK tcnvk = new TrangChuNVK();

            // Hiển thị Form quản lý nhân viên
            tcnvk.Show();
            // Ẩn form hiện tại
            this.Hide();
        }
        private void TinhTongTienVaSoLuong()
        {
            int tongSoLuong = 0;
            decimal tongTien = 0;

            foreach (DataGridViewRow row in dgvCTPN.Rows)
            {
                if (row.IsNewRow) continue;

                if (row.Cells["SlNhap"].Value != null && row.Cells["DgNhap"].Value != null)
                {
                    int sl = Convert.ToInt32(row.Cells["SlNhap"].Value);
                    decimal dg = Convert.ToDecimal(row.Cells["DgNhap"].Value);
                    tongSoLuong += sl;
                    tongTien += sl * dg;
                }
            }

            txtTongSL.Text = tongSoLuong.ToString("N0");
            txtTongTien.Text = tongTien.ToString("N0");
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

        private void txtSL_TextChanged(object sender, EventArgs e)
        {

        }

        private void label9_Click(object sender, EventArgs e)
        {

        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void label8_Click(object sender, EventArgs e)
        {

        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void label5_Click(object sender, EventArgs e)
        {

        }
        private void LoadSanPhamToComboBox(string maDM = null)
        {
            /*string sql = "SELECT MaSP, TenSP FROM SanPham";
            DataTable dt = data.ExcuteQuery(sql);

            cbxTenSP.DataSource = dt;
            cbxTenSP.DisplayMember = "TenSP";
            cbxTenSP.ValueMember = "MaSP";
            cbxTenSP.SelectedIndex = -1;*/
            string sql = "SELECT MaSP, TenSP FROM SanPham WHERE 1=1";

            if (!string.IsNullOrEmpty(maDM))
            {
                sql += " AND MaDM = '" + maDM + "'";
            }

            DataTable dt = data.ExcuteQuery(sql);

            cbxTenSP.DataSource = dt;
            cbxTenSP.DisplayMember = "TenSP";
            cbxTenSP.ValueMember = "MaSP";
            cbxTenSP.SelectedIndex = -1;
        }
        private void cbxDM_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbxDM.SelectedIndex < 0) return;

            string maDM = cbxDM.SelectedValue.ToString();
            LoadSanPhamToComboBox(maDM);
        }

        private void cbxTenSP_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbxTenSP.SelectedIndex < 0) return;

            txtMaSP.Text = cbxTenSP.SelectedValue.ToString();

            txtSoLo.Text = TaoSoLoTuDong();   // 🔥 sinh SOLO tự động

            string sql = @"SELECT sp.DgNhap, sp.MaNCC, ncc.TenNCC
                   FROM SanPham sp
                   JOIN NCC ncc ON sp.MaNCC = ncc.MaNCC
                   WHERE MaSP = '" + txtMaSP.Text + "'";

            DataTable dt = data.ExcuteQuery(sql);

            if (dt.Rows.Count > 0)
            {
                txtDGN.Text = dt.Rows[0]["DgNhap"].ToString();
                txtMaNCC.Text = dt.Rows[0]["MaNCC"].ToString();
                txtTenNCC.Text = dt.Rows[0]["TenNCC"].ToString();
            }
        }
        private void LoadKhoToComboBox()
        {
            try
            {
                string sql = "SELECT MaKho, TenKho FROM Kho";
                DataTable dt = data.ExcuteQuery(sql);

                cbxTenKho.DataSource = dt;
                cbxTenKho.DisplayMember = "TenKho";
                cbxTenKho.ValueMember = "MaKho";
                cbxTenKho.SelectedIndex = -1;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải danh sách kho: " + ex.Message);
            }
        }

        private void cbxTenNCC_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void cbxTenKho_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbxTenKho.SelectedIndex < 0) return;

            txtMaKho.Text = cbxTenKho.SelectedValue.ToString();
        }
    }
}
    

