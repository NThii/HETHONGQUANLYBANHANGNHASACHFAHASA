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
using static System.Windows.Forms.VisualStyles.VisualStyleElement.TrackBar;

namespace QUANLYBANHANGNHASACHFAHASA
{
    // Class hiển thị "MaSP - TenSP" trong ComboBox
    
    public partial class TrangChuNVBH : Form
    {
        public TrangChuNVBH()
        {
            InitializeComponent();
            this.txtTienThoi.Click += new System.EventHandler(this.txtTienThoi_TextChanged);
            
        }
        public TrangChuNVBH(string maKH, string tenKH, string sdtKH) : this() // gọi constructor mặc định
        {
            
        }

        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        private DataTable tempTable = new DataTable(); // Bảng tạm
        private double totalAmount = 0.0; // Biến lưu tổng tiền
        private decimal tongChietKhauKM = 0;
        private string moTaKhuyenMai = "";
        private List<DataRow> sanPhamTangTemp = new List<DataRow>(); // Lưu tạm SP tặng trước khi thêm vào giỏ
        private AutoCompleteStringCollection autoCompleteCollection = new AutoCompleteStringCollection();
        private int rowIndexDangSua = -1; // -1 = đang thêm mới, >=0 = đang sửa dòng này
                                          // Biến kiểm tra trạng thái thanh toán QR
        private bool daThanhToanQR = false;
        private Timer timerKiemTraQR; // Timer giả lập kiểm tra thanh toán (trong thực tế sẽ gọi API ngân hàng/ví)


        private void CreateTempTable()
        {
            tempTable.Columns.Add("MaSP", typeof(string));
            tempTable.Columns.Add("TenSP", typeof(string));
            tempTable.Columns.Add("DonViTinh", typeof(string));
            tempTable.Columns.Add("SlBan", typeof(int));
            tempTable.Columns.Add("DgBan", typeof(decimal));
            tempTable.Columns.Add("ThueVAT", typeof(float));     // ĐÃ ĐÚNG
            tempTable.Columns.Add("ThanhTien", typeof(decimal)); // THÊM CỘT MỚI

            dgvCTHD.DataSource = tempTable;

            dgvCTHD.Columns["TenSP"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            dgvCTHD.Columns["MaSP"].Visible = false;

            dgvCTHD.Columns["TenSP"].HeaderText = "Tên sản phẩm";
            dgvCTHD.Columns["DonViTinh"].HeaderText = "ĐVT";
            dgvCTHD.Columns["SlBan"].HeaderText = "SL";
            dgvCTHD.Columns["DgBan"].HeaderText = "Đơn giá";
            dgvCTHD.Columns["ThueVAT"].HeaderText = "VAT (%)";   // ĐÃ ĐÚNG
            dgvCTHD.Columns["ThanhTien"].HeaderText = "Thành tiền"; // CỘT MỚI
            dgvCTHD.Columns["ThanhTien"].DefaultCellStyle.Format = "#,0 VND";
            dgvCTHD.Columns["ThanhTien"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            dgvCTHD.Columns["DgBan"].DefaultCellStyle.Format = "#,0 VND";
            dgvCTHD.Columns["DgBan"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        }
        private void load()
        {
            try
            {
                using (SqlConnection conn = data.getConnect())  // Ensuring connection is closed properly
                {
                    // Tải dữ liệu từ bảng CTHD
                    string queryCTHD = @"
SELECT CTHD.MaSP, SanPham.TenSP, SanPham.DonViTinh, CTHD.SlBan, CTHD.DgBan, CTHD.ThueVAT
FROM CTHD
INNER JOIN SanPham ON CTHD.MaSP = SanPham.MaSP"; SqlDataAdapter daCTHD = new SqlDataAdapter(queryCTHD, conn);
                    DataTable dtCTHD = new DataTable();
                    daCTHD.Fill(dtCTHD);

                    bdsource.DataSource = dtCTHD;
                    dgvCTHD.DataSource = bdsource;

                    // Tải dữ liệu từ bảng HoaDon (nếu cần)
                    string queryHoaDon = "SELECT * FROM HoaDon";
                    SqlDataAdapter daHoaDon = new SqlDataAdapter(queryHoaDon, conn);
                    DataTable dtHoaDon = new DataTable();
                    daHoaDon.Fill(dtHoaDon);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi khi tải dữ liệu: {ex.Message}", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }



        }
        private void TrangChuNVBH_Load(object sender, EventArgs e)
        {
            CreateTempTable();

            // Cấu hình ComboBox cbxMaTenSP
            cbxMaTenSP.DropDownStyle = ComboBoxStyle.DropDown;
            cbxMaTenSP.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            cbxMaTenSP.AutoCompleteSource = AutoCompleteSource.ListItems; // Dùng Items làm nguồn gợi ý

            cbxMaTenSP.SelectedIndexChanged += cbxMaTenSP_SelectedIndexChanged;

            LoadDanhMucSP();
            // ===> THÊM VÀO ĐÂY: Sinh mã hóa đơn tự động khi mở form <===
            txtMaHD.Text = SinhMaHoaDonMoi();
            txtMaHD.ReadOnly = true; // Không cho sửa tay
            // Thông tin nhân viên
            txtMaNV.Text = NguoiDungDN.MaNV;
            txtHoTenNV.Text = NguoiDungDN.HoTenNV;
            
            txtMaNV.ReadOnly = txtHoTenNV.ReadOnly = true;
            lblHoTenNV.Text = $"{NguoiDungDN.GetVietTat()}: {NguoiDungDN.HoTenNV}";
            dgvCTHD.CellClick += dgvCTHD_CellClick; // <-- THÊM DÒNG NÀY
            InitializeUserInfo();
            SetupTimer();

            if (cbxDMSP.Items.Count > 0)
                cbxDMSP.SelectedIndex = 0;

            txtSL.Text = "1";
            // Gắn đúng sự kiện cho cbxDMSP
            cbxDMSP.SelectedIndexChanged += cbxDMSP_SelectedIndexChanged;
            cbxMaTenSP.TextChanged += cbxMaTenSP_TextChanged;
            txtSL.TextChanged += txtSL_TextChanged;
            txtSDT.TextChanged += txtSDT_TextChanged;

           
        }
        
        // =============== LOAD DANH MỤC SẢN PHẨM ===============
        private void LoadDanhMucSP()
        {
            string query = "SELECT MaDM, TenDM FROM DanhMucSP ORDER BY TenDM";
            DataTable dt = data.ExcuteQuery(query);

            DataRow rowAll = dt.NewRow();
            rowAll["MaDM"] = "";
            rowAll["TenDM"] = "-- Tất cả danh mục --";
            dt.Rows.InsertAt(rowAll, 0);

            cbxDMSP.DisplayMember = "TenDM";
            cbxDMSP.ValueMember = "MaDM";
            cbxDMSP.DataSource = dt;
        }
        private void btnDangXuat_Click(object sender, EventArgs e)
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

        private void txtTienNhan_TextChanged(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi khi tính tiền thối: {ex.Message}", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void txtTienThoi_TextChanged(object sender, EventArgs e)
        {
            try
            {
                // Lấy số tiền khách đưa vào
                if (double.TryParse(txtTienNhan.Text.Trim(), out double tienNhan))
                {
                    // Lấy tổng tiền từ TextBox txtTT (đã định dạng VND nên cần loại bỏ "VND" và khoảng trắng)
                    string tongTienStr = txtThanhToan.Text.Replace("VND", "").Trim();

                    if (double.TryParse(tongTienStr, out double tongTien))
                    {
                        // So sánh tiền nhận và tổng tiền
                        if (tienNhan >= tongTien)
                        {
                            double tienThoi = tienNhan - tongTien;
                            txtTienThoi.Text = tienThoi.ToString("#,0 VND");
                        }
                        else
                        {
                            txtTienThoi.Clear();
                            MessageBox.Show("Số tiền nhận không đủ để thanh toán!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }
                    else
                    {
                        txtTienThoi.Clear();
                        MessageBox.Show("Không thể lấy tổng tiền từ hệ thống!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
                else
                {
                    txtTienThoi.Clear();
                    MessageBox.Show("Vui lòng nhập số tiền hợp lệ!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi khi tính tiền thối: {ex.Message}", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnMatHang_Click(object sender, EventArgs e)
        {
            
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

        private void dgvCTHD_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (dgvCTHD.CurrentRow != null)
                {
                    //txtMaMH.Text = dgvCTHD.CurrentRow.Cells["MaMh"]?.Value?.ToString();
                    cbxMaTenSP.Text = dgvCTHD.CurrentRow.Cells["TenSP"]?.Value?.ToString();
                    txtDVT.Text = dgvCTHD.CurrentRow.Cells["DonViTinh"]?.Value?.ToString();
                    txtSL.Text = dgvCTHD.CurrentRow.Cells["SlBan"]?.Value?.ToString();
                    txtDG.Text = dgvCTHD.CurrentRow.Cells["DgBan"]?.Value?.ToString();
                    txtVAT.Text = dgvCTHD.CurrentRow.Cells["ThueVAT"]?.Value?.ToString();


                    string mahd = dgvCTHD.CurrentRow.Cells["MaHd"]?.Value?.ToString();

                    if (!string.IsNullOrEmpty(mahd))
                    {
                        using (SqlConnection conn = data.getConnect())
                        {
                            conn.Open(); // Mở kết nối
                            string query = "SELECT MaHd, MaKh, MaNv, NgaylapHD FROM HoaDon WHERE MaHd = @MaHd";
                            using (SqlCommand cmd = new SqlCommand(query, conn))
                            {
                                cmd.Parameters.AddWithValue("@MaHd", mahd);
                                using (SqlDataReader reader = cmd.ExecuteReader())
                                {
                                    if (reader.Read())
                                    {
                                        txtMaHD.Text = reader["MaHd"].ToString();
                                        txtMaKH.Text = reader["MaKh"].ToString();
                                        txtMaNV.Text = reader["MaNv"].ToString();
                                        //NgayGio.Value = Convert.ToDateTime(reader["NgaylapHD"]);
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi khi hiển thị dữ liệu: {ex.Message}", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            // Thiết lập độ rộng cột thủ công
            dgvCTHD.Columns["TenSP"].Width = 150;
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtMaSP.Text))
            {
                MessageBox.Show("Vui lòng chọn sản phẩm!");
                return;
            }
            if (!int.TryParse(txtSL.Text, out int sl) || sl <= 0)
            {
                MessageBox.Show("Số lượng phải là số dương!");
                return;
            }

            decimal donGia = decimal.Parse(txtDG.Text.Replace(",", ""));
            float vat = float.Parse(txtVAT.Text);

            // Tính thành tiền trước khi thêm vào giỏ
            decimal thanhTien = sl * donGia * (1 + (decimal)vat / 100);

            // Thêm vào bảng tạm
            tempTable.Rows.Add(txtMaSP.Text, cbxMaTenSP.Text, txtDVT.Text, sl, donGia, vat, thanhTien);

            // TỰ ĐỘNG ÁP DỤNG KHUYẾN MÃI NGAY SAU KHI THÊM
            ApDungKhuyenMaiTuDong();

            // Cập nhật tổng tiền + chiết khấu
            CalculateTotalAmount();

            ClearProductFields();
            
        }

        
        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (dgvCTHD.CurrentRow == null || dgvCTHD.CurrentRow.IsNewRow)
            {
                MessageBox.Show("Vui lòng chọn dòng cần xóa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn xóa dòng này khỏi giỏ hàng?", "Xác nhận xóa",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                dgvCTHD.Rows.RemoveAt(dgvCTHD.CurrentRow.Index);
                CalculateTotalAmount(); // Tính lại tổng tiền
                MessageBox.Show("Đã xóa sản phẩm khỏi giỏ hàng!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void btnCN_Click(object sender, EventArgs e)
        {
            if (rowIndexDangSua == -1)  // Bây giờ biến này đã được gán → không còn báo lỗi
            {
                MessageBox.Show("Vui lòng chọn dòng trong giỏ hàng để cập nhật!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtMaSP.Text))
            {
                MessageBox.Show("Thông tin sản phẩm không hợp lệ!");
                return;
            }
            if (!int.TryParse(txtSL.Text, out int sl) || sl <= 0)
            {
                MessageBox.Show("Số lượng phải là số dương!");
                return;
            }

            decimal donGia = decimal.Parse(txtDG.Text.Replace(",", ""));
            float vat = float.Parse(txtVAT.Text);
            decimal thanhTien = sl * donGia * (1 + (decimal)vat / 100);

            DataGridViewRow row = dgvCTHD.Rows[rowIndexDangSua];

            row.Cells["MaSP"].Value = txtMaSP.Text;
            row.Cells["TenSP"].Value = cbxMaTenSP.Text;
            row.Cells["DonViTinh"].Value = txtDVT.Text;
            row.Cells["SlBan"].Value = sl;
            row.Cells["DgBan"].Value = donGia;
            row.Cells["ThueVAT"].Value = vat;
            if (dgvCTHD.Columns.Contains("ThanhTien"))
                row.Cells["ThanhTien"].Value = thanhTien;

            CalculateTotalAmount();
            ClearProductFields();

            rowIndexDangSua = -1; // Reset trạng thái
            MessageBox.Show("Cập nhật thành công!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void btnLuu_Click(object sender, EventArgs e)
        {
            // 1. Kiểm tra giỏ hàng
            if (tempTable.Rows.Count == 0)
            {
                MessageBox.Show("Chưa có sản phẩm nào trong giỏ hàng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 2. Tự động coi như đã thanh toán nếu chọn CK hoặc Ví
            if (rboCK.Checked || rboVTT.Checked)
                daThanhToanQR = true;

            // 3. Xác nhận lưu đơn
            if (MessageBox.Show($"Xác nhận lưu đơn hàng {txtMaHD.Text}?\nTổng thanh toán: {txtThanhToan.Text}",
                "Xác nhận lưu đơn", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    conn.Open();
                    SqlTransaction trans = conn.BeginTransaction();

                    try
                    {
                        // ===== 1. XỬ LÝ MaQuay – ĐẢM BẢO 100% KHÔNG LỖI =====
                        string maQuay = "Q01"; // Giá trị mặc định an toàn
                        if (!string.IsNullOrEmpty(NguoiDungDN.MaQuay))
                        {
                            string checkQuay = "SELECT COUNT(1) FROM QuayTT WHERE MaQuay = @MaQuay";
                            using (SqlCommand cmd = new SqlCommand(checkQuay, conn, trans))
                            {
                                cmd.Parameters.AddWithValue("@MaQuay", NguoiDungDN.MaQuay.Trim());
                                if ((int)cmd.ExecuteScalar() > 0)
                                    maQuay = NguoiDungDN.MaQuay.Trim();
                            }
                        }

                        // ===== 2. XỬ LÝ MaKh – CHỈ LƯU KHI TÍCH ĐIỂM =====
                        string maKhLuu = "KH000"; // Khách lẻ mặc định
                        if (rboTD.Checked && !string.IsNullOrEmpty(txtMaKH.Text) && txtMaKH.Text != "KH000")
                        {
                            string checkKH = "SELECT COUNT(1) FROM KhachHang WHERE MaKh = @MaKh";
                            using (SqlCommand cmd = new SqlCommand(checkKH, conn, trans))
                            {
                                cmd.Parameters.AddWithValue("@MaKh", txtMaKH.Text.Trim());
                                if ((int)cmd.ExecuteScalar() > 0)
                                    maKhLuu = txtMaKH.Text.Trim();
                            }
                        }

                        // ===== 3. LƯU HÓA ĐƠN TRƯỚC (bắt buộc!) =====
                        string sqlHD = @"
                    INSERT INTO HoaDon(MaHD, NgayGio, TongSL, TongTien, ChietKhau, ThanhToan, PTTT, MaNv, MaKh, MaQuay)
                    VALUES(@MaHD, GETDATE(), @TongSL, @TongTien, @ChietKhau, @ThanhToan, @PTTT, @MaNv, @MaKh, @MaQuay)";

                        using (SqlCommand cmdHD = new SqlCommand(sqlHD, conn, trans))
                        {
                            cmdHD.Parameters.AddWithValue("@MaHD", txtMaHD.Text);
                            cmdHD.Parameters.AddWithValue("@TongSL", int.Parse(txtTongSL.Text));
                            cmdHD.Parameters.AddWithValue("@TongTien", ParseTienTe(txtTongTien.Text));
                            cmdHD.Parameters.AddWithValue("@ChietKhau", tongChietKhauKM);
                            cmdHD.Parameters.AddWithValue("@ThanhToan", ParseTienTe(txtThanhToan.Text));
                            cmdHD.Parameters.AddWithValue("@PTTT", rboTM.Checked ? "Tiền mặt" :
                                                                  rboCK.Checked ? "Chuyển khoản" : "Ví điện tử");
                            cmdHD.Parameters.AddWithValue("@MaNv", txtMaNV.Text);
                            cmdHD.Parameters.AddWithValue("@MaKh", maKhLuu);
                            cmdHD.Parameters.AddWithValue("@MaQuay", maQuay);
                            cmdHD.ExecuteNonQuery();
                        }

                        // ===== 4. LƯU CHI TIẾT HÓA ĐƠN + TRỪ TỒN KHO =====
                        foreach (DataRow row in tempTable.Rows)
                        {
                            using (SqlCommand cmd = new SqlCommand(
                                "INSERT INTO CTHD(MaHD, MaSP, SLBan, DgBan, ThueVAT) VALUES(@MaHD, @MaSP, @SLBan, @DgBan, @ThueVAT)", conn, trans))
                            {
                                cmd.Parameters.AddWithValue("@MaHD", txtMaHD.Text);
                                cmd.Parameters.AddWithValue("@MaSP", row["MaSP"].ToString());
                                cmd.Parameters.AddWithValue("@SLBan", Convert.ToInt32(row["SlBan"]));
                                cmd.Parameters.AddWithValue("@DgBan", Convert.ToDecimal(row["DgBan"]));
                                cmd.Parameters.AddWithValue("@ThueVAT", Convert.ToSingle(row["ThueVAT"]));
                                cmd.ExecuteNonQuery();
                            }

                            using (SqlCommand cmd = new SqlCommand(
                                "UPDATE SanPham SET SlTon = SlTon - @SL WHERE MaSP = @MaSP", conn, trans))
                            {
                                cmd.Parameters.AddWithValue("@SL", Convert.ToInt32(row["SlBan"]));
                                cmd.Parameters.AddWithValue("@MaSP", row["MaSP"].ToString());
                                cmd.ExecuteNonQuery();
                            }
                        }

                        // ===== 5. CẬP NHẬT ĐIỂM TÍCH LŨY (chỉ khi tích điểm + có khách thật) =====
                        if (rboTD.Checked && maKhLuu != "KH000")
                        {
                            int diemTich = 0, diemDung = 0;
                            int.TryParse(txtTDT.Text.Replace(",", ""), out diemTich);
                            int.TryParse(txtDSD.Text.Replace(",", ""), out diemDung);

                            using (SqlCommand cmd = new SqlCommand(
                                "UPDATE TheTV SET DiemTL = DiemTL + @Tich - @Dung WHERE MaKh = @MaKh", conn, trans))
                            {
                                cmd.Parameters.AddWithValue("@Tich", diemTich);
                                cmd.Parameters.AddWithValue("@Dung", diemDung);
                                cmd.Parameters.AddWithValue("@MaKh", maKhLuu);
                                cmd.ExecuteNonQuery();
                            }
                        }

                        trans.Commit();
                        MessageBox.Show($"Lưu đơn hàng {txtMaHD.Text} thành công!", "THÀNH CÔNG",
                                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                        LamMoiDonHangMoi();
                    }
                    catch (Exception ex)
                    {
                        trans.Rollback();
                        MessageBox.Show("Lỗi khi lưu đơn hàng:\n" + ex.Message, "LỖI", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối: " + ex.Message);
            }

        }
        

        
        private void btnLuuDonHang_Click(object sender, EventArgs e)
        {
            if (tempTable.Rows.Count == 0)
            {
                MessageBox.Show("Chưa có sản phẩm nào!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Tự động xác nhận thanh toán QR nếu chọn chuyển khoản/ví
            if (rboCK.Checked || rboVTT.Checked) daThanhToanQR = true;

            if (MessageBox.Show($"Xác nhận lưu đơn hàng {txtMaHD.Text}?\nTổng thanh toán: {txtThanhToan.Text}",
                "Xác nhận lưu đơn", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    conn.Open();
                    SqlTransaction trans = conn.BeginTransaction();

                    try
                    {
                        // ====== 1. XỬ LÝ MaQuay – ĐẢM BẢO LUÔN TỒN TẠI ======
                        string maQuay = "Q01"; // Quầy mặc định
                        if (!string.IsNullOrEmpty(NguoiDungDN.MaQuay))
                        {
                            string checkQuay = "SELECT COUNT(*) FROM QuayTT WHERE MaQuay = @MaQuay";
                            using (SqlCommand cmd = new SqlCommand(checkQuay, conn, trans))
                            {
                                cmd.Parameters.AddWithValue("@MaQuay", NguoiDungDN.MaQuay);
                                if ((int)cmd.ExecuteScalar() == 0)
                                    maQuay = "Q01"; // Nếu quầy nhân viên không tồn tại → dùng Q01
                                else
                                    maQuay = NguoiDungDN.MaQuay;
                            }
                        }

                        // ====== 2. XỬ LÝ MaKh – CHỈ LƯU KHI TÍCH ĐIỂM ======
                        string maKhLuu = "KH000"; // Mặc định khách lẻ
                        if (rboTD.Checked && !string.IsNullOrEmpty(txtMaKH.Text) && txtMaKH.Text != "KH000")
                        {
                            // Kiểm tra khách có thật tồn tại không
                            string checkKH = "SELECT COUNT(*) FROM KhachHang WHERE MaKh = @MaKh";
                            using (SqlCommand cmd = new SqlCommand(checkKH, conn, trans))
                            {
                                cmd.Parameters.AddWithValue("@MaKh", txtMaKH.Text);
                                if ((int)cmd.ExecuteScalar() > 0)
                                    maKhLuu = txtMaKH.Text;
                            }
                        }
                        // ====== 3. LƯU HÓA ĐƠN TRƯỚC (bắt buộc!) ======
                        string sqlHD = @"
    INSERT INTO HoaDon(MaHD, NgayGio, TongSL, TongTien, ChietKhau, ThanhToan, PTTT, MaNv, MaKh, MaQuay)
    VALUES (@MaHD, GETDATE(), @TongSL, @TongTien, @ChietKhau, @ThanhToan, @PTTT, @MaNv, @MaKh, @MaQuay)";

                        using (SqlCommand cmdHD = new SqlCommand(sqlHD, conn, trans))
                        {
                            cmdHD.Parameters.AddWithValue("@MaHD", txtMaHD.Text);
                            cmdHD.Parameters.AddWithValue("@TongSL", int.Parse(txtTongSL.Text));

                            // LƯU DẠNG SỐ NGUYÊN (KHÔNG THẬP PHÂN)
                            cmdHD.Parameters.AddWithValue("@TongTien", Convert.ToInt64(ParseTienTe(txtTongTien.Text)));
                            cmdHD.Parameters.AddWithValue("@ChietKhau", Convert.ToInt64(tongChietKhauKM));
                            cmdHD.Parameters.AddWithValue("@ThanhToan", Convert.ToInt64(ParseTienTe(txtThanhToan.Text)));

                            cmdHD.Parameters.AddWithValue("@PTTT", rboTM.Checked ? "Tiền mặt" :
                                                                  rboCK.Checked ? "Chuyển khoản" : "Ví điện tử");
                            cmdHD.Parameters.AddWithValue("@MaNv", txtMaNV.Text);
                            cmdHD.Parameters.AddWithValue("@MaKh", maKhLuu);
                            cmdHD.Parameters.AddWithValue("@MaQuay", maQuay);

                            cmdHD.ExecuteNonQuery();
                        }
                        // ====== 4. LƯU CHI TIẾT HÓA ĐƠN + TRỪ TỒN KHO + LƯU MaThuTuKM ======
                        foreach (DataRow row in tempTable.Rows)
                        {
                            string maSP = row["MaSP"].ToString();
                            int slBan = Convert.ToInt32(row["SlBan"]);
                            decimal dgBan = Convert.ToDecimal(row["DgBan"]);
                            float thueVAT = Convert.ToSingle(row["ThueVAT"]);

                            // TỰ ĐỘNG TÌM MaThuTuKM CHO SẢN PHẨM NÀY (nếu có KM đang hoạt động)
                            string maThuTuKM = null;

                            try
                            {
                                using (SqlConnection connKM = data.getConnect())
                                {
                                    connKM.Open();
                                    string sqlFinKMM = @"
                SELECT TOP 1 tt.MaThuTuKM
                FROM ThuTuKM tt
                INNER JOIN ApDungKM a ON tt.MaThuTuKM = a.MaThuTuKM
                INNER JOIN SanPham s ON (a.LoaiApDung = 'SP' AND a.MaSP = s.MaSP)
                                     OR (a.LoaiApDung = 'DMCon' AND a.MaDMCon = s.MaDM)
                WHERE tt.TrangThai = N'Hoạt Động'
                  AND GETDATE() BETWEEN tt.TuNgay AND tt.DenNgay
                  AND s.MaSP = @MaSP";

                                    using (SqlCommand cmKMM = new SqlCommand(sqlFinKMM, connKM))
                                    {
                                        cmKMM.Parameters.AddWithValue("@MaSP", maSP);
                                        object result = cmKMM.ExecuteScalar();
                                        if (result != null)
                                            maThuTuKM = result.ToString();
                                    }
                                }
                            }
                            catch { /* Nếu lỗi thì bỏ qua, MaThuTuKM = null */ }

                            // LƯU CTHD VỚI MaThuTuKM
                            string sqlCT = @"
        INSERT INTO CTHD (MaHD, MaSP, SLBan, DgBan, ThueVAT, MaThuTuKM)
        VALUES (@MaHD, @MaSP, @SLBan, @DgBan, @ThueVAT, @MaThuTuKM)";

                            using (SqlCommand cmdCT = new SqlCommand(sqlCT, conn, trans))
                            {
                                cmdCT.Parameters.AddWithValue("@MaHD", txtMaHD.Text);
                                cmdCT.Parameters.AddWithValue("@MaSP", maSP);
                                cmdCT.Parameters.AddWithValue("@SLBan", slBan);
                                cmdCT.Parameters.AddWithValue("@DgBan", dgBan);
                                cmdCT.Parameters.AddWithValue("@ThueVAT", thueVAT);
                                cmdCT.Parameters.AddWithValue("@MaThuTuKM", (object)maThuTuKM ?? DBNull.Value);
                                cmdCT.ExecuteNonQuery();
                            }

                            // Trừ tồn kho
                            string sqlTon = "UPDATE SanPham SET SlTon = SlTon - @SL WHERE MaSP = @MaSP";
                            using (SqlCommand cmdTon = new SqlCommand(sqlTon, conn, trans))
                            {
                                cmdTon.Parameters.AddWithValue("@SL", slBan);
                                cmdTon.Parameters.AddWithValue("@MaSP", maSP);
                                cmdTon.ExecuteNonQuery();
                            }
                        }

                        // ====== 5. CẬP NHẬT ĐIỂM (chỉ khi tích điểm + có khách thật) ======
                        if (rboTD.Checked && maKhLuu != "KH000")
                        {
                            int diemTich = 0, diemDung = 0;
                            int.TryParse(txtTDT.Text.Replace(",", ""), out diemTich);
                            int.TryParse(txtDSD.Text.Replace(",", ""), out diemDung);

                            string sqlDiem = "UPDATE TheTV SET DiemTL = DiemTL + @Tich - @Dung WHERE MaKh = @MaKh";
                            using (SqlCommand cmd = new SqlCommand(sqlDiem, conn, trans))
                            {
                                cmd.Parameters.AddWithValue("@Tich", diemTich);
                                cmd.Parameters.AddWithValue("@Dung", diemDung);
                                cmd.Parameters.AddWithValue("@MaKh", maKhLuu);
                                cmd.ExecuteNonQuery();
                            }
                        }

                        trans.Commit();

                        MessageBox.Show($"Lưu đơn hàng {txtMaHD.Text} thành công!", "THÀNH CÔNG",
                                        MessageBoxButtons.OK, MessageBoxIcon.Information);

                        LamMoiDonHangMoi();
                    }
                    catch (Exception ex)
                    {
                        trans.Rollback();
                        MessageBox.Show("Lỗi khi lưu đơn: " + ex.Message, "LỖI", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối: " + ex.Message);
            }
        }

        // Hàm làm mới form cho đơn hàng tiếp theo
        private void LamMoiDonHangMoi()
        {
            tempTable.Clear();
            txtMaHD.Text = SinhMaHoaDonMoi();
            txtTongSL.Text = "0";
            txtTongTien.Text = "0 VND";
            txtCK.Text = "0 VNĐ";
            txtThanhToan.Text = "0 VND";
            txtTDT.Text = "0";
            txtDSD.Text = "0";
            txtTienNhan.Clear();
            txtTienThoi.Clear();

          
            cbxMaTenSP.Focus();
        }
        private void txtMaMH_TextChanged(object sender, EventArgs e)
        {
          
            
        }
        private void dgvCTHD_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= dgvCTHD.Rows.Count || dgvCTHD.Rows[e.RowIndex].IsNewRow)
                return;

            // ===> THÊM DÒNG NÀY VÀO ĐÂY (QUAN TRỌNG NHẤT) <===
            rowIndexDangSua = e.RowIndex;  // Lưu lại dòng đang chọn để sửa
                                           // ================================================

            DataGridViewRow row = dgvCTHD.Rows[e.RowIndex];

            // Load dữ liệu lên các ô nhập
            txtMaSP.Text = row.Cells["MaSP"].Value?.ToString() ?? "";
            cbxMaTenSP.Text = row.Cells["TenSP"].Value?.ToString() ?? "";
            txtDVT.Text = row.Cells["DonViTinh"].Value?.ToString() ?? "";
            txtSL.Text = row.Cells["SlBan"].Value?.ToString() ?? "1";
            txtDG.Text = Convert.ToDecimal(row.Cells["DgBan"].Value).ToString("#,0");
            txtVAT.Text = row.Cells["ThueVAT"].Value?.ToString() ?? "5";

            TinhThanhTien();

            if (!string.IsNullOrEmpty(txtMaSP.Text))
            {
                int sl = int.Parse(txtSL.Text);
                ApDungKhuyenMaiTuDong();
            }

            txtSL.Focus();
            txtSL.SelectAll();
        }


        private void rboTD_CheckedChanged(object sender, EventArgs e)
        {
            if (rboTD.Checked)
            {
                if (string.IsNullOrEmpty(txtMaKH.Text) || txtMaKH.Text == "KH000")
                {
                    MessageBox.Show("Vui lòng nhập SĐT hoặc quét thẻ thành viên để tích điểm!",
                                    "Chưa có thông tin khách", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtSDT.Focus();
                    rboKTD.Checked = true; // Tự động quay lại "Không tích điểm"
                    return;
                }
            }
            TinhLaiTatCa();
        }
        private string SinhMaHoaDonMoi()
        {
            string maHdMoi = "HD001";
            string query = "SELECT TOP 1 MaHd FROM HoaDon ORDER BY MaHd DESC";

            using (SqlConnection conn = data.getConnect())
            {
                // Chỉ mở khi kết nối chưa mở
                if (conn.State != ConnectionState.Open)
                    conn.Open();

                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    object result = cmd.ExecuteScalar();
                    if (result != null && result.ToString().StartsWith("HD"))
                    {
                        string maHdCu = result.ToString();
                        int soCu = int.Parse(maHdCu.Substring(2));    // Lấy phần số
                        int soMoi = soCu + 1;
                        maHdMoi = "HD" + soMoi.ToString("D3");        // Định dạng HDxxx
                    }
                }
            }

            return maHdMoi;
        }

        private void txtSDT_TextChanged(object sender, EventArgs e)
        {
            string sdt = txtSDT.Text.Trim();

            if (sdt.Length < 10)
            {
                // Nếu xóa SĐT → tự động chuyển về "Không tích điểm"
                rboKTD.Checked = true;  // Không tích điểm
                XoaThongTinKhach();
                return;
            }

            string query = @"
        SELECT kh.MaKh, kh.HoTenKh, ISNULL(tt.DiemTL, 0) AS DiemTL
        FROM KhachHang kh
        LEFT JOIN TheTV tt ON kh.MaKh = tt.MaKH
        WHERE kh.Sdt = @Sdt";

            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    conn.Open();
                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@Sdt", sdt);
                        using (SqlDataReader r = cmd.ExecuteReader())
                        {
                            if (r.Read())
                            {
                                txtMaKH.Text = r["MaKh"].ToString();
                                txtHoTenKH.Text = r["HoTenKh"].ToString();
                                txtTDTL.Text = Convert.ToInt32(r["DiemTL"]).ToString("N0");
                                txtTDT.Text = "0";
                                txtDSD.Text = "0";

                                // TỰ ĐỘNG CHỌN "Tích điểm" KHI TÌM THẤY KHÁCH
                                rboTD.Checked = true;

                                TinhLaiTatCa();
                                MessageBox.Show("Tìm thấy khách hàng thành viên!\nĐã tự động chọn chế độ Tích điểm.",
                                                "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                XoaThongTinKhach();
                                rboKTD.Checked = true; // Không tích điểm
                            }
                        }
                    }
                }
            }
            catch { }
        }
        // Hàm chính: Tính điểm tích + cộng vào txtTDTL
        private void CapNhatDiemTichLuy()
        {
            if (!rboTD.Checked)
            {
                txtTDT.Text = "0";
                // Khi bỏ tích điểm → giữ nguyên txtTDTL (không trừ điểm mới)
                return;
            }

            // Lấy tiền thanh toán hiện tại (sau chiết khấu, trước điểm sử dụng)
            if (decimal.TryParse(txtThanhToan.Text.Replace("VND", "").Replace(",", "").Trim(), out decimal thanhToan))
            {
                int diemMoi = (int)(thanhToan / 1000); // 1000đ = 1 điểm
                txtTDT.Text = diemMoi.ToString("N0");

                // CỘNG LUÔN VÀO TỔNG ĐIỂM (txtTDTL)
                if (int.TryParse(txtTDTL.Text.Replace(",", ""), out int diemHienTai))
                {
                    txtTDTL.Text = (diemHienTai + diemMoi).ToString("N0");
                }
            }
            else
            {
                txtTDT.Text = "0";
            }
        }
        private void btnTaoTTV_Click(object sender, EventArgs e)
        {
            TaoTTV taoTTV = new TaoTTV(this); // Truyền form hiện tại
            taoTTV.Show();
            this.Enabled = false;
        }

        private void btnInHD_Click(object sender, EventArgs e)
        {
            try
            {
                List<CTHD> dsCTHD = new List<CTHD>();
                int stt = 1;
                foreach (DataRow row in tempTable.Rows)
                {
                    int slBan = Convert.ToInt32(row["SlBan"]);
                    decimal dgBan = Convert.ToDecimal(row["DgBan"]);
                    float thuePhanTram = Convert.ToSingle(row["ThueVAT"]); // ví dụ: 5, 8, 10

                    dsCTHD.Add(new CTHD
                    {
                        STT = stt++,
                        TenSP = row["TenSP"].ToString(),
                        SLBan = slBan,
                        DgBan = dgBan,
                        // 🔥 SỬA: Ép kiểu float → decimal để hiển thị nguyên 5, 8, 10
                        ThueVAT = Convert.ToDecimal(thuePhanTram),  // ← HOẶC (decimal)thuePhanTram
                        ThanhTien = Convert.ToDecimal(row["ThanhTien"])
                    });
                }

                string maHD = txtMaHD.Text.Trim();
                string ngayLap = dtpNgayLapHD.Text.Trim();

                string tenQuay = lblQuay.Text.Trim();
                string tenNV = lblHoTenNV.Text.Trim();
                


                int tongSL = int.Parse(txtTongSL.Text);
                
                // ===> SỬ DỤNG HÀM AN TOÀN <===
                decimal tongCong = ParseTienTe(txtTongTien.Text);
                decimal chietKhau = ParseTienTe(txtCK.Text);
                decimal thanhToan = ParseTienTe(txtThanhToan.Text);
                decimal tienNhan = ParseTienTe(txtTienNhan.Text);
                decimal tienThoi = ParseTienTe(txtTienThoi.Text);
                
                HoaDonBH frmInHD = new HoaDonBH(dsCTHD, maHD, ngayLap, tenQuay, tenNV, tongSL, tongCong, chietKhau, thanhToan, tienNhan, tienThoi);
                frmInHD.ShowDialog();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi in hóa đơn: " + ex.Message);
            }
        }
        private long ParseTienTe(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return 0;

            // Loại bỏ tất cả ký tự không phải số
            string cleaned = new string(text.Where(char.IsDigit).ToArray());

            if (long.TryParse(cleaned, out long result))
                return result;

            return 0;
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

        private void guna2Panel2_Paint(object sender, PaintEventArgs e)
        {

        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void groupBox5_Enter(object sender, EventArgs e)
        {

        }

        private void guna2Panel4_Paint(object sender, PaintEventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void label8_Click(object sender, EventArgs e)
        {

        }

        private void label13_Click(object sender, EventArgs e)
        {

        }

        private void txtMaKH_TextChanged(object sender, EventArgs e)
        {

        }

        private void label12_Click(object sender, EventArgs e)
        {

        }

        private void txtHoTenKH_TextChanged(object sender, EventArgs e)
        {

        }

        private void pbxSP_Click(object sender, EventArgs e)
        {

        }

        private void guna2TextBox1_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void label10_Click(object sender, EventArgs e)
        {

        }

        private void label15_Click(object sender, EventArgs e)
        {

        }

        private void label21_Click(object sender, EventArgs e)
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

        private void label31_Click(object sender, EventArgs e)
        {

        }

        private void lblThoiGianThuc_Click(object sender, EventArgs e)
        {

        }

        private void guna2Button4_Click(object sender, EventArgs e)
        {

        }

        private void btnTheTV_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            XemTTV xemttv = new XemTTV();

            // Hiển thị Form quản lý nhân viên
            xemttv.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void cbxDMSP_SelectedIndexChanged(object sender, EventArgs e)
        {
            string maDM = cbxDMSP.SelectedValue?.ToString() ?? "";

            cbxMaTenSP.Items.Clear();
            cbxMaTenSP.Text = "";
            ClearProductFields();

            string query = @"
        SELECT MaSP, TenSP
        FROM SanPham
        WHERE 1=1";
            if (!string.IsNullOrEmpty(maDM))
                query += " AND MaDM = @MaDM";
            query += " ORDER BY TenSP";

            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    conn.Open();
                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        if (!string.IsNullOrEmpty(maDM))
                            cmd.Parameters.AddWithValue("@MaDM", maDM);

                        using (SqlDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                string maSP = reader["MaSP"].ToString().Trim();
                                string tenSP = reader["TenSP"].ToString().Trim();
                                cbxMaTenSP.Items.Add(new SanPhamItem { MaSP = maSP, TenSP = tenSP });
                            }
                        }
                    }
                }

                // ===> THÊM DÒNG NÀY VÀO ĐÂY <===
                if (cbxMaTenSP.Items.Count > 0)
                {
                    cbxMaTenSP.DroppedDown = true;  // Tự động thả xuống khi có dữ liệu
                }
                // =================================
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải sản phẩm: " + ex.Message);
            }
        }


        // =============== ĐIỀN THÔNG TIN SẢN PHẨM ===============
        private void TinhThanhTien()
        {
            if (decimal.TryParse(txtDG.Text.Replace(",", ""), out decimal donGia) &&
                int.TryParse(txtSL.Text, out int soLuong) &&
                float.TryParse(txtVAT.Text, out float vat) &&
                soLuong > 0)
            {
                decimal thanhTien = soLuong * donGia * (1 + (decimal)vat / 100);
                txtThanhTien.Text = thanhTien.ToString("#,0 VND");
            }
            else
            {
                txtThanhTien.Text = "0 VND";
            }
        }

        private void ClearProductFields()
        {
            txtMaSP.Clear();
            cbxMaTenSP.Text = "";           // Xóa text hiển thị
            cbxMaTenSP.SelectedIndex = -1;  // Bỏ chọn item
            txtDVT.Clear();
            txtDG.Clear();
            txtVAT.Clear();
            txtSL.Text = "1";
            //ResetKhuyenMai();
        }
        //---------
        // =============== KHUYẾN MÃI ===============
        private void ResetKhuyenMai()
        {
           
            moTaKhuyenMai = "";
            sanPhamTangTemp.Clear();
            txtCK.Text = "0 VND";
            lblKM.Text = "Không có khuyến mãi";
        }

        private void ApDungKhuyenMaiTuDong()
        {
            // BƯỚC 1: Tính tổng tiền sau VAT (trước mọi khuyến mãi)
            decimal tongTienSauVAT = 0;
            int tongSoLuong = 0;

            foreach (DataRow row in tempTable.Rows)
            {
                int sl = Convert.ToInt32(row["SlBan"]);
                decimal dg = Convert.ToDecimal(row["DgBan"]);
                float vat = Convert.ToSingle(row["ThueVAT"]);
                decimal thanhTien = sl * dg * (1 + (decimal)vat / 100);

                tongTienSauVAT += thanhTien;
                tongSoLuong += sl;
            }

            // Reset mô tả KM (không reset tongChietKhauKM nữa!)
            moTaKhuyenMai = "";
            sanPhamTangTemp.Clear();

            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    conn.Open();

                    string sql = @"
                SELECT  tt.MaThuTuKM,
                        tt.MaCTKM,
                        tt.HinhThucKM,
                        ISNULL(tt.SoTienKM, 0) AS DieuKienTien,
                        ISNULL(tt.SoLuongKM, 0) AS DieuKienSL,
                        ISNULL(tt.ChietKhauKM, 0) AS ChietKhau,
                        ISNULL(tt.DienGiaiThuTuKM, N'Khuyến mãi') AS TenKM
                FROM ThuTuKM tt
                WHERE tt.TrangThai = N'Hoạt Động'
                  AND GETDATE() BETWEEN tt.TuNgay AND tt.DenNgay
                ORDER BY 
                    CASE WHEN tt.MaCTKM = 'CT' THEN 0 ELSE 1 END,  -- Ưu tiên KM toàn đơn trước
                    tt.SoTienKM DESC";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    using (SqlDataReader r = cmd.ExecuteReader())
                    {
                        while (r.Read())
                        {
                            string maKM = r["MaThuTuKM"].ToString();
                            string loaiKM = r["MaCTKM"].ToString().Trim(); // SP, NSP, CT
                            string hinhThuc = r["HinhThucKM"].ToString();
                            decimal dkTien = Convert.ToDecimal(r["DieuKienTien"]);
                            int dkSL = Convert.ToInt32(r["DieuKienSL"]);
                            decimal giamGia = Convert.ToDecimal(r["ChietKhau"]);
                            string tenKM = r["TenKM"].ToString();

                            // ========================================
                            // 1. KHUYẾN MÃI TOÀN ĐƠN HÀNG (CT) – ƯU TIÊN CAO NHẤT
                            // ========================================
                            if (loaiKM == "CT" && tongTienSauVAT >= dkTien)
                            {
                                decimal tienGiam = 0;

                                if (hinhThuc == "Giảm tiền")
                                    tienGiam = giamGia;
                                else if (hinhThuc == "Giảm %")
                                    tienGiam = tongTienSauVAT * giamGia / 100;

                                tongChietKhauKM += tienGiam;
                                moTaKhuyenMai += $"{tenKM}: -{tienGiam:#,0}đ (toàn đơn); ";

                                // Nếu là tặng hàng → thêm sản phẩm tặng vào giỏ
                                if (hinhThuc == "Tặng hàng")
                                    ThemSanPhamTang(maKM, conn);

                                // Chỉ áp dụng 1 KM toàn đơn duy nhất → thoát luôn
                                goto CapNhatVaThoat;
                            }

                            // ========================================
                            // 2. KHUYẾN MÃI THEO SẢN PHẨM (SP)
                            // ========================================
                            else if (loaiKM == "SP")
                            {
                                foreach (DataRow sp in tempTable.Rows)
                                {
                                    if (!SanPhamThuocKM(maKM, sp["MaSP"].ToString())) continue;

                                    decimal thanhTienSP = Convert.ToDecimal(sp["ThanhTien"]);
                                    if (thanhTienSP < dkTien) continue;

                                    decimal giam = 0;
                                    if (hinhThuc == "Giảm tiền")
                                        giam = giamGia * Convert.ToInt32(sp["SlBan"]);
                                    else if (hinhThuc == "Giảm %")
                                        giam = thanhTienSP * giamGia / 100;

                                    tongChietKhauKM += giam;
                                    moTaKhuyenMai += $"{tenKM}: {sp["TenSP"]} -{giam:#,0}đ; ";
                                }
                            }

                            // ========================================
                            // 3. KHUYẾN MÃI NHÓM SẢN PHẨM (NSP)
                            // ========================================
                            else if (loaiKM == "NSP")
                            {
                                var spTrongKM = tempTable.AsEnumerable()
        .Where(row => SanPhamThuocKM(maKM, row["MaSP"].ToString()))
        .ToList();

                                int tongSLNhom = spTrongKM.Sum(x => Convert.ToInt32(x["SlBan"])); // ĐỔI TÊN BIẾN

                                if (dkSL > 0 && tongSLNhom >= dkSL)
                                {
                                    int soLan = tongSLNhom / dkSL;

                                    if (hinhThuc == "Tặng hàng")
                                    {
                                        ThemSanPhamTang(maKM, conn);
                                        moTaKhuyenMai += $"{tenKM}: Tặng hàng x{soLan}; ";
                                    }
                                    else
                                    {
                                        decimal tongTienNhom = spTrongKM.Sum(x => Convert.ToDecimal(x["ThanhTien"]));
                                        decimal giam = hinhThuc == "Giảm tiền"
                                            ? giamGia * soLan
                                            : tongTienNhom * giamGia / 100;

                                        tongChietKhauKM += giam;
                                        moTaKhuyenMai += $"{tenKM}: -{giam:#,0}đ (nhóm); ";
                                    }
                                }
                            }
                        }
                    }

                CapNhatVaThoat:
                    // Cập nhật giao diện
                    txtCK.Text = tongChietKhauKM > 0 ? $"-{tongChietKhauKM:#,0} VNĐ" : "0 VNĐ";
                    lblKM.Text = string.IsNullOrEmpty(moTaKhuyenMai.Trim()) ? "Không có khuyến mãi" : moTaKhuyenMai.TrimEnd(';', ' ');

                    // TÍNH LẠI TỔNG THANH TOÁN (SAU KHI ĐÃ CÓ KHUYẾN MÃI)
                    CalculateTotalAmount();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi áp dụng khuyến mãi:\n" + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Kiểm tra sản phẩm có thuộc chương trình KM không
        private bool SanPhamThuocKM(string maThuTuKM, string maSP)
        {
            using (SqlConnection conn = data.getConnect())
            {
                conn.Open();
                string sql = @"
            SELECT COUNT(1)
            FROM ApDungKM a
            LEFT JOIN SanPham s ON (a.LoaiApDung = 'SP' AND a.MaSP = s.MaSP)
                                OR (a.LoaiApDung = 'DMCon' AND a.MaDMCon = s.MaDMCon)
            WHERE a.MaThuTuKM = @MaKM AND s.MaSP = @MaSP";

                using (SqlCommand cmd = new SqlCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@MaKM", maThuTuKM);
                    cmd.Parameters.AddWithValue("@MaSP", maSP);
                    return (int)cmd.ExecuteScalar() > 0;
                }
            }
        }

        private void ThemSanPhamTang(string maThuTu, SqlConnection conn)
        {
            string query = @"
                SELECT sp.MaSP, sp.TenSP, sp.DonViTinh, spkm.SoLuong
                FROM SanPhamKM spkm
                INNER JOIN SanPham sp ON spkm.MaSP = sp.MaSP
                WHERE spkm.MaThuTuKM = @MaThuTu";

            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                cmd.Parameters.AddWithValue("@MaThuTu", maThuTu);
                using (SqlDataReader r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        moTaKhuyenMai += $"Tặng {r["SoLuong"]} {r["TenSP"]}; ";

                        DataRow rowTang = tempTable.NewRow();
                        rowTang["MaSP"] = r["MaSP"];
                        rowTang["TenSP"] = r["TenSP"].ToString() + " (Tặng)";
                        rowTang["DonViTinh"] = r["DonViTinh"];
                        rowTang["SlBan"] = r["SoLuong"];
                        rowTang["DgBan"] = 0m;
                        rowTang["ThueVAT"] = 0f;
                        sanPhamTangTemp.Add(rowTang);
                    }
                }
            }
        }
        private void FillSanPhamByMa(string maSP)
        {
            string query = @"
        SELECT MaSP, TenSP, DonViTinh, DgBan, ThueVAT
        FROM SanPham
        WHERE MaSP = @MaSP";

            try
            {
                using (SqlConnection conn = data.getConnect())
                {
                    conn.Open();
                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@MaSP", maSP);
                        using (SqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                txtMaSP.Text = reader["MaSP"].ToString();
                                txtDVT.Text = reader["DonViTinh"].ToString();
                                txtDG.Text = Convert.ToDecimal(reader["DgBan"]).ToString("#,0");
                                txtVAT.Text = reader["ThueVAT"]?.ToString() ?? "5";

                                // Tính Thành tiền ngay khi chọn sản phẩm
                                TinhThanhTien();

                                // Áp dụng khuyến mãi
                                ResetKhuyenMai();
                                int sl = string.IsNullOrEmpty(txtSL.Text) ? 1 : int.Parse(txtSL.Text);
                                ApDungKhuyenMaiTuDong();

                                // Focus vào số lượng để nhân viên chỉnh nhanh
                                txtSL.Focus();
                                txtSL.SelectAll();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải thông tin sản phẩm: " + ex.Message);
            }
        }
        private void cbxMaTenSP_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbxMaTenSP.SelectedItem == null) return;

            // Lấy object SanPhamItem đã chọn
            SanPhamItem selected = (SanPhamItem)cbxMaTenSP.SelectedItem;
            string maSP = selected.MaSP;

            // Load thông tin chi tiết sản phẩm
            FillSanPhamByMa(maSP);

        }
        private void cbxMaTenSP_TextChanged(object sender, EventArgs e)
        {
            if (cbxMaTenSP.Text.Length >= 2 && cbxMaTenSP.Items.Count > 0)
            {
                cbxMaTenSP.DroppedDown = true;
                // Đưa con trỏ về cuối để tiếp tục gõ
                cbxMaTenSP.SelectionStart = cbxMaTenSP.Text.Length;
            }
        }

        private void txtSL_TextChanged(object sender, EventArgs e)
        {
            TinhThanhTien();

            // Nếu đã chọn sản phẩm → cập nhật lại khuyến mãi (nếu có điều kiện theo số lượng)
            if (!string.IsNullOrEmpty(txtMaSP.Text))
            {
                int sl = string.IsNullOrEmpty(txtSL.Text) ? 1 : int.Parse(txtSL.Text);
                ApDungKhuyenMaiTuDong();
            }

            CalculateTotalAmount(); 
        }
        private void XoaThongTinKhach()
        {
            txtMaKH.Clear(); txtHoTenKH.Clear();
            txtTDTL.Text = "0";
            txtTDT.Text = "0";
            txtDSD.Text = "0";
        }
        private void rboKTD_CheckedChanged(object sender, EventArgs e)
        {
            if (rboKTD.Checked)
            {
                // Có thể giữ lại SĐT hoặc xóa cũng được, tùy bạn
                // Mình giữ lại SĐT để lần sau tiện tìm lại
                txtTDT.Text = "0";
                TinhLaiTatCa();
            }
        }
        

        private void txtDSD_TextChanged(object sender, EventArgs e)
        {
            if (!int.TryParse(txtDSD.Text.Replace(",", ""), out int diemDung))
            {
                txtDSD.Text = "0";
                txtDSD.SelectAll();
                diemDung = 0;
            }

            if (int.TryParse(txtTDTL.Text.Replace(",", ""), out int diemHienCo))
            {
                if (diemDung > diemHienCo)
                {
                    MessageBox.Show($"Chỉ được dùng tối đa {diemHienCo:N0} điểm!", "Thông báo",
                                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtDSD.Text = diemHienCo.ToString("N0");
                    txtDSD.SelectAll();
                    diemDung = diemHienCo;
                }
            }

            CalculateTotalAmount(); // Tính lại tổng tiền (trừ điểm)
        }
        // 4. Hàm chính: Tính điểm + tổng tiền (gọi mọi lúc cần)
        private void CapNhatDiemVaTongTien()
        {
            // Bước 1: Tính tổng tiền trước mọi thứ (VAT, chiết khấu, điểm sử dụng)
            CalculateTotalAmount();

            // Bước 2: Nếu chọn tích điểm → tính điểm mới và cộng luôn vào txtTDTL
            if (rboTD.Checked)
            {
                if (decimal.TryParse(txtThanhToan.Text.Replace("VND", "").Replace(",", "").Trim(), out decimal thanhToanHienTai))
                {
                    int diemMoi = (int)(thanhToanHienTai / 1000); // 1000đ = 1 điểm
                    txtTDT.Text = diemMoi.ToString("N0");

                    // Cộng luôn vào tổng điểm
                    if (int.TryParse(txtTDTL.Text.Replace(",", ""), out int diemHienTai))
                    {
                        txtTDTL.Text = (diemHienTai + diemMoi).ToString("N0");
                    }
                }
            }
            else
            {
                txtTDT.Text = "0";
                // Nếu bỏ tích → không cộng điểm mới (nhưng giữ điểm cũ)
            }
        }

        // 4. CalculateTotalAmount – chỉ trừ điểm sử dụng
        private void CalculateTotalAmount()
        {
            decimal tongTruoc = 0;
            int tongSL = 0;

            foreach (DataRow row in tempTable.Rows)
            {
                int sl = Convert.ToInt32(row["SlBan"]);
                decimal dg = Convert.ToDecimal(row["DgBan"]);
                float vat = Convert.ToSingle(row["ThueVAT"]);
                decimal thanhTien = sl * dg * (1 + (decimal)vat / 100);
                tongTruoc += thanhTien;
                tongSL += sl;
            }

            // TRỪ KHUYẾN MÃI (bao gồm cả loại CT)
            decimal thanhToan = tongTruoc - tongChietKhauKM;

            // Trừ điểm (nếu có)
            if (int.TryParse(txtDSD.Text.Replace(",", ""), out int diemDung) && diemDung > 0)
                thanhToan -= diemDung;

            thanhToan = thanhToan < 0 ? 0 : thanhToan;

            txtTongTien.Text = tongTruoc.ToString("#,0 VND");
            txtCK.Text = tongChietKhauKM > 0 ? $"-{tongChietKhauKM:#,0} VNĐ" : "0 VNĐ";
            txtThanhToan.Text = thanhToan.ToString("#,0 VND");
            txtTongSL.Text = tongSL.ToString();
        }
        // 5. Gọi lại ở mọi nơi cần
        private void TinhLaiTatCa()
        {
            CalculateTotalAmount();
            CapNhatDiemTichLuy(); // Đảm bảo điểm mới được cộng vào txtTDTL
        }

        private void guna2Button3_Click(object sender, EventArgs e)
        {
            
        }
    }
    
}
