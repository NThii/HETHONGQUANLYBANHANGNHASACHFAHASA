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
    public partial class TrangChuKT : Form
    {
        public TrangChuKT()
        {
            InitializeComponent();
        }
        ketnoi data = new ketnoi(); // lớp kết nối giống bạn đang dùng
        DataTable dtThongKe = new DataTable(); // bảng tạm cho thống kê
        BindingSource bsThongKe = new BindingSource();
        
        private void TrangChuKT_Load(object sender, EventArgs e)
        {
            // Tự động hiển thị mã và tên nhân viên
            txtMaNV.Text = NguoiDungDN.MaNV;
            txtHoTenNV.Text = NguoiDungDN.HoTenNV;

            txtMaNV.ReadOnly = true;
            lblHoTenNV.Text = NguoiDungDN.HoTenNV;

            // Sinh mã báo cáo mới
            txtMaBC.Text = SinhMaBaoCaoMoi();

            // Load các loại báo cáo
            LoadLoaiBaoCao();

            BindingSource bsThongKe = new BindingSource();
            bsThongKe.DataSource = dtThongKe;
            dgvThongKe.DataSource = bsThongKe;
            bindingNavigator2.BindingSource = bsThongKe;

          

        }
        private void LoadLoaiBaoCao()
        {

            DataTable dtLoai = new DataTable();
            dtLoai.Columns.Add("TenHienThi");
            dtLoai.Columns.Add("GiaTri");

            dtLoai.Rows.Add("Doanh thu", "Doanh thu");
            dtLoai.Rows.Add("Tồn kho", "Tồn kho");
            dtLoai.Rows.Add("Nhập hàng", "Nhập hàng");
            dtLoai.Rows.Add("Xuất hàng", "Xuất hàng");
            dtLoai.Rows.Add("Top 5 bán chạy", "Top 5 bán chạy");
            dtLoai.Rows.Add("Bán chậm", "Bán chậm");
            dtLoai.Rows.Add("Doanh thu theo nhân viên", "DT theo nhân viên");
            dtLoai.Rows.Add("Doanh thu theo NCC", "DT theo NCC");
            dtLoai.Rows.Add("Doanh thu theo loại hàng", "DT theo loại hàng");
            dtLoai.Rows.Add("Tổng hợp tháng", "Tổng hợp tháng");
            dtLoai.Rows.Add("Nhập – Xuất – Tồn", "NXT");

            cbxLoaiBC.DataSource = dtLoai;
            cbxLoaiBC.DisplayMember = "TenHienThi";
            cbxLoaiBC.ValueMember = "GiaTri";

        }
        // Hàm ClearGrid() dùng để reset DataGridView cho tất cả các loại báo cáo
        private void ClearGrid()
        {
            dgvThongKe.DataSource = null;
            bsThongKe.DataSource = null;
            dgvThongKe.Columns.Clear();
            dgvThongKe.AutoGenerateColumns = true;
            dtThongKe.Clear();
            bindingNavigator2.BindingSource = null;
        }
        private string SinhMaBaoCaoMoi()
        {
            string vietTat = "BC";  // Cố định tiền tố BC
            string maMoi = vietTat + "001";
            string query = $"SELECT TOP 1 MaBC FROM tbBaoCao WHERE MaBC LIKE '{vietTat}%' ORDER BY MaBC DESC";

            using (SqlConnection conn = data.getConnect())
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                //conn.Open();
                object result = cmd.ExecuteScalar();
                if (result != null)
                {
                    // Lấy phần số trong mã báo cáo hiện tại
                    string soStr = result.ToString().Substring(vietTat.Length);
                    int so = int.Parse(soStr) + 1;
                    maMoi = vietTat + so.ToString("D3");
                }
            }
            return maMoi;
        }


        private void btnThongKe_Click(object sender, EventArgs e)
        {
            string loaiBC = cbxLoaiBC.SelectedValue?.ToString();
            DateTime tuNgay = dtpTuNgay.Value.Date;
            DateTime denNgay = dtpDenNgay.Value.Date;

            if (string.IsNullOrEmpty(loaiBC))
            {
                MessageBox.Show("Vui lòng chọn loại báo cáo!", "Thông báo");
                return;
            }

            ClearGrid();

            string query = "";

            switch (loaiBC)
            {
                case "Doanh thu":
                    query = $@"
SELECT mh.MaMh, mh.TenMh, CONVERT(date, hd.NgaylapHD) AS NgayLapHD,
       SUM(ct.SlMua) AS SoLuong,
       SUM(ct.SlMua * ct.DgBan) AS GiaTri
FROM tbCTHD ct
JOIN tbHoaDon hd ON ct.MaHd = hd.MaHd
JOIN tbMatHang mh ON ct.MaMh = mh.MaMh
WHERE hd.NgaylapHD BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY mh.MaMh, mh.TenMh, CONVERT(date, hd.NgaylapHD)";
                    break;

                case "Tồn kho":
                    query = @"
SELECT MaMh, TenMh, SlTon AS SoLuong,
       (SlTon * DgBan) AS GiaTri
FROM tbMatHang
WHERE SlTon > 0";
                    break;

                case "Nhập hàng":
                    query = $@"
SELECT mh.MaMh, mh.TenMh, CONVERT(date, pn.NgayLapPNK) AS NgayNhap,
       SUM(ct.SlNhap) AS SoLuong,
       SUM(ct.SlNhap * ct.DgNhap) AS GiaTri
FROM tbCTPN ct
JOIN tbPhieuNK pn ON ct.MaPNK = pn.MaPNK
JOIN tbMatHang mh ON ct.MaMh = mh.MaMh
WHERE pn.NgayLapPNK BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY mh.MaMh, mh.TenMh, CONVERT(date, pn.NgayLapPNK)";
                    break;

                case "Xuất hàng":
                    query = $@"
SELECT mh.MaMh, mh.TenMh, CONVERT(date, px.NgayLapPXK) AS NgayXuat,
       SUM(ct.SlXuat) AS SoLuong,
       SUM(ct.SlXuat * ct.DgXuat) AS GiaTri
FROM tbCTPX ct
JOIN tbPhieuXK px ON ct.MaPXK = px.MaPXK
JOIN tbMatHang mh ON ct.MaMh = mh.MaMh
WHERE px.NgayLapPXK BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY mh.MaMh, mh.TenMh, CONVERT(date, px.NgayLapPXK)";
                    break;

                case "DT theo nhân viên":
                    query = $@"
SELECT nv.MaNv, nv.HoTenNv,
       SUM(ct.SlMua * ct.DgBan) AS GiaTri
FROM tbCTHD ct
JOIN tbHoaDon hd ON ct.MaHd = hd.MaHd
JOIN tbNhanVien nv ON hd.MaNv = nv.MaNv
WHERE hd.NgaylapHD BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY nv.MaNv, nv.HoTenNv";
                    break;

                case "DT theo NCC":
                    query = $@"
SELECT ncc.MaNCC, ncc.TenNCC,
       SUM(ct.SlMua * ct.DgBan) AS GiaTri
FROM tbCTHD ct
JOIN tbHoaDon hd ON ct.MaHd = hd.MaHd
JOIN tbMatHang mh ON ct.MaMh = mh.MaMh
JOIN tbNhaCC ncc ON mh.MaMh = ncc.MaMh
WHERE hd.NgaylapHD BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY ncc.MaNCC, ncc.TenNCC";
                    break;

                case "DT theo loại hàng":
                    query = $@"
SELECT lo.MaLoaiHang, lo.TenLoaiHang,
       SUM(ct.SlMua * ct.DgBan) AS GiaTri
FROM tbCTHD ct
JOIN tbHoaDon hd ON ct.MaHd = hd.MaHd
JOIN tbMatHang mh ON ct.MaMh = mh.MaMh
JOIN tbLoaiHang lo ON mh.MaLoaiHang = lo.MaLoaiHang
WHERE hd.NgaylapHD BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY lo.MaLoaiHang, lo.TenLoaiHang";
                    break;

                case "Tổng hợp tháng":
                    query = $@"
SELECT FORMAT(hd.NgaylapHD, 'yyyy-MM') AS Thang,
       SUM(ct.SlMua * ct.DgBan) AS GiaTri
FROM tbCTHD ct
JOIN tbHoaDon hd ON ct.MaHd = hd.MaHd
WHERE hd.NgaylapHD BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY FORMAT(hd.NgaylapHD, 'yyyy-MM')";
                    break;

                case "Top 5 bán chạy":
                    query = $@"
SELECT TOP 5 mh.MaMh, mh.TenMh,
       SUM(ct.SlMua) AS SoLuong,
       SUM(ct.SlMua * ct.DgBan) AS GiaTri
FROM tbCTHD ct
JOIN tbHoaDon hd ON ct.MaHd = hd.MaHd
JOIN tbMatHang mh ON ct.MaMh = mh.MaMh
WHERE hd.NgaylapHD BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY mh.MaMh, mh.TenMh
ORDER BY SoLuong DESC";
                    break;

                case "Bán chậm":
                    query = $@"
SELECT mh.MaMh, mh.TenMh,
       SUM(ct.SlMua) AS SoLuong,
       SUM(ct.SlMua * ct.DgBan) AS GiaTri
FROM tbCTHD ct
JOIN tbHoaDon hd ON ct.MaHd = hd.MaHd
JOIN tbMatHang mh ON ct.MaMh = mh.MaMh
WHERE hd.NgaylapHD BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
GROUP BY mh.MaMh, mh.TenMh
ORDER BY SoLuong ASC";
                    break;

                case "NXT":
                    query = $@"
SELECT mh.MaMh, mh.TenMh,
       ISNULL(nhap.TongNhap, 0) AS SoLuongNhap,
       ISNULL(xuat.TongXuat, 0) AS SoLuongXuat,
       mh.SlTon AS TonKho
FROM tbMatHang mh
LEFT JOIN (
    SELECT MaMh, SUM(SlNhap) AS TongNhap
    FROM tbCTPN ct
    JOIN tbPhieuNK pn ON ct.MaPNK = pn.MaPNK
    WHERE pn.NgayLapPNK BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
    GROUP BY MaMh
) nhap ON mh.MaMh = nhap.MaMh
LEFT JOIN (
    SELECT MaMh, SUM(SlXuat) AS TongXuat
    FROM tbCTPX ct
    JOIN tbPhieuXK px ON ct.MaPXK = px.MaPXK
    WHERE px.NgayLapPXK BETWEEN '{tuNgay:yyyy-MM-dd}' AND '{denNgay:yyyy-MM-dd}'
    GROUP BY MaMh
) xuat ON mh.MaMh = xuat.MaMh";
                    break;

                default:
                    MessageBox.Show("Loại báo cáo chưa hỗ trợ", "Thông báo");
                    return;
            }

            DataTable tempTable = new DataTable();
            SqlDataAdapter da = new SqlDataAdapter(query, data.getConnect());
            da.Fill(tempTable);
            dgvThongKe.DataSource = tempTable;
            dtThongKe = tempTable;

            decimal tong = 0;
            if (dtThongKe.Columns.Contains("GiaTri"))
            {
                foreach (DataRow row in dtThongKe.Rows)
                    tong += Convert.ToDecimal(row["GiaTri"]);
            }
            txtTongGT.Text = tong.ToString("N0") + " VND";
        }
    

        private void btnLuu_Click(object sender, EventArgs e)
        {
            if (dtThongKe.Rows.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu để lưu!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string maBC = txtMaBC.Text.Trim();
            string tenBC = txtTenBC.Text.Trim();
            string loaiBC = cbxLoaiBC.SelectedValue?.ToString();
            DateTime tuNgay = dtpTuNgay.Value;
            DateTime denNgay = dtpDenNgay.Value;
            decimal tongGiaTri = 0;

            string tongGTText = txtTongGT.Text.Replace("VND", "").Replace(",", "").Trim();
            decimal.TryParse(tongGTText, out tongGiaTri);

            string maNV = txtMaNV.Text;

            using (SqlConnection conn = data.getConnect())
            {
                using (SqlTransaction tran = conn.BeginTransaction())
                using (SqlCommand cmd = conn.CreateCommand())
                {
                    cmd.Transaction = tran;
                    try
                    {
                        // Lưu bảng báo cáo chính
                        cmd.CommandText = @"
INSERT INTO tbBaoCao (MaBC, TenBC, LoaiBC, TuNgay, DenNgay, TongGiaTri, MaNv)
VALUES (@MaBC, @TenBC, @LoaiBC, @TuNgay, @DenNgay, @TongGiaTri, @MaNV)";
                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                        cmd.Parameters.AddWithValue("@TenBC", tenBC);
                        cmd.Parameters.AddWithValue("@LoaiBC", loaiBC);
                        cmd.Parameters.AddWithValue("@TuNgay", tuNgay);
                        cmd.Parameters.AddWithValue("@DenNgay", denNgay);
                        cmd.Parameters.AddWithValue("@TongGiaTri", tongGiaTri);
                        cmd.Parameters.AddWithValue("@MaNV", maNV);
                        cmd.ExecuteNonQuery();

                        // Chỉ lưu chi tiết nếu có đủ cột cần thiết
                        if (dtThongKe.Columns.Contains("MaHd"))
                        {
                            switch (loaiBC)
                            {
                                case "Doanh thu":
                                    foreach (DataRow row in dtThongKe.Rows)
                                    {
                                        cmd.Parameters.Clear();
                                        cmd.CommandText = @"
INSERT INTO tbThongKeCT (MaBC, MaHd, SoLuong, GiaTri)
VALUES (@MaBC, @MaHd, @SoLuong, @GiaTri)";
                                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                                        cmd.Parameters.AddWithValue("@MaHd", row["MaHd"].ToString());
                                        cmd.Parameters.AddWithValue("@SoLuong", Convert.ToInt32(row["SoLuong"]));
                                        cmd.Parameters.AddWithValue("@GiaTri", Convert.ToDecimal(row["GiaTri"]));
                                        cmd.ExecuteNonQuery();
                                    }
                                    break;

                                case "Top 5 bán chạy":
                                case "Bán chậm":
                                    foreach (DataRow row in dtThongKe.Rows)
                                    {
                                        cmd.Parameters.Clear();
                                        cmd.CommandText = @"
INSERT INTO tbThongKeCT (MaBC, MaMh, SoLuong, GiaTri)
VALUES (@MaBC, @MaMh, @SoLuong, @GiaTri)";
                                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                                        cmd.Parameters.AddWithValue("@MaMh", row["MaMh"].ToString());
                                        cmd.Parameters.AddWithValue("@SoLuong", Convert.ToInt32(row["SoLuong"]));
                                        cmd.Parameters.AddWithValue("@GiaTri", Convert.ToDecimal(row["GiaTri"]));
                                        cmd.ExecuteNonQuery();
                                    }
                                    break;

                                case "DT theo nhân viên":
                                    foreach (DataRow row in dtThongKe.Rows)
                                    {
                                        cmd.Parameters.Clear();
                                        cmd.CommandText = @"
INSERT INTO tbThongKeCT (MaBC, MaNV, GiaTri)
VALUES (@MaBC, @MaNV, @GiaTri)";
                                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                                        cmd.Parameters.AddWithValue("@MaNV", row["MaNV"].ToString());
                                        cmd.Parameters.AddWithValue("@GiaTri", Convert.ToDecimal(row["GiaTri"]));
                                        cmd.ExecuteNonQuery();
                                    }
                                    break;

                                case "DT theo NCC":
                                    foreach (DataRow row in dtThongKe.Rows)
                                    {
                                        cmd.Parameters.Clear();
                                        cmd.CommandText = @"
INSERT INTO tbThongKeCT (MaBC, MaNCC, GiaTri)
VALUES (@MaBC, @MaNCC, @GiaTri)";
                                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                                        cmd.Parameters.AddWithValue("@MaNCC", row["MaNCC"].ToString());
                                        cmd.Parameters.AddWithValue("@GiaTri", Convert.ToDecimal(row["GiaTri"]));
                                        cmd.ExecuteNonQuery();
                                    }
                                    break;

                                case "DT theo loại hàng":
                                    foreach (DataRow row in dtThongKe.Rows)
                                    {
                                        cmd.Parameters.Clear();
                                        cmd.CommandText = @"
INSERT INTO tbThongKeCT (MaBC, MaLoaiHang, GiaTri)
VALUES (@MaBC, @MaLoaiHang, @GiaTri)";
                                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                                        cmd.Parameters.AddWithValue("@MaLoaiHang", row["MaLoaiHang"].ToString());
                                        cmd.Parameters.AddWithValue("@GiaTri", Convert.ToDecimal(row["GiaTri"]));
                                        cmd.ExecuteNonQuery();
                                    }
                                    break;

                                case "Tổng hợp tháng":
                                    foreach (DataRow row in dtThongKe.Rows)
                                    {
                                        cmd.Parameters.Clear();
                                        cmd.CommandText = @"
INSERT INTO tbThongKeCT (MaBC, Thang, GiaTri)
VALUES (@MaBC, @Thang, @GiaTri)";
                                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                                        cmd.Parameters.AddWithValue("@Thang", row["Thang"].ToString());
                                        cmd.Parameters.AddWithValue("@GiaTri", Convert.ToDecimal(row["GiaTri"]));
                                        cmd.ExecuteNonQuery();
                                    }
                                    break;

                                case "Nhập hàng":
                                case "Xuất hàng":
                                    foreach (DataRow row in dtThongKe.Rows)
                                    {
                                        cmd.Parameters.Clear();
                                        cmd.CommandText = @"
INSERT INTO tbThongKeCT (MaBC, MaMh, NgayNhapXuat, SoLuong, GiaTri)
VALUES (@MaBC, @MaMh, @NgayNhapXuat, @SoLuong, @GiaTri)";
                                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                                        cmd.Parameters.AddWithValue("@MaMh", row["MaMh"].ToString());
                                        cmd.Parameters.AddWithValue("@NgayNhapXuat", Convert.ToDateTime(row["NgayNhap"])); // hoặc NgayXuat
                                        cmd.Parameters.AddWithValue("@SoLuong", Convert.ToInt32(row["SoLuong"]));
                                        cmd.Parameters.AddWithValue("@GiaTri", Convert.ToDecimal(row["GiaTri"]));
                                        cmd.ExecuteNonQuery();
                                    }
                                    break;

                                case "NXT":
                                    foreach (DataRow row in dtThongKe.Rows)
                                    {
                                        cmd.Parameters.Clear();
                                        cmd.CommandText = @"
INSERT INTO tbThongKeCT (MaBC, MaMh, SoLuongNhap, SoLuongXuat, TonKho)
VALUES (@MaBC, @MaMh, @Nhap, @Xuat, @Ton)";
                                        cmd.Parameters.AddWithValue("@MaBC", maBC);
                                        cmd.Parameters.AddWithValue("@MaMh", row["MaMh"].ToString());
                                        cmd.Parameters.AddWithValue("@Nhap", Convert.ToInt32(row["SoLuongNhap"]));
                                        cmd.Parameters.AddWithValue("@Xuat", Convert.ToInt32(row["SoLuongXuat"]));
                                        cmd.Parameters.AddWithValue("@Ton", Convert.ToInt32(row["TonKho"]));
                                        cmd.ExecuteNonQuery();
                                    }
                                    break;
                            }

                        }

                        tran.Commit();
                        MessageBox.Show("Lưu báo cáo thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        // Reset
                        txtMaBC.Text = SinhMaBaoCaoMoi();
                        txtTenBC.Clear();
                        txtTongGT.Clear();
                        dtThongKe.Clear();
                        dgvThongKe.DataSource = null;
                    }
                    catch (Exception ex)
                    {
                        tran.Rollback();
                        MessageBox.Show("Lỗi khi lưu báo cáo: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void btnXemBCTK_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            XemBCTK xembctk = new XemBCTK();

            // Hiển thị Form quản lý nhân viên
            xembctk.Show();
            // Ẩn form hiện tại
            this.Hide();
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

        private void cbxLoaiBC_SelectedIndexChanged(object sender, EventArgs e)
        {
            bool canUseDate = cbxLoaiBC.Text != "Tồn kho";

            dtpTuNgay.Enabled = canUseDate;
            dtpDenNgay.Enabled = canUseDate;
        }

        private void label9_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            XemBCTK xembctk = new XemBCTK();

            // Hiển thị Form quản lý nhân viên
            xembctk.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        private void btnInHD_Click(object sender, EventArgs e)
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
