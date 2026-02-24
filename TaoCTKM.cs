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
using static System.Windows.Forms.VisualStyles.VisualStyleElement.ProgressBar;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public partial class TaoCTKM : Form
    {
        private string maThuTuKMToEdit = ""; // Biến lưu mã khi sửa
        public TaoCTKM()
        {
            InitializeComponent();
        }
        // Constructor mới để sửa (nhận MaThuTuKM)
        // Constructor để sửa (nhận MaThuTuKM)
        public TaoCTKM(string maThuTuKM)
        {
            InitializeComponent();

            maThuTuKMToEdit = maThuTuKM;

            // SỬA: Load ComboBox trước khi fill dữ liệu
            LoadComboBoxMaCTKM();

            // Setup dgv trước khi add row
            SetupDgvDieuKien();
            SetupDgvSanPhamKM();
            SetupDgvApDung();

            LoadDuLieuKhiSua(maThuTuKM);
        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        private string currentMaThuTuKM = ""; // Biến lưu MaThuTuKM hiện tại (khi sửa chi tiết KM)
        private string currentMaCTKM = ""; // Lưu MaCTKM khi sửa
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
        
        private void TaoCTKM_Load(object sender, EventArgs e)
        {
            cbxHTKM.Items.AddRange(new[] { "Giảm tiền", "Giảm %", "Tặng hàng" });
            cbxKTT.Items.AddRange(new[] { "Số Lượng", "Số Tiền" });
            cbxTrangThai.Items.AddRange(new[] { "Hoạt động", "Tạm ngưng" });

            // Chỉ load combo MaCTKM khi tạo mới
            if (string.IsNullOrEmpty(maThuTuKMToEdit))
            {
                LoadComboBoxMaCTKM();
                SetupDgvDieuKien();
                SetupDgvSanPhamKM();
                SetupDgvApDung();
                LoadTreeViewDanhMuc();
                LoadDuLieuDeXuatSanPham();
            }

            dgvSanPhamKM.EditingControlShowing += dgvSanPhamKM_EditingControlShowing;
            dgvSanPhamKM.CellEndEdit += dgvSanPhamKM_CellEndEdit;
            dgvApDung.CellEndEdit += dgvApDung_CellEndEdit;
        }

        // Load dữ liệu cũ khi sửa
        private void LoadDuLieuKhiSua(string maThuTuKM)
        {
            string query = "SELECT * FROM ThuTuKM WHERE MaThuTuKM = @ma";
            DataTable dt = data.ExecuteQuery(query, new[] { new SqlParameter("@ma", maThuTuKM) });

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];

                txtMaTTKM.Text = row["MaThuTuKM"].ToString();
                txtDGTTKM.Text = row["DienGiaiThuTuKM"].ToString();
                dtpTuNgay.Value = Convert.ToDateTime(row["TuNgay"]);
                dtpDenNgay.Value = Convert.ToDateTime(row["DenNgay"]);

                // SỬA: Dùng SelectedIndex = -1 trước khi gán để tránh lỗi
                cbxMaCTKM.SelectedIndex = -1;
                cbxHTKM.SelectedIndex = -1;
                cbxKTT.SelectedIndex = -1;
                cbxTrangThai.SelectedIndex = -1;

                // Gán giá trị ComboBox (dùng Text thay vì SelectedItem để chắc chắn)
                cbxMaCTKM.Text = row["MaCTKM"].ToString();
                cbxHTKM.Text = row["HinhThucKM"].ToString();
                cbxKTT.Text = row["KiemTraKM"].ToString();
                cbxTrangThai.Text = row["TrangThai"].ToString();

                // SỬA: Gọi thủ công sự kiện để fill Loại CTKM và Diễn giải CTKM
                cbxMaCTKM_SelectedIndexChanged(null, null);

                // Fill dgvDieuKien
                dgvDieuKien.Rows.Clear();
                dgvDieuKien.Rows.Add(
                    row["SoLuongKM"] == DBNull.Value ? "" : row["SoLuongKM"].ToString(),
                    row["SoTienKM"] == DBNull.Value ? "" : row["SoTienKM"].ToString(),
                    row["ChietKhauKM"] == DBNull.Value ? "" : row["ChietKhauKM"].ToString(),
                    row["SoSuatKM"] == DBNull.Value ? "" : row["SoSuatKM"].ToString()
                );

                // Load dgvApDung và dgvSanPhamKM
                LoadApDungKM(maThuTuKM);
                LoadSanPhamTang(maThuTuKM);

                txtMaTTKM.Enabled = false;
            }
        }
        // Load áp dụng
        private void LoadApDungKM(string maThuTuKM)
        {
            string query = @"
                SELECT LoaiApDung, MaSP, MaDMCon, GhiChu
                FROM ApDungKM
                WHERE MaThuTuKM = @ma";

            DataTable dt = data.ExecuteQuery(query, new[] { new SqlParameter("@ma", maThuTuKM) });

            dgvApDung.Rows.Clear();
            foreach (DataRow row in dt.Rows)
            {
                string maSP = row["MaSP"] == DBNull.Value ? "" : row["MaSP"].ToString();
                string tenSP = "";
                string dvt = "";

                if (!string.IsNullOrEmpty(maSP))
                {
                    string qSP = "SELECT TenSP, DonViTinh FROM SanPham WHERE MaSP = @ma";
                    DataTable dtSP = data.ExecuteQuery(qSP, new[] { new SqlParameter("@ma", maSP) });
                    if (dtSP.Rows.Count > 0)
                    {
                        tenSP = dtSP.Rows[0]["TenSP"].ToString();
                        dvt = dtSP.Rows[0]["DonViTinh"].ToString();
                    }
                }

                dgvApDung.Rows.Add(
                    row["LoaiApDung"],
                    maSP,
                    tenSP,
                    dvt,
                    row["MaDMCon"] == DBNull.Value ? "" : row["MaDMCon"],
                    row["GhiChu"]
                );
            }
        }

        // Load sản phẩm tặng
        private void LoadSanPhamTang(string maThuTuKM)
        {
            string query = @"
                SELECT sp.MaSP + ' - ' + sp.TenSP AS Display, sp.TenSP, sp.DonViTinh AS DVT, sk.SoLuong
                FROM SanPhamKM sk
                INNER JOIN SanPham sp ON sk.MaSP = sp.MaSP
                WHERE sk.MaThuTuKM = @ma";

            DataTable dt = data.ExecuteQuery(query, new[] { new SqlParameter("@ma", maThuTuKM) });

            dgvSanPhamKM.Rows.Clear();
            foreach (DataRow row in dt.Rows)
            {
                dgvSanPhamKM.Rows.Add(
                    row["Display"],
                    row["TenSP"],
                    row["DVT"],
                    row["SoLuong"]
                );
            }
        }

        // Cập nhật ComboBox MaCTKM (thêm vào Load form hoặc hàm khởi tạo)
        private void LoadComboBoxMaCTKM()
        {
            cbxMaCTKM.Items.Clear();
            string query = "SELECT MaCTKM FROM CTKM ORDER BY MaCTKM";
            DataTable dt = data.ExcuteQuery(query);
            foreach (DataRow row in dt.Rows)
                cbxMaCTKM.Items.Add(row["MaCTKM"].ToString());
        }
        private void SetupDgvDieuKien()
        {
            dgvDieuKien.AutoGenerateColumns = false;
            dgvDieuKien.Columns.Clear();
            dgvDieuKien.Columns.Add(new DataGridViewTextBoxColumn { Name = "SoLuong", HeaderText = "Số lượng" });
            dgvDieuKien.Columns.Add(new DataGridViewTextBoxColumn { Name = "SoTien", HeaderText = "Số tiền" });
            dgvDieuKien.Columns.Add(new DataGridViewTextBoxColumn { Name = "ChietKhau", HeaderText = "Chiết khấu" }); // <-- Tên cột thay đổi theo hình thức
            dgvDieuKien.Columns.Add(new DataGridViewTextBoxColumn { Name = "SoSuat", HeaderText = "Số suất" });
        }

        private void SetupDgvSanPhamKM()
        {
            dgvSanPhamKM.AutoGenerateColumns = false;
            dgvSanPhamKM.Columns.Clear();

            // Cột ComboBox Mã SP - hiển thị "MaSP - TenSP", rộng để thấy hết
            DataGridViewComboBoxColumn colMaSP = new DataGridViewComboBoxColumn
            {
                Name = "MaSP",
                HeaderText = "Mã Sản Phẩm",
                Width = 300, // <-- Rộng để thấy hết "MaSP - TenSP"
                FlatStyle = FlatStyle.Flat,
                DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton // Hiển thị nút thả xuống rõ ràng
            };
            dgvSanPhamKM.Columns.Add(colMaSP);

            // Các cột còn lại
            dgvSanPhamKM.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "TenSP",
                HeaderText = "Tên SP",
                ReadOnly = true,
                Width = 250
            });
            dgvSanPhamKM.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "DVT",
                HeaderText = "Đơn Vị",
                ReadOnly = true,
                Width = 100
            });
            dgvSanPhamKM.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "SoLuong",
                HeaderText = "Số Lượng Tặng",
                ValueType = typeof(int),
                Width = 120
            });

            // Header đỏ FAHASA
            dgvSanPhamKM.EnableHeadersVisualStyles = false;
            dgvSanPhamKM.ColumnHeadersDefaultCellStyle.BackColor = Color.Maroon;
            dgvSanPhamKM.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvSanPhamKM.ColumnHeadersDefaultCellStyle.Font = new Font("Inter V", 10F, FontStyle.Bold);
        }

        // <-- Sửa: dgvApDung thêm cột Tên SP
        private void SetupDgvApDung()
        {
            dgvApDung.AutoGenerateColumns = false;
            dgvApDung.Columns.Clear();

            dgvApDung.Columns.Add(new DataGridViewTextBoxColumn { Name = "LoaiApDung", HeaderText = "Loại Áp Dụng" });
            dgvApDung.Columns.Add(new DataGridViewTextBoxColumn { Name = "MaSP", HeaderText = "Mã SP" });
            dgvApDung.Columns.Add(new DataGridViewTextBoxColumn { Name = "TenSP", HeaderText = "Tên SP", ReadOnly = true }); // <-- Mới: Tên SP
            dgvApDung.Columns.Add(new DataGridViewTextBoxColumn { Name = "DVT", HeaderText = "Đơn Vị Tính", ReadOnly = true }); // <-- Mới: Đơn Vị Tính
            dgvApDung.Columns.Add(new DataGridViewTextBoxColumn { Name = "MaDMCon", HeaderText = "Mã DMCon" });
            dgvApDung.Columns.Add(new DataGridViewTextBoxColumn { Name = "GhiChu", HeaderText = "Ghi chú" });
        }

        #region === ComboBox đề xuất & Fill SP ===
        private void LoadDuLieuDeXuatSanPham()
        {
            string query = "SELECT MaSP, TenSP FROM SanPham WHERE SlTon > 0 ORDER BY MaSP";
            DataTable dt = data.ExcuteQuery(query);

            var items = new List<string>();
            foreach (DataRow row in dt.Rows)
            {
                string ma = row["MaSP"]?.ToString().Trim() ?? "";
                string ten = row["TenSP"]?.ToString().Trim() ?? ""; // <-- Sửa ở đây: xóa " without null check"
                items.Add($"{ma} - {ten}");
            }

            if (dgvSanPhamKM.Columns["MaSP"] is DataGridViewComboBoxColumn col)
            {
                col.DataSource = items;
            }
        }

        private void dgvSanPhamKM_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {
            if (dgvSanPhamKM.CurrentCell.ColumnIndex == dgvSanPhamKM.Columns["MaSP"].Index && e.Control is ComboBox cb)
            {
                cb.DropDownStyle = ComboBoxStyle.DropDown;
                cb.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                cb.TextChanged -= Cb_TextChanged;
                cb.TextChanged += Cb_TextChanged;
            }
        }

        private void Cb_TextChanged(object sender, EventArgs e)
        {
            if (sender is ComboBox cb)
            {
                cb.DroppedDown = true;
                cb.SelectionStart = cb.Text.Length;
            }
        }

        private void dgvSanPhamKM_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == dgvSanPhamKM.Columns["MaSP"].Index && e.RowIndex >= 0)
            {
                string selected = dgvSanPhamKM.Rows[e.RowIndex].Cells["MaSP"].Value?.ToString() ?? "";
                if (string.IsNullOrEmpty(selected)) return;

                // Lấy MaSP từ chuỗi "MaSP - TenSP"
                string maSP = selected.Split(new string[] { " - " }, StringSplitOptions.None)[0].Trim();

                string query = "SELECT TenSP, DonViTinh FROM SanPham WHERE MaSP = @ma";
                DataTable dt = data.ExecuteQuery(query, new[] { new SqlParameter("@ma", maSP) });

                if (dt.Rows.Count > 0)
                {
                    dgvSanPhamKM.Rows[e.RowIndex].Cells["TenSP"].Value = dt.Rows[0]["TenSP"].ToString();
                    dgvSanPhamKM.Rows[e.RowIndex].Cells["DVT"].Value = dt.Rows[0]["DonViTinh"].ToString();
                }
                else
                {
                    dgvSanPhamKM.Rows[e.RowIndex].Cells["TenSP"].Value = "Không tìm thấy";
                    dgvSanPhamKM.Rows[e.RowIndex].Cells["DVT"].Value = "";
                }
            }
        }

        // <-- Mới: Fill Tên SP cho dgvApDung
        private void dgvApDung_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == dgvApDung.Columns["MaSP"].Index && e.RowIndex >= 0)
            {
                string maSP = dgvApDung.Rows[e.RowIndex].Cells["MaSP"].Value?.ToString().Trim();
                if (string.IsNullOrEmpty(maSP)) return;

                string query = "SELECT TenSP, DonViTinh FROM SanPham WHERE MaSP = @ma";
                DataTable dt = data.ExecuteQuery(query, new[] { new SqlParameter("@ma", maSP) });

                if (dt.Rows.Count > 0)
                {
                    dgvApDung.Rows[e.RowIndex].Cells["TenSP"].Value = dt.Rows[0]["TenSP"].ToString();
                    dgvApDung.Rows[e.RowIndex].Cells["DVT"].Value = dt.Rows[0]["DonViTinh"].ToString();
                }
                else
                {
                    dgvApDung.Rows[e.RowIndex].Cells["TenSP"].Value = "Không tìm thấy";
                    dgvApDung.Rows[e.RowIndex].Cells["DVT"].Value = "";
                }
            }
        }

        private void FillThongTinSPKhiChonMaSP(DataGridView dgv, int rowIndex, int colIndex)
        {
            if (rowIndex < 0 || colIndex != dgv.Columns["MaSP"].Index) return;

            string selected = dgv.Rows[rowIndex].Cells["MaSP"].Value?.ToString() ?? "";
            if (string.IsNullOrEmpty(selected)) return;

            string maSP = selected.Split('-')[0].Trim();

            string query = "SELECT TenSP FROM SanPham WHERE MaSP = @ma";
            DataTable dt = data.ExecuteQuery(query, new[] { new SqlParameter("@ma", maSP) });

            if (dt.Rows.Count > 0 && dgv.Columns.Contains("TenSP"))
            {
                dgv.Rows[rowIndex].Cells["TenSP"].Value = dt.Rows[0]["TenSP"].ToString();
            }
        }
        #endregion

        #region === TreeView Danh Mục (cho tab Sản Phẩm Áp Dụng) ===
        private void LoadTreeViewDanhMuc()
        {
            treeDanhMuc.Nodes.Clear();
            string queryDM = "SELECT MaDM, TenDM FROM DanhMucSP";
            DataTable dtDM = data.ExcuteQuery(queryDM);

            foreach (DataRow dm in dtDM.Rows)
            {
                TreeNode nodeDM = new TreeNode(dm["TenDM"].ToString())
                {
                    Tag = "DM|" + dm["MaDM"]
                };
                treeDanhMuc.Nodes.Add(nodeDM);

                // Load danh mục con
                string queryDMCon = $"SELECT MaDMCon, TenDMCon FROM DanhMucConSP WHERE MaDM = '{dm["MaDM"]}'";
                DataTable dtDMCon = data.ExcuteQuery(queryDMCon);
                foreach (DataRow dmcon in dtDMCon.Rows)
                {
                    TreeNode nodeDMCon = new TreeNode(dmcon["TenDMCon"].ToString())
                    {
                        Tag = "DMCON" + dmcon["MaDMCon"]
                    };
                    nodeDM.Nodes.Add(nodeDMCon);

                    // Load sản phẩm trong danh mục con
                    string querySP = $"SELECT MaSP, TenSP FROM SanPham WHERE MaDMCon = '{dmcon["MaDMCon"]}'";
                    DataTable dtSP = data.ExcuteQuery(querySP);
                    foreach (DataRow sp in dtSP.Rows)
                    {
                        TreeNode nodeSP = new TreeNode($"{sp["MaSP"]} - {sp["TenSP"]}")
                        {
                            Tag = "SP|" + sp["MaSP"]
                        };
                        nodeDMCon.Nodes.Add(nodeSP);
                    }
                }
            }
        }
        private void Combo_TextChanged(object sender, EventArgs e)
        {
            ComboBox combo = sender as ComboBox;
            if (combo == null) return;

            string text = combo.Text.Trim();
            if (string.IsNullOrEmpty(text))
            {
                combo.DroppedDown = false;
                return;
            }

            // Lọc theo ký tự đầu
            combo.DroppedDown = true;
            Cursor.Current = Cursors.Default;

            // Di chuyển con trỏ về cuối
            combo.SelectionStart = text.Length;
            combo.SelectionLength = 0;
        }
        
       
        private void cbxMaCTKM_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbxMaCTKM.SelectedItem == null) return;

            string maCTKM = cbxMaCTKM.SelectedItem.ToString();
            currentMaCTKM = maCTKM;

            string query = "SELECT LoaiCTKM, DienGiaiCTKM FROM CTKM WHERE MaCTKM = @ma";
            var dt = data.ExecuteQuery(query, new[] { new SqlParameter("@ma", maCTKM) });

            if (dt.Rows.Count == 0) return;

            string loaiCTKM = dt.Rows[0]["LoaiCTKM"].ToString().Trim();
            txtLoaiCTKM.Text = loaiCTKM;
            txtDienGiaiCTKM.Text = dt.Rows[0]["DienGiaiCTKM"]?.ToString() ?? "";

            // ================== XỬ LÝ THEO LOẠI KHUYẾN MÃI ==================
            if (maCTKM == "CT" || loaiCTKM.Contains("Chứng từ"))
            {
                // Loại CHỨNG TỪ → TOÀN ĐƠN → KHÔNG CẦN CHỌN SẢN PHẨM ÁP DỤNG
                dgvApDung.Enabled = false;
                dgvApDung.Visible = false;

                // Nhưng vẫn cho phép tặng hàng (ví dụ: đơn 1 triệu tặng balo)
                dgvSanPhamKM.Enabled = cbxHTKM.Text == "Tặng hàng";
                dgvSanPhamKM.Visible = true;

                
            }
            else
            {
                // Loại SP hoặc NSP → BẮT BUỘC CHỌN SẢN PHẨM/DANH MỤC
                dgvApDung.Enabled = true;
                dgvApDung.Visible = true;

                dgvSanPhamKM.Enabled = cbxHTKM.Text == "Tặng hàng";
                dgvSanPhamKM.Visible = true;

                //lblCanhBao.Visible = false;
            }

        }
        private void LoadDanhSachApDung(string maCTKM)
        {
            try
            {
                string query = @"
                    SELECT LoaiApDung, MaSP, MaDMCon, GhiChu 
                    FROM ApDungKM 
                    WHERE MaThuTuKM IN (SELECT MaThuTuKM FROM ThuTuKM WHERE MaCTKM = @maCTKM)
                       OR MaThuTuKM IS NULL"; // Nếu cần load theo CTKM, điều chỉnh lại

                // Nếu bạn muốn load theo MaThuTuKM hiện tại (khi đang sửa chi tiết), dùng currentMaThuTuKM
                if (!string.IsNullOrEmpty(currentMaThuTuKM))
                {
                    query = @"
                        SELECT LoaiApDung, MaSP, MaDMCon, GhiChu 
                        FROM ApDungKM 
                        WHERE MaThuTuKM = @maTT";
                    var param = new SqlParameter("@maTT", currentMaThuTuKM);
                    DataTable dt = data.ExecuteQuery(query, new[] { param });
                    dgvApDung.DataSource = dt;
                }
                else
                {
                    dgvApDung.DataSource = null; // Trống khi tạo mới
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi load áp dụng: " + ex.Message);
                dgvApDung.DataSource = null;
            }
        }
        private void dgvSanPhamKM_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == dgvSanPhamKM.Columns["MaSP"].Index && e.RowIndex >= 0)
            {
                var cell = dgvSanPhamKM.Rows[e.RowIndex].Cells["MaSP"];
                string selected = cell.Value?.ToString() ?? "";
                if (string.IsNullOrEmpty(selected)) return;

                // Lấy MaSP từ chuỗi "MaSP - TenSP"
                string maSP = selected.Split('-')[0].Trim();

                // Lấy thông tin sản phẩm
                string query = "SELECT TenSP, MaDMCon, DonViTinh FROM SanPham WHERE MaSP = @ma";
                var param = new[] { new SqlParameter("@ma", maSP) };
                DataTable dt = data.ExecuteQuery(query, param);

                if (dt.Rows.Count > 0)
                {
                    dgvSanPhamKM.Rows[e.RowIndex].Cells["TenSP"].Value = dt.Rows[0]["TenSP"].ToString();

                    // Nếu có cột DanhMucCon
                    if (dgvSanPhamKM.Columns.Contains("DanhMucCon"))
                    {
                        string maDMCon = dt.Rows[0]["MaDMCon"].ToString();
                        string tenDM = data.ExecuteScalar($"SELECT TenDMCon FROM DanhMucConSP WHERE MaDMCon = '{maDMCon}'")?.ToString() ?? "";
                        dgvSanPhamKM.Rows[e.RowIndex].Cells["DanhMucCon"].Value = tenDM;
                    }

                    if (dgvSanPhamKM.Columns.Contains("DVT"))
                        dgvSanPhamKM.Rows[e.RowIndex].Cells["DVT"].Value = dt.Rows[0]["DonViTinh"].ToString();
                }
            }
        }

        private void btnAddFromTree_Click(object sender, EventArgs e)
        {
            if (treeDanhMuc.SelectedNode == null)
            {
                MessageBox.Show("Vui lòng chọn sản phẩm hoặc danh mục con!");
                return;
            }

            string tag = treeDanhMuc.SelectedNode.Tag?.ToString() ?? "";
            string loai = "";
            string maSP = "";
            string maDMCon = "";
            string tenSP = "";
            string dvt = "";

            if (tag.StartsWith("SP|"))
            {
                loai = "SP";
                maSP = tag.Substring(3);

                // Lấy thông tin Tên SP và Đơn Vị Tính từ CSDL
                string query = "SELECT TenSP, DonViTinh FROM SanPham WHERE MaSP = @ma";
                DataTable dt = data.ExecuteQuery(query, new[] { new SqlParameter("@ma", maSP) });

                if (dt.Rows.Count > 0)
                {
                    tenSP = dt.Rows[0]["TenSP"].ToString();
                    dvt = dt.Rows[0]["DonViTinh"].ToString();
                }
            }
            else if (tag.StartsWith("DMCON|"))
            {
                loai = "DMCon";
                maDMCon = tag.Substring(6);
            }
            else
            {
                return;
            }

            // Thêm dòng mới vào dgvApDung với đầy đủ thông tin
            dgvApDung.Rows.Add(loai, maSP, tenSP, dvt, maDMCon, "");
        }

        private void dgvDieuKien_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void cbxHTKM_SelectedIndexChanged(object sender, EventArgs e)
        {
            string hinhThucKM = cbxHTKM.SelectedItem?.ToString() ?? "";

            if (hinhThucKM == "Tặng hàng")
            {
                dgvSanPhamKM.Enabled = true;
                dgvSanPhamKM.Visible = true;
                dgvSanPhamKM.BringToFront(); // đưa lên trên nếu bị che
            }
            else
            {
                dgvSanPhamKM.Enabled = false;
                dgvSanPhamKM.Visible = false; // Ẩn hẳn cho đẹp
                dgvSanPhamKM.Rows.Clear();
            }

            // Cập nhật tiêu đề cột chiết khấu
            if (hinhThucKM == "Giảm tiền")
                dgvDieuKien.Columns["ChietKhau"].HeaderText = "Chiết khấu (đ)";
            else if (hinhThucKM == "Giảm %")
                dgvDieuKien.Columns["ChietKhau"].HeaderText = "Chiết khấu (%)";
            else
                dgvDieuKien.Columns["ChietKhau"].HeaderText = "Chiết khấu";
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            currentMaCTKM = "";
            currentMaThuTuKM = "";
            cbxMaCTKM.SelectedIndex = -1;
            txtLoaiCTKM.Clear();
            txtDienGiaiCTKM.Clear();
            // Xóa trắng các dgv
            dgvDieuKien.Rows.Clear();
            dgvSanPhamKM.Rows.Clear();
            dgvApDung.Rows.Clear();
            MessageBox.Show("Sẵn sàng tạo chương trình khuyến mãi mới!", "Thêm mới", MessageBoxButtons.OK, MessageBoxIcon.Information);

            // HIỆN LẠI ĐẦY ĐỦ KHI TẠO MỚI
            dgvApDung.Enabled = true;
            dgvApDung.Visible = true;
            dgvSanPhamKM.Enabled = false;
            dgvSanPhamKM.Visible = false;
            

            MessageBox.Show("Sẵn sàng tạo chương trình khuyến mãi mới!", "Thêm mới", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(maThuTuKMToEdit))
            {
                MessageBox.Show("Không có Thứ tự KM nào để xóa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DialogResult result = MessageBox.Show(
                $"Bạn có chắc chắn muốn xóa Thứ tự KM \"{maThuTuKMToEdit}\"?\n\nThao tác này sẽ xóa toàn bộ dữ liệu liên quan và không thể khôi phục!",
                "Xác nhận xóa",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (result == DialogResult.Yes)
            {
                try
                {
                    using (SqlConnection conn = new SqlConnection(data.connectString))
                    {
                        conn.Open();
                        SqlTransaction tran = conn.BeginTransaction();

                        try
                        {
                            // Xóa bảng con trước
                            SqlCommand cmdSPKM = new SqlCommand("DELETE FROM SanPhamKM WHERE MaThuTuKM = @ma", conn, tran);
                            cmdSPKM.Parameters.AddWithValue("@ma", maThuTuKMToEdit);
                            cmdSPKM.ExecuteNonQuery();

                            SqlCommand cmdApDung = new SqlCommand("DELETE FROM ApDungKM WHERE MaThuTuKM = @ma", conn, tran);
                            cmdApDung.Parameters.AddWithValue("@ma", maThuTuKMToEdit);
                            cmdApDung.ExecuteNonQuery();

                            // Xóa chính ThuTuKM
                            SqlCommand cmdThuTu = new SqlCommand("DELETE FROM ThuTuKM WHERE MaThuTuKM = @ma", conn, tran);
                            cmdThuTu.Parameters.AddWithValue("@ma", maThuTuKMToEdit);
                            cmdThuTu.ExecuteNonQuery();

                            tran.Commit();

                            MessageBox.Show("Xóa Thứ tự KM thành công!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);

                            
                        }
                        catch (Exception ex)
                        {
                            tran.Rollback();
                            MessageBox.Show("Lỗi khi xóa: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi kết nối CSDL: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
        // Hàm hỗ trợ thêm param
        
        private void btnLuu_Click(object sender, EventArgs e)
        {
            // ================== 1. KIỂM TRA CƠ BẢN ==================
            if (cbxMaCTKM.SelectedItem == null)
            {
                MessageBox.Show("Vui lòng chọn loại chương trình khuyến mãi!", "Thiếu thông tin",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtMaTTKM.Text))
            {
                MessageBox.Show("Vui lòng nhập Mã thứ tự khuyến mãi!", "Thiếu thông tin",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string maCTKM = cbxMaCTKM.SelectedItem.ToString().Trim();      // SP, NSP hoặc CT
            string maThuTuKM = txtMaTTKM.Text.Trim();
            string hinhThucKM = cbxHTKM.SelectedItem?.ToString() ?? "";
            string kiemTraTheo = cbxKTT.SelectedItem?.ToString() ?? "";

            // ================== 2. LẤY ĐIỀU KIỆN TỪ dgvDieuKien ==================
            decimal? soLuongKM = null, soTienKM = null, chietKhauKM = null;
            int? soSuatKM = null;

            if (dgvDieuKien.Rows.Count > 0 && !dgvDieuKien.Rows[0].IsNewRow)
            {
                string sl = dgvDieuKien.Rows[0].Cells["SoLuong"].Value?.ToString() ?? "";
                string st = dgvDieuKien.Rows[0].Cells["SoTien"].Value?.ToString() ?? "";
                string ck = dgvDieuKien.Rows[0].Cells["ChietKhau"].Value?.ToString() ?? "";
                string ss = dgvDieuKien.Rows[0].Cells["SoSuat"].Value?.ToString() ?? "";

                decimal.TryParse(sl.Replace(",", ""), out decimal tmpSL);
                decimal.TryParse(st.Replace(",", ""), out decimal tmpST);
                decimal.TryParse(ck.Replace(",", ""), out decimal tmpCK);
                int.TryParse(ss.Replace(",", ""), out int tmpSS);

                soLuongKM = tmpSL > 0 ? tmpSL : (decimal?)null;
                soTienKM = tmpST > 0 ? tmpST : (decimal?)null;
                chietKhauKM = tmpCK > 0 ? tmpCK : (decimal?)null;
                soSuatKM = tmpSS > 0 ? tmpSS : (int?)null;
            }

            // ================== 3. KIỂM TRA LOGIC NHẬP LIỆU ==================
            if (kiemTraTheo == "Số Lượng" && (!soLuongKM.HasValue || soLuongKM <= 0))
            {
                MessageBox.Show("Kiểm tra theo Số lượng → phải nhập số lượng > 0!", "Lỗi",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (kiemTraTheo == "Số Tiền" && (!soTienKM.HasValue || soTienKM <= 0))
            {
                MessageBox.Show("Kiểm tra theo Số tiền → phải nhập số tiền > 0!", "Lỗi",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if ((hinhThucKM == "Giảm tiền" || hinhThucKM == "Giảm %") &&
                (!chietKhauKM.HasValue || chietKhauKM <= 0))
            {
                MessageBox.Show("Chọn Giảm tiền hoặc Giảm % → phải nhập chiết khấu > 0!", "Lỗi",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Nếu là "Tặng hàng" → bắt buộc có ít nhất 1 sản phẩm tặng
            if (hinhThucKM == "Tặng hàng")
            {
                bool coSPTang = dgvSanPhamKM.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && r.Cells["MaSP"].Value != null &&
                             !string.IsNullOrWhiteSpace(r.Cells["MaSP"].Value.ToString()));

                if (!coSPTang)
                {
                    MessageBox.Show("Chọn hình thức Tặng hàng → phải chọn ít nhất 1 sản phẩm tặng!", "Thiếu dữ liệu",
                                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            // ================== 4. KIỂM TRA BẮT BUỘC CHỌN SẢN PHẨM ÁP DỤNG ==================
            // CHỈ BẮT BUỘC KHI KHÔNG PHẢI LOẠI "CT" (Chứng từ)
            if (maCTKM != "CT")
            {
                bool coApDung = false;
                foreach (DataGridViewRow row in dgvApDung.Rows)
                {
                    if (row.IsNewRow) continue;

                    string maSP = row.Cells["MaSP"].Value?.ToString() ?? "";
                    string maDM = row.Cells["MaDMCon"].Value?.ToString() ?? "";

                    if (!string.IsNullOrWhiteSpace(maSP) || !string.IsNullOrWhiteSpace(maDM))
                    {
                        coApDung = true;
                        break;
                    }
                }

                if (!coApDung)
                {
                    MessageBox.Show("Loại khuyến mãi này yêu cầu chọn ít nhất 1 sản phẩm hoặc danh mục con!",
                                    "Thiếu thông tin", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            // Nếu là loại CT → được phép trống dgvApDung → khuyến mãi áp dụng cho TOÀN BỘ ĐƠN HÀNG

            // ================== 5. LƯU VÀO CƠ SỞ DỮ LIỆU ==================
            try
            {
                using (SqlConnection conn = new SqlConnection(data.connectString))
                {
                    conn.Open();
                    SqlTransaction tran = conn.BeginTransaction();

                    try
                    {
                        // Kiểm tra tồn tại để INSERT hoặc UPDATE
                        bool daTonTai = false;
                        using (SqlCommand chk = new SqlCommand("SELECT COUNT(*) FROM ThuTuKM WHERE MaThuTuKM = @ma", conn, tran))
                        {
                            chk.Parameters.AddWithValue("@ma", maThuTuKM);
                            daTonTai = Convert.ToInt32(chk.ExecuteScalar()) > 0;
                        }

                        string sqlThuTu;
                        if (!daTonTai)
                        {
                            sqlThuTu = @"
                        INSERT INTO ThuTuKM (MaThuTuKM, MaCTKM, HinhThucKM, KiemTraKM, DienGiaiThuTuKM, TrangThai, TuNgay, DenNgay,
                                            SoLuongKM, SoTienKM, ChietKhauKM, SoSuatKM)
                        VALUES (@maTT, @maCT, @ht, @kt, @dg, @tt, @tu, @den, @sl, @st, @ck, @ss)";
                        }
                        else
                        {
                            sqlThuTu = @"
                        UPDATE ThuTuKM SET MaCTKM=@maCT, HinhThucKM=@ht, KiemTraKM=@kt, DienGiaiThuTuKM=@dg,
                               TrangThai=@tt, TuNgay=@tu, DenNgay=@den,
                               SoLuongKM=@sl, SoTienKM=@st, ChietKhauKM=@ck, SoSuatKM=@ss
                        WHERE MaThuTuKM = @maTT";
                        }

                        using (SqlCommand cmd = new SqlCommand(sqlThuTu, conn, tran))
                        {
                            cmd.Parameters.AddWithValue("@maTT", maThuTuKM);
                            cmd.Parameters.AddWithValue("@maCT", maCTKM);
                            cmd.Parameters.AddWithValue("@ht", hinhThucKM);
                            cmd.Parameters.AddWithValue("@kt", kiemTraTheo);
                            cmd.Parameters.AddWithValue("@dg", txtDGTTKM.Text.Trim());
                            cmd.Parameters.AddWithValue("@tt", cbxTrangThai.SelectedItem?.ToString() ?? "Hoạt động");
                            cmd.Parameters.AddWithValue("@tu", dtpTuNgay.Value);
                            cmd.Parameters.AddWithValue("@den", dtpDenNgay.Value);
                            cmd.Parameters.AddWithValue("@sl", soLuongKM ?? (object)DBNull.Value);
                            cmd.Parameters.AddWithValue("@st", soTienKM ?? (object)DBNull.Value);
                            cmd.Parameters.AddWithValue("@ck", chietKhauKM ?? (object)DBNull.Value);
                            cmd.Parameters.AddWithValue("@ss", soSuatKM ?? (object)DBNull.Value);

                            cmd.ExecuteNonQuery();
                        }

                        // Luôn lưu bảng Áp dụng (dù rỗng khi là loại CT)
                        SaveApDungKM(conn, tran, maThuTuKM);

                        // Chỉ lưu sản phẩm tặng khi chọn hình thức "Tặng hàng"
                        if (hinhThucKM == "Tặng hàng")
                            SaveSanPhamKM(conn, tran, maThuTuKM);

                        tran.Commit();

                        MessageBox.Show($"Lưu chương trình khuyến mãi thành công!\nMã: {maThuTuKM}", "THÀNH CÔNG",
                                        MessageBoxButtons.OK, MessageBoxIcon.Information);

                        // Cập nhật lại biến để lần sau mở form là chế độ sửa
                        maThuTuKMToEdit = maThuTuKM;
                        currentMaThuTuKM = maThuTuKM;
                    }
                    catch (Exception ex)
                    {
                        tran.Rollback();
                        MessageBox.Show("Lỗi khi lưu vào CSDL:\n" + ex.Message, "LỖI",
                                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối database:\n" + ex.Message, "LỖI",
                                MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        // Kiểm tra ThuTuKM đã tồn tại chưa
        private bool KiemTraThuTuKMTonTai(string maTT, SqlConnection conn, SqlTransaction tran)
        {
            string query = "SELECT COUNT(*) FROM ThuTuKM WHERE MaThuTuKM = @ma";
            SqlCommand cmd = new SqlCommand(query, conn, tran);
            cmd.Parameters.AddWithValue("@ma", maTT);
            return Convert.ToInt32(cmd.ExecuteScalar()) > 0;
        }
        private void SaveApDungKM(SqlConnection conn, SqlTransaction tran, string maThuTuKM)
        {
            SqlCommand cmdDel = new SqlCommand("DELETE FROM ApDungKM WHERE MaThuTuKM = @ma", conn, tran);
            cmdDel.Parameters.AddWithValue("@ma", maThuTuKM);
            cmdDel.ExecuteNonQuery();

            foreach (DataGridViewRow row in dgvApDung.Rows)
            {
                if (row.IsNewRow) continue;

                string loai = row.Cells["LoaiApDung"].Value?.ToString() ?? "SP";
                string maSP = row.Cells["MaSP"].Value?.ToString() ?? "";
                string maDMCon = row.Cells["MaDMCon"].Value?.ToString() ?? "";
                string ghiChu = row.Cells["GhiChu"].Value?.ToString() ?? "";

                SqlCommand cmd = new SqlCommand(@"
            INSERT INTO ApDungKM (MaThuTuKM, LoaiApDung, MaSP, MaDMCon, GhiChu)
            VALUES (@maTT, @loai, @maSP, @maDM, @ghiChu)", conn, tran);

                cmd.Parameters.AddWithValue("@maTT", maThuTuKM);
                cmd.Parameters.AddWithValue("@loai", loai);
                cmd.Parameters.AddWithValue("@maSP", loai == "SP" ? maSP : (object)DBNull.Value);
                cmd.Parameters.AddWithValue("@maDM", loai == "DMCon" ? maDMCon : (object)DBNull.Value);
                cmd.Parameters.AddWithValue("@ghiChu", ghiChu);
                cmd.ExecuteNonQuery();
            }
        }

        private void SaveSanPhamKM(SqlConnection conn, SqlTransaction tran, string maThuTuKM)
        {
            SqlCommand cmdDel = new SqlCommand("DELETE FROM SanPhamKM WHERE MaThuTuKM = @ma", conn, tran);
            cmdDel.Parameters.AddWithValue("@ma", maThuTuKM);
            cmdDel.ExecuteNonQuery();

            foreach (DataGridViewRow row in dgvSanPhamKM.Rows)
            {
                if (row.IsNewRow) continue;

                string selected = row.Cells["MaSP"].Value?.ToString() ?? "";
                if (string.IsNullOrEmpty(selected)) continue;

                string maSP = selected.Split('-')[0].Trim();
                int soLuong = Convert.ToInt32(row.Cells["SoLuong"].Value ?? 1);

                SqlCommand cmd = new SqlCommand(@"
            INSERT INTO SanPhamKM (MaThuTuKM, MaSP, SoLuong)
            VALUES (@ma, @sp, @sl)", conn, tran);

                cmd.Parameters.AddWithValue("@ma", maThuTuKM);
                cmd.Parameters.AddWithValue("@sp", maSP);
                cmd.Parameters.AddWithValue("@sl", soLuong);
                cmd.ExecuteNonQuery();
            }
        }
        #endregion

        private void cbxKTT_SelectedIndexChanged(object sender, EventArgs e)
        {
            string kiemTraTheo = cbxKTT.SelectedItem?.ToString() ?? "";
            foreach (DataGridViewRow row in dgvDieuKien.Rows)
            {
                if (row.IsNewRow) continue;
                row.Cells["SoLuong"].Value = kiemTraTheo == "Số Lượng" ? "" : "0";
                row.Cells["SoTien"].Value = kiemTraTheo == "Số Tiền" ? "" : "0";
                row.Cells["ChietKhau"].Value = ""; // Reset chiết khấu để tính lại
            }
        }

        private void btnTV_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLKM qlkm = new QLKM();

            // Hiển thị Form quản lý nhân viên
            qlkm.Show();
            // Ẩn form hiện tại
            this.Hide();
        }

        
    }

    
}
 