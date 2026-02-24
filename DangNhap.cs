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

namespace QUANLYBANHANGNHASACHFAHASA
{
    public partial class DangNhap : Form
    {
        private bool isPasswordVisible = false;


        public DangNhap()
        {
            InitializeComponent();
            // Mặc định ẩn mật khẩu
            txtMatKhau.UseSystemPasswordChar = true;

            // Gán icon con mắt ban đầu
            btnEyeToggle.Image = Properties.Resources.eye_slash;
        }

        private void guna2Button5_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void DangNhap_Load(object sender, EventArgs e)
        {
            cbxChucVu.Items.Add("Quản lý");
            cbxChucVu.Items.Add("Nhân viên bán hàng");
            cbxChucVu.Items.Add("Nhân viên kho");
            cbxChucVu.Items.Add("Kế toán");
            cbxChucVu.SelectedIndex = 0; // chọn mặc định

            // Khởi tạo ComboBox Quầy
            LoadQuayOptions();

            // Gọi hàm kiểm tra lần đầu để ẩn/hiện Quầy đúng
            cbxChucVu_SelectedIndexChanged(sender, e);
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn thoát không?", "Xác nhận thoát",
                                          MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                Application.Exit(); // hoặc this.Close() nếu chỉ muốn đóng form hiện tại
            }
        }

        private void btnDangNhap_Click(object sender, EventArgs e)
        {
           
                string username = txtDangNhap.Text;
                string password = txtMatKhau.Text;
                string selectedRole = cbxChucVu.SelectedItem.ToString();
                string selectedQuay = null; // Biến để lưu Quầy

                // 1. Kiểm tra điều kiện Quầy cho Nhân viên bán hàng
                if (selectedRole == "Nhân viên bán hàng")
                {
                    if (cbxQuay.SelectedItem == null)
                    {
                        MessageBox.Show("Vui lòng chọn Quầy làm việc.", "Lỗi đăng nhập", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        cbxQuay.Focus();
                        return; // Dừng lại nếu chưa chọn quầy
                    }
                    selectedQuay = cbxQuay.SelectedItem.ToString();
                }

                // 2. Xác thực người dùng
                if (AuthenticateUser(username, password, selectedRole))
                {
                    // 3. LƯU THÔNG TIN QUẦY VÀO CLASS TĨNH
                    if (selectedRole == "Nhân viên bán hàng")
                    {
                        NguoiDungDN.MaQuay = selectedQuay; // Lưu thông tin Quầy đã chọn
                    }

                    // 4. Chuyển Form
                    switch (NguoiDungDN.ChucVu)
                    {
                        // ... (Giữ nguyên switch case của bạn)
                        case "Nhân viên bán hàng":
                            new TrangChuNVBH().Show();
                            break;
                        case "Quản lý":
                            new TrangChuQL().Show();
                            break;
                        case "Nhân viên kho":
                            new TrangChuNVK().Show();
                            break;
                        case "Kế toán":
                            new TrangChuKT().Show();
                            break;
                    }
                    this.Hide();
                }
                else
                {
                    MessageBox.Show("Tên đăng nhập, mật khẩu hoặc chức vụ không đúng.", "Lỗi đăng nhập", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            
        }
        // Phương thức xác thực người dùng
        private bool AuthenticateUser(string username, string password, string selectedRole)
        {
            string connectionString = @"Data Source=SVPRO-20240526J\SQLEXPRESS; Initial Catalog=QLBanHangNhaSachFahasa; Integrated Security=True";
            string query = @"
        SELECT tk.TenDN, tk.MatKhau, nv.HoTenNV, nv.ChucVu , tk.MaNV
        FROM TaiKhoan tk
        JOIN NhanVien nv ON tk.MaNV = nv.MaNV
        WHERE tk.TenDN = @username AND tk.MatKhau = @password AND nv.ChucVu = @role";

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@username", username);
                cmd.Parameters.AddWithValue("@password", password);
                cmd.Parameters.AddWithValue("@role", selectedRole);

                conn.Open();
                SqlDataReader reader = cmd.ExecuteReader();

                if (reader.Read())
                {
                    // Gán vào class tĩnh
                    NguoiDungDN.TenDN= reader["TenDN"].ToString();
                    NguoiDungDN.MaNV = reader["MaNV"].ToString();
                    NguoiDungDN.HoTenNV = reader["HoTenNV"].ToString();
                    NguoiDungDN.ChucVu = reader["ChucVu"].ToString();
                    return true;
                }
            }
            return false;
        }

        private void btnEyeToggle_Click(object sender, EventArgs e)
        {
            isPasswordVisible = !isPasswordVisible;

            if (isPasswordVisible)
            {
                txtMatKhau.UseSystemPasswordChar = false;
                btnEyeToggle.Image = Properties.Resources.eye; // Mắt gạch
            }
            else
            {
                txtMatKhau.UseSystemPasswordChar = true;
                btnEyeToggle.Image = Properties.Resources.eye_slash;       // Mắt thường
            }
        }
        // --- Thêm hàm Load danh sách Quầy ---
        private void LoadQuayOptions()
        {
            // Giả lập dữ liệu Quầy tĩnh nếu bạn không muốn kết nối CSDL tại đây
            // Nếu muốn kết nối CSDL, bạn dùng logic tương tự LoadQuayData ở FormChonQuay trước đó.
            cbxQuay.Items.Clear();
            cbxQuay.Items.Add("Quầy 1");
            cbxQuay.Items.Add("Quầy 2");
            cbxQuay.Items.Add("Quầy 3");
            cbxQuay.Items.Add("Quầy 4");
            cbxQuay.SelectedIndex = 0;
        }


        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void guna2Panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void cbxQuay_SelectedIndexChanged(object sender, EventArgs e)
        {
            // Lấy chức vụ hiện tại đang được chọn
            string selectedRole = cbxChucVu.SelectedItem?.ToString();

            if (selectedRole == "Nhân viên bán hàng")
            {
                // Ẩn/Hiện ComboBox Quầy và Label Quầy
                cbxQuay.Visible = true;
                // Giả sử Label của Quầy tên là lblQuay
                lblQuay.Visible = true;

                // Đảm bảo phải chọn Quầy
                cbxQuay.Focus();
            }
            else
            {
                // Ẩn ComboBox Quầy nếu là chức vụ khác
                cbxQuay.Visible = false;
                lblQuay.Visible = false;
            }
        }

        private void cbxChucVu_SelectedIndexChanged(object sender, EventArgs e)
        {
            // Lấy chức vụ hiện tại đang được chọn
            string selectedRole = cbxChucVu.SelectedItem?.ToString();

            // Giả sử label của Quầy là lblQuayCaption và ComboBox là cbxQuay
            // Bạn cần chắc chắn rằng các control này đã được đặt tên đúng trong Designer
            if (selectedRole == "Nhân viên bán hàng")
            {
                // Hiển thị ComboBox Quầy và Label Quầy
                lblQuay.Visible = true; // Cần thay thế lblQuayCaption bằng tên Label Quầy thực tế của bạn
                cbxQuay.Visible = true;

                // Đảm bảo ComboBox Quầy có focus
                if (cbxQuay.SelectedIndex == -1 && cbxQuay.Items.Count > 0)
                {
                    cbxQuay.SelectedIndex = 0;
                }
            }
            else
            {
                // Ẩn ComboBox Quầy nếu là chức vụ khác
                lblQuay.Visible = false;
                cbxQuay.Visible = false;

                // Đặt giá trị Quầy về null/rỗng khi không phải NVBH
                cbxQuay.SelectedIndex = -1;
            }
        }

        private void lblQMK_Click(object sender, EventArgs e)
        {
            QuenMatKhauOTP frm = new QuenMatKhauOTP();
            frm.ShowDialog();
        }
    }

}
