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
    public partial class SaoLuuPhucHoi : Form
    {
        public SaoLuuPhucHoi()
        {
            InitializeComponent();
        }
        SqlConnection sqlConn = new SqlConnection(@"Data Source = SVPRO-20240526J\SQLEXPRESS; Initial Catalog = QLBanHangNhaSachFahasa; Integrated Security=True");

        private void SaoLuuPhucHoi_Load(object sender, EventArgs e)
        {

        }

        private void btnDangXuat_Click(object sender, EventArgs e)
        {
            /*DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn thoát không?", "Xác nhận thoát",
                                         MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                Application.Exit(); // hoặc this.Close() nếu chỉ muốn đóng form hiện tại
            }*/
            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn đăng xuất không?", "Xác nhận",
                                 MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                this.Hide(); // Ẩn form hiện tại
                DangNhap fDangNhap = new DangNhap();
                fDangNhap.Show(); // Hiện lại form đăng nhập
            }
        }

        private void btnTrangChu_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            TrangChuQL tcql = new TrangChuQL();

            // Hiển thị Form quản lý nhân viên
            tcql.Show();

        }

        private void btnNhanVien_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLNhanVien qlnv = new QLNhanVien();

            // Hiển thị Form quản lý nhân viên
            qlnv.Show();
        }

        private void btnTaiKhoan_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLTaiKhoan qltk = new QLTaiKhoan();

            // Hiển thị Form quản lý nhân viên
            qltk.Show();
        }

        private void btnMatHang_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLSP qlmh = new QLSP();

            // Hiển thị Form quản lý nhân viên
            qlmh.Show();

        }

        private void btnHoaDon_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLHoaDon qlhd = new QLHoaDon();

            // Hiển thị Form quản lý nhân viên
            qlhd.Show();

        }

        private void btnNhaCungCap_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLNCC qlncc = new QLNCC();

            // Hiển thị Form quản lý nhân viên
            qlncc.Show();

        }

        private void btnKho_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLKho qlk = new QLKho();

            // Hiển thị Form quản lý nhân viên
            qlk.Show();

        }

        private void btnTheTV_Click(object sender, EventArgs e)
        {
            // Tạo một instance của Form quản lý nhân viên
            QLTheTV qlttv = new QLTheTV();

            // Hiển thị Form quản lý nhân viên
            qlttv.Show();

        }

        private void btnTKBC_Click(object sender, EventArgs e)
        {

        }

        private void btnChonBackup_Click(object sender, EventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "Backup Files (*.bak)|*.bak";
            saveFileDialog.Title = "Chọn nơi lưu file sao lưu";
            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                txtBackupPath.Text = saveFileDialog.FileName;
            }
        }

        private void btnBackup_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtBackupPath.Text)) // Kiểm tra nếu chưa chọn đường dẫn sao lưu
            {
                MessageBox.Show("Vui lòng chọn đường dẫn để sao lưu!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string backupQuery = $"BACKUP DATABASE QLBanHangNhaSachFahasa TO DISK = '{txtBackupPath.Text}'";

            try
            {
                sqlConn.Open();
                SqlCommand cmd = new SqlCommand(backupQuery, sqlConn);
                cmd.ExecuteNonQuery();
                MessageBox.Show("Sao lưu thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi sao lưu: {ex.Message}", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                sqlConn.Close();
            }
        }

        private void btnChonRestore_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Filter = "Backup Files (*.bak)|*.bak";
            openFileDialog.Title = "Chọn file phục hồi";
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                txtRestorePath.Text = openFileDialog.FileName;
            }
        }

        private void btnRestore_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtRestorePath.Text)) // Kiểm tra nếu chưa chọn file phục hồi
            {
                MessageBox.Show("Vui lòng chọn đường dẫn tập tin phục hồi!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string restoreQuery = $@"
                USE master;
                ALTER DATABASE QLBanHangNhaSachFahasa SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
                RESTORE DATABASE QLBanHangNhaSachFahasa FROM DISK = '{txtRestorePath.Text}' WITH REPLACE;
                ALTER DATABASE QLBanHangNhaSachFahasa SET MULTI_USER;";

            try
            {
                sqlConn.Open();
                SqlCommand cmd = new SqlCommand(restoreQuery, sqlConn);
                cmd.ExecuteNonQuery();
                MessageBox.Show("Phục hồi thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi phục hồi: {ex.Message}", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                sqlConn.Close();
            }
        }
    }
}
