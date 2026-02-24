using Microsoft.Reporting.WinForms;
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
    public partial class HoaDonBH : Form
    {
        private List<CTHD> _dsCTHD;
        private string _maHD, _ngayLap, _tenQuay, _tenNV;
        private int _tongSL;
        private decimal _tongCong, _chietKhau, _thanhToan;
        private decimal _thue5;
        private decimal _thue8;
        private decimal _thue10;

        private void reportViewer1_Load(object sender, EventArgs e)
        {

        }
        private void TinhTongThue()
        {
            _thue5 = _thue8 = _thue10 = 0;

            foreach (var ct in _dsCTHD)
            {
                decimal tienHang = ct.SLBan * ct.DgBan; // tiền chưa thuế
                decimal thue = ct.ThueVAT; // bây giờ là 5, 8, 10

                if (Math.Abs(thue - 5) < 0.001m)
                    _thue5 += tienHang * 0.05m;
                else if (Math.Abs(thue - 8) < 0.001m)
                    _thue8 += tienHang * 0.08m;
                else if (Math.Abs(thue - 10) < 0.001m)
                    _thue10 += tienHang * 0.10m;
            }
        }

        private decimal _tienNhan, _tienThoi;

        public HoaDonBH(List<CTHD> dsCTHD, string maHD, string ngayLap, string tenQuay, string tenNV, int tongSL, decimal tongCong, decimal chietKhau, decimal thanhToan, decimal tienNhan, decimal tienThoi)
        {
            InitializeComponent();
            _dsCTHD = dsCTHD;
            _maHD = maHD;
            _ngayLap = ngayLap;
            _tenQuay = tenQuay;
            _tenNV = tenNV;
            _tongSL = tongSL;
            _tongCong = tongCong;
            _chietKhau = chietKhau;
            _thanhToan = thanhToan;
            _tienNhan = tienNhan;
            _tienThoi = tienThoi;
            
        }
        ketnoi data = new ketnoi();

        private void HoaDonBH_Load(object sender, EventArgs e)
        {
            TinhTongThue();
            

            try
            {
                // Thiết lập đường dẫn report
                reportViewer1.LocalReport.ReportEmbeddedResource = "QUANLYBANHANGNHASACHFAHASA.ReportHDBH.rdlc";

                // Gắn dữ liệu chi tiết hóa đơn
                reportViewer1.LocalReport.DataSources.Clear();
                reportViewer1.LocalReport.DataSources.Add(new ReportDataSource("DataSet1", _dsCTHD));

                // Format tiền tệ có "VND"
                /*string tongCongStr = _tongCong.ToString("#,0") + " VND";
                string chietKhauStr = _chietKhau.ToString("#,0") + " VND";
                string thanhToanStr = _thanhToan.ToString("#,0") + " VND";
                string tienNhanStr = _tienNhan.ToString("#,0") + " VND";
                string tienThoiStr = _tienThoi.ToString("#,0") + " VND";
                string thue5tr = _thue5.ToString("#,0") + " VND";
                string thue8tr = _thue8.ToString("#,0") + " VND";
                string thue10tr = _thue10.ToString("#,0") + " VND";*/
                // Chỉ truyền giá trị số thuần túy (dùng InvariantCulture để đảm bảo dấu chấm thập phân)
        string tongCongStr = _tongCong.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string chietKhauStr = _chietKhau.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string thanhToanStr = _thanhToan.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string tienNhanStr = _tienNhan.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string tienThoiStr = _tienThoi.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string thue5tr = _thue5.ToString(System.Globalization.CultureInfo.InvariantCulture); // SỬA LỖI TONGTHUE5
        string thue8tr = _thue8.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string thue10tr = _thue10.ToString(System.Globalization.CultureInfo.InvariantCulture);

                // Gắn các tham số cho báo cáo
                var parameters = new[]
                {
                    new ReportParameter("MaHD", _maHD),
                    new ReportParameter("NgayGio", _ngayLap), // kiểu chuỗi yyyy-MM-dd
                    new ReportParameter("TenQuay", _tenQuay),
                    new ReportParameter("HoTenNV", _tenNV),
                    new ReportParameter("TongSL", _tongSL.ToString()),
                    new ReportParameter("TongCong", tongCongStr),
                    new ReportParameter("ChietKhau", chietKhauStr),
                    new ReportParameter("ThanhToan", thanhToanStr),
                    new ReportParameter("TienNhan", tienNhanStr),
                    new ReportParameter("TienThoi", tienThoiStr),
                     // 👉 THÊM THUẾ
    new ReportParameter("TongThue5", thue5tr),
    new ReportParameter("TongThue8", thue8tr),
    new ReportParameter("TongThue10", thue10tr)

                };

                reportViewer1.LocalReport.SetParameters(parameters);
                reportViewer1.RefreshReport();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi Load Report:\n" + ex.ToString(), "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
