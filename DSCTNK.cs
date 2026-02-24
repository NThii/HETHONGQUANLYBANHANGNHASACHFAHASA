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
    public partial class DSCTNK : Form
    {
        private string maPNK;
        public DSCTNK(string mapnk)
        {
            InitializeComponent();
            this.maPNK = mapnk;

        }
        ketnoi data = new ketnoi();
        private void DSCTNKcs_Load(object sender, EventArgs e)
        {
            try
            {
                reportViewer1.LocalReport.ReportEmbeddedResource =
                    "QUANLYBANHANGNHASACHFAHASA.ReportDSCTPN.rdlc";

                // Dùng trực tiếp SqlDataAdapter để lấy 3 bảng từ SP
                DataSet ds = new DataSet();

                using (SqlConnection conn = data.getConnect()) // thay bằng chuỗi kết nối của bạn
                {
                    SqlCommand cmd = new SqlCommand("sp_LayChiTietPhieuNhapKho", conn);
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.Parameters.AddWithValue("@MaPNK", maPNK);

                    SqlDataAdapter adapter = new SqlDataAdapter(cmd);
                    adapter.Fill(ds); // Tự động lấy hết 3 result sets
                }

                // Đặt tên bảng cho rõ
                if (ds.Tables.Count >= 3)
                {
                    ds.Tables[0].TableName = "Header";
                    ds.Tables[1].TableName = "ChiTiet";
                    ds.Tables[2].TableName = "TongHop";
                }

                // Gán DataSource (tên phải trùng với Dataset trong RDLC)
                reportViewer1.LocalReport.DataSources.Clear();
                reportViewer1.LocalReport.DataSources.Add(new ReportDataSource("DataSetCTPNT1", ds.Tables["Header"]));
                reportViewer1.LocalReport.DataSources.Add(new ReportDataSource("DataSetCTPN2", ds.Tables["ChiTiet"]));
                reportViewer1.LocalReport.DataSources.Add(new ReportDataSource("DataSetCTPN3", ds.Tables["TongHop"]));

                reportViewer1.RefreshReport();
                reportViewer1.SetDisplayMode(DisplayMode.PrintLayout);
                reportViewer1.ZoomMode = ZoomMode.PageWidth;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }

        private void reportViewer1_Load(object sender, EventArgs e)
        {

        }
    }
}
