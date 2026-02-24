using Microsoft.Reporting.WinForms;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public partial class DSHoaDon : Form
    {
        public DSHoaDon()
        {
            InitializeComponent();
        }

        private void DSHoaDon_Load(object sender, EventArgs e)
        {
            try
            {
                // Thiết lập đường dẫn báo cáo RDLC
                reportViewer1.LocalReport.ReportEmbeddedResource =
                    "QUANLYBANHANGNHASACHFAHASA.ReportDSHD.rdlc";

                // Khởi tạo adapter và lấy dữ liệu từ bảng
                //DataSetHDTableAdapters.DataTable1TableAdapter adapter = new DataSetHDTableAdapters.DataTable1TableAdapter();
                //DataSetHD.DataTable1DataTable dt = adapter.GetData();

                // Đặt nguồn dữ liệu cho ReportViewer
                //ReportDataSource rds = new ReportDataSource("DataSet1", (DataTable)dt);

                reportViewer1.LocalReport.DataSources.Clear();
               // reportViewer1.LocalReport.DataSources.Add(rds);

                // Làm mới báo cáo
                reportViewer1.RefreshReport();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tải báo cáo:\n" + ex.Message, "Lỗi",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            this.reportViewer1.RefreshReport();
        }
    }
}
