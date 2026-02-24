using Microsoft.Reporting.Map.WebForms.BingMaps;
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
    public partial class DSNhanVien : Form
    {
        private string _option;
        public DSNhanVien(string option)
        {
            InitializeComponent();
            _option = option;
        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        
        private void DSNhanVien_Load(object sender, EventArgs e)
        {

            try
            {
                reportViewer1.LocalReport.ReportEmbeddedResource =
                    "QUANLYBANHANGNHASACHFAHASA.ReportNV.rdlc";

                QLBanHangNhaSachFahasaDataSet ds = new QLBanHangNhaSachFahasaDataSet();

                QLBanHangNhaSachFahasaDataSetTableAdapters.NhanVienTableAdapter adapter =
                    new QLBanHangNhaSachFahasaDataSetTableAdapters.NhanVienTableAdapter();

                adapter.Fill(ds.NhanVien);  // Fill vào DataTable tên NhanVien

                // Sửa ở đây: ép kiểu DataTable
                ReportDataSource rds = new ReportDataSource("DataSet1", (DataTable)ds.NhanVien);

                reportViewer1.LocalReport.DataSources.Clear();
                reportViewer1.LocalReport.DataSources.Add(rds);

                reportViewer1.SetDisplayMode(DisplayMode.PrintLayout);
                reportViewer1.ZoomMode = ZoomMode.PageWidth;
                reportViewer1.RefreshReport();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tải báo cáo: " + ex.Message);
            }

        }

        private void reportViewer1_Load(object sender, EventArgs e)
        {

        }
    }
}
