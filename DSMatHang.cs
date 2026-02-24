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
    public partial class DSMatHang : Form
    {
        private string _option;

        public DSMatHang(string option)
        {
            InitializeComponent();
            _option = option;

        }
        private BindingSource bdsource = new BindingSource();
        ketnoi data = new ketnoi();
        
        private void DSMatHang_Load(object sender, EventArgs e)
        {
            try
            {
                reportViewer1.LocalReport.ReportEmbeddedResource = "QUANLYBANHANGNHASACHFAHASA.ReportMH.rdlc";

                ReportDataSource reportDataSource = new ReportDataSource();
                reportDataSource.Name = "DataSetMH";

                string query = @"SELECT * FROM tbMatHang";
                SqlDataAdapter da = new SqlDataAdapter(query, data.getConnect());
                DataTable dt = new DataTable();
                da.Fill(dt);

                reportDataSource.Value = dt;

                reportViewer1.LocalReport.DataSources.Clear();
                reportViewer1.LocalReport.DataSources.Add(reportDataSource);

                this.reportViewer1.RefreshReport(); // ✅ Đặt ở cuối
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tải báo cáo: " + ex.Message);
            }
            this.reportViewer1.RefreshReport();
        }
    }
}
