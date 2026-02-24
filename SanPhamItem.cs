using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public class SanPhamItem
    {
        public string MaSP { get; set; }
        public string TenSP { get; set; }

        // Điều này quyết định nội dung hiển thị trong ComboBox
        public override string ToString()
        {
            return $"{MaSP} - {TenSP}";
        }
    }
}
