using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace QUANLYBANHANGNHASACHFAHASA
{
    internal class NguoiDungDN
    {
        public static string TenDN { get; set; }
        public static string HoTenNV { get; set; }
        public static string MaNV { get; set; }
        public static string ChucVu { get; set; }
        // Thêm thuộc tính này
        public static string MaQuay { get; set; }

        // ✅ Hàm lấy viết tắt chức vụ để dùng chung
        public static string GetVietTat()
        {
            switch (ChucVu)
            {
                case "Nhân viên bán hàng": return "NVBH";
                case "Quản lý": return "QL";
                case "Nhân viên kho": return "NVK";
                case "Kế toán": return "KT";
                default: return ChucVu;
            }
        }
    }


}

