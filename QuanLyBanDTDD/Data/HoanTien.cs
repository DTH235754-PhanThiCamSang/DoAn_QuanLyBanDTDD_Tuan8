using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace QuanLyBanDTDD.Data
{
    public class HoanTien
    {
        public int ID { get; set; }

        // 1. LIÊN KẾT: Hoàn tiền cho phiếu đổi trả nào?
        public int DoiTraID { get; set; }
        [ForeignKey("DoiTraID")]
        public virtual DoiTra? DoiTra { get; set; }

        // 2. THÔNG TIN CHI TIỀN
        public DateTime NgayHoan { get; set; } = DateTime.Now;

        public decimal SoTienDaChi { get; set; }
        // Số tiền thực tế rút từ két đưa cho khách

        // 3. CÁCH THỨC
        [StringLength(50)]
        public string PhuongThuc { get; set; } = "Tiền mặt";
        // Các giá trị: "Tiền mặt", "Chuyển khoản", "Trừ vào đơn hàng mới" (nếu đổi máy khác)

        // 4. NGƯỜI THỰC HIỆN
        public int NhanVienID { get; set; }
        [ForeignKey("NhanVienID")]
        public virtual NhanVien? NhanVien { get; set; } // Nhân viên lập phiếu chi

        [StringLength(255)]
        public string? GhiChu { get; set; }
    }
}
