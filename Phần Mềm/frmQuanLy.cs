using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;

using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Xceed.Document.NET;
using Xceed.Document.NET;
using Xceed.Words.NET;
#pragma warning disable CS0618 

namespace Phần_Mềm
{
    public partial class frmQuanLy : Form
    {
        // Chuỗi kết nối cơ sở dữ liệu
        string connectionString = @"Data Source=tuyenkieu;
                                  Initial Catalog=Payroll_TH_DB;
                                  Integrated Security=True";
        SqlConnection conn;
        SqlDataAdapter da;
        DataTable dt;


        private string quyenNguoiDung = "";
        private string maNVHienTai = "";
        private string hoTenHienTai = "";
        private string chucVuHienTai = "";
        private string phongBanHienTai = "";

        public frmQuanLy()
        {
            conn = new SqlConnection(connectionString);
            InitializeComponent();
        }

        public frmQuanLy(string quyen, string maNV, string hoTen, string chucVu, string phongBan)
        {
            InitializeComponent();
            this.quyenNguoiDung = quyen;
            this.maNVHienTai = maNV ?? "";
            this.hoTenHienTai = hoTen ?? "";
            this.chucVuHienTai = chucVu ?? "";
            this.phongBanHienTai = phongBan ?? "";

            lblXinChao.Text = $"Xin chào: {this.hoTenHienTai} - {this.chucVuHienTai} - {this.phongBanHienTai}";
            ThietLapPhanQuyen();
        }
        // 2. Hàm bổ trợ: Tự động tìm kiếm và vô hiệu hóa các nút Thêm, Sửa, Xóa trên toàn giao diện
        private void VoHieuHoaNutThemSuaXoa(Control parent)
        {
            foreach (Control c in parent.Controls)
            {
                // 1. Chỉ xử lý nếu là Button
                if (c is Button btn)
                {
                    string chuTrenNut = btn.Text.Trim().ToLower();
                    if (chuTrenNut.Contains("thêm") || chuTrenNut.Contains("sửa") ||
                        chuTrenNut.Contains("xóa") || chuTrenNut.Contains("tìm kiếm"))
                    {
                        btn.Visible = false;
                    }
                }
                // 2. Chỉ xử lý nếu là ToolStrip
                else if (c is ToolStrip toolStrip)
                {
                    foreach (ToolStripItem item in toolStrip.Items)
                    {
                        if (item is ToolStripButton btnTool)
                        {
                            string chuTrenNutTool = btnTool.Text.Trim().ToLower();
                            if (chuTrenNutTool.Contains("thêm") || chuTrenNutTool.Contains("sửa") ||
                                chuTrenNutTool.Contains("xóa") || chuTrenNutTool.Contains("tìm kiếm"))
                            {
                                btnTool.Visible = false;
                            }
                        }
                    }
                }
                // 3. Đệ quy tiếp tục (Dùng 'else if' để tránh quét nhầm các control gây lỗi)
                else if (c.HasChildren && !(c is ComboBox))
                {
                    VoHieuHoaNutThemSuaXoa(c);
                }
            }
        }
        private void ThietLapPhanQuyen()
        {
            if (string.IsNullOrEmpty(this.quyenNguoiDung)) return;
            string quyen = this.quyenNguoiDung.Trim().ToLower();

            // Duyệt ngược danh sách Tab để xóa các tab không hợp lệ
            for (int i = tabQuanLy.TabPages.Count - 1; i >= 0; i--)
            {
                TabPage page = tabQuanLy.TabPages[i];
                string tenHienThiCuaTab = page.Text.Trim();

                // 1. PHÂN QUYỀN CHO HR
                if (quyen == "hr")
                {
                    if (tenHienThiCuaTab == "Quản lý tài khoản")
                    {
                        tabQuanLy.TabPages.Remove(page);
                    }
                }
                // 2. PHÂN QUYỀN CHO USER THƯỜNG
                else if (quyen == "user")
                {
                    // Thêm tên "Bảng chấm công tổng" vào danh sách bị XÓA dưới đây:
                    if (tenHienThiCuaTab.Contains("Quản lý nhân sự") ||
                        tenHienThiCuaTab.Contains("Quản lý tài khoản") ||
                          tenHienThiCuaTab.Contains("Đơn Từ") ||
                            tenHienThiCuaTab.Contains("Phụ cấp và khấu trừ") ||
                              tenHienThiCuaTab.Contains("Biến Động Lương") ||
                        tenHienThiCuaTab.Contains("Quản lý chấm công")// <-- THÊM DÒNG NÀY (Thay bằng tên chính xác của Tab đó)
                   )
                    {
                        tabQuanLy.TabPages.Remove(page);
                    }
                }
            }

            // Nếu là USER thường, tự động khóa toàn bộ nút Thêm, Sửa, Xóa trên các tab còn lại (như tab Chấm công cá nhân)
            if (quyen == "user")
            {
                VoHieuHoaNutThemSuaXoa(this);
            }
        }

        private void frmQuanLy_Load(object sender, EventArgs e)
        {
            LoadDuLieuCacComboBoxBienDong();
            LoadDuLieuBienDong();
            ThietLapPhanQuyen();
            LoadGridPhuCap();
            HienThiDuLieuPhuCap();
            LoadDataDuyetDon();
            TaiDuLieuPhuCapKhauTru();
            LoadDataTK();
            TaiDuLieuNghiViec();
            LoadDanhSachTaiKhoan();
            LoadComboBoxTimKiem();
            LoadDataToComboBoxes();
            LoadDanhSachNhanVien();
            TaiDuLieuChamCong();
            TaiDanhSachPhongBanQL();
            TaiTatCaDuLieuQLCong(); // Khi mới mở form, hiện đầy đủ dữ liệu
        }
        private void LoadDuLieuCacComboBoxBienDong()
        {
            try
            {
                // ---------------------------------------------------------
                // 1. Đổ dữ liệu PHÒNG BAN vào comboBox10 (Từ Database)
                // ---------------------------------------------------------
                string sqlPB = "SELECT MaPB, TenPB FROM PhongBan";
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    using (SqlDataAdapter da = new SqlDataAdapter(sqlPB, conn))
                    {
                        DataTable dtPB = new DataTable();
                        da.Fill(dtPB);

                        // QUAN TRỌNG: Gán Display và Value TRƯỚC DataSource để tránh lỗi văng app
                        comboBox10.DisplayMember = "TenPB"; // Tên hiển thị ra cho người dùng xem
                        comboBox10.ValueMember = "MaPB";    // Giá trị thật (Mã) ẩn bên dưới
                        comboBox10.DataSource = dtPB;

                        // Kiểm tra an toàn trước khi chọn dòng đầu tiên
                        if (comboBox10.Items.Count > 0)
                        {
                            comboBox10.SelectedIndex = 0;
                        }
                    }
                }

                // ---------------------------------------------------------
                // 2. Đổ dữ liệu LOẠI ĐIỀU CHỈNH vào comboBox11 (Dữ liệu tĩnh)
                // ---------------------------------------------------------
                comboBox11.Items.Clear(); // Xóa dữ liệu cũ (nếu có)
                comboBox11.Items.AddRange(new string[] { "Tăng", "Giảm" }); // Nạp 2 giá trị

                if (comboBox11.Items.Count > 0)
                {
                    comboBox11.SelectedIndex = 0; // Mặc định chọn "Tăng"
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi nạp dữ liệu ComboBox: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {// 1. Hiển thị thông báo xác nhận để tránh việc bấm nhầm
            if (MessageBox.Show("Bạn có chắc chắn muốn đăng xuất?", "Thông báo", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                // Thay vì đóng chương trình, ta ẩn form này đi và gọi lại form đăng nhập
                this.Hide();
                Form1 loginForm = new Form1();

                // Nếu đăng nhập lại thành công thì hiện lại form quản lý
                if (loginForm.ShowDialog() == DialogResult.OK)
                {
                    this.Show();
                }
                else
                {
                    // Nếu hủy đăng nhập thì mới đóng form quản lý
                    this.Close();
                }
            }
        }

        // =========================================================================
        // PHẦN 1: TAB CHẤM CÔNG CÁ NHÂN
        // =========================================================================
        private void TaiDuLieuChamCong()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string sql = @"SELECT MaCC AS [Mã chấm công], 
                                          MaNV AS [Mã nhân viên], 
                                          CONVERT(VARCHAR, NgayChamCong, 103) AS [Ngày chấm công], 
                                          CONVERT(VARCHAR(8), GioVao, 108) AS [Giờ vào], 
                                          CONVERT(VARCHAR(8), GioRa, 108) AS [Giờ ra], 
                                          SoGioLam AS [Số giờ làm]
                                   FROM ChamCong 
                                   WHERE MaNV = @MaNV
                                   ORDER BY NgayChamCong DESC";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@MaNV", maNVHienTai);
                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);
                            dgvChamCong.DataSource = dt;
                        }
                    }
                }
            }
            catch (Exception ex) { Console.WriteLine(ex.Message); }
        }

        private void btnCheckIn_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(maNVHienTai)) return;
            DateTime bayGio = DateTime.Now;
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string sqlInsert = @"INSERT INTO ChamCong (Thang, Nam, MaNV, NgayChamCong, GioVao, SoGioLam, SoCongThucTe, SoGioOT) 
                                         VALUES (@Thang, @Nam, @MaNV, @Ngay, @GioVao, 0, 0, 0)";
                    using (SqlCommand cmdInsert = new SqlCommand(sqlInsert, conn))
                    {
                        cmdInsert.Parameters.AddWithValue("@Thang", bayGio.Month);
                        cmdInsert.Parameters.AddWithValue("@Nam", bayGio.Year);
                        cmdInsert.Parameters.AddWithValue("@MaNV", maNVHienTai);
                        cmdInsert.Parameters.AddWithValue("@Ngay", bayGio.Date);
                        cmdInsert.Parameters.AddWithValue("@GioVao", bayGio.TimeOfDay);
                        cmdInsert.ExecuteNonQuery();
                        MessageBox.Show("Check In thành công!");
                        TaiDuLieuChamCong();
                        TaiTatCaDuLieuQLCong();
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show("Lỗi: " + ex.Message); }
        }

        private void btnCheckOut_Click(object sender, EventArgs e)
        {
            // 1. Kiểm tra an toàn xem hệ thống đã nhận diện được nhân viên đăng nhập chưa
            if (string.IsNullOrEmpty(maNVHienTai))
            {
                MessageBox.Show("Lỗi Hệ Thống: Không tìm thấy thông tin nhân viên hiện tại! Vui lòng đăng nhập lại.", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            DateTime bayGio = DateTime.Now;
            DateTime ngayHienTai = bayGio.Date; // Lấy ngày hôm nay (00:00:00)
            TimeSpan gioRaHienTai = bayGio.TimeOfDay; // Lấy giờ, phút, giây hiện tại để ghi nhận

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    // 2. KIỂM TRA ĐIỀU KIỆN 1: Nhân viên đã bấm Check In ngày hôm nay chưa?
                    string sqlCheckIn = "SELECT COUNT(*) FROM ChamCong WHERE MaNV = @MaNV AND NgayChamCong = @Ngay";
                    using (SqlCommand cmdCheckIn = new SqlCommand(sqlCheckIn, conn))
                    {
                        cmdCheckIn.Parameters.AddWithValue("@MaNV", maNVHienTai);
                        cmdCheckIn.Parameters.AddWithValue("@Ngay", ngayHienTai);
                        int countCheckIn = (int)cmdCheckIn.ExecuteScalar();

                        if (countCheckIn == 0)
                        {
                            MessageBox.Show("Bạn chưa thực hiện Check In sáng nay! Không thể thực hiện Check Out.", "Lỗi Check Out", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return; // Thoát hàm, không cho chạy tiếp
                        }
                    }

                    // 3. KIỂM TRA ĐIỀU KIỆN 2 (QUAN TRỌNG): Nhân viên đã từng Check Out trong ngày hôm nay chưa?
                    // Kiểm tra xem cột GioRa của dòng chấm công hôm nay đã được cập nhật (khác NULL) hay chưa
                    string sqlCheckOut = "SELECT GioRa FROM ChamCong WHERE MaNV = @MaNV AND NgayChamCong = @Ngay";
                    using (SqlCommand cmdCheckOut = new SqlCommand(sqlCheckOut, conn))
                    {
                        cmdCheckOut.Parameters.AddWithValue("@MaNV", maNVHienTai);
                        cmdCheckOut.Parameters.AddWithValue("@Ngay", ngayHienTai);

                        object ketQuaGioRa = cmdCheckOut.ExecuteScalar();

                        // Nếu kết quả trả về không phải là DBNull (tức là đã có giờ ra rồi)
                        if (ketQuaGioRa != null && ketQuaGioRa != DBNull.Value)
                        {
                            MessageBox.Show("Hôm nay bạn đã thực hiện Check Out rồi! Hệ thống chỉ ghi nhận Check Out 1 lần duy nhất trong ngày.", "Thông báo chặn", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return; // Chặn lại, thoát hàm ngay lập tức
                        }
                    }

                    // 4. TIẾN HÀNH CẬP NHẬT GIO RA (Chỉ chạy khi vượt qua cả 2 điều kiện chặn ở trên)
                    string sqlUpdate = @"UPDATE ChamCong 
                                 SET GioRa = @GioRa, 
                                     SoGioLam = ROUND(CAST(DATEDIFF(MINUTE, GioVao, @GioRa) AS FLOAT) / 60.0, 2)
                                 WHERE MaNV = @MaNV AND NgayChamCong = @Ngay";

                    using (SqlCommand cmdUpdate = new SqlCommand(sqlUpdate, conn))
                    {
                        cmdUpdate.Parameters.AddWithValue("@GioRa", gioRaHienTai);
                        cmdUpdate.Parameters.AddWithValue("@MaNV", maNVHienTai);
                        cmdUpdate.Parameters.AddWithValue("@Ngay", ngayHienTai);

                        cmdUpdate.ExecuteNonQuery();
                        MessageBox.Show($"Ghi nhận Check Out thành công lúc: {bayGio:HH:mm:ss}!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        // 5. Tải lại dữ liệu lên các bảng hiển thị sau khi cập nhật thành công
                        TaiDuLieuChamCong();
                        TaiTatCaDuLieuQLCong();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi xử lý hệ thống Check Out: " + ex.Message, "Lỗi kết nối", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        // =========================================================================
        // PHẦN 2: TAB QUẢN LÝ CHẤM CÔNG - LOGIC LỌC CHÍNH XÁC TUYỆT ĐỐI
        // =========================================================================
        private void TaiDanhSachPhongBanQL()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string sql = "SELECT MaPB, TenPB FROM PhongBan";
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);

                            DataRow row = dt.NewRow();
                            row["MaPB"] = "ALL";
                            row["TenPB"] = "--- Tất cả phòng ban ---";
                            dt.Rows.InsertAt(row, 0);

                            cboPhongBan.DataSource = dt;
                            cboPhongBan.DisplayMember = "TenPB";
                            cboPhongBan.ValueMember = "MaPB";
                            cboPhongBan.SelectedIndex = 0;
                        }
                    }
                }
            }
            catch (Exception ex) { Console.WriteLine(ex.Message); }
        }

        // Hàm cốt lõi: Quét cơ sở dữ liệu và CHỈ lấy ra những gì người dùng chọn
        private void TaiTatCaDuLieuQLCong(string ngay = "", string thang = "", string nam = "", string tenPhongBan = "", string maNV = "")
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string sql = @"SELECT cc.MaCC AS [Mã CC], 
                                  cc.MaNV AS [Mã nhân viên], 
                                  nv.HoTen AS [Họ tên], 
                                  pb.TenPB AS [Phòng ban],
                                  CONVERT(VARCHAR, cc.NgayChamCong, 103) AS [Ngày chấm công], 
                                  CONVERT(VARCHAR(8), cc.GioVao, 108) AS [Giờ vào], 
                                  CONVERT(VARCHAR(8), cc.GioRa, 108) AS [Giờ ra], 
                                  cc.SoGioLam AS [Số giờ làm],
                                  cc.SoCongThucTe AS [Số công],
                                  cc.SoGioOT AS [Giờ OT]
                           FROM ChamCong cc
                           INNER JOIN NhanVien nv ON cc.MaNV = nv.MaNV
                           INNER JOIN PhongBan pb ON nv.MaPB = pb.MaPB
                           WHERE 1=1";

                    // 1. Lọc theo ô Ngày, Tháng, Năm nếu có nhập
                    if (!string.IsNullOrEmpty(ngay)) sql += " AND DAY(cc.NgayChamCong) = @Ngay";
                    if (!string.IsNullOrEmpty(thang)) sql += " AND cc.Thang = @Thang";
                    if (!string.IsNullOrEmpty(nam)) sql += " AND cc.Nam = @Nam";

                    // 2. LỌC CHÍNH XÁC PHÒNG BAN: Nếu chọn phòng ban cụ thể thì CHỈ hiện phòng ban đó
                    if (!string.IsNullOrEmpty(tenPhongBan) && tenPhongBan != "ALL" && !tenPhongBan.Contains("Tất cả"))
                    {
                        sql += " AND pb.TenPB = @PhongBan";
                    }

                    // 3. LỌC CHÍNH XÁC MÃ NHÂN VIÊN: Nếu nhập mã nhân viên thì CHỈ hiện mã nhân viên đó
                    if (!string.IsNullOrEmpty(maNV))
                    {
                        sql += " AND cc.MaNV = @MaNV";
                    }

                    sql += " ORDER BY cc.NgayChamCong DESC, cc.GioVao DESC";

                    // Khối khai báo biến 'cmd' bắt đầu từ đây
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        if (!string.IsNullOrEmpty(ngay)) cmd.Parameters.AddWithValue("@Ngay", ngay);
                        if (!string.IsNullOrEmpty(thang)) cmd.Parameters.AddWithValue("@Thang", thang);
                        if (!string.IsNullOrEmpty(nam)) cmd.Parameters.AddWithValue("@Nam", nam);
                        if (!string.IsNullOrEmpty(maNV)) cmd.Parameters.AddWithValue("@MaNV", maNV);
                        if (!string.IsNullOrEmpty(tenPhongBan) && tenPhongBan != "ALL" && !tenPhongBan.Contains("Tất cả"))
                        {
                            cmd.Parameters.AddWithValue("@PhongBan", tenPhongBan);
                        }

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);
                            dgvQLCong.DataSource = dt; // Đổ dữ liệu đã lọc sạch sẽ lên DataGridView

                            // === ĐOẠN ĐỊNH DẠNG XÓA .00 ĐƯỢC ĐẶT AN TOÀN TẠI ĐÂY ===
                            if (dgvQLCong.Columns["Số giờ làm"] != null)
                                dgvQLCong.Columns["Số giờ làm"].DefaultCellStyle.Format = "0.##";

                            if (dgvQLCong.Columns["Số công"] != null)
                                dgvQLCong.Columns["Số công"].DefaultCellStyle.Format = "0.##";

                            if (dgvQLCong.Columns["Giờ OT"] != null)
                                dgvQLCong.Columns["Giờ OT"].DefaultCellStyle.Format = "0.##";
                        }
                    } // Khối 'cmd' kết thúc tại đây hành trình an toàn
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tìm kiếm dữ liệu: " + ex.Message, "Lỗi kết nối", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Hàm trung gian thu thập dữ liệu từ các ô nhập liệu giao diện
        private void ThucHienTimKiem()
        {
            string ngay = txtNgay.Text.Trim();
            string thang = txtThang.Text.Trim();
            string nam = txtNam.Text.Trim();
            string maNV = txtMaNV.Text.Trim();

            string tenPhongBan = "";
            if (cboPhongBan.SelectedItem != null)
            {
                string txtSelected = cboPhongBan.Text.Trim();
                if (!txtSelected.Contains("Tất cả"))
                {
                    tenPhongBan = txtSelected; // Lấy chuỗi chữ thực tế hiển thị như "Phòng Nhân Sự"
                }
            }

            // Thực thi truy vấn động đổ lại dữ liệu đã lọc
            TaiTatCaDuLieuQLCong(ngay, thang, nam, tenPhongBan, maNV);
        }

        // ĐỒNG BỘ TOÀN BỘ CÁC TÊN HÀM SỰ KIỆN CLICK CÓ THỂ CÓ TRÊN FORM CỦA BẠN
        private void button16_Click(object sender, EventArgs e) { LamMoiGiaoDien(); }

        // Sự kiện nút làm mới dữ liệu về ban đầu
        private void LamMoiGiaoDien()
        {
            txtNgay.Text = "";
            txtThang.Text = "";
            txtNam.Text = "";
            txtMaNV.Text = "";
            if (cboPhongBan.Items.Count > 0) cboPhongBan.SelectedIndex = 0;
            TaiTatCaDuLieuQLCong();
        }

        private void button17_Click(object sender, EventArgs e) { ThucHienTimKiem(); }


        // Nút xuất file Excel
        private void btnXuatFile_Click(object sender, EventArgs e)
        {
            if (dgvQLCong.Rows.Count == 0) return;
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel Documents (*.xls)|*.xls";
            sfd.FileName = $"BaoCaoChamCong_{DateTime.Now:yyyyMMdd_HHmmss}.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    using (System.IO.StreamWriter sw = new System.IO.StreamWriter(sfd.FileName, false, Encoding.Unicode))
                    {
                        sw.Write("<table border='1' cellspacing='0' cellpadding='3' style='font-family:Tahoma; font-size:11pt;'>");
                        sw.Write("<tr bgcolor='#2196F3' style='color:white; font-weight:bold;'>");
                        foreach (DataGridViewColumn col in dgvQLCong.Columns) sw.Write($"<th>{col.HeaderText}</th>");
                        sw.Write("</tr>");

                        foreach (DataGridViewRow row in dgvQLCong.Rows)
                        {
                            if (!row.IsNewRow)
                            {
                                sw.Write("<tr>");
                                foreach (DataGridViewCell cell in row.Cells) sw.Write($"<td style='vnd.ms-excel.numberformat:@'>{cell.Value}</td>");
                                sw.Write("</tr>");
                            }
                        }
                        sw.Write("</table>");
                    }
                    MessageBox.Show("Xuất file báo cáo thành công!", "Thông báo");
                }
                catch (Exception ex) { MessageBox.Show("Lỗi: " + ex.Message); }
            }
        }

        // Các thành phần phụ khác giữ nguyên cấu trúc
        private void tableLayoutPanel2_Paint(object sender, PaintEventArgs e) { }
        private void lblXinChao_Click(object sender, EventArgs e) { }
        private void button5_Click(object sender, EventArgs e) { }
        private void button5_Click_1(object sender, EventArgs e) { }
        private void tableLayoutPanel15_Paint(object sender, PaintEventArgs e) { }
        private void txtMaNV_TextChanged(object sender, EventArgs e) { }
        private void tableLayoutPanel17_Paint(object sender, PaintEventArgs e) { }
        private void dgvQLCong_CellContentClick(object sender, DataGridViewCellEventArgs e) { }
        private void cboPhongBan_SelectedIndexChanged(object sender, EventArgs e) { }
        private void comboBox4_SelectedIndexChanged(object sender, EventArgs e) { }

        private void label40_Click(object sender, EventArgs e)
        {

        }

        private void comboBox15_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void textBox7_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox11_TextChanged(object sender, EventArgs e)
        {

        }

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {

        }

        private void textBox9_TextChanged(object sender, EventArgs e)
        {

        }

        private void comboBox17_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void textBox8_TextChanged(object sender, EventArgs e)
        {

        }
        private void LoadCombo(string query, ComboBox cbo, string display, string value)
        {
            using (SqlDataAdapter da = new SqlDataAdapter(query, connectionString))
            {
                DataTable dt = new DataTable();
                da.Fill(dt);
                cbo.DataSource = dt;
                cbo.DisplayMember = display;
                cbo.ValueMember = value;
            }
        }
        private void LoadDataToComboBoxes()
        {
            try
            {
                // 1. Phòng Ban (comboBox2)
                LoadCombo("SELECT MaPB, TenPB FROM PhongBan", comboBox2, "TenPB", "MaPB");

                // 2. Chức Vụ (comboBox3)
                LoadCombo("SELECT MaCV, TenCV FROM ChucVu", comboBox3, "TenCV", "MaCV");

                // 3. Trình Độ (comboBox17)
                LoadCombo("SELECT MaTD, TenTD FROM TrinhDo", comboBox17, "TenTD", "MaTD");

                // 4. Trạng Thái (comboBox5)
                comboBox5.Items.Clear();
                comboBox5.Items.AddRange(new string[] { "Đang làm việc", "Đã nghỉ việc", "Tạm đình chỉ" });
                comboBox5.SelectedIndex = 0;

                // 5. Giới Tính (Hãy kiểm tra tên chuẩn trên máy bạn, ở đây tạm gọi là comboBox4)
                // comboBox4.Items.Clear();
                // comboBox4.Items.AddRange(new string[] { "Nam", "Nữ" });
                // comboBox4.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi nạp danh mục: " + ex.Message);
            }
        }
        private void LoadDanhSachNhanVien()
        {
            try
            {
                // Câu lệnh SQL tối ưu dùng ISNULL để chống ô trống (NULL)
                string sql = @"
SELECT 
    nv.MaNV, 
    nv.HoTen, 
    nv.NgaySinh, 
    nv.GioiTinh, 
    nv.Email, 
    td.TenTD AS TrinhDo,   
    pb.TenPB AS PhongBan, 
    cv.TenCV AS ChucVu,   
    nv.NgayVaoLam, 
    nv.TrangThai, 
    nv.DiaChi,
    td.HeSo AS HeSoTrinhDo,                    -- Hệ số gốc của trình độ
    ISNULL(nv.HeSoLuong, td.HeSo) AS HeSoLuong -- Hệ số thực tế (nếu trống thì lấy hệ số trình độ)
FROM NhanVien nv
LEFT JOIN TrinhDo td ON nv.MaTD = td.MaTD
LEFT JOIN PhongBan pb ON nv.MaPB = pb.MaPB
LEFT JOIN ChucVu cv ON nv.MaCV = cv.MaCV";

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    using (SqlDataAdapter da = new SqlDataAdapter(sql, conn))
                    {
                        DataTable dt = new DataTable();
                        da.Fill(dt);
                        dataGridView3.DataSource = dt; // dataGridView3 là bảng ở tab Nhân Sự

                        // --- GÁN TIÊU ĐỀ TIẾNG VIỆT CÓ DẤU ---
                        if (dataGridView3.Columns["MaNV"] != null) dataGridView3.Columns["MaNV"].HeaderText = "Mã Nhân Viên";
                        if (dataGridView3.Columns["HoTen"] != null) dataGridView3.Columns["HoTen"].HeaderText = "Họ Tên";
                        if (dataGridView3.Columns["NgaySinh"] != null) dataGridView3.Columns["NgaySinh"].HeaderText = "Ngày Sinh";
                        if (dataGridView3.Columns["GioiTinh"] != null) dataGridView3.Columns["GioiTinh"].HeaderText = "Giới Tính";
                        if (dataGridView3.Columns["Email"] != null) dataGridView3.Columns["Email"].HeaderText = "Email";
                        if (dataGridView3.Columns["TrinhDo"] != null) dataGridView3.Columns["TrinhDo"].HeaderText = "Trình Độ";
                        if (dataGridView3.Columns["PhongBan"] != null) dataGridView3.Columns["PhongBan"].HeaderText = "Phòng Ban";
                        if (dataGridView3.Columns["ChucVu"] != null) dataGridView3.Columns["ChucVu"].HeaderText = "Chức Vụ";
                        if (dataGridView3.Columns["NgayVaoLam"] != null) dataGridView3.Columns["NgayVaoLam"].HeaderText = "Ngày Vào Làm";
                        if (dataGridView3.Columns["TrangThai"] != null) dataGridView3.Columns["TrangThai"].HeaderText = "Trạng Thái";
                        if (dataGridView3.Columns["DiaChi"] != null) dataGridView3.Columns["DiaChi"].HeaderText = "Địa Chỉ";

                        // Định dạng hiển thị cột Hệ số trình độ gốc
                        if (dataGridView3.Columns["HeSoTrinhDo"] != null)
                        {
                            dataGridView3.Columns["HeSoTrinhDo"].HeaderText = "Hệ Số Trình Độ";
                            dataGridView3.Columns["HeSoTrinhDo"].DefaultCellStyle.Format = "N2";
                        }

                        // Định dạng hiển thị cột Hệ số thực tế hiện tại
                        if (dataGridView3.Columns["HeSoLuong"] != null)
                        {
                            dataGridView3.Columns["HeSoLuong"].HeaderText = "Hệ Số Lương (HT)";
                            dataGridView3.Columns["HeSoLuong"].DefaultCellStyle.Format = "N2";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải dữ liệu nhân viên: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        // --- CODE XỬ LÝ NÚT THÊM (LƯU NHÂN VIÊN) ---
        private void btnThem_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox7.Text) || string.IsNullOrWhiteSpace(textBox11.Text))
            {
                MessageBox.Show("Vui lòng nhập Mã NV và Họ Tên đầy đủ!");
                return;
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string sql = @"INSERT INTO NhanVien (MaNV, HoTen, NgaySinh, GioiTinh, Email, MaTD, MaPB, MaCV, NgayVaoLam, TrangThai, DiaChi) 
                                   VALUES (@MaNV, @HoTen, @NgaySinh, @GioiTinh, @Email, @MaTD, @MaPB, @MaCV, @NgayVaoLam, @TrangThai, @DiaChi)";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@MaNV", textBox7.Text.Trim());
                        cmd.Parameters.AddWithValue("@HoTen", textBox11.Text.Trim());
                        cmd.Parameters.AddWithValue("@NgaySinh", dateTimePicker3.Value);

                        // Thay comboBox4 bằng tên thực tế ô Giới Tính của bạn
                        cmd.Parameters.AddWithValue("@GioiTinh", "Nam");

                        cmd.Parameters.AddWithValue("@Email", textBox9.Text.Trim());
                        cmd.Parameters.AddWithValue("@MaTD", comboBox17.SelectedValue);
                        cmd.Parameters.AddWithValue("@MaPB", comboBox2.SelectedValue);
                        cmd.Parameters.AddWithValue("@MaCV", comboBox3.SelectedValue);
                        cmd.Parameters.AddWithValue("@NgayVaoLam", dateTimePicker1.Value);
                        cmd.Parameters.AddWithValue("@TrangThai", comboBox5.SelectedItem.ToString());
                        cmd.Parameters.AddWithValue("@DiaChi", textBox8.Text.Trim());

                        cmd.ExecuteNonQuery();
                        MessageBox.Show("Thêm nhân viên mới thành công!");
                        LoadDanhSachNhanVien(); // Tải lại bảng sau khi thêm thành công
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi thêm dữ liệu: " + ex.Message);
            }
        }

        private void button15_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox7.Text) || string.IsNullOrWhiteSpace(textBox11.Text))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ Mã nhân viên và Họ tên!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string connectionString = @"Data Source=tuyenkieu;Initial Catalog=Payroll_TH_DB;Integrated Security=True;TrustServerCertificate=True";

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string sql = @"INSERT INTO NhanVien (MaNV, HoTen, NgaySinh, GioiTinh, Email, MaTD, MaPB, MaCV, NgayVaoLam, TrangThai, DiaChi) 
                           VALUES (@MaNV, @HoTen, @NgaySinh, @GioiTinh, @Email, @MaTD, @MaPB, @MaCV, @NgayVaoLam, @TrangThai, @DiaChi)";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@MaNV", textBox7.Text.Trim());
                        cmd.Parameters.AddWithValue("@HoTen", textBox11.Text.Trim());
                        cmd.Parameters.AddWithValue("@NgaySinh", dateTimePicker3.Value);

                        // Mẹo: Nếu bạn chưa rõ tên ComboBox Giới tính, dòng này sẽ lấy giá trị mặc định là "Nam"
                        cmd.Parameters.AddWithValue("@GioiTinh", "Nam");

                        cmd.Parameters.AddWithValue("@Email", textBox9.Text.Trim());
                        cmd.Parameters.AddWithValue("@MaTD", comboBox17.SelectedValue);
                        cmd.Parameters.AddWithValue("@MaPB", comboBox2.SelectedValue);
                        cmd.Parameters.AddWithValue("@MaCV", comboBox3.SelectedValue);
                        cmd.Parameters.AddWithValue("@NgayVaoLam", dateTimePicker1.Value);
                        cmd.Parameters.AddWithValue("@TrangThai", comboBox5.SelectedItem?.ToString() ?? "Đang làm việc");
                        cmd.Parameters.AddWithValue("@DiaChi", textBox8.Text.Trim());

                        // Thực thi thêm vào Database
                        cmd.ExecuteNonQuery();

                        // Hiển thị thông báo thành công
                        MessageBox.Show("Thêm nhân viên mới thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        // ========================================================
                        // ĐÂY LÀ HÀM TỰ ĐỘNG LOAD LẠI DỮ LIỆU LÊN DATAGRIDVIEW3
                        // ========================================================
                        LoadDanhSachNhanVien();

                        // (Tùy chọn) Xóa sạch các ô nhập liệu sau khi thêm để người dùng nhập người tiếp theo
                        ClearTextBoxes();
                    }
                }
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627)
                    MessageBox.Show("Mã nhân viên này đã tồn tại!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                else
                    MessageBox.Show("Lỗi CSDL: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi hệ thống: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ClearTextBoxes()
        {
            textBox7.Text = "";  // Xóa Mã NV
            textBox11.Text = ""; // Xóa Họ Tên
            textBox9.Text = "";  // Xóa Email
            textBox8.Text = "";  // Xóa Địa chỉ
            textBox7.Focus();    // Đưa con trỏ chuột về lại ô Mã NV để nhập tiếp
        }
        private void dataGridView3_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            // Kiểm tra nếu người dùng click vào dòng hợp lệ (không phải tiêu đề)
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dataGridView3.Rows[e.RowIndex];

                // SỬA: Đổi tất cả tên cột thành KHÔNG DẤU để trùng khớp hoàn toàn với câu lệnh SQL
                textBox7.Text = row.Cells["MaNV"].Value?.ToString();
                textBox11.Text = row.Cells["HoTen"].Value?.ToString();

                if (row.Cells["NgaySinh"].Value != DBNull.Value && row.Cells["NgaySinh"].Value != null)
                    dateTimePicker3.Value = Convert.ToDateTime(row.Cells["NgaySinh"].Value);

                textBox9.Text = row.Cells["Email"].Value?.ToString();
                textBox8.Text = row.Cells["DiaChi"].Value?.ToString();

                // Khóa ô Mã nhân viên lại không cho sửa
                textBox7.ReadOnly = true;

                // Đối với các ComboBox (Hiển thị chữ tiếng Việt dựa theo các cột đã kết nối JOIN từ bảng phụ)
                comboBox17.Text = row.Cells["TrinhDo"].Value?.ToString();  // Tên cột SQL là TrinhDo
                comboBox2.Text = row.Cells["PhongBan"].Value?.ToString();   // Tên cột SQL là PhongBan
                comboBox3.Text = row.Cells["ChucVu"].Value?.ToString();     // Tên cột SQL là ChucVu
                comboBox5.Text = row.Cells["TrangThai"].Value?.ToString();   // Tên cột SQL là TrangThai

                if (row.Cells["NgayVaoLam"].Value != DBNull.Value && row.Cells["NgayVaoLam"].Value != null)
                    dateTimePicker1.Value = Convert.ToDateTime(row.Cells["NgayVaoLam"].Value);

                // LƯU Ý: Hệ số lương (HeSoLuong) sẽ tự động chạy và hiển thị trực tiếp trên bảng dataGridView3 
                // nhờ vào lệnh LEFT JOIN td.HeSo AS HeSoLuong từ bảng TrinhDo mà không cần bạn phải nạp vào ô nhập liệu nào!
            }
        }

        private void button14_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox7.Text))
            {
                MessageBox.Show("Vui lòng chọn nhân viên cần sửa từ danh sách!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string connectionString = @"Data Source=tuyenkieu;Initial Catalog=Payroll_TH_DB;Integrated Security=True;TrustServerCertificate=True";

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    // Câu lệnh UPDATE dựa theo Mã NV (@MaNV)
                    string sql = @"UPDATE NhanVien 
                           SET HoTen = @HoTen, 
                               NgaySinh = @NgaySinh, 
                               Email = @Email, 
                               MaTD = @MaTD, 
                               MaPB = @MaPB, 
                               MaCV = @MaCV, 
                               NgayVaoLam = @NgayVaoLam, 
                               TrangThai = @TrangThai, 
                               DiaChi = @DiaChi
                           WHERE MaNV = @MaNV";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        // Truyền tham số
                        cmd.Parameters.AddWithValue("@MaNV", textBox7.Text.Trim()); // Điều kiện để sửa
                        cmd.Parameters.AddWithValue("@HoTen", textBox11.Text.Trim());
                        cmd.Parameters.AddWithValue("@NgaySinh", dateTimePicker3.Value);
                        cmd.Parameters.AddWithValue("@Email", textBox9.Text.Trim());

                        // Lấy mã ẩn (ValueMember) từ các ComboBox
                        cmd.Parameters.AddWithValue("@MaTD", comboBox17.SelectedValue);
                        cmd.Parameters.AddWithValue("@MaPB", comboBox2.SelectedValue);
                        cmd.Parameters.AddWithValue("@MaCV", comboBox3.SelectedValue);

                        cmd.Parameters.AddWithValue("@NgayVaoLam", dateTimePicker1.Value);
                        cmd.Parameters.AddWithValue("@TrangThai", comboBox5.SelectedItem?.ToString() ?? "Đang làm việc");
                        cmd.Parameters.AddWithValue("@DiaChi", textBox8.Text.Trim());

                        // Thực thi lệnh cập nhật
                        int rowsAffected = cmd.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("Cập nhật thông tin nhân viên thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                            // Tự động load lại dataGridView3 sau khi sửa
                            LoadDanhSachNhanVien();

                            // Mở lại ô Mã NV và xóa trắng các ô để chuẩn bị cho thao tác khác
                            textBox7.ReadOnly = false;
                            ClearTextBoxes();
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy nhân viên có mã này để cập nhật!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi cập nhật dữ liệu: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button12_Click(object sender, EventArgs e)
        {
            // 1. Kiểm tra xem người dùng đã chọn nhân viên chưa
            if (string.IsNullOrWhiteSpace(textBox7.Text))
            {
                MessageBox.Show("Vui lòng chọn nhân viên cần xóa từ danh sách bên dưới!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string maNV = textBox7.Text.Trim();
            string hoTen = textBox11.Text.Trim();

            // 2. Hiển thị hộp thoại xác nhận xóa để tránh bấm nhầm
            DialogResult result = MessageBox.Show($"Bạn có chắc chắn muốn xóa nhân viên [{hoTen}] (Mã: {maNV}) ra khỏi hệ thống không?\nHành động này không thể hoàn tác!",
                                                  "Xác nhận xóa",
                                                  MessageBoxButtons.YesNo,
                                                  MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                string connectionString = @"Data Source=tuyenkieu;Initial Catalog=Payroll_TH_DB;Integrated Security=True;TrustServerCertificate=True";

                try
                {
                    using (SqlConnection conn = new SqlConnection(connectionString))
                    {
                        conn.Open();

                        // Câu lệnh SQL xóa nhân viên theo Mã NV
                        string sql = "DELETE FROM NhanVien WHERE MaNV = @MaNV";

                        using (SqlCommand cmd = new SqlCommand(sql, conn))
                        {
                            cmd.Parameters.AddWithValue("@MaNV", maNV);

                            int rowsAffected = cmd.ExecuteNonQuery();

                            if (rowsAffected > 0)
                            {
                                MessageBox.Show("Xóa nhân viên thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                                // Tự động tải lại lưới dữ liệu dataGridView3 để cập nhật danh sách mới
                                LoadDanhSachNhanVien();

                                // Trả lại trạng thái cho ô nhập liệu
                                textBox7.ReadOnly = false;
                                ClearTextBoxes(); // Hàm làm sạch các ô nhập liệu
                            }
                            else
                            {
                                MessageBox.Show("Không tìm thấy nhân viên này trong hệ thống hoặc đã bị xóa trước đó!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }
                    }
                }
                catch (SqlException ex)
                {
                    // Lỗi số 547 là lỗi ràng buộc khóa ngoại (ví dụ: nhân viên này đã có dữ liệu tính lương trong bảng BangLuong hoặc lịch sử ở bảng BienDongLuong)
                    if (ex.Number == 547)
                    {
                        MessageBox.Show("Không thể xóa nhân viên này vì dữ liệu của họ đang liên kết với bảng Lịch sử biến động hoặc Bảng lương!\n\nGợi ý: Bạn nên chuyển trạng thái của nhân viên này thành 'Đã nghỉ việc' thay vì xóa hoàn toàn.",
                                        "Lỗi ràng buộc dữ liệu", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    }
                    else
                    {
                        MessageBox.Show("Lỗi CSDL: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi hệ thống: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void button11_Click(object sender, EventArgs e)
        {
            string connectionString = @"Data Source=tuyenkieu;Initial Catalog=Payroll_TH_DB;Integrated Security=True;TrustServerCertificate=True";

            string sql = @"SELECT nv.MaNV AS [Mã NV], nv.HoTen AS [Họ Tên], nv.NgaySinh AS [Ngày Sinh], 
                          nv.GioiTinh AS [Giới Tính], nv.Email AS [Email], td.TenTD AS [Trình Độ], 
                          pb.TenPB AS [Phòng Ban], cv.TenCV AS [Chức Vụ], 
                          nv.NgayVaoLam AS [Ngày Vào Làm], nv.TrangThai AS [Trạng Thái], nv.DiaChi AS [Địa Chỉ]
                   FROM NhanVien nv
                   LEFT JOIN TrinhDo td ON nv.MaTD = td.MaTD
                   LEFT JOIN PhongBan pb ON nv.MaPB = pb.MaPB
                   LEFT JOIN ChucVu cv ON nv.MaCV = cv.MaCV
                   WHERE 1=1";

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                using (SqlCommand cmd = new SqlCommand())
                {
                    // A. Lọc theo Mã NV (textBox12)
                    if (!string.IsNullOrWhiteSpace(textBox12.Text))
                    {
                        sql += " AND nv.MaNV LIKE @MaNV";
                        cmd.Parameters.AddWithValue("@MaNV", "%" + textBox12.Text.Trim() + "%");
                    }

                    // B. Lọc theo Phòng Ban (comboBox6) - Chỉ lọc nếu không phải chọn "--- Tất cả ---"
                    if (comboBox6.SelectedValue != null && comboBox6.SelectedValue.ToString() != "ALL")
                    {
                        sql += " AND nv.MaPB = @MaPB";
                        cmd.Parameters.AddWithValue("@MaPB", comboBox6.SelectedValue.ToString());
                    }

                    // C. Lọc theo Chức Vụ (comboBox7) - Chỉ lọc nếu không phải chọn "--- Tất cả ---"
                    if (comboBox7.SelectedValue != null && comboBox7.SelectedValue.ToString() != "ALL")
                    {
                        sql += " AND nv.MaCV = @MaCV";
                        cmd.Parameters.AddWithValue("@MaCV", comboBox7.SelectedValue.ToString());
                    }

                    // D. Lọc theo Trạng Thái (comboBox8)
                    if (comboBox8.SelectedItem != null)
                    {
                        string trangThai = comboBox8.SelectedItem.ToString();
                        if (trangThai != "Tất cả")
                        {
                            sql += " AND nv.TrangThai = @TrangThai";
                            cmd.Parameters.AddWithValue("@TrangThai", trangThai);
                        }
                    }

                    try
                    {
                        conn.Open();
                        cmd.Connection = conn;
                        cmd.CommandText = sql;

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);

                            // Đổ dữ liệu tìm thấy vào lưới dataGridView3
                            dataGridView3.DataSource = dt;
                            dataGridView3.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

                            if (dt.Rows.Count == 0)
                            {
                                MessageBox.Show("Không tìm thấy nhân viên nào phù hợp với điều kiện lọc!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Lỗi khi tìm kiếm dữ liệu: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }
        private void LoadComboBoxTimKiem()
        {
            string connectionString = @"Data Source=tuyenkieu;Initial Catalog=Payroll_TH_DB;Integrated Security=True;TrustServerCertificate=True";

            try
            {
                // 1. Đổ dữ liệu vào ComboBox Phòng Ban Tìm Kiếm (comboBox6)
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT MaPB, TenPB FROM PhongBan", connectionString))
                {
                    DataTable dtPB = new DataTable();
                    da.Fill(dtPB);

                    // Tạo dòng Tất cả
                    DataRow row = dtPB.NewRow();
                    row["MaPB"] = "ALL";
                    row["TenPB"] = "--- Tất cả ---";
                    dtPB.Rows.InsertAt(row, 0);

                    // QUAN TRỌNG: Gán Display và Value TRƯỚC DataSource
                    comboBox6.DisplayMember = "TenPB";
                    comboBox6.ValueMember = "MaPB";
                    comboBox6.DataSource = dtPB;

                    // Thêm kiểm tra an toàn
                    if (comboBox6.Items.Count > 0) comboBox6.SelectedIndex = 0;
                }

                // 2. Đổ dữ liệu vào ComboBox Chức Vụ Tìm Kiếm (comboBox7)
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT MaCV, TenCV FROM ChucVu", connectionString))
                {
                    DataTable dtCV = new DataTable();
                    da.Fill(dtCV);

                    DataRow row = dtCV.NewRow();
                    row["MaCV"] = "ALL";
                    row["TenCV"] = "--- Tất cả ---";
                    dtCV.Rows.InsertAt(row, 0);

                    // QUAN TRỌNG: Gán Display và Value TRƯỚC DataSource
                    comboBox7.DisplayMember = "TenCV";
                    comboBox7.ValueMember = "MaCV";
                    comboBox7.DataSource = dtCV;

                    // Thêm kiểm tra an toàn
                    if (comboBox7.Items.Count > 0) comboBox7.SelectedIndex = 0;
                }

                // 3. Đổ dữ liệu vào ComboBox Trạng Thái Tìm Kiếm (comboBox8)
                comboBox8.Items.Clear();
                comboBox8.Items.AddRange(new string[] { "Tất cả", "Đang làm việc", "Đã nghỉ việc", "Tạm đình chỉ" });

                // Thêm kiểm tra an toàn
                if (comboBox8.Items.Count > 0) comboBox8.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi nạp bộ lọc tìm kiếm: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button10_Click(object sender, EventArgs e)
        {
            // 1. Reset các ô thuộc bộ lọc tìm kiếm ở phía dưới về mặc định
            textBox12.Text = ""; // Xóa trắng ô Mã NV tìm kiếm

            if (comboBox6.Items.Count > 0) comboBox6.SelectedIndex = 0; // Đưa Phòng ban về "--- Tất cả ---"
            if (comboBox7.Items.Count > 0) comboBox7.SelectedIndex = 0; // Đưa Chức vụ về "--- Tất cả ---"
            if (comboBox8.Items.Count > 0) comboBox8.SelectedIndex = 0; // Đưa Trạng thái về "Tất cả"

            // 2. (Tùy chọn) Nếu bạn muốn xóa sạch cả các ô nhập liệu chi tiết ở phía trên để nhập mới
            textBox7.Text = "";  // Xóa Mã NV nhập liệu
            textBox7.ReadOnly = false; // Mở khóa ô Mã NV phòng trường hợp đang bị khóa sau khi click lưới
            textBox11.Text = ""; // Xóa Họ Tên
            textBox9.Text = "";  // Xóa Email
            textBox8.Text = "";  // Xóa Địa chỉ

            if (comboBox17.Items.Count > 0) comboBox17.SelectedIndex = 0; // Reset Trình độ
            if (comboBox2.Items.Count > 0) comboBox2.SelectedIndex = 0;   // Reset Phòng ban nhập liệu
            if (comboBox3.Items.Count > 0) comboBox3.SelectedIndex = 0;   // Reset Chức vụ nhập liệu
            if (comboBox5.Items.Count > 0) comboBox5.SelectedIndex = 0;   // Reset Trạng thái nhập liệu

            dateTimePicker3.Value = DateTime.Now; // Reset Ngày sinh
            dateTimePicker1.Value = DateTime.Now; // Reset Ngày vào làm

            // 3. Tải lại toàn bộ danh sách nhân viên ban đầu lên lưới dataGridView3
            LoadDanhSachNhanVien();

            // Thông báo nhẹ hoặc đưa con trỏ chuột về ô nhập Mã NV để người dùng biết hệ thống đã làm mới xong
            textBox7.Focus();
        }

        private void button13_Click(object sender, EventArgs e)
        {
            if (dataGridView3.Rows.Count == 0) return;

            // 1. Đặt tên file tự động
            string fileName = $"Danh_Sach_Nhan_Vien_{DateTime.Now:yyyyMMdd_HHmmss}.docx";
            SaveFileDialog sfd = new SaveFileDialog { Filter = "Word Document (*.docx)|*.docx", FileName = fileName };

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    using (DocX doc = DocX.Create(sfd.FileName))
                    {
                        // 2. PHẦN ĐẦU (Header)
                        Table head = doc.AddTable(1, 2);
                        head.Design = TableDesign.None;
                        head.Rows[0].Cells[0].Paragraphs.First().Append("CÔNG TY CP ĐẦU TƯ T&H VIỆT NAM\nPHÒNG QUẢN LÝ NHÂN SỰ\n-------------------------").Alignment = Alignment.center;
                        head.Rows[0].Cells[1].Paragraphs.First().Append("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc\n-------------------------").Alignment = Alignment.center;
                        doc.InsertTable(head);

                        doc.InsertParagraph("\nDANH SÁCH THÔNG TIN NHÂN SỰ").Bold().FontSize(14).Alignment = Alignment.center;
                        doc.InsertParagraph($"Ngày xuất báo cáo: {DateTime.Now:dd/MM/yyyy}\n").Italic().FontSize(11).Alignment = Alignment.center;

                        // 3. BẢNG DỮ LIỆU - CỐ ĐỊNH ĐỘ RỘNG CỘT
                        int rowCount = dataGridView3.Rows.Count;
                        if (dataGridView3.AllowUserToAddRows) rowCount--;

                        Table table = doc.AddTable(rowCount + 1, dataGridView3.Columns.Count);
                        table.Design = TableDesign.TableGrid;

                        // Thiết lập để bảng dàn đều theo trang giấy
                        table.AutoFit = AutoFit.Window;

                        // Điền tiêu đề cột
                        for (int i = 0; i < dataGridView3.Columns.Count; i++)
                        {
                            table.Rows[0].Cells[i].Paragraphs.First().Append(dataGridView3.Columns[i].HeaderText).Bold().FontSize(9).Alignment = Alignment.center;
                        }

                        // Điền dữ liệu chi tiết - SỬA LỖI 12:00:00 AM
                        for (int r = 0; r < rowCount; r++)
                        {
                            for (int c = 0; c < dataGridView3.Columns.Count; c++)
                            {
                                object val = dataGridView3.Rows[r].Cells[c].Value;
                                string text = (val is DateTime dt) ? dt.ToString("dd/MM/yyyy") : val?.ToString();

                                var p = table.Rows[r + 1].Cells[c].Paragraphs.First();
                                p.Append(text).FontSize(8); // Giảm font xuống 8 để chứa được nhiều nội dung hơn
                                p.Alignment = Alignment.center;
                            }
                        }
                        doc.InsertTable(table);

                        // 4. PHẦN CHỮ KÝ
                        doc.InsertParagraph("\n");
                        Table sign = doc.AddTable(1, 2);
                        sign.Design = TableDesign.None;
                        sign.Rows[0].Cells[0].Paragraphs.First().Append("GIÁM ĐỐC\n(Ký, đóng dấu)").Alignment = Alignment.center;
                        sign.Rows[0].Cells[1].Paragraphs.First().Append($"Hà Nội, ngày {DateTime.Now:dd} tháng {DateTime.Now:MM} năm {DateTime.Now:yyyy}\nNGƯỜI LẬP BẢNG\n(Ký, ghi rõ họ tên)\n\n\n\n\n").Alignment = Alignment.center;
                        doc.InsertTable(sign);

                        doc.Save();
                        MessageBox.Show("Xuất file thành công!");
                    }
                }
                catch (Exception ex) { MessageBox.Show("Lỗi: " + ex.Message); }
            }
        }




        private void dataGridView3_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        private void LoadDataTK()
        {
            try
            {
                conn = new SqlConnection(connectionString);
                conn.Open();
                // Thay đổi tên cột thành Username, Password theo đúng CSDL
                string query = "SELECT Username, Password, MaNV, Quyen FROM TaiKhoan";
                da = new SqlDataAdapter(query, conn);
                dt = new DataTable();
                da.Fill(dt);

                // Nạp dữ liệu vào dataGridView1
                dataGridView2.DataSource = dt;
                conn.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối dữ liệu: " + ex.Message);
            }
        }

        private void button9_Click(object sender, EventArgs e)
        {
            textBox3.Enabled = true;
            textBox3.ReadOnly = false;

            // 2. Xóa sạch chữ ở các ô nhập liệu để đưa về trạng thái trống
            textBox3.Text = ""; // Xóa ô Tài khoản (Đã sửa từ textBox1 thành textBox3)
            textBox4.Text = ""; // Xóa ô Mật khẩu
            textBox5.Text = ""; // Xóa ô Mã nhân viên
            textBox6.Text = ""; // Xóa ô Tìm kiếm MãNV

            // 3. Đưa combobox quyền về lựa chọn đầu tiên (Admin)
            if (comboBox1.Items.Count > 0)
            {
                comboBox1.SelectedIndex = 0;
            }

            // 4. Nạp lại toàn bộ dữ liệu ban đầu lên bảng hiển thị (dataGridView2)
            LoadDanhSachTaiKhoan();
        }

        private void button7_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(textBox3.Text) || string.IsNullOrEmpty(textBox4.Text) || string.IsNullOrEmpty(textBox5.Text))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ thông tin Tài khoản, Mật khẩu và Mã NV!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                conn.Open();
                string query = "INSERT INTO TaiKhoan (Username, Password, MaNV, Quyen) VALUES (@user, @pass, @manv, @quyen)";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@user", textBox3.Text);
                cmd.Parameters.AddWithValue("@pass", textBox4.Text);
                cmd.Parameters.AddWithValue("@manv", textBox5.Text);
                cmd.Parameters.AddWithValue("@quyen", comboBox1.SelectedItem.ToString());

                cmd.ExecuteNonQuery();
                conn.Close();
                MessageBox.Show("Thêm tài khoản thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                LoadDataTK();
                button9_Click(sender, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi thêm: " + ex.Message);
                if (conn.State == ConnectionState.Open) conn.Close();
            }
        }

        private void button8_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox3.Text))
            {
                MessageBox.Show("Vui lòng chọn tài khoản từ danh sách cần sửa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Xác nhận lại với người dùng trước khi sửa
            DialogResult dr = MessageBox.Show($"Bạn có chắc chắn muốn cập nhật thông tin cho tài khoản [{textBox3.Text.Trim()}] không?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (dr == DialogResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    // 2. Câu lệnh SQL cập nhật Mật khẩu và Quyền dựa theo tên Tài khoản (Username)
                    string sqlUpdate = "UPDATE TaiKhoan SET Password = @password, Quyen = @quyen WHERE Username = @username";

                    using (SqlCommand cmd = new SqlCommand(sqlUpdate, conn))
                    {
                        // Gán các giá trị từ giao diện vào câu lệnh SQL
                        cmd.Parameters.AddWithValue("@password", textBox4.Text.Trim()); // Mật khẩu mới
                        cmd.Parameters.AddWithValue("@quyen", comboBox1.Text.Trim());     // Quyền mới (Admin/User/Hr...)
                        cmd.Parameters.AddWithValue("@username", textBox3.Text.Trim());  // Tài khoản cần sửa

                        int result = cmd.ExecuteNonQuery();

                        if (result > 0)
                        {
                            MessageBox.Show("Cập nhật thông tin tài khoản thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                            // 3. Gọi lại hàm nạp dữ liệu để bảng cập nhật ngay lập tức thay đổi mới
                            LoadDanhSachTaiKhoan();
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy tài khoản tương ứng trong hệ thống để sửa!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi cập nhật tài khoản: " + ex.Message, "Lỗi hệ thống", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button5_Click_2(object sender, EventArgs e)
        {
            // 1. Kiểm tra chính xác ô tài khoản (textBox3)
            if (string.IsNullOrWhiteSpace(textBox3.Text))
            {
                MessageBox.Show("Vui lòng chọn tài khoản cần xóa khỏi danh sách!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string taiKhoanCanXoa = textBox3.Text.Trim();

            DialogResult dr = MessageBox.Show($"Bạn có chắc chắn muốn XÓA tài khoản [{taiKhoanCanXoa}] không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (dr == DialogResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    // Sử dụng RTRIM phòng trường hợp database bị thừa khoảng trắng bẫy dữ liệu
                    string sqlDelete = "DELETE FROM TaiKhoan WHERE RTRIM(Username) = @username";

                    using (SqlCommand cmd = new SqlCommand(sqlDelete, conn))
                    {
                        cmd.Parameters.AddWithValue("@username", taiKhoanCanXoa);

                        int rowsAffected = cmd.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("Xóa tài khoản thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                            // Làm sạch các ô nhập liệu
                            textBox3.Text = "";
                            textBox4.Text = "";
                            textBox5.Text = "";

                            // Nạp lại danh sách tài khoản mới lên bảng
                            LoadDanhSachTaiKhoan();
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy tài khoản tương ứng trong cơ sở dữ liệu!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi hệ thống: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        } // KẾT THÚC HÀM XÓA CHUẨN XÁC


        private void button6_Click(object sender, EventArgs e)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    // Câu lệnh SQL thông minh: 
                    // - Nếu textBox6 trống, điều kiện (MaNV LIKE '%%') sẽ đúng với tất cả mọi người.
                    // - Nếu comboBox1 không được chọn hoặc trống, điều kiện về Quyền sẽ được bỏ qua.
                    string query = "SELECT Username AS [Tài Khoản], Password AS [Mật Khẩu], MaNV AS [Mã Nhân Viên], Quyen AS [Quyền] " +
                                   "FROM TaiKhoan " +
                                   "WHERE (@manv = '' OR MaNV LIKE '%' + @manv + '%') " +
                                   "AND (@quyen = '' OR Quyen = @quyen)";

                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        // Lấy giá trị từ giao diện và xóa khoảng trắng thừa
                        string maNVTimKiem = textBox6.Text.Trim();
                        string quyenTimKiem = comboBox1.SelectedItem != null ? comboBox1.Text.Trim() : "";

                        cmd.Parameters.AddWithValue("@manv", maNVTimKiem);
                        cmd.Parameters.AddWithValue("@quyen", quyenTimKiem);

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);

                            // Cập nhật kết quả lên dataGridView2
                            dataGridView2.DataSource = dt;

                            // Thông báo nếu không tìm thấy kết quả nào
                            if (dt.Rows.Count == 0)
                            {
                                MessageBox.Show("Không tìm thấy tài khoản nào khớp với điều kiện lọc!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tìm kiếm: " + ex.Message, "Thông báo lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

        }
        private void dataGridView2_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dataGridView2.Rows[e.RowIndex];

                // Gán chính xác theo tên trường dữ liệu mới
                textBox3.Text = row.Cells["Tài Khoản"].Value?.ToString() ?? "";
                textBox4.Text = row.Cells["Mật Khẩu"].Value?.ToString() ?? "";
                textBox5.Text = row.Cells["Mã Nhân Viên"].Value?.ToString() ?? "";
                comboBox1.Text = row.Cells["Quyền"].Value?.ToString() ?? "";

                // Khóa textBox tài khoản lại để không cho sửa Username trực tiếp (vì Username là khóa chính)
                textBox3.Enabled = false;
            }
        }
        private void LoadDanhSachTaiKhoan()
        {
            try
            {
                // Chuỗi kết nối của bạn: "Data Source=tuyenkieu;Initial Catalog=Payroll_TH_DB;..."
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    // Lấy toàn bộ danh sách tài khoản từ bảng TaiKhoan
                    string sql = "SELECT Username AS [Tài Khoản], Password AS [Mật Khẩu], MaNV AS [Mã Nhân Viên], Quyen AS [Quyền] FROM TaiKhoan";

                    using (SqlDataAdapter da = new SqlDataAdapter(sql, conn))
                    {
                        DataTable dt = new DataTable();
                        da.Fill(dt);

                        // Gán dữ liệu vào lưới hiển thị trên giao diện của bạn
                        // Lưu ý: dataGridView1 là tên mặc định của bảng nằm trong Tab này, bạn kiểm tra xem đúng tên chưa nhé
                        dataGridView2.DataSource = dt;
                        dataGridView2.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tải danh sách tài khoản: " + ex.Message, "Thông báo lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void dataGridView2_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void btnXuatFile_Click_1(object sender, EventArgs e)
        {
            // 1. Kiểm tra dữ liệu an toàn
            if (dgvQLCong == null || dgvQLCong.Rows.Count == 0 || (dgvQLCong.Rows.Count == 1 && dgvQLCong.Rows[0].IsNewRow))
            {
                MessageBox.Show("Không có dữ liệu chấm công trong danh sách để xuất file!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Tự động tách chuỗi an toàn chống lỗi Null từ Label giao diện
            string nguoiXuat = "Người lập báo cáo";
            string chucVu = "Phòng Quản Lý";
            string txtXinChao = lblXinChao?.Text ?? "";

            if (!string.IsNullOrEmpty(txtXinChao) && txtXinChao.Contains(":") && txtXinChao.Contains("-"))
            {
                try
                {
                    string thongTinUser = txtXinChao.Split(':')[1].Trim();
                    string[] parts = thongTinUser.Split('-');
                    if (parts.Length >= 1) nguoiXuat = parts[0].Trim();
                    if (parts.Length >= 2) chucVu = parts[1].Trim();
                    if (parts.Length >= 3) chucVu += " - " + parts[2].Trim();
                }
                catch { /* Bỏ qua nếu lỗi cắt chuỗi */ }
            }

            // 2. Mở hộp thoại lưu file
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "Word Document (*.docx)|*.docx";
            saveFileDialog.FileName = "BaoCao_ChamCong_" + DateTime.Now.ToString("yyyyMMdd") + ".docx";

            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // GIẢI PHÁP SỬA LỖI BUFFERSIZE: Tạo tài liệu trực tiếp trên bộ nhớ thay vì gọi DocX.Create(path)
                    using (MemoryStream ms = new MemoryStream())
                    {
                        using (DocX document = DocX.Create(ms))
                        {
                            // =========================================================================
                            // PHẦN 1: TÊN CÔNG TY & TIÊU NGỮ (Không màu, căn lề chuẩn)
                            // =========================================================================
                            Table headerTable = document.AddTable(1, 2);
                            headerTable.Alignment = Alignment.center;
                            headerTable.AutoFit = AutoFit.Window;

                            Paragraph pCompany = headerTable.Rows[0].Cells[0].Paragraphs[0];
                            pCompany.Append("CÔNG TY CỔ PHẦN ĐẦU TƯ T&H VIỆT NAM\n").Font("Arial").FontSize(10).Bold();
                            pCompany.Append("Địa chỉ: Số 12, Đường Nguyễn Chí Thanh, Ba Đình, Hà Nội").Font("Arial").FontSize(9).Italic();
                            pCompany.Alignment = Alignment.left;

                            Paragraph pMotto = headerTable.Rows[0].Cells[1].Paragraphs[0];
                            pMotto.Append("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n").Font("Arial").FontSize(10).Bold();
                            pMotto.Append("Độc lập - Tự do - Hạnh phúc").Font("Arial").FontSize(10).Bold().Italic();
                            pMotto.Alignment = Alignment.center;

                            // Ẩn viền bảng tiêu đề
                            Border borderNone = new Border(Xceed.Document.NET.BorderStyle.Tcbs_none, BorderSize.one, 0, Xceed.Drawing.Color.White);
                            headerTable.SetBorder(TableBorderType.InsideH, borderNone);
                            headerTable.SetBorder(TableBorderType.InsideV, borderNone);
                            headerTable.SetBorder(TableBorderType.Top, borderNone);
                            headerTable.SetBorder(TableBorderType.Bottom, borderNone);
                            headerTable.SetBorder(TableBorderType.Left, borderNone);
                            headerTable.SetBorder(TableBorderType.Right, borderNone);

                            document.InsertTable(headerTable);

                            Paragraph lineSeparator = document.InsertParagraph();
                            lineSeparator.Append("__________________________________________________________________")
                                         .Font("Arial").FontSize(10).Alignment = Alignment.center; // Không in màu xám nữa, để mặc định đen/đậm
                            lineSeparator.SpacingAfter(25);

                            // =========================================================================
                            // PHẦN 2: TIÊU ĐỀ BÁO CÁO & NGÀY THÁNG LẬP
                            // =========================================================================
                            Paragraph mainTitle = document.InsertParagraph();
                            mainTitle.Append("BÁO CÁO CHI TIẾT CHẤM CÔNG\n").Font("Arial").FontSize(16).Bold().Alignment = Alignment.center;
                            mainTitle.Append($"Hà Nội, ngày {DateTime.Now.Day} tháng {DateTime.Now.Month} năm {DateTime.Now.Year}\n").Font("Arial").FontSize(11).Italic().Alignment = Alignment.center;
                            mainTitle.Append($"Người lập báo cáo: {nguoiXuat} ({chucVu})").Font("Arial").FontSize(11).Alignment = Alignment.center;
                            mainTitle.SpacingAfter(20);

                            // =========================================================================
                            // PHẦN 3: BẢNG DỮ LIỆU (Chỉ đen trắng, viền mảnh chuẩn báo cáo)
                            // =========================================================================
                            int rowCount = dgvQLCong.Rows.Count;
                            if (dgvQLCong.AllowUserToAddRows) rowCount--;
                            int colCount = dgvQLCong.Columns.Count;

                            Table wordTable = document.AddTable(rowCount + 1, colCount);
                            wordTable.Alignment = Alignment.center;

                            // Viền bảng đen/mảnh truyền thống
                            Border gridBorder = new Border(Xceed.Document.NET.BorderStyle.Tcbs_single, BorderSize.one, 0, Xceed.Drawing.Color.Black);
                            wordTable.SetBorder(TableBorderType.InsideH, gridBorder);
                            wordTable.SetBorder(TableBorderType.InsideV, gridBorder);
                            wordTable.SetBorder(TableBorderType.Top, gridBorder);
                            wordTable.SetBorder(TableBorderType.Bottom, gridBorder);
                            wordTable.SetBorder(TableBorderType.Left, gridBorder);
                            wordTable.SetBorder(TableBorderType.Right, gridBorder);

                            // Tiêu đề cột (Chữ đậm, nền trắng hoàn toàn)
                            for (int j = 0; j < colCount; j++)
                            {
                                string headerText = dgvQLCong.Columns[j].HeaderText;
                                Cell cell = wordTable.Rows[0].Cells[j];
                                Paragraph p = cell.Paragraphs[0];
                                p.Append(headerText).Font("Arial").FontSize(10).Bold().Alignment = Alignment.center;
                                cell.FillColor = Xceed.Drawing.Color.White; // Ép nền trắng sạch
                            }

                            // Nội dung các hàng dữ liệu
                            for (int i = 0; i < rowCount; i++)
                            {
                                for (int j = 0; j < colCount; j++)
                                {
                                    string cellValue = dgvQLCong.Rows[i].Cells[j].Value?.ToString() ?? "";
                                    Cell cell = wordTable.Rows[i + 1].Cells[j];
                                    Paragraph p = cell.Paragraphs[0];
                                    p.Append(cellValue).Font("Arial").FontSize(9);
                                    cell.FillColor = Xceed.Drawing.Color.White; // Ép nền trắng sạch

                                    if (j == 0 || j == 1 || j >= 4)
                                        p.Alignment = Alignment.center;
                                    else
                                        p.Alignment = Alignment.left;
                                }
                            }

                            document.InsertTable(wordTable);

                            // =========================================================================
                            // PHẦN 4: KHU VỰC CHỮ KÝ (Trắng đen thuần túy)
                            // =========================================================================
                            Paragraph signatureSpace = document.InsertParagraph();
                            signatureSpace.SpacingBefore(30);

                            Table footerSignTable = document.AddTable(1, 2);
                            footerSignTable.Alignment = Alignment.center;
                            footerSignTable.AutoFit = AutoFit.Window;

                            Paragraph pLeftSign = footerSignTable.Rows[0].Cells[0].Paragraphs[0];
                            pLeftSign.Append("NGƯỜI KIỂM DUYỆT\n").Font("Arial").FontSize(11).Bold();
                            pLeftSign.Append("(Ký, họ tên)").Font("Arial").FontSize(10).Italic();
                            pLeftSign.Alignment = Alignment.center;

                            Paragraph pRightSign = footerSignTable.Rows[0].Cells[1].Paragraphs[0];
                            pRightSign.Append("NGƯỜI LẬP BÁO CÁO\n").Font("Arial").FontSize(11).Bold();
                            pRightSign.Append("(Ký, họ tên)\n\n\n\n").Font("Arial").FontSize(10).Italic();
                            pRightSign.Append(nguoiXuat).Font("Arial").FontSize(11).Bold();
                            pRightSign.Alignment = Alignment.center;

                            footerSignTable.SetBorder(TableBorderType.InsideH, borderNone);
                            footerSignTable.SetBorder(TableBorderType.InsideV, borderNone);
                            footerSignTable.SetBorder(TableBorderType.Top, borderNone);
                            footerSignTable.SetBorder(TableBorderType.Bottom, borderNone);
                            footerSignTable.SetBorder(TableBorderType.Left, borderNone);
                            footerSignTable.SetBorder(TableBorderType.Right, borderNone);

                            document.InsertTable(footerSignTable);

                            document.Save();
                        }

                        // Lưu dữ liệu từ MemoryStream thực tế xuống file cứng của người dùng
                        File.WriteAllBytes(saveFileDialog.FileName, ms.ToArray());
                    }

                    MessageBox.Show("Xuất báo cáo chấm công thành công!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Đã xảy ra lỗi khi tạo file Word: " + ex.Message, "Lỗi hệ thống", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void dataGridView7_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        private string SinhMaTuTangPhuCap(string loai)
        {
            // Xác định tiền tố: PC cho Phụ cấp, KT cho Khấu trừ
            string prefix = (loai == "Phụ cấp") ? "PC" : "KT";
            string maMoi = prefix + "001"; // Mã mặc định nếu chưa có dữ liệu

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    // Lấy mã lớn nhất hiện tại của loại đó
                    string sql = "SELECT TOP 1 MaPCKT FROM PhuCapKhauTru WHERE MaPCKT LIKE @Prefix ORDER BY MaPCKT DESC";
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@Prefix", prefix + "%");
                        object result = cmd.ExecuteScalar();

                        if (result != null && result != DBNull.Value)
                        {
                            string maLonNhat = result.ToString(); // Ví dụ: "PC002"
                                                                  // Cắt lấy phần số (bỏ 2 ký tự đầu PC hoặc KT)
                            string phanSoStr = maLonNhat.Substring(2);
                            if (int.TryParse(phanSoStr, out int soHienTai))
                            {
                                int soMoi = soHienTai + 1;
                                // Định dạng lại thành chuỗi có 3 chữ số (Ví dụ: PC003)
                                maMoi = prefix + soMoi.ToString("D3");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tự sinh mã: " + ex.Message);
            }
            return maMoi;
        }
        private string selectedMaPCKT = "";
        private void dataGridView7_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dataGridView7.Rows[e.RowIndex];

                if (row.Cells["Mã"].Value != null && row.Cells["Mã"].Value.ToString() != "")
                {
                    // Lưu lại mã chuỗi (Ví dụ: "PC001") để dùng khi bấm nút Sửa/Xóa
                    selectedMaPCKT = row.Cells["Mã"].Value.ToString();

                    // Đổ dữ liệu lên giao diện
                    textBox1.Text = row.Cells["Tên Phụ Cấp/Khấu Trừ"].Value.ToString();
                    comboBox14.Text = row.Cells["Loại"].Value.ToString();

                    if (row.Cells["Số Tiền"].Value != DBNull.Value)
                    {
                        decimal soTien = Convert.ToDecimal(row.Cells["Số Tiền"].Value);
                        textBox2.Text = soTien.ToString("0.##"); // Định dạng số gọn gàng
                    }
                }
            }
        }
        private void TaiDuLieuPhuCapKhauTru()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    // Đã thay đổi định dạng thành '#,##0.##' để giữ lại số thập phân (VD: 10.5)
                    // nhưng vẫn ẩn .00 đối với số chẵn (VD: 1,000,000)
                    string sql = @"SELECT MaPCKT AS [Mã], 
                                  TenPCKT AS [Tên Phụ Cấp/Khấu Trừ], 
                                  Loai AS [Loại], 
                                  FORMAT(GiaTriMacDinh, '#,##0.##') AS [Số Tiền] 
                           FROM PhuCapKhauTru";

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);
                            dataGridView7.DataSource = dt;

                            // Tự động căn lề rộng vừa khít bảng
                            dataGridView7.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

                            // Căn lề phải cho cột Số Tiền (đẩy số sang mép phải cho dễ nhìn)
                            if (dataGridView7.Columns["Số Tiền"] != null)
                            {
                                dataGridView7.Columns["Số Tiền"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải danh sách: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void comboBox14_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(selectedMaPCKT)) // Chỉ tự sinh mã khi đang ở chế độ THÊM MỚI
            {
                textBox3.Text = SinhMaTuTangPhuCap(comboBox14.Text);
            }
            if (dataGridView2.Columns["GiaTriMacDinh"] != null)
            {
                // Thêm dấu phẩy phân cách và bỏ số thập phân thừa (VD: 1,000,000)
                dataGridView7.Columns["GiaTriMacDinh"].DefaultCellStyle.Format = "N0";

                // Căn lề phải cho cột tiền để giống chuẩn kế toán
                dataGridView7.Columns["GiaTriMacDinh"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            }
        }
        private void LamMoiGiaoDienPCKT()
        {
            textBox1.Text = ""; // Xóa tên
            textBox2.Text = ""; // Xóa tiền
            selectedMaPCKT = ""; // Reset trạng thái chọn

            textBox3.ReadOnly = true; // Khóa không cho người dùng tự nhập mã
            textBox3.Text = SinhMaTuTangPhuCap(comboBox14.Text); // Tự sinh mã mới

            TaiDuLieuPhuCapKhauTru();
        }
        private void SetupComboBoxLoai()
        {
            comboBox14.Items.Clear();
            comboBox14.Items.Add("Phụ cấp");
            comboBox14.Items.Add("Khấu trừ");
            if (comboBox14.Items.Count > 0)
            {
                comboBox14.SelectedIndex = 0; // Chọn mặc định dòng đầu tiên
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox1.Text) || string.IsNullOrWhiteSpace(textBox2.Text))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ Tên phụ cấp/khấu trừ và Số tiền!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!decimal.TryParse(textBox2.Text, out decimal soTien))
            {
                MessageBox.Show("Số tiền nhập vào phải là một con số hợp lệ!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    // =========================================================================
                    // THUẬT TOÁN TỰ SINH MÃ THEO LOẠI PHÙ HỢP VỚI KIỂU VARCHAR
                    // =========================================================================
                    string prefix = (comboBox14.Text == "Phụ cấp") ? "PC" : "KT"; // Phụ cấp -> PC, Khấu trừ -> KT
                    string maMoi = prefix + "001"; // Mã mặc định nếu bảng chưa có gì

                    // Tìm mã lớn nhất đang tồn tại của nhóm đó trong CSDL
                    string sqlGetMax = "SELECT TOP 1 MaPCKT FROM PhuCapKhauTru WHERE MaPCKT LIKE @Prefix ORDER BY MaPCKT DESC";
                    using (SqlCommand cmdMax = new SqlCommand(sqlGetMax, conn))
                    {
                        cmdMax.Parameters.AddWithValue("@Prefix", prefix + "%");
                        object result = cmdMax.ExecuteScalar();

                        if (result != null && result != DBNull.Value)
                        {
                            string maLonNhatHienTai = result.ToString();
                            // Cắt bỏ phần chữ ký tự đầu (PC hoặc KT) để lấy phần số đằng sau
                            string phanSoStr = maLonNhatHienTai.Substring(prefix.Length);
                            if (int.TryParse(phanSoStr, out int soHienTai))
                            {
                                // Tăng số hiện tại lên 1 đơn vị và định dạng lại thành chuỗi 3 chữ số (D3)
                                maMoi = prefix + (soHienTai + 1).ToString("D3");
                            }
                        }
                    }

                    // =========================================================================
                    // TIẾN HÀNH THÊM MỚI VÀO CSDL VỚI MÃ VỪA TỰ SINH
                    // =========================================================================
                    string sqlInsert = "INSERT INTO PhuCapKhauTru (MaPCKT, TenPCKT, Loai, GiaTriMacDinh) VALUES (@Ma, @Ten, @Loai, @SoTien)";
                    using (SqlCommand cmdInsert = new SqlCommand(sqlInsert, conn))
                    {
                        cmdInsert.Parameters.AddWithValue("@Ma", maMoi);
                        cmdInsert.Parameters.AddWithValue("@Ten", textBox1.Text.Trim());
                        cmdInsert.Parameters.AddWithValue("@Loai", comboBox14.Text);
                        cmdInsert.Parameters.AddWithValue("@SoTien", soTien);

                        cmdInsert.ExecuteNonQuery();
                        MessageBox.Show($"Thêm thành công! Mã hệ thống tự cấp là: {maMoi}", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        LamMoiGiaoDienPCKT(); // Tải lại bảng và làm sạch ô nhập
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Đã xảy ra lỗi khi thêm dữ liệu: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(selectedMaPCKT))
            {
                MessageBox.Show("Vui lòng bấm chọn một dòng dưới bảng trước khi thực hiện Sửa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!decimal.TryParse(textBox2.Text, out decimal soTien))
            {
                MessageBox.Show("Số tiền không hợp lệ!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string sql = "UPDATE PhuCapKhauTru SET TenPCKT = @Ten, Loai = @Loai, GiaTriMacDinh = @SoTien WHERE MaPCKT = @Ma";
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@Ten", textBox1.Text.Trim());
                        cmd.Parameters.AddWithValue("@Loai", comboBox14.Text);
                        cmd.Parameters.AddWithValue("@SoTien", soTien);
                        cmd.Parameters.AddWithValue("@Ma", selectedMaPCKT); // Sửa theo đúng mã đã chọn

                        cmd.ExecuteNonQuery();
                        MessageBox.Show("Cập nhật thông tin thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        LamMoiGiaoDienPCKT();
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show("Lỗi: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(selectedMaPCKT))
            {
                MessageBox.Show("Vui lòng chọn một dòng dưới bảng cần xóa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (MessageBox.Show($"Bạn có chắc chắn muốn xóa mục [{textBox1.Text}] có mã [{selectedMaPCKT}] không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                try
                {
                    using (SqlConnection conn = new SqlConnection(connectionString))
                    {
                        conn.Open();
                        string sql = "DELETE FROM PhuCapKhauTru WHERE MaPCKT = @Ma";
                        using (SqlCommand cmd = new SqlCommand(sql, conn))
                        {
                            cmd.Parameters.AddWithValue("@Ma", selectedMaPCKT);
                            cmd.ExecuteNonQuery();
                            MessageBox.Show("Xóa mục thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                            LamMoiGiaoDienPCKT();
                        }
                    }
                }
                catch (SqlException sqlEx)
                {
                    if (sqlEx.Number == 547) // Lỗi vướng khóa ngoại trong CSDL
                    {
                        MessageBox.Show("Không thể xóa danh mục này vì nó đã được áp dụng và liên kết với dữ liệu chấm công của nhân viên!", "Lỗi ràng buộc", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    else { MessageBox.Show("Lỗi hệ thống CSDL: " + sqlEx.Message); }
                }
                catch (Exception ex) { MessageBox.Show("Lỗi: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            textBox1.Text = "";
            textBox2.Text = "";
            if (comboBox14.Items.Count > 0) comboBox14.SelectedIndex = 0;

            selectedMaPCKT = ""; // Xóa trạng thái hàng đang chọn
            TaiDuLieuPhuCapKhauTru(); // Tải lại bảng danh sách mới nhất
        }

        private void button18_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox13.Text) || string.IsNullOrWhiteSpace(comboBox9.Text))
            {
                MessageBox.Show("Vui lòng điền Mã nhân viên và chọn Loại nghỉ!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    // 1. Kiểm tra mã nhân viên hợp lệ
                    string checkSql = "SELECT COUNT(*) FROM NhanVien WHERE MaNV = @MaNV";
                    using (SqlCommand checkCmd = new SqlCommand(checkSql, conn))
                    {
                        checkCmd.Parameters.AddWithValue("@MaNV", textBox13.Text.Trim());
                        int count = (int)checkCmd.ExecuteScalar();
                        if (count == 0)
                        {
                            MessageBox.Show("Mã nhân viên này không tồn tại!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }
                    }

                    // 2. Tính toán số ngày nghỉ
                    int soNgayNghi = 0;
                    if (comboBox9.Text != "Nghỉ Việc")
                    {
                        TimeSpan hieuSo = dateTimePicker5.Value.Date - dateTimePicker4.Value.Date;
                        soNgayNghi = hieuSo.Days + 1;
                        if (soNgayNghi <= 0) soNgayNghi = 1;
                    }

                    // 3. Câu lệnh SQL Insert 
                    string sqlInsert = @"INSERT INTO DonXinNghiViec (MaNV, LoaiNghi, TuNgay, DenNgay, SoNgayNghi, LyDo, NgayLap, TrangThai) 
                                 VALUES (@MaNV, @LoaiNghi, @TuNgay, @DenNgay, @SoNgayNghi, @LyDo, @NgayLap, @TrangThai)";

                    using (SqlCommand cmd = new SqlCommand(sqlInsert, conn))
                    {
                        cmd.Parameters.AddWithValue("@MaNV", textBox13.Text.Trim());
                        cmd.Parameters.AddWithValue("@LoaiNghi", comboBox9.Text);
                        cmd.Parameters.AddWithValue("@DenNgay", dateTimePicker5.Value.Date);
                        cmd.Parameters.AddWithValue("@SoNgayNghi", soNgayNghi);
                        cmd.Parameters.AddWithValue("@LyDo", textBox16.Text.Trim());
                        cmd.Parameters.AddWithValue("@NgayLap", dateTimePicker2.Value.Date);

                        // ĐÃ SỬA: Bỏ chữ N ở đây
                        cmd.Parameters.AddWithValue("@TrangThai", "Chưa duyệt");

                        if (comboBox9.Text == "Nghỉ việc")
                        {
                            cmd.Parameters.AddWithValue("@TuNgay", DBNull.Value);
                        }
                        else
                        {
                            cmd.Parameters.AddWithValue("@TuNgay", dateTimePicker4.Value.Date);
                        }

                        cmd.ExecuteNonQuery();
                        MessageBox.Show("Tạo phiếu thành công! Trạng thái: Chưa duyệt.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        // Tải lại bảng để cập nhật dữ liệu mới lên GridView
                        TaiDuLieuNghiViec();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tạo phiếu: " + ex.Message, "Lỗi hệ thống", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void TaiDuLieuNghiViec()
        {
            try
            {
                // Lấy quyền và giữ nguyên chữ hoa/thường
                string quyen = this.quyenNguoiDung != null ? this.quyenNguoiDung.Trim() : "";
                string sql = "";

                // 1. PHÂN LUỒNG SQL DỰA THEO QUYỀN
                if (quyen == "User")
                {
                    // Quyền User: Lọc theo mã nhân viên đang đăng nhập
                    sql = @"SELECT p.MaDon, p.MaNV, nv.HoTen, p.LoaiNghi, p.TuNgay, p.DenNgay, 
                       p.SoNgayNghi, p.LyDo, p.NgayLap, p.TrangThai
                FROM DonXinNghiViec p
                INNER JOIN NhanVien nv ON p.MaNV = nv.MaNV
                WHERE p.MaNV = @maNV
                ORDER BY p.NgayLap DESC";
                }
                else // (quyen == "Admin" || quyen == "Hr")
                {
                    // Quyền Admin hoặc Hr: Xem toàn bộ
                    sql = @"SELECT p.MaDon, p.MaNV, nv.HoTen, p.LoaiNghi, p.TuNgay, p.DenNgay, 
                       p.SoNgayNghi, p.LyDo, p.NgayLap, p.TrangThai
                FROM DonXinNghiViec p
                INNER JOIN NhanVien nv ON p.MaNV = nv.MaNV
                ORDER BY p.NgayLap DESC";
                }

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        // 2. TRUYỀN THAM SỐ NẾU LÀ USER
                        if (quyen == "User")
                        {
                            cmd.Parameters.AddWithValue("@maNV", this.maNVHienTai);
                        }

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);

                            // 3. ĐỔ DỮ LIỆU VÀO BẢNG
                            dataGridView4.DataSource = dt;
                            dataGridView4.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

                            // 4. GÁN TIÊU ĐỀ TIẾNG VIỆT
                            if (dataGridView4.Columns["MaDon"] != null) dataGridView4.Columns["MaDon"].HeaderText = "Mã Đơn";
                            if (dataGridView4.Columns["MaNV"] != null) dataGridView4.Columns["MaNV"].HeaderText = "Mã NV";
                            if (dataGridView4.Columns["HoTen"] != null) dataGridView4.Columns["HoTen"].HeaderText = "Họ Tên";
                            if (dataGridView4.Columns["LoaiNghi"] != null) dataGridView4.Columns["LoaiNghi"].HeaderText = "Loại Nghỉ";
                            if (dataGridView4.Columns["TuNgay"] != null) dataGridView4.Columns["TuNgay"].HeaderText = "Từ Ngày";
                            if (dataGridView4.Columns["DenNgay"] != null) dataGridView4.Columns["DenNgay"].HeaderText = "Đến Ngày";
                            if (dataGridView4.Columns["SoNgayNghi"] != null) dataGridView4.Columns["SoNgayNghi"].HeaderText = "Số Ngày Nghỉ";
                            if (dataGridView4.Columns["LyDo"] != null) dataGridView4.Columns["LyDo"].HeaderText = "Lý Do";
                            if (dataGridView4.Columns["NgayLap"] != null) dataGridView4.Columns["NgayLap"].HeaderText = "Ngày Lập";
                            if (dataGridView4.Columns["TrangThai"] != null) dataGridView4.Columns["TrangThai"].HeaderText = "Trạng Thái";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải danh sách: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void dateTimePicker5_ValueChanged(object sender, EventArgs e)
        {
            if (comboBox9.Text == "Nghỉ Việc")
            {
                dateTimePicker5.Enabled = false;
            }
            else
            {
                dateTimePicker5.Enabled = true;
            }
        }

        private void button19_Click(object sender, EventArgs e)
        {// Kiểm tra đã chọn phiếu chưa
            if (string.IsNullOrEmpty(maDonSelected))
            {
                MessageBox.Show("Vui lòng chọn một phiếu trên bảng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                // 1. Xác định file mẫu dựa trên loại nghỉ trong comboBox9
                string loaiNghi = comboBox9.Text.Trim();
                string fileName = loaiNghi.Equals("Nghỉ phép", StringComparison.OrdinalIgnoreCase) ? "DonXinNghiPhep.docx" : "DonXinNghiViec.docx";
                string templatePath = Path.Combine(Application.StartupPath, fileName);

                if (!File.Exists(templatePath))
                {
                    MessageBox.Show("Không tìm thấy file mẫu: " + fileName, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // 2. Mở kết nối Database
                if (conn.State == ConnectionState.Closed) conn.Open();

                // 3. Truy vấn lấy thông tin chi tiết bằng JOIN (Khớp với sơ đồ DB của bạn)
                string hoTen = "", phongBan = "", chucVu = "";
                string query = @"SELECT NV.HoTen, PB.TenPB, CV.TenCV 
                         FROM NhanVien NV
                         JOIN PhongBan PB ON NV.MaPB = PB.MaPB
                         JOIN ChucVu CV ON NV.MaCV = CV.MaCV
                         WHERE NV.MaNV = @MaNV";

                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@MaNV", textBox13.Text); // Lấy MaNV từ textbox
                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            hoTen = reader["HoTen"].ToString();
                            phongBan = reader["TenPB"].ToString();
                            chucVu = reader["TenCV"].ToString();
                        }
                    }
                }

                // 4. Đường dẫn lưu file ra Desktop
                string savePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                                  $"DonXin_{loaiNghi}_{textBox13.Text}_{DateTime.Now:yyyyMMddHHmmss}.docx");

                // 5. Thay thế dữ liệu vào file Word
                using (var doc = DocX.Load(templatePath))
                {
                    doc.ReplaceText("[HoTen]", hoTen);
                    doc.ReplaceText("[MaNV]", textBox13.Text);
                    doc.ReplaceText("[ChucVu]", chucVu);
                    doc.ReplaceText("[PhongBan]", phongBan);
                    doc.ReplaceText("[TuNgay]", dateTimePicker4.Value.ToString("dd/MM/yyyy"));
                    doc.ReplaceText("[DenNgay]", dateTimePicker5.Value.ToString("dd/MM/yyyy"));
                    doc.ReplaceText("[LyDo]", textBox16.Text);
                    doc.ReplaceText("[NgayLap]", dateTimePicker2.Value.ToString("dd/MM/yyyy"));

                    doc.SaveAs(savePath);
                }

                // 6. Mở file thành công
                MessageBox.Show("Xuất đơn thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(savePath) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi xuất file: " + ex.Message, "Lỗi hệ thống", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (conn.State == ConnectionState.Open) conn.Close();
            }
        }
        string maDonSelected = "";
        private void dataGridView4_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                // Lấy ra dòng hiện tại đang được click
                DataGridViewRow row = dataGridView4.Rows[e.RowIndex];

                // 1. LẤY MÃ ĐƠN LƯU VÀO BIẾN TOÀN CỤC (Phục vụ cho chức năng Xuất File, Sửa, Xóa)
                if (row.Cells["Mã Đơn"].Value != null)
                {
                    maDonSelected = row.Cells["Mã Đơn"].Value.ToString();
                }

                // 2. ĐỔ DỮ LIỆU LÊN CÁC Ô TEXTBOX VÀ COMBOBOX
                if (row.Cells["Mã NV"].Value != null) textBox13.Text = row.Cells["Mã NV"].Value.ToString();
                if (row.Cells["Loại Nghỉ"].Value != null) comboBox9.Text = row.Cells["Loại Nghỉ"].Value.ToString();
                if (row.Cells["Lý Do"].Value != null) textBox16.Text = row.Cells["Lý Do"].Value.ToString();

                // 3. ĐỔ DỮ LIỆU LÊN ĐỊNH DẠNG NGÀY THÁNG (Cần kiểm tra tránh lỗi dữ liệu rỗng - DBNull)
                if (row.Cells["Ngày Lập"].Value != DBNull.Value && row.Cells["Ngày Lập"].Value != null)
                {
                    dateTimePicker2.Value = Convert.ToDateTime(row.Cells["Ngày Lập"].Value);
                }

                if (row.Cells["Đến Ngày"].Value != DBNull.Value && row.Cells["Đến Ngày"].Value != null)
                {
                    dateTimePicker5.Value = Convert.ToDateTime(row.Cells["Đến Ngày"].Value);
                }

                // 4. XỬ LÝ RIÊNG CHO Ô "TỪ NGÀY" (Nghỉ việc hẳn thì ô này rỗng và bị khóa)
                if (string.Equals(comboBox9.Text.Trim(), "Nghỉ việc", StringComparison.OrdinalIgnoreCase))
                {
                    dateTimePicker4.Enabled = false; // Khóa ô Từ Ngày lại
                }
                else
                {
                    if (row.Cells["Từ Ngày"].Value != DBNull.Value && row.Cells["Từ Ngày"].Value != null)
                    {
                        dateTimePicker4.Value = Convert.ToDateTime(row.Cells["Từ Ngày"].Value);
                    }
                    dateTimePicker4.Enabled = true; // Mở ra nếu là Nghỉ Phép
                }
            }
        }

        private void button37_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(maDonSelected))
            {
                MessageBox.Show("Vui lòng chọn dòng cần sửa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                if (conn.State == ConnectionState.Closed) conn.Open();

                // Kiểm tra tên cột trong SQL của bạn: MaDon, LoaiNghi, TuNgay, DenNgay, LyDo, NgayLap
                string query = @"UPDATE DonXinNghiViec 
                         SET MaNV = @MaNV, LoaiNghi = @LoaiNghi, TuNgay = @TuNgay, 
                             DenNgay = @DenNgay, LyDo = @LyDo, NgayLap = @NgayLap 
                         WHERE MaDon = @MaDon";

                using (SqlCommand cmd = new SqlCommand(query, conn)) // Sửa ở đây
                {
                    cmd.Parameters.AddWithValue("@MaDon", maDonSelected);
                    cmd.Parameters.AddWithValue("@MaNV", textBox13.Text);
                    cmd.Parameters.AddWithValue("@LoaiNghi", comboBox9.Text);
                    cmd.Parameters.AddWithValue("@TuNgay", dateTimePicker4.Value);
                    cmd.Parameters.AddWithValue("@DenNgay", dateTimePicker5.Value);
                    cmd.Parameters.AddWithValue("@LyDo", textBox16.Text);
                    cmd.Parameters.AddWithValue("@NgayLap", dateTimePicker2.Value);

                    cmd.ExecuteNonQuery();
                }

                MessageBox.Show("Cập nhật thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                TaiDuLieuNghiViec();// Gọi lại hàm nạp dữ liệu lên lưới
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi sửa: " + ex.Message);
            }
            finally { if (conn.State == ConnectionState.Open) conn.Close(); }
        }

        private void button36_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(maDonSelected))
            {
                MessageBox.Show("Vui lòng chọn dòng cần xóa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult result = MessageBox.Show("Bạn có chắc chắn muốn xóa đơn này?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.No) return;

            try
            {
                if (conn.State == ConnectionState.Closed) conn.Open();

                string query = "DELETE FROM DonXinNghiViec WHERE MaDon = @MaDon";

                // Đã sửa đúng: truyền biến 'conn' vào đây
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@MaDon", maDonSelected);
                    cmd.ExecuteNonQuery();
                }

                MessageBox.Show("Xóa thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                TaiDuLieuNghiViec();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi xóa: " + ex.Message);
            }
            finally
            {
                if (conn.State == ConnectionState.Open) conn.Close();
            }
        }

        private void dataGridView6_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        string maDonDangChon = "";
        private void LoadDataDuyetDon()
        {
            // Kiểm tra và khởi tạo kết nối nếu chưa có
            if (conn == null)
            {
                conn = new SqlConnection(@"Data Source=tuyenkieu; Initial Catalog=Payroll_TH_DB; Integrated Security=True");
            }

            try
            {
                if (conn.State == ConnectionState.Closed)
                {
                    conn.Open();
                }

                string query = "SELECT MaDon, MaNV, LoaiNghi, TuNgay, DenNgay, SoNgayNghi, LyDo, NgayLap, TrangThai FROM DonXinNghiViec";

                SqlDataAdapter da = new SqlDataAdapter(query, conn);
                DataTable dt = new DataTable();
                da.Fill(dt);

                dataGridView6.DataSource = dt;

                // --- GÁN TIÊU ĐỀ TIẾNG VIỆT CÓ DẤU ---
                // Lưu ý: Đảm bảo tên trong ngoặc vuông [] khớp với tên cột trong CSDL
                if (dataGridView6.Columns["MaDon"] != null) dataGridView6.Columns["MaDon"].HeaderText = "Mã Đơn";
                if (dataGridView6.Columns["MaNV"] != null) dataGridView6.Columns["MaNV"].HeaderText = "Mã Nhân Viên";
                if (dataGridView6.Columns["LoaiNghi"] != null) dataGridView6.Columns["LoaiNghi"].HeaderText = "Loại Nghỉ";
                if (dataGridView6.Columns["TuNgay"] != null) dataGridView6.Columns["TuNgay"].HeaderText = "Từ Ngày";
                if (dataGridView6.Columns["DenNgay"] != null) dataGridView6.Columns["DenNgay"].HeaderText = "Đến Ngày";
                if (dataGridView6.Columns["SoNgayNghi"] != null) dataGridView6.Columns["SoNgayNghi"].HeaderText = "Số Ngày Nghỉ";
                if (dataGridView6.Columns["LyDo"] != null) dataGridView6.Columns["LyDo"].HeaderText = "Lý Do";
                if (dataGridView6.Columns["NgayLap"] != null) dataGridView6.Columns["NgayLap"].HeaderText = "Ngày Lập";
                if (dataGridView6.Columns["TrangThai"] != null) dataGridView6.Columns["TrangThai"].HeaderText = "Trạng Thái";

                // Tùy chọn: Căn giữa cột Số Ngày Nghỉ
                if (dataGridView6.Columns["SoNgayNghi"] != null)
                {
                    dataGridView6.Columns["SoNgayNghi"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi nạp dữ liệu: " + ex.Message);
            }
            finally
            {
                if (conn != null && conn.State == ConnectionState.Open)
                {
                    conn.Close();
                }
            }
        }

        private void dataGridView6_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dataGridView6.Rows[e.RowIndex];

                // Gán dữ liệu lên TextBox và ComboBox
                if (row.Cells["MaNV"].Value != null) textBox18.Text = row.Cells["MaNV"].Value.ToString();
                if (row.Cells["LoaiNghi"].Value != null) comboBox12.Text = row.Cells["LoaiNghi"].Value.ToString();

                // Lưu lại Mã đơn (nếu có) vào một biến toàn cục để dùng khi bấm nút Duyệt
                if (row.Cells["MaDon"].Value != null) maDonDangChon = row.Cells["MaDon"].Value.ToString();
            }
        }

        private void button28_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(maDonDangChon))
            {
                MessageBox.Show("Vui lòng chọn đơn trong danh sách để duyệt!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                if (conn.State == ConnectionState.Closed) conn.Open();

                // Cập nhật trạng thái sang "Đã duyệt"
                string query = "UPDATE DonXinNghiViec SET TrangThai = N'Đã duyệt' WHERE MaDon = @MaDon";

                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@MaDon", maDonDangChon);
                    int rows = cmd.ExecuteNonQuery();

                    if (rows > 0)
                    {
                        MessageBox.Show("Đã duyệt đơn thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        LoadDataDuyetDon(); // Gọi lại hàm nạp dữ liệu để lưới cập nhật
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
            finally
            {
                if (conn.State == ConnectionState.Open) conn.Close();
            }
        }

        private void button26_Click(object sender, EventArgs e)
        {
            if (conn == null)
            {
                conn = new SqlConnection(@"Data Source=tuyenkieu; Initial Catalog=Payroll_TH_DB; Integrated Security=True");
            }

            try
            {
                // Câu lệnh SQL cơ bản
                string query = "SELECT MaDon, MaNV, LoaiNghi, TuNgay, DenNgay, SoNgayNghi, LyDo, NgayLap, TrangThai FROM DonXinNghiViec WHERE 1=1";

                // Thêm điều kiện nếu có nhập MaNV
                if (!string.IsNullOrWhiteSpace(textBox18.Text))
                {
                    query += " AND MaNV = @MaNV";
                }

                // Thêm điều kiện nếu có chọn LoaiNghi
                if (comboBox12.SelectedIndex > -1 && !string.IsNullOrWhiteSpace(comboBox12.Text))
                {
                    query += " AND LoaiNghi = @LoaiNghi";
                }

                // Tạo Adapter và truyền tham số để tránh SQL Injection
                SqlDataAdapter da = new SqlDataAdapter(query, conn);

                if (!string.IsNullOrWhiteSpace(textBox18.Text))
                {
                    da.SelectCommand.Parameters.AddWithValue("@MaNV", textBox18.Text.Trim());
                }

                if (comboBox12.SelectedIndex > -1 && !string.IsNullOrWhiteSpace(comboBox12.Text))
                {
                    da.SelectCommand.Parameters.AddWithValue("@LoaiNghi", comboBox12.Text.Trim());
                }

                // Nạp dữ liệu vào bảng
                DataTable dt = new DataTable();
                da.Fill(dt);

                // Hiển thị lên lưới
                dataGridView6.DataSource = dt;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tìm kiếm: " + ex.Message);
            }
        }
        private string maNVDangChon = "";
        private string maPCKTDangChon = "";

        private void HienThiDuLieuPhuCap()
        {
            if (conn == null) conn = new SqlConnection(@"Data Source=tuyenkieu; Initial Catalog=Payroll_TH_DB; Integrated Security=True");
            if (conn.State == ConnectionState.Closed) conn.Open();

            try
            {
                // 1. Nạp dữ liệu cho comboBox15 (Tên Phụ Cấp)
                string queryPC = "SELECT MaPCKT, TenPCKT FROM PhuCapKhauTru";
                SqlDataAdapter daPC = new SqlDataAdapter(queryPC, conn);
                DataTable dtPC = new DataTable();
                daPC.Fill(dtPC);
                comboBox15.DataSource = dtPC;
                comboBox15.DisplayMember = "TenPCKT";
                comboBox15.ValueMember = "MaPCKT";
                comboBox15.SelectedIndex = -1;

                // 2. Nạp dữ liệu cho comboBox16 (Nhân Viên) - Thêm tùy chọn "Tất cả"
                string queryNV = "SELECT MaNV, HoTen FROM NhanVien";
                SqlDataAdapter daNV = new SqlDataAdapter(queryNV, conn);
                DataTable dtNV = new DataTable();
                daNV.Fill(dtNV);

                // Thêm một dòng "Tất cả" lên đầu danh sách
                DataRow dr = dtNV.NewRow();
                dr["MaNV"] = "ALL";
                dr["HoTen"] = "--- Áp dụng cho TẤT CẢ nhân viên ---";
                dtNV.Rows.InsertAt(dr, 0);

                comboBox16.DataSource = dtNV;
                comboBox16.DisplayMember = "HoTen";
                comboBox16.ValueMember = "MaNV";
                comboBox16.SelectedIndex = 0; // Mặc định chọn "Tất cả"

                // 3. Nạp dữ liệu lên dataGridView1
                LoadGridPhuCap();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khởi tạo dữ liệu: " + ex.Message);
            }
        }

        private void LoadGridPhuCap()
        {
            if (conn == null)
            {
                conn = new SqlConnection(@"Data Source=tuyenkieu; Initial Catalog=Payroll_TH_DB; Integrated Security=True");
            }

            try
            {
                // 2. Câu truy vấn gốc (Dùng SELECT đầy đủ)
                string query = @"SELECT c.MaNV, n.HoTen, p.TenPCKT, p.GiaTriMacDinh, c.NgayApDung, c.MaPCKT 
                 FROM ChiTietPhuCapNhanVien c
                 JOIN NhanVien n ON c.MaNV = n.MaNV
                 JOIN PhuCapKhauTru p ON c.MaPCKT = p.MaPCKT";

                // 3. Nếu là User, chỉ lấy dữ liệu của chính nhân viên đó
                if (this.quyenNguoiDung != null && this.quyenNguoiDung.Trim().ToLower() == "user")
                {
                    query += " WHERE c.MaNV = @MaNV";
                }

                SqlCommand cmd = new SqlCommand(query, conn);

                // 4. Truyền tham số lọc nếu là User
                if (this.quyenNguoiDung != null && this.quyenNguoiDung.Trim().ToLower() == "user")
                {
                    cmd.Parameters.AddWithValue("@MaNV", this.maNVHienTai);
                }

                // 5. Mở kết nối và nạp dữ liệu
                if (conn.State == ConnectionState.Closed) conn.Open();

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                DataTable dt = new DataTable();
                da.Fill(dt);
                dataGridView1.DataSource = dt;
                if (dataGridView1.Columns["MaNV"] != null) dataGridView1.Columns["MaNV"].HeaderText = "Mã Nhân Viên";
                if (dataGridView1.Columns["HoTen"] != null) dataGridView1.Columns["HoTen"].HeaderText = "Họ Tên";
                if (dataGridView1.Columns["TenPCKT"] != null) dataGridView1.Columns["TenPCKT"].HeaderText = "Tên Phụ Cấp/Khấu Trừ";
                if (dataGridView1.Columns["GiaTriMacDinh"] != null) dataGridView1.Columns["GiaTriMacDinh"].HeaderText = "Số Tiền";
                if (dataGridView1.Columns["NgayApDung"] != null) dataGridView1.Columns["NgayApDung"].HeaderText = "Ngày Áp Dụng";
                // 6. Ẩn cột thừa
                if (dataGridView1.Columns["MaPCKT"] != null)
                    dataGridView1.Columns["MaPCKT"].Visible = false;

                // 7. GỌI HÀM ẨN NÚT (Sử dụng hàm đệ quy bạn đã gửi)
                // Nếu là User, thực hiện ẩn các nút Thêm, Sửa, Xóa trên form
                if (this.quyenNguoiDung != null && this.quyenNguoiDung.Trim().ToLower() == "user")
                {
                    // Truyền 'this' là toàn bộ form để đệ quy quét sạch các nút
                    VoHieuHoaNutThemSuaXoa(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi nạp dữ liệu: " + ex.Message);
            }
            finally
            {
                // 8. Luôn đóng kết nối
                if (conn != null && conn.State == ConnectionState.Open) conn.Close();
            }
            dataGridView1.Columns["GiaTriMacDinh"].HeaderText = "Số Tiền";

            // 2. Thêm dấu phẩy phân cách hàng nghìn và bỏ phần thập phân (VD: 1,000,000)
            dataGridView1.Columns["GiaTriMacDinh"].DefaultCellStyle.Format = "N1";

            // 3. Căn lề phải cho cột tiền (Chuẩn giao diện phần mềm)
            dataGridView1.Columns["GiaTriMacDinh"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;

        }
        private void button35_Click(object sender, EventArgs e)
        {
            if (comboBox15.SelectedValue == null || comboBox16.SelectedValue == null)
            {
                MessageBox.Show("Vui lòng chọn Phụ cấp và Nhân viên!");
                return;
            }

            if (conn.State == ConnectionState.Closed) conn.Open();

            try
            {
                string maPC = comboBox15.SelectedValue.ToString();
                string maNV = comboBox16.SelectedValue.ToString();
                DateTime ngayAD = dateTimePicker9.Value;

                if (maNV == "ALL") // ÁP DỤNG CHO TẤT CẢ NHÂN VIÊN
                {
                    // Dùng lệnh này để thêm cho tất cả, đồng thời bỏ qua những người đã có phụ cấp này rồi (tránh lỗi trùng lặp)
                    string queryAll = @"INSERT INTO ChiTietPhuCapNhanVien (MaNV, MaPCKT, NgayApDung) 
                                SELECT MaNV, @MaPCKT, @NgayApDung FROM NhanVien 
                                WHERE NOT EXISTS (
                                    SELECT 1 FROM ChiTietPhuCapNhanVien 
                                    WHERE MaNV = NhanVien.MaNV AND MaPCKT = @MaPCKT
                                )";
                    SqlCommand cmd = new SqlCommand(queryAll, conn);
                    cmd.Parameters.AddWithValue("@MaPCKT", maPC);
                    cmd.Parameters.AddWithValue("@NgayApDung", ngayAD);

                    int rowsAffected = cmd.ExecuteNonQuery();
                    MessageBox.Show($"Đã áp dụng thành công cho {rowsAffected} nhân viên mới!");
                }
                else // ÁP DỤNG CHO 1 NHÂN VIÊN
                {
                    string queryOne = "INSERT INTO ChiTietPhuCapNhanVien (MaNV, MaPCKT, NgayApDung) VALUES (@MaNV, @MaPCKT, @NgayApDung)";
                    SqlCommand cmd = new SqlCommand(queryOne, conn);
                    cmd.Parameters.AddWithValue("@MaNV", maNV);
                    cmd.Parameters.AddWithValue("@MaPCKT", maPC);
                    cmd.Parameters.AddWithValue("@NgayApDung", ngayAD);

                    cmd.ExecuteNonQuery();
                    MessageBox.Show("Thêm phụ cấp cho nhân viên thành công!");
                }

                LoadGridPhuCap();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi thêm dữ liệu (Có thể nhân viên này đã có phụ cấp này rồi): " + ex.Message);
            }
        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dataGridView1.Rows[e.RowIndex];

                // Lưu lại mã để dùng cho nút Sửa / Xóa
                maNVDangChon = row.Cells["MaNV"].Value.ToString();
                maPCKTDangChon = row.Cells["MaPCKT"].Value.ToString();

                // Đẩy dữ liệu ngược lên Control
                comboBox16.SelectedValue = maNVDangChon;
                comboBox15.SelectedValue = maPCKTDangChon;

                if (row.Cells["NgayApDung"].Value != DBNull.Value)
                {
                    dateTimePicker9.Value = Convert.ToDateTime(row.Cells["NgayApDung"].Value);
                }
            }
        }

        private void button32_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(maNVDangChon) || string.IsNullOrEmpty(maPCKTDangChon))
            {
                MessageBox.Show("Vui lòng chọn một dòng dưới danh sách để sửa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 2. Kiểm tra xem các ô nhập liệu có bị trống không
            if (comboBox15.SelectedValue == null || comboBox16.SelectedValue == null)
            {
                MessageBox.Show("Vui lòng chọn đầy đủ Phụ cấp và Nhân viên!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string maNVMoi = comboBox16.SelectedValue.ToString();
            string maPCKTMoi = comboBox15.SelectedValue.ToString();
            DateTime ngayADMoi = dateTimePicker9.Value;

            // 3. Chặn không cho phép chọn "Tất cả" khi đang Sửa 1 dòng cụ thể
            if (maNVMoi == "ALL")
            {
                MessageBox.Show("Không thể sửa thành 'Tất cả' nhân viên. Vui lòng chọn một nhân viên cụ thể!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 4. Khởi tạo kết nối (Luôn có dòng này để chống lỗi null)
            if (conn == null)
            {
                conn = new SqlConnection(@"Data Source=tuyenkieu; Initial Catalog=Payroll_TH_DB; Integrated Security=True");
            }

            try
            {
                if (conn.State == ConnectionState.Closed) conn.Open();

                // 5. Câu lệnh UPDATE: Đổi mã mới (Mã NV, Mã PC, Ngày) dựa trên mã cũ đang chọn
                string query = @"UPDATE ChiTietPhuCapNhanVien 
                         SET MaNV = @MaNVMoi, 
                             MaPCKT = @MaPCKTMoi, 
                             NgayApDung = @NgayADMoi
                         WHERE MaNV = @MaNVCuu AND MaPCKT = @MaPCKTCu";

                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    // Tham số mới (lấy từ các ô Combobox/Datepicker)
                    cmd.Parameters.AddWithValue("@MaNVMoi", maNVMoi);
                    cmd.Parameters.AddWithValue("@MaPCKTMoi", maPCKTMoi);
                    cmd.Parameters.AddWithValue("@NgayADMoi", ngayADMoi);

                    // Tham số cũ (lấy từ biến toàn cục lúc click chuột vào Grid)
                    cmd.Parameters.AddWithValue("@MaNVCuu", maNVDangChon);
                    cmd.Parameters.AddWithValue("@MaPCKTCu", maPCKTDangChon);

                    int result = cmd.ExecuteNonQuery();

                    if (result > 0)
                    {
                        MessageBox.Show("Cập nhật thông tin phụ cấp thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        // Cập nhật lại biến tạm để tránh lỗi nếu người dùng nhấn Sửa liên tiếp nhiều lần
                        maNVDangChon = maNVMoi;
                        maPCKTDangChon = maPCKTMoi;

                        // Tải lại lưới dữ liệu
                        LoadGridPhuCap();
                    }
                    else
                    {
                        MessageBox.Show("Không tìm thấy dữ liệu để cập nhật!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi sửa dữ liệu (Có thể bạn đang sửa trùng với phụ cấp đã có): \n" + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (conn != null && conn.State == ConnectionState.Open) conn.Close();
            }
        }

        private void button33_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(maNVDangChon) || string.IsNullOrEmpty(maPCKTDangChon))
            {
                MessageBox.Show("Vui lòng chọn một dòng dưới bảng để xóa!");
                return;
            }

            if (MessageBox.Show("Bạn có chắc muốn xóa phụ cấp này của nhân viên?", "Xác nhận", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                try
                {
                    if (conn.State == ConnectionState.Closed) conn.Open();
                    string query = "DELETE FROM ChiTietPhuCapNhanVien WHERE MaNV = @MaNV AND MaPCKT = @MaPCKT";
                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@MaNV", maNVDangChon);
                    cmd.Parameters.AddWithValue("@MaPCKT", maPCKTDangChon);

                    cmd.ExecuteNonQuery();
                    MessageBox.Show("Xóa thành công!");
                    LoadGridPhuCap();
                    button34_Click(null, null); // Reset form
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi xóa: " + ex.Message);
                }
            }
        }

        private void button34_Click(object sender, EventArgs e)
        {
            textBox20.Clear(); // Xóa trắng ô tìm kiếm
            comboBox15.SelectedIndex = -1;
            comboBox16.SelectedIndex = 0; // Đưa về "Tất cả"
            dateTimePicker9.Value = DateTime.Now;
            maNVDangChon = "";
            maPCKTDangChon = "";
            LoadGridPhuCap();
        }

        private void button31_Click(object sender, EventArgs e)
        {
            if (conn == null)
            {
                conn = new SqlConnection(@"Data Source=tuyenkieu; Initial Catalog=Payroll_TH_DB; Integrated Security=True");
            }

            try
            {
                if (conn.State == ConnectionState.Closed) conn.Open();

                // Lấy giá trị từ textBox20, xóa khoảng trắng 2 đầu để tránh lỗi tìm kiếm
                string tuKhoa = textBox20.Text.Trim();

                // 2. Câu lệnh SQL cơ bản (giống với lúc nạp dữ liệu ban đầu)
                string query = @"SELECT c.MaNV, n.HoTen, p.TenPCKT, c.NgayApDung, c.MaPCKT 
                         FROM ChiTietPhuCapNhanVien c
                         JOIN NhanVien n ON c.MaNV = n.MaNV
                         JOIN PhuCapKhauTru p ON c.MaPCKT = p.MaPCKT
                         WHERE 1=1 ";

                // 3. Nếu người dùng có nhập từ khóa thì nối thêm điều kiện tìm kiếm
                if (!string.IsNullOrEmpty(tuKhoa))
                {
                    // Dùng LIKE để tìm kiếm tương đối (ví dụ nhập '001' sẽ ra 'TH001')
                    query += " AND c.MaNV LIKE '%' + @MaNV + '%'";
                }

                SqlDataAdapter da = new SqlDataAdapter(query, conn);

                // 4. Truyền tham số để chống SQL Injection
                if (!string.IsNullOrEmpty(tuKhoa))
                {
                    da.SelectCommand.Parameters.AddWithValue("@MaNV", tuKhoa);
                }

                DataTable dt = new DataTable();
                da.Fill(dt);

                // 5. Hiển thị kết quả lên DataGridView
                dataGridView1.DataSource = dt;

                // Ẩn cột MaPCKT cho đẹp (nếu cột này tồn tại)
                if (dataGridView1.Columns["MaPCKT"] != null)
                {
                    dataGridView1.Columns["MaPCKT"].Visible = false;
                }

                // 6. Thông báo nếu không tìm thấy dữ liệu
                if (dt.Rows.Count == 0 && !string.IsNullOrEmpty(tuKhoa))
                {
                    MessageBox.Show("Không tìm thấy phụ cấp/khấu trừ nào của nhân viên có mã: " + tuKhoa, "Kết quả tìm kiếm", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tìm kiếm: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button29_Click(object sender, EventArgs e)
        {
            int thang = dateTimePicker7.Value.Month;
            int nam = dateTimePicker8.Value.Year;

            double luongCoBan = 5400000;
            int ngayCongQuyDinh = 26;
            double heSoLuongOT = 1.5;

            string maNVLoc = textBox19.Text.Trim();
            string maPBLoc = comboBox13.SelectedValue != null ? comboBox13.SelectedValue.ToString() : "";

            if (conn == null)
            {
                conn = new SqlConnection(@"Data Source=tuyenkieu; Initial Catalog=Payroll_TH_DB; Integrated Security=True");
            }

            try
            {
                if (conn.State == ConnectionState.Closed) conn.Open();

                // 1. Lấy dữ liệu chấm công đã gộp
                string sqlLayDuLieu = @"SELECT cc.MaNV, nv.HeSoLuong, cv.HeSoPhuCap, SUM(cc.SoCongThucTe) AS SoCongThucTe, SUM(cc.SoGioOT) AS SoGioOT
                                FROM ChamCong cc
                                INNER JOIN NhanVien nv ON cc.MaNV = nv.MaNV
                                LEFT JOIN ChucVu cv ON nv.MaCV = cv.MaCV
                                WHERE cc.Thang = @Thang AND cc.Nam = @Nam";

                if (!string.IsNullOrEmpty(maNVLoc)) sqlLayDuLieu += " AND cc.MaNV = @MaNVLoc";
                if (!string.IsNullOrEmpty(maPBLoc) && maPBLoc != "ALL" && maPBLoc != "Tất cả") sqlLayDuLieu += " AND nv.MaPB = @MaPBLoc";
                sqlLayDuLieu += " GROUP BY cc.MaNV, nv.HeSoLuong, cv.HeSoPhuCap";

                DataTable dtDuLieu = new DataTable();
                using (SqlCommand cmdLay = new SqlCommand(sqlLayDuLieu, conn))
                {
                    cmdLay.Parameters.AddWithValue("@Thang", thang);
                    cmdLay.Parameters.AddWithValue("@Nam", nam);
                    if (!string.IsNullOrEmpty(maNVLoc)) cmdLay.Parameters.AddWithValue("@MaNVLoc", maNVLoc);
                    if (!string.IsNullOrEmpty(maPBLoc) && maPBLoc != "ALL" && maPBLoc != "Tất cả") cmdLay.Parameters.AddWithValue("@MaPBLoc", maPBLoc);

                    SqlDataAdapter da = new SqlDataAdapter(cmdLay);
                    da.Fill(dtDuLieu);
                }

                if (dtDuLieu.Rows.Count == 0)
                {
                    MessageBox.Show("Không có dữ liệu chấm công để tính lương!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 2. Duyệt và tính toán
                foreach (DataRow row in dtDuLieu.Rows)
                {
                    string maNV = row["MaNV"].ToString();
                    double heSoLuong = row["HeSoLuong"] != DBNull.Value ? Convert.ToDouble(row["HeSoLuong"]) : 1.0;
                    double heSoPhuCapCV = row["HeSoPhuCap"] != DBNull.Value ? Convert.ToDouble(row["HeSoPhuCap"]) : 0.0;
                    double soCongThucTe = row["SoCongThucTe"] != DBNull.Value ? Convert.ToDouble(row["SoCongThucTe"]) : 0.0;
                    double soGioOT = row["SoGioOT"] != DBNull.Value ? Convert.ToDouble(row["SoGioOT"]) : 0.0;

                    double luongHanhChinh = (luongCoBan * heSoLuong) / ngayCongQuyDinh * soCongThucTe;
                    double luongMotGio = (luongCoBan * heSoLuong) / (ngayCongQuyDinh * 8);
                    double tienOT = soGioOT * luongMotGio * heSoLuongOT;

                    double phuCapChucVu = (soCongThucTe > 15) ? (heSoPhuCapCV * 1000000) : 0;
                    // ... (Giữ nguyên logic tính các khoản phụ cấp khác nếu có)

                    double thucLinh = luongHanhChinh + tienOT + phuCapChucVu; // Tạm tính

                    // 3. Xóa cũ và Thêm mới vào BangLuong
                    string sqlDelete = "DELETE FROM BangLuong WHERE Thang = @Thang AND Nam = @Nam AND MaNV = @MaNV";
                    SqlCommand cmdDel = new SqlCommand(sqlDelete, conn);
                    cmdDel.Parameters.AddWithValue("@Thang", thang);
                    cmdDel.Parameters.AddWithValue("@Nam", nam);
                    cmdDel.Parameters.AddWithValue("@MaNV", maNV);
                    cmdDel.ExecuteNonQuery();

                    string sqlInsert = @"INSERT INTO BangLuong (Thang, Nam, MaNV, LuongHanhChinh, TienOT, PhuCapChucVu, ThucLinh, NgayChot, TongCong, TongOT) 
                                 VALUES (@Thang, @Nam, @MaNV, @LHC, @OT, @PCCV, @TL, @Ngay, @TC, @TOT)";

                    using (SqlCommand cmdIns = new SqlCommand(sqlInsert, conn))
                    {
                        cmdIns.Parameters.AddWithValue("@Thang", thang);
                        cmdIns.Parameters.AddWithValue("@Nam", nam);
                        cmdIns.Parameters.AddWithValue("@MaNV", maNV);
                        cmdIns.Parameters.AddWithValue("@LHC", Math.Round(luongHanhChinh, 0));
                        cmdIns.Parameters.AddWithValue("@OT", Math.Round(tienOT, 0));
                        cmdIns.Parameters.AddWithValue("@PCCV", Math.Round(phuCapChucVu, 0));
                        cmdIns.Parameters.AddWithValue("@TL", Math.Round(thucLinh, 0));
                        cmdIns.Parameters.AddWithValue("@Ngay", DateTime.Now);
                        cmdIns.Parameters.AddWithValue("@TC", soCongThucTe); // Hiện Tổng Công
                        cmdIns.Parameters.AddWithValue("@TOT", soGioOT);     // Hiện Tổng OT
                        cmdIns.ExecuteNonQuery();
                    }
                }

                MessageBox.Show("Đã tính lương và cập nhật bảng lương thành công!");
                LoadGridBangLuong(thang, nam); // Gọi hàm nạp lại lưới
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
            finally { if (conn.State == ConnectionState.Open) conn.Close(); }
        }



        private void LoadGridBangLuong(int thang, int nam)
        {
            string quyen = this.quyenNguoiDung.Trim().ToLower();
            string query = "";

            // 2. THIẾT LẬP CÂU LỆNH SQL (Sử dụng JOIN để lấy thêm Họ Tên và Phòng Ban)
            if (quyen == "user")
            {
                query = @"SELECT bl.*, nv.HoTen, pb.TenPB 
              FROM BangLuong bl
              LEFT JOIN NhanVien nv ON bl.MaNV = nv.MaNV
              LEFT JOIN PhongBan pb ON nv.MaPB = pb.MaPB
              WHERE bl.Thang = @thang AND bl.Nam = @nam AND bl.MaNV = @maNV";
            }
            else
            {
                query = @"SELECT bl.*, nv.HoTen, pb.TenPB 
              FROM BangLuong bl
              LEFT JOIN NhanVien nv ON bl.MaNV = nv.MaNV
              LEFT JOIN PhongBan pb ON nv.MaPB = pb.MaPB
              WHERE bl.Thang = @thang AND bl.Nam = @nam";
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@thang", thang);
                        cmd.Parameters.AddWithValue("@nam", nam);

                        if (quyen == "user")
                        {
                            cmd.Parameters.AddWithValue("@maNV", this.maNVHienTai);
                        }

                        SqlDataAdapter da = new SqlDataAdapter(cmd);
                        DataTable dt = new DataTable();
                        da.Fill(dt);

                        // GÁN DỮ LIỆU VÀO GRID
                        dataGridView8.DataSource = dt;

                        // 3. ĐẶT TIÊU ĐỀ CỘT (Sau khi có dữ liệu)
                        if (dataGridView8.Columns["MaBL"] != null) dataGridView8.Columns["MaBL"].HeaderText = "Mã Lương";
                        if (dataGridView8.Columns["Thang"] != null) dataGridView8.Columns["Thang"].HeaderText = "Tháng";
                        if (dataGridView8.Columns["Nam"] != null) dataGridView8.Columns["Nam"].HeaderText = "Năm";
                        if (dataGridView8.Columns["MaNV"] != null) dataGridView8.Columns["MaNV"].HeaderText = "Mã Nhân Viên";

                        // --- THÊM TIÊU ĐỀ CHO 2 CỘT MỚI ---
                        if (dataGridView8.Columns["HoTen"] != null) dataGridView8.Columns["HoTen"].HeaderText = "Họ Tên";
                        if (dataGridView8.Columns["TenPB"] != null) dataGridView8.Columns["TenPB"].HeaderText = "Phòng Ban";

                        if (dataGridView8.Columns["LuongHanhChinh"] != null) dataGridView8.Columns["LuongHanhChinh"].HeaderText = "Lương Hành Chính";
                        if (dataGridView8.Columns["TienOT"] != null) dataGridView8.Columns["TienOT"].HeaderText = "Tiền Tăng Ca";
                        if (dataGridView8.Columns["PhuCapChucVu"] != null) dataGridView8.Columns["PhuCapChucVu"].HeaderText = "Phụ Cấp Chức Vụ";
                        if (dataGridView8.Columns["TongPhuCapNgoai"] != null) dataGridView8.Columns["TongPhuCapNgoai"].HeaderText = "Tổng Phụ Cấp Ngoài";
                        if (dataGridView8.Columns["TongKhauTru"] != null) dataGridView8.Columns["TongKhauTru"].HeaderText = "Tổng Khấu Trừ";
                        if (dataGridView8.Columns["NgayChot"] != null) dataGridView8.Columns["NgayChot"].HeaderText = "Ngày Chốt";
                        if (dataGridView8.Columns["ThucLinh"] != null) dataGridView8.Columns["ThucLinh"].HeaderText = "Thực Lĩnh";
                        if (dataGridView8.Columns["TongCong"] != null) dataGridView8.Columns["TongCong"].HeaderText = "Tổng Công";
                        if (dataGridView8.Columns["TongOT"] != null) dataGridView8.Columns["TongOT"].HeaderText = "Tổng OT";

                        // --- SẮP XẾP LẠI THỨ TỰ CỘT (Đẩy Họ Tên và Phòng ban lên cạnh Mã NV) ---
                        if (dataGridView8.Columns["MaNV"] != null) dataGridView8.Columns["MaNV"].DisplayIndex = 3;
                        if (dataGridView8.Columns["HoTen"] != null) dataGridView8.Columns["HoTen"].DisplayIndex = 4;
                        if (dataGridView8.Columns["TenPB"] != null) dataGridView8.Columns["TenPB"].DisplayIndex = 5;

                        // 4. ĐỊNH DẠNG CỘT TIỀN TỆ
                        string[] danhSachCotTien = { "LuongHanhChinh", "TienOT", "PhuCapChucVu", "TongPhuCapNgoai", "TongKhauTru", "ThucLinh" };
                        foreach (string tenCot in danhSachCotTien)
                        {
                            if (dataGridView8.Columns[tenCot] != null)
                            {
                                dataGridView8.Columns[tenCot].DefaultCellStyle.Format = "N0";
                                dataGridView8.Columns[tenCot].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi hiển thị bảng lương: " + ex.Message);
            }
        }

        private void button20_Click(object sender, EventArgs e)
        {
            // 1. Kiểm tra nếu lưới hiển thị đang trống không có dữ liệu
            if (dgvQLCong.Rows.Count == 0 || dgvQLCong.DataSource == null)
            {
                MessageBox.Show("Không có dữ liệu nhân viên nào trên lưới để tính công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int soDongThanhCong = 0;

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    // 2. Duyệt qua từng dòng dữ liệu đang hiển thị trên DataGridView dgvQLCong
                    foreach (DataGridViewRow row in dgvQLCong.Rows)
                    {
                        // Bỏ qua dòng trống cuối cùng của lưới (nếu có) hoặc dòng có dữ liệu lỗi
                        if (row.IsNewRow || row.Cells["Mã CC"].Value == null || row.Cells["Mã CC"].Value == DBNull.Value)
                            continue;

                        // 3. Lấy Mã CC và Số giờ làm dựa theo đúng Tên Cột hiển thị của bạn
                        int maCC = Convert.ToInt32(row.Cells["Mã CC"].Value);

                        double gioLam = 0;
                        if (row.Cells["Số giờ làm"].Value != null && row.Cells["Số giờ làm"].Value != DBNull.Value)
                        {
                            gioLam = Convert.ToDouble(row.Cells["Số giờ làm"].Value);
                        }

                        // 4. ÁP DỤNG CÔNG THỨC TÍNH TOÁN
                        // Tính giờ OT: Giờ làm - 8 (Nếu lớn hơn 8 thì lấy phần dư, ngược lại bằng 0)
                        double gioOT = gioLam > 9 ? (gioLam - 9) : 0;

                        // Quy đổi Số công thực tế theo chuẩn doanh nghiệp
                        double soCong = 0;
                        if (gioLam >= 9)
                        {
                            soCong = 1.0; // Làm đủ hoặc trên 8 tiếng tính 1 công
                        }
                        else if (gioLam >= 4)
                        {
                            soCong = 0.5; // Làm từ 4 tiếng đến dưới 8 tiếng tính nửa công (0.5)
                        }
                        else
                        {
                            soCong = 0.0; // Làm dưới 4 tiếng không tính công
                        }

                        // 5. CẬP NHẬT KẾT QUẢ VÀO DATABASE (Cột gốc: SoCongThucTe và SoGioOT)
                        string queryUpdate = @"UPDATE ChamCong 
                                      SET SoCongThucTe = @SoCong, SoGioOT = @GioOT 
                                      WHERE MaCC = @MaCC";

                        using (SqlCommand cmd = new SqlCommand(queryUpdate, conn))
                        {
                            cmd.Parameters.AddWithValue("@SoCong", soCong);
                            cmd.Parameters.AddWithValue("@GioOT", gioOT);
                            cmd.Parameters.AddWithValue("@MaCC", maCC);

                            cmd.ExecuteNonQuery();
                            soDongThanhCong++;
                        }
                    }
                }

                // 6. Thông báo và tự động gọi hàm tìm kiếm để tải lại lưới, giữ nguyên các bộ lọc Ngày/Tháng/Năm đang chọn
                MessageBox.Show($"Đã tính công và tính giờ OT thành công cho {soDongThanhCong} dòng dữ liệu!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);

                // Gọi lại hàm này để lưới dgvQLCong lập tức hiển thị dữ liệu mới tính xong
                ThucHienTimKiem();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Gặp lỗi khi đang tính toán công: " + ex.Message, "Lỗi hệ thống", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button30_Click(object sender, EventArgs e)
        {
            if (dataGridView8.Rows.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu trên lưới để xuất!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Word Document (*.docx)|*.docx";
            sfd.FileName = "BaoCao_TinhLuong_" + DateTime.Now.ToString("yyyyMMdd") + ".docx";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    using (DocX document = DocX.Create(sfd.FileName))
                    {
                        // 1. CHÈN PHẦN QUỐC NGỮ (Căn giữa hoặc đặt bên phải tùy ý)
                        document.InsertParagraph("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
                            .FontSize(12).Bold().Alignment = Alignment.center;
                        document.InsertParagraph("Độc lập - Tự do - Hạnh phúc")
      .FontSize(12).Bold().Alignment = Alignment.center;

                        // Khoảng cách sau phần Quốc ngữ
                        document.InsertParagraph("\n");

                        // 2. Tên Công ty
                        document.InsertParagraph("CÔNG TY CỔ PHẦN ĐẦU TƯ T&H VIỆT NAM")
                            .FontSize(12).Bold().Alignment = Alignment.center;
                        document.InsertParagraph("Địa chỉ: Số 12, Đường Nguyễn Chí Thanh, Ba Đình, Hà Nội")
                            .FontSize(10).Alignment = Alignment.center;
                        document.InsertParagraph("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━").Alignment = Alignment.center;

                        // 3. Tiêu đề báo cáo
                        document.InsertParagraph("\nBẢNG CHI TIẾT CHẤM CÔNG")
                            .FontSize(16).Bold().Alignment = Alignment.center;
                        document.InsertParagraph($"Ngày xuất báo cáo: {DateTime.Now:dd/MM/yyyy HH:mm}\n")
                            .FontSize(11).Italic().Alignment = Alignment.center;

                        // 4. Tạo bảng dữ liệu
                        int rowCount = dataGridView8.Rows.Count;
                        int colCount = dataGridView8.Columns.Count;

                        Table table = document.AddTable(rowCount + 1, colCount);
                        table.Design = TableDesign.TableGrid;
                        table.Alignment = Alignment.center;

                        // Điền tiêu đề cột
                        for (int i = 0; i < colCount; i++)
                        {
                            table.Rows[0].Cells[i].Paragraphs[0].Append(dataGridView8.Columns[i].HeaderText)
                                .Bold().Alignment = Alignment.center;
                        }

                        // Điền dữ liệu từ Grid
                        for (int r = 0; r < rowCount; r++)
                        {
                            if (dataGridView8.Rows[r].IsNewRow) continue;
                            for (int c = 0; c < colCount; c++)
                            {
                                object val = dataGridView8.Rows[r].Cells[c].Value;
                                table.Rows[r + 1].Cells[c].Paragraphs[0].Append(val?.ToString() ?? "")
                                    .Alignment = Alignment.center;
                            }
                        }
                        document.InsertTable(table);

                        // 5. Chữ ký
                        document.InsertParagraph("\n\n").Append("Người lập biểu             Giám đốc phê duyệt")
                            .Bold().Alignment = Alignment.center;

                        document.Save();
                        MessageBox.Show("Xuất báo cáo thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi: " + ex.Message);
                }
            }
        }

        private void label54_Click(object sender, EventArgs e)
        {

        }
        private void LoadDuLieuBienDong()
        {
            try
            {
                string quyen = this.quyenNguoiDung != null ? this.quyenNguoiDung.Trim() : "";
                string sql = "";

                // 1. Phân luồng câu lệnh SQL
                if (quyen == "User")
                {
                    sql = @"SELECT b.ID, b.MaNV, nv.HoTen, b.NgayHieuLuc, b.NoiDung, b.HeSoCu, b.HeSoMoi
                    FROM BienDongLuong b
                    INNER JOIN NhanVien nv ON b.MaNV = nv.MaNV
                    WHERE b.MaNV = @maNV
                    ORDER BY b.NgayHieuLuc DESC";
                }
                else // Admin hoặc Hr
                {
                    sql = @"SELECT b.ID, b.MaNV, nv.HoTen, b.NgayHieuLuc, b.NoiDung, b.HeSoCu, b.HeSoMoi
                    FROM BienDongLuong b
                    INNER JOIN NhanVien nv ON b.MaNV = nv.MaNV
                    ORDER BY b.NgayHieuLuc DESC";
                }

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        if (quyen == "User")
                        {
                            cmd.Parameters.AddWithValue("@maNV", this.maNVHienTai);
                        }

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);

                            // Gán vào dataGridView5 (theo hình bạn chụp)
                            dataGridView5.DataSource = dt;
                            dataGridView5.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

                            // Đổi tên cột
                            if (dataGridView5.Columns["MaNV"] != null) dataGridView5.Columns["MaNV"].HeaderText = "Mã NV";
                            if (dataGridView5.Columns["HoTen"] != null) dataGridView5.Columns["HoTen"].HeaderText = "Họ Tên";
                            if (dataGridView5.Columns["NgayHieuLuc"] != null) dataGridView5.Columns["NgayHieuLuc"].HeaderText = "Ngày Hiệu Lực";
                            if (dataGridView5.Columns["NoiDung"] != null) dataGridView5.Columns["NoiDung"].HeaderText = "Nội Dung (Lý do)";

                            // Định dạng số thập phân cho hệ số (Hiển thị 2 chữ số sau dấu phẩy)
                            if (dataGridView5.Columns["HeSoCu"] != null)
                            {
                                dataGridView5.Columns["HeSoCu"].HeaderText = "Hệ Số Cũ";
                                dataGridView5.Columns["HeSoCu"].DefaultCellStyle.Format = "N2";
                            }
                            if (dataGridView5.Columns["HeSoMoi"] != null)
                            {
                                dataGridView5.Columns["HeSoMoi"].HeaderText = "Hệ Số Mới";
                                dataGridView5.Columns["HeSoMoi"].DefaultCellStyle.Format = "N2";
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải dữ liệu biến động lương: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button21_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(comboBox10.Text) || string.IsNullOrEmpty(textBox14.Text))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ Mã nhân viên và Hệ số điều chỉnh!", "Thông báo");
                return;
            }

            string maNV = textBox10.Text.Trim();
            string loaiDieuChinh = comboBox11.SelectedItem.ToString(); // "Tăng" hoặc "Giảm"
            decimal heSoThayDoi = Convert.ToDecimal(textBox14.Text);
            DateTime ngayHieuLuc = dateTimePicker6.Value;
            string lyDo = textBox15.Text.Trim();

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlTransaction transaction = conn.BeginTransaction();

                try
                {
                    // BƯỚC 1: Lấy hệ số hiện tại an toàn (Nếu nv.HeSoLuong NULL thì lấy td.HeSo gốc)
                    decimal heSoCu = 0;
                    string sqlGetHeSo = @"
                SELECT ISNULL(nv.HeSoLuong, td.HeSo) 
                FROM NhanVien nv
                LEFT JOIN TrinhDo td ON nv.MaTD = td.MaTD
                WHERE nv.MaNV = @MaNV";

                    using (SqlCommand cmdGet = new SqlCommand(sqlGetHeSo, conn, transaction))
                    {
                        cmdGet.Parameters.AddWithValue("@MaNV", maNV);
                        object result = cmdGet.ExecuteScalar();

                        if (result == null)
                        {
                            MessageBox.Show("Không tìm thấy mã nhân viên này trong hệ thống!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            transaction.Rollback();
                            return;
                        }
                        heSoCu = Convert.ToDecimal(result);
                    }

                    // BƯỚC 2: Tính toán hệ số mới dựa trên Loại (Tăng/Giảm)
                    decimal heSoMoi = 0;
                    if (loaiDieuChinh == "Tăng")
                    {
                        heSoMoi = heSoCu + heSoThayDoi;
                    }
                    else // Giảm
                    {
                        heSoMoi = heSoCu - heSoThayDoi;
                        if (heSoMoi < 0) heSoMoi = 0; // Đảm bảo không bị âm hệ số
                    }

                    // BƯỚC 3: Cập nhật hệ số mới vào bảng NhanVien
                    string sqlUpdateNV = "UPDATE NhanVien SET HeSoLuong = @HeSoMoi WHERE MaNV = @MaNV";
                    using (SqlCommand cmdUpdate = new SqlCommand(sqlUpdateNV, conn, transaction))
                    {
                        cmdUpdate.Parameters.AddWithValue("@HeSoMoi", heSoMoi);
                        cmdUpdate.Parameters.AddWithValue("@MaNV", maNV);
                        cmdUpdate.ExecuteNonQuery();
                    }

                    // BƯỚC 4: Lưu lịch sử vào bảng BienDongLuong
                    string sqlInsertBD = @"
                INSERT INTO BienDongLuong (MaNV, NgayHieuLuc, NoiDung, HeSoCu, HeSoMoi) 
                VALUES (@MaNV, @NgayHieuLuc, @NoiDung, @HeSoCu, @HeSoMoi)";

                    using (SqlCommand cmdInsert = new SqlCommand(sqlInsertBD, conn, transaction))
                    {
                        cmdInsert.Parameters.AddWithValue("@MaNV", maNV);
                        cmdInsert.Parameters.AddWithValue("@NgayHieuLuc", ngayHieuLuc);
                        cmdInsert.Parameters.AddWithValue("@NoiDung", string.IsNullOrEmpty(lyDo) ? loaiDieuChinh + " hệ số: " + heSoThayDoi : lyDo);
                        cmdInsert.Parameters.AddWithValue("@HeSoCu", heSoCu);
                        cmdInsert.Parameters.AddWithValue("@HeSoMoi", heSoMoi);
                        cmdInsert.ExecuteNonQuery();
                    }

                    // Xác nhận hoàn tất lưu vào Database
                    transaction.Commit();
                    MessageBox.Show($"Điều chỉnh lương thành công!\nHệ số cũ: {heSoCu:N2} -> Hệ số mới: {heSoMoi:N2}", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    // BƯỚC 5: LÀM MỚI DỮ LIỆU TRÊN CẢ 2 TAB
                    LoadDuLieuBienDong();   // Hàm load lại bảng lịch sử biến động lương hiện tại
                    LoadDanhSachNhanVien(); // Tải lại bảng nhân viên để cập nhật ngay lập tức hệ số mới sang tab bên kia

                }
                catch (Exception ex)
                {
                    transaction.Rollback(); // Hoàn tác nếu có bất kỳ lỗi nào xảy ra
                    MessageBox.Show("Thao tác thất bại. Lỗi: " + ex.Message, "Lỗi kết nối", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void button22_Click(object sender, EventArgs e)
        {
            if (dataGridView5.CurrentRow == null || dataGridView5.CurrentRow.Cells["ID"].Value == null)
            {
                MessageBox.Show("Vui lòng chọn một dòng lịch sử biến động lương ở bảng bên dưới trước khi sửa!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 2. Kiểm tra dữ liệu đầu vào rỗng giống như nút Áp Dụng
            if (string.IsNullOrEmpty(comboBox10.Text) || string.IsNullOrEmpty(textBox14.Text))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ Mã nhân viên và Hệ số điều chỉnh!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Lấy thông tin từ các điều khiển đầu vào
            int idBienDong = Convert.ToInt32(dataGridView5.CurrentRow.Cells["ID"].Value); // Lấy mã ID tự tăng của dòng đang sửa
            string maNV = comboBox10.Text.Trim();
            string loaiDieuChinh = comboBox11.SelectedItem?.ToString() ?? "Tăng";
            decimal heSoThayDoi = Convert.ToDecimal(textBox14.Text);
            DateTime ngayHieuLuc = dateTimePicker6.Value;
            string lyDo = textBox15.Text.Trim();

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlTransaction transaction = conn.BeginTransaction();

                try
                {
                    // BƯỚC 1: Lấy lại Hệ số cũ gốc của chính bản ghi biến động này từ Database
                    decimal heSoCu = 0;
                    string sqlGetHeSoCu = "SELECT HeSoCu FROM BienDongLuong WHERE ID = @ID";
                    using (SqlCommand cmdGet = new SqlCommand(sqlGetHeSoCu, conn, transaction))
                    {
                        cmdGet.Parameters.AddWithValue("@ID", idBienDong);
                        object res = cmdGet.ExecuteScalar();
                        if (res != null) heSoCu = Convert.ToDecimal(res);
                    }

                    // BƯỚC 2: Tính toán lại Hệ số mới dựa trên thông tin vừa sửa đổi
                    decimal heSoMoi = 0;
                    if (loaiDieuChinh == "Tăng")
                    {
                        heSoMoi = heSoCu + heSoThayDoi;
                    }
                    else // Giảm
                    {
                        heSoMoi = heSoCu - heSoThayDoi;
                        if (heSoMoi < 0) heSoMoi = 0; // Tránh hệ số âm
                    }

                    // BƯỚC 3: Cập nhật lại thông tin chỉnh sửa vào bảng lịch sử BienDongLuong
                    string sqlUpdateBD = @"
                UPDATE BienDongLuong 
                SET NgayHieuLuc = @NgayHieuLuc, 
                    NoiDung = @NoiDung, 
                    HeSoMoi = @HeSoMoi
                WHERE ID = @ID";

                    using (SqlCommand cmdUpdateBD = new SqlCommand(sqlUpdateBD, conn, transaction))
                    {
                        cmdUpdateBD.Parameters.AddWithValue("@NgayHieuLuc", ngayHieuLuc);
                        cmdUpdateBD.Parameters.AddWithValue("@NoiDung", string.IsNullOrEmpty(lyDo) ? loaiDieuChinh + " hệ số: " + heSoThayDoi : lyDo);
                        cmdUpdateBD.Parameters.AddWithValue("@HeSoMoi", heSoMoi);
                        cmdUpdateBD.Parameters.AddWithValue("@ID", idBienDong);
                        cmdUpdateBD.ExecuteNonQuery();
                    }

                    // BƯỚC 4: Đồng bộ cập nhật lại hệ số mới nhất này vào bảng NhanVien
                    string sqlUpdateNV = "UPDATE NhanVien SET HeSoLuong = @HeSoMoi WHERE MaNV = @MaNV";
                    using (SqlCommand cmdUpdateNV = new SqlCommand(sqlUpdateNV, conn, transaction))
                    {
                        cmdUpdateNV.Parameters.AddWithValue("@HeSoMoi", heSoMoi);
                        cmdUpdateNV.Parameters.AddWithValue("@MaNV", maNV);
                        cmdUpdateNV.ExecuteNonQuery();
                    }

                    // Hoàn tất lưu dữ liệu an toàn
                    transaction.Commit();
                    MessageBox.Show("Cập nhật thông tin điều chỉnh lương thành công!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    // BƯỚC 5: Tải lại giao diện cả 2 tab
                    LoadDuLieuBienDong();
                    LoadDanhSachNhanVien();
                }
                catch (Exception ex)
                {
                    transaction.Rollback();
                    MessageBox.Show("Sửa đổi thất bại! Lỗi: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void dataGridView5_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dataGridView5.Rows[e.RowIndex];

                // 1. Đổ Mã NV, Ngày và Lý do lên Form
                comboBox10.Text = row.Cells["MaNV"].Value?.ToString() ?? "";
                if (row.Cells["NgayHieuLuc"].Value != DBNull.Value && row.Cells["NgayHieuLuc"].Value != null)
                {
                    dateTimePicker6.Value = Convert.ToDateTime(row.Cells["NgayHieuLuc"].Value);
                }
                textBox15.Text = row.Cells["NoiDung"].Value?.ToString() ?? "";

                // 2. Tự động tính ngược toán hệ số thay đổi và loại (Tăng/Giảm) để điền vào Form
                if (row.Cells["HeSoCu"].Value != DBNull.Value && row.Cells["HeSoMoi"].Value != DBNull.Value)
                {
                    decimal cu = Convert.ToDecimal(row.Cells["HeSoCu"].Value);
                    decimal moi = Convert.ToDecimal(row.Cells["HeSoMoi"].Value);

                    if (moi >= cu)
                    {
                        comboBox11.SelectedItem = "Tăng";
                        textBox14.Text = (moi - cu).ToString("0.00"); // Lấy độ lệch tăng
                    }
                    else
                    {
                        comboBox11.SelectedItem = "Giảm";
                        textBox14.Text = (cu - moi).ToString("0.00"); // Lấy độ lệch giảm
                    }
                }
            }
        }

        private void button23_Click(object sender, EventArgs e)
        {
            // Xóa trắng dữ liệu trên các ô nhập liệu
            comboBox10.Text = "";
            comboBox10.SelectedIndex = -1;

            if (comboBox11.Items.Count > 0)
                comboBox11.SelectedIndex = 0; // Mặc định chọn dòng đầu (ví dụ: "Tăng")

            textBox14.Text = ""; // Hệ số trống
            textBox15.Text = ""; // Lý do trống
            dateTimePicker6.Value = DateTime.Now; // Đưa ngày về hiện tại

            // Tải lại dữ liệu ở cả 2 tab để cập nhật trạng thái mới nhất
            LoadDuLieuBienDong();   // Tải lại bảng lịch sử biến động lương
            LoadDanhSachNhanVien(); // Tải lại bảng quản lý nhân sự

            MessageBox.Show("Đã làm mới các ô nhập liệu và tải lại danh sách!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void tabQuanLy_DrawItem(object sender, DrawItemEventArgs e)
        {
            Rectangle tabRect = tabQuanLy.GetTabRect(e.Index);

            // QUAN TRỌNG: Thu hẹp chiều rộng hình chữ nhật lại để tạo "khe hở" giữa các tab
            // Trừ đi 6 pixel ở chiều rộng sẽ tạo ra khoảng cách 6px trống giữa các tab
            Rectangle paddedRect = new Rectangle(tabRect.X + 3, tabRect.Y, tabRect.Width - 6, tabRect.Height);

            // Khai báo bút vẽ màu chữ và màu nền
            Brush textBrush = new SolidBrush(Color.Black);
            Brush bgBrush;

            // Kiểm tra xem Tab này có đang được chọn (Active) hay không để tô màu riêng
            if (tabQuanLy.SelectedIndex == e.Index)
            {
                bgBrush = new SolidBrush(Color.FromArgb(192, 255, 192)); // Màu xanh lá nhạt tươi sáng giống nút của bạn
                textBrush = new SolidBrush(Color.DarkGreen);             // Chữ màu xanh đậm
            }
            else
            {
                bgBrush = new SolidBrush(Color.Gainsboro);               // Màu xám nhạt cho các tab chưa chọn
                textBrush = new SolidBrush(Color.DimGray);               // Chữ màu xám
            }

            // Tiến hành vẽ nền cho Tab (theo kích thước đã thu nhỏ để lộ khoảng trống)
            e.Graphics.FillRectangle(bgBrush, paddedRect);

            // Vẽ viền mờ bao quanh tab cho đẹp (Tùy chọn)
            using (Pen pen = new Pen(Color.LightGray))
            {
                e.Graphics.DrawRectangle(pen, paddedRect);
            }

            // Cấu hình chữ luôn nằm căn giữa Tab
            StringFormat sf = new StringFormat();
            sf.Alignment = StringAlignment.Center;
            sf.LineAlignment = StringAlignment.Center;

            // Tiến hành vẽ chữ tiêu đề của TabPage lên
            string tabText = tabQuanLy.TabPages[e.Index].Text;
            e.Graphics.DrawString(tabText, tabQuanLy.Font, textBrush, paddedRect, sf);

            // Giải phóng bộ nhớ đầu vẽ
            bgBrush.Dispose();
            textBrush.Dispose();
        }
    }
}



#pragma warning restore CS0618