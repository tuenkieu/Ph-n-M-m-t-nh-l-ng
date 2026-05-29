#nullable disable // Tắt toàn bộ các cảnh báo bắt lỗi null rườm rà từ .NET


using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace Phần_Mềm
{
    public partial class Form1 : Form
    {
        // Chuỗi kết nối đồng bộ theo cơ sở dữ liệu thực tế trên máy bạn
        private string connectionString = @"Data Source=tuyenkieu;Initial Catalog=Payroll_TH_DB;Integrated Security=True;TrustServerCertificate=True";

        public Form1()
        {
            InitializeComponent();
        }

        // Căn giữa panel đăng nhập khi thay đổi kích thước cửa sổ
        private void Form1_Resize(object sender, EventArgs e)
        {
            if (panelLogin != null)
            {
                panelLogin.Left = (this.ClientSize.Width - panelLogin.Width) / 2;
                panelLogin.Top = (this.ClientSize.Height - panelLogin.Height) / 2;
            }
        }

        // SỰ KIỆN KHÍ BẤM NÚT ĐĂNG NHẬP
        private void button1_Click(object sender, EventArgs e)
        {
            string user = textBox1.Text.Trim(); // Ô nhập Tài khoản
            string pass = textBox2.Text.Trim(); // Ô nhập Mật khẩu

            if (string.IsNullOrEmpty(user) || string.IsNullOrEmpty(pass))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ tài khoản và mật khẩu!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    // 1. Kiểm tra thông tin tài khoản đăng nhập (Username và Password)
                    string sql = "SELECT Quyen, MaNV FROM TaiKhoan WHERE Username = @user AND Password = @pass";
                    using (SqlCommand cmd = new SqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@user", user);
                        cmd.Parameters.AddWithValue("@pass", pass);

                        using (SqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // ĐỌC GIÁ TRỊ DẠNG STRING: Giải quyết triệt để lỗi ép kiểu 'Admin' thành số int
                                string quyen = reader["Quyen"].ToString();
                                string maNV = reader["MaNV"].ToString();

                                reader.Close(); // Đóng reader cũ để chuẩn bị thực hiện truy vấn tiếp theo

                                // 2. TRUY VẤN LIÊN KẾT BẢNG: Lấy thông tin chi tiết nhân viên để hiển thị lời chào
                                string sqlNV = @"SELECT nv.HoTen, cv.TenCV, pb.TenPB 
                                                 FROM NhanVien nv
                                                 INNER JOIN ChucVu cv ON nv.MaCV = cv.MaCV
                                                 INNER JOIN PhongBan pb ON nv.MaPB = pb.MaPB
                                                 WHERE nv.MaNV = @maNV";

                                using (SqlCommand cmdNV = new SqlCommand(sqlNV, conn))
                                {
                                    cmdNV.Parameters.AddWithValue("@maNV", maNV);
                                    using (SqlDataReader readerNV = cmdNV.ExecuteReader())
                                    {
                                        string hoTen = "Không xác định";
                                        string chucVu = "Nhân viên";
                                        string phongBan = "Văn phòng";

                                        if (readerNV.Read())
                                        {
                                            hoTen = readerNV["HoTen"] != DBNull.Value ? readerNV["HoTen"].ToString() : "Không xác định";
                                            chucVu = readerNV["TenCV"] != DBNull.Value ? readerNV["TenCV"].ToString() : "Nhân viên";
                                            phongBan = readerNV["TenPB"] != DBNull.Value ? readerNV["TenPB"].ToString() : "Văn phòng";
                                        }
                                        readerNV.Close();

                                        MessageBox.Show($"Đăng nhập thành công!\nChào mừng {chucVu}: {hoTen}", "Chào mừng T&H", MessageBoxButtons.OK, MessageBoxIcon.Information);

                                        // 3. Ẩn form đăng nhập hiện tại và mở Form Quản Lý chính
                                        this.Hide();

                                        // Truyền toàn bộ thông tin đăng nhập sang Form quản lý để sử dụng
                                        frmQuanLy frm = new frmQuanLy(quyen, maNV, hoTen, chucVu, phongBan);
                                        frm.ShowDialog();

                                        this.Close(); // Giải phóng bộ nhớ sau khi tắt chương trình
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Tài khoản hoặc mật khẩu không chính xác!", "Lỗi đăng nhập", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối cơ sở dữ liệu: " + ex.Message, "Lỗi hệ thống", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // SỰ KIỆN CHECKBOX HIỂN THỊ / ẨN MẬT KHẨU
        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            // Nếu tích chọn thì hiện chữ, bỏ chọn thì chuyển sang ký tự ẩn (*)
            textBox2.PasswordChar = checkBox1.Checked ? '\0' : '*';
        }

        // SỰ KIỆN LINK QUÊN MẬT KHẨU
        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            string thongBao = "--- HỖ TRỢ HỆ THỐNG T&H ---\n\n" +
                              "Vì lý do bảo mật, bạn không thể tự khôi phục mật khẩu.\n" +
                              "Vui lòng thực hiện các bước sau:\n" +
                              "1. Liên hệ phòng IT (Quản trị hệ thống).\n" +
                              "2. Cung cấp Mã Nhân Viên để xác minh danh tính.\n" +
                              "3. Admin sẽ reset mật khẩu về mặc định cho bạn.\n\n" +
                              "Hotline nội bộ: 0985829418";

            MessageBox.Show(thongBao, "Thông báo Quên mật khẩu", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // Giữ lại các hàm trống cũ để tránh lỗi mất liên kết giao diện trên Designer
        private void label1_Click(object sender, EventArgs e) { }
        private void pictureBox1_Click(object sender, EventArgs e) { }
        private void Form1_Load(object sender, EventArgs e) { }
        private void label3_Resize(object sender, EventArgs e) { }
        private void pictureBox1_Click_1(object sender, EventArgs e) { }
        private void label5_Click(object sender, EventArgs e) { }
        private void label3_Click(object sender, EventArgs e) { }

    }
}