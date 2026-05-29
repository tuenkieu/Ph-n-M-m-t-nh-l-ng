namespace Phần_Mềm
{
    partial class Form1
    {
        /// <summary>
        ///  Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        ///  Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        ///  Required method for Designer support - do not modify
        ///  the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            panelLogin = new Panel();
            button1 = new Button();
            linkLabel1 = new LinkLabel();
            checkBox1 = new CheckBox();
            label4 = new Label();
            label3 = new Label();
            textBox2 = new TextBox();
            textBox1 = new TextBox();
            label2 = new Label();
            label1 = new Label();
            pictureBox1 = new PictureBox();
            label5 = new Label();
            panelLogin.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBox1).BeginInit();
            SuspendLayout();
            // 
            // panelLogin
            // 
            panelLogin.Anchor = AnchorStyles.None;
            panelLogin.BackColor = Color.SeaShell;
            panelLogin.BorderStyle = BorderStyle.FixedSingle;
            panelLogin.Controls.Add(label5);
            panelLogin.Controls.Add(button1);
            panelLogin.Controls.Add(linkLabel1);
            panelLogin.Controls.Add(checkBox1);
            panelLogin.Controls.Add(label4);
            panelLogin.Controls.Add(label3);
            panelLogin.Controls.Add(textBox2);
            panelLogin.Controls.Add(textBox1);
            panelLogin.Controls.Add(label2);
            panelLogin.Controls.Add(label1);
            panelLogin.Controls.Add(pictureBox1);
            panelLogin.Location = new Point(284, 37);
            panelLogin.Name = "panelLogin";
            panelLogin.Size = new Size(791, 820);
            panelLogin.TabIndex = 1;
            // 
            // button1
            // 
            button1.BackColor = Color.BurlyWood;
            button1.Font = new Font("Times New Roman", 12F);
            button1.ForeColor = SystemColors.Highlight;
            button1.Location = new Point(251, 650);
            button1.Name = "button1";
            button1.Size = new Size(247, 54);
            button1.TabIndex = 9;
            button1.Text = "Đăng Nhập";
            button1.UseVisualStyleBackColor = false;
            button1.Click += button1_Click;
            // 
            // linkLabel1
            // 
            linkLabel1.AutoSize = true;
            linkLabel1.Font = new Font("Times New Roman", 12F);
            linkLabel1.Location = new Point(493, 548);
            linkLabel1.Name = "linkLabel1";
            linkLabel1.Size = new Size(125, 22);
            linkLabel1.TabIndex = 8;
            linkLabel1.TabStop = true;
            linkLabel1.Text = "Quên mật khẩu";
            linkLabel1.LinkClicked += linkLabel1_LinkClicked;
            // 
            // checkBox1
            // 
            checkBox1.AutoSize = true;
            checkBox1.Font = new Font("Times New Roman", 12F);
            checkBox1.ForeColor = SystemColors.Highlight;
            checkBox1.Location = new Point(129, 548);
            checkBox1.Name = "checkBox1";
            checkBox1.Size = new Size(169, 26);
            checkBox1.TabIndex = 7;
            checkBox1.Text = "Hiển thị mật khẩu";
            checkBox1.UseVisualStyleBackColor = true;
            checkBox1.CheckedChanged += checkBox1_CheckedChanged;
            // 
            // label4
            // 
            label4.AutoSize = true;
            label4.Location = new Point(29, 170);
            label4.Name = "label4";
            label4.Size = new Size(0, 20);
            label4.TabIndex = 6;
            // 
            // label3
            // 
            label3.AutoSize = true;
            label3.Font = new Font("Times New Roman", 16.2F, FontStyle.Regular, GraphicsUnit.Point, 0);
            label3.ForeColor = SystemColors.Highlight;
            label3.Location = new Point(157, 245);
            label3.Name = "label3";
            label3.Size = new Size(461, 33);
            label3.TabIndex = 5;
            label3.Text = "Công ty Cổ phần Đầu tư T&&H Việt Nam";
            label3.Click += label3_Click;
            label3.Resize += label3_Resize;
            // 
            // textBox2
            // 
            textBox2.Location = new Point(170, 463);
            textBox2.Name = "textBox2";
            textBox2.PasswordChar = '*';
            textBox2.Size = new Size(479, 27);
            textBox2.TabIndex = 4;
            // 
            // textBox1
            // 
            textBox1.Location = new Point(170, 365);
            textBox1.Name = "textBox1";
            textBox1.Size = new Size(479, 27);
            textBox1.TabIndex = 3;
            // 
            // label2
            // 
            label2.AutoSize = true;
            label2.Font = new Font("Times New Roman", 12F);
            label2.ForeColor = SystemColors.Highlight;
            label2.Location = new Point(71, 468);
            label2.Name = "label2";
            label2.Size = new Size(98, 22);
            label2.TabIndex = 2;
            label2.Text = "Mật Khẩu :";
            label2.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // label1
            // 
            label1.AutoSize = true;
            label1.Font = new Font("Times New Roman", 12F);
            label1.ForeColor = SystemColors.Highlight;
            label1.Location = new Point(71, 370);
            label1.Name = "label1";
            label1.Size = new Size(104, 22);
            label1.TabIndex = 1;
            label1.Text = "Tài Khoản :";
            label1.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // pictureBox1
            // 
            pictureBox1.Image = Properties.Resources.ChatGPT_Image_21_40_21_15_thg_5__2026;
            pictureBox1.Location = new Point(204, 3);
            pictureBox1.Name = "pictureBox1";
            pictureBox1.Size = new Size(405, 220);
            pictureBox1.SizeMode = PictureBoxSizeMode.Zoom;
            pictureBox1.TabIndex = 0;
            pictureBox1.TabStop = false;
            pictureBox1.Click += pictureBox1_Click_1;
            // 
            // label5
            // 
            label5.AutoSize = true;
            label5.Font = new Font("Times New Roman", 9F, FontStyle.Regular, GraphicsUnit.Point, 0);
            label5.ForeColor = SystemColors.Highlight;
            label5.Location = new Point(204, 287);
            label5.Name = "label5";
            label5.Size = new Size(359, 17);
            label5.TabIndex = 10;
            label5.Text = "Địa chỉ: Số 12, Đường Nguyễn Chí Thanh, Ba Đình, Hà Nội";
            label5.Click += label5_Click;
            // 
            // Form1
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            BackColor = Color.LightSteelBlue;
            ClientSize = new Size(1347, 854);
            Controls.Add(panelLogin);
            Name = "Form1";
            Text = "Form1";
            Load += Form1_Load;
            Resize += Form1_Resize;
            panelLogin.ResumeLayout(false);
            panelLogin.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBox1).EndInit();
            ResumeLayout(false);
        }

        #endregion
        private Panel panelLogin;
        private PictureBox pictureBox1;
        private Label label2;
        private Label label1;
        private TextBox textBox2;
        private TextBox textBox1;
        private Label label3;
        private Button button1;
        private LinkLabel linkLabel1;
        private CheckBox checkBox1;
        private Label label4;
        private Label label5;
    }
}
