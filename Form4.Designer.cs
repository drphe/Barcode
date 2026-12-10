namespace QLKhamsuckhoe
{
    partial class doimk
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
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
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.btndoi = new System.Windows.Forms.Button();
            this.btnthooat = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.txttendangnhap = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.txtmkcu = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.txtmkmoi = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.txtnhaplai = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.SuspendLayout();
            // 
            // btndoi
            // 
            this.btndoi.Location = new System.Drawing.Point(194, 262);
            this.btndoi.Margin = new System.Windows.Forms.Padding(5);
            this.btndoi.Name = "btndoi";
            this.btndoi.Size = new System.Drawing.Size(124, 43);
            this.btndoi.TabIndex = 4;
            this.btndoi.Text = "Đổi Mật Khẩu";
            this.btndoi.UseVisualStyleBackColor = true;
            this.btndoi.Click += new System.EventHandler(this.btndoi_Click);
            // 
            // btnthooat
            // 
            this.btnthooat.Location = new System.Drawing.Point(412, 262);
            this.btnthooat.Margin = new System.Windows.Forms.Padding(5);
            this.btnthooat.Name = "btnthooat";
            this.btnthooat.Size = new System.Drawing.Size(124, 43);
            this.btnthooat.TabIndex = 5;
            this.btnthooat.Text = "Thoát";
            this.btnthooat.UseVisualStyleBackColor = true;
            this.btnthooat.Click += new System.EventHandler(this.button2_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(63, 86);
            this.label1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(121, 21);
            this.label1.TabIndex = 1;
            this.label1.Text = "Tên đăng nhập";
            // 
            // txttendangnhap
            // 
            this.txttendangnhap.Location = new System.Drawing.Point(194, 78);
            this.txttendangnhap.Margin = new System.Windows.Forms.Padding(5);
            this.txttendangnhap.Name = "txttendangnhap";
            this.txttendangnhap.Size = new System.Drawing.Size(342, 29);
            this.txttendangnhap.TabIndex = 0;
            this.txttendangnhap.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txttendangnhap_KeyDown);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(82, 125);
            this.label2.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(102, 21);
            this.label2.TabIndex = 1;
            this.label2.Text = "Mật khẩu cũ";
            // 
            // txtmkcu
            // 
            this.txtmkcu.Location = new System.Drawing.Point(194, 122);
            this.txtmkcu.Margin = new System.Windows.Forms.Padding(5);
            this.txtmkcu.Name = "txtmkcu";
            this.txtmkcu.Size = new System.Drawing.Size(342, 29);
            this.txtmkcu.TabIndex = 1;
            this.txtmkcu.UseSystemPasswordChar = true;
            this.txtmkcu.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtmkcu_KeyDown);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(72, 164);
            this.label3.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(112, 21);
            this.label3.TabIndex = 1;
            this.label3.Text = "Mật khẩu mới";
            // 
            // txtmkmoi
            // 
            this.txtmkmoi.Location = new System.Drawing.Point(194, 161);
            this.txtmkmoi.Margin = new System.Windows.Forms.Padding(5);
            this.txtmkmoi.Name = "txtmkmoi";
            this.txtmkmoi.Size = new System.Drawing.Size(342, 29);
            this.txtmkmoi.TabIndex = 2;
            this.txtmkmoi.UseSystemPasswordChar = true;
            this.txtmkmoi.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtmkmoi_KeyDown);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(14, 203);
            this.label4.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(176, 21);
            this.label4.TabIndex = 1;
            this.label4.Text = "Nhập lại mật khẩu mới";
            // 
            // txtnhaplai
            // 
            this.txtnhaplai.Location = new System.Drawing.Point(194, 200);
            this.txtnhaplai.Margin = new System.Windows.Forms.Padding(5);
            this.txtnhaplai.Name = "txtnhaplai";
            this.txtnhaplai.Size = new System.Drawing.Size(342, 29);
            this.txtnhaplai.TabIndex = 3;
            this.txtnhaplai.UseSystemPasswordChar = true;
            this.txtnhaplai.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtnhaplai_KeyDown);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Times New Roman", 26.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(167, 9);
            this.label5.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(386, 40);
            this.label5.TabIndex = 1;
            this.label5.Text = "Đổi mật khẩu đăng nhập";
            // 
            // doimk
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(10F, 21F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(627, 337);
            this.Controls.Add(this.txtnhaplai);
            this.Controls.Add(this.txtmkmoi);
            this.Controls.Add(this.txtmkcu);
            this.Controls.Add(this.txttendangnhap);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.btnthooat);
            this.Controls.Add(this.btndoi);
            this.Font = new System.Drawing.Font("Times New Roman", 14.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Margin = new System.Windows.Forms.Padding(5);
            this.Name = "doimk";
            this.Text = "Đổi mật khẩu";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button btndoi;
        private System.Windows.Forms.Button btnthooat;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox txttendangnhap;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtmkcu;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtmkmoi;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtnhaplai;
        private System.Windows.Forms.Label label5;
    }
}