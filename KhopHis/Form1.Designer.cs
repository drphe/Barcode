namespace WindowsFormsApplication1
{
    partial class Form1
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
            this.txtFilePath = new System.Windows.Forms.TextBox();
            this.txtStartRow = new System.Windows.Forms.TextBox();
            this.txtColKyTu = new System.Windows.Forms.TextBox();
            this.txtColSo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.btnstop = new System.Windows.Forms.Button();
            this.btnauto = new System.Windows.Forms.Button();
            this.checkBox1 = new System.Windows.Forms.CheckBox();
            this.lblStatus = new System.Windows.Forms.Label();
            this.btnKyTu = new System.Windows.Forms.Button();
            this.btnSo = new System.Windows.Forms.Button();
            this.label5 = new System.Windows.Forms.Label();
            this.btnBrowse = new System.Windows.Forms.Button();
            this.btnSetRow = new System.Windows.Forms.Button();
            this.dgvLoi = new System.Windows.Forms.DataGridView();
            this.btnXoaLoi = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvLoi)).BeginInit();
            this.SuspendLayout();
            // 
            // txtFilePath
            // 
            this.txtFilePath.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtFilePath.Location = new System.Drawing.Point(56, 47);
            this.txtFilePath.Margin = new System.Windows.Forms.Padding(4);
            this.txtFilePath.Multiline = true;
            this.txtFilePath.Name = "txtFilePath";
            this.txtFilePath.Size = new System.Drawing.Size(365, 29);
            this.txtFilePath.TabIndex = 0;
            // 
            // txtStartRow
            // 
            this.txtStartRow.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtStartRow.Location = new System.Drawing.Point(58, 84);
            this.txtStartRow.Margin = new System.Windows.Forms.Padding(4);
            this.txtStartRow.Name = "txtStartRow";
            this.txtStartRow.Size = new System.Drawing.Size(33, 26);
            this.txtStartRow.TabIndex = 1;
            // 
            // txtColKyTu
            // 
            this.txtColKyTu.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtColKyTu.Location = new System.Drawing.Point(187, 84);
            this.txtColKyTu.Margin = new System.Windows.Forms.Padding(4);
            this.txtColKyTu.Name = "txtColKyTu";
            this.txtColKyTu.Size = new System.Drawing.Size(33, 26);
            this.txtColKyTu.TabIndex = 2;
            // 
            // txtColSo
            // 
            this.txtColSo.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtColSo.Location = new System.Drawing.Point(289, 84);
            this.txtColSo.Margin = new System.Windows.Forms.Padding(4);
            this.txtColSo.Name = "txtColSo";
            this.txtColSo.Size = new System.Drawing.Size(33, 26);
            this.txtColSo.TabIndex = 3;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(12, 57);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(36, 19);
            this.label1.TabIndex = 4;
            this.label1.Text = "Path";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(13, 87);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(38, 19);
            this.label2.TabIndex = 5;
            this.label2.Text = "Row";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(97, 87);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(80, 19);
            this.label3.TabIndex = 6;
            this.label3.Text = "Cột CCCD";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(228, 87);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(52, 19);
            this.label4.TabIndex = 7;
            this.label4.Text = "Cột ID";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.btnstop);
            this.groupBox1.Controls.Add(this.btnauto);
            this.groupBox1.Controls.Add(this.checkBox1);
            this.groupBox1.Controls.Add(this.lblStatus);
            this.groupBox1.Controls.Add(this.btnKyTu);
            this.groupBox1.Controls.Add(this.btnSo);
            this.groupBox1.Location = new System.Drawing.Point(17, 133);
            this.groupBox1.Margin = new System.Windows.Forms.Padding(4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Padding = new System.Windows.Forms.Padding(4);
            this.groupBox1.Size = new System.Drawing.Size(404, 112);
            this.groupBox1.TabIndex = 8;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Thông tin";
            // 
            // btnstop
            // 
            this.btnstop.Location = new System.Drawing.Point(316, 69);
            this.btnstop.Name = "btnstop";
            this.btnstop.Size = new System.Drawing.Size(75, 33);
            this.btnstop.TabIndex = 16;
            this.btnstop.Text = "Stop";
            this.btnstop.UseVisualStyleBackColor = true;
            this.btnstop.Click += new System.EventHandler(this.btnstop_Click);
            // 
            // btnauto
            // 
            this.btnauto.Location = new System.Drawing.Point(320, 69);
            this.btnauto.Name = "btnauto";
            this.btnauto.Size = new System.Drawing.Size(75, 33);
            this.btnauto.TabIndex = 15;
            this.btnauto.Text = "Bắt đầu";
            this.btnauto.UseVisualStyleBackColor = true;
            this.btnauto.Click += new System.EventHandler(this.btnauto_Click);
            // 
            // checkBox1
            // 
            this.checkBox1.AutoSize = true;
            this.checkBox1.Location = new System.Drawing.Point(262, 11);
            this.checkBox1.Name = "checkBox1";
            this.checkBox1.Size = new System.Drawing.Size(114, 23);
            this.checkBox1.TabIndex = 14;
            this.checkBox1.Text = "Khớp tự động";
            this.checkBox1.UseVisualStyleBackColor = true;
            this.checkBox1.CheckedChanged += new System.EventHandler(this.checkBox1_CheckedChanged);
            // 
            // lblStatus
            // 
            this.lblStatus.AutoSize = true;
            this.lblStatus.BackColor = System.Drawing.Color.Gold;
            this.lblStatus.Font = new System.Drawing.Font("Times New Roman", 12.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblStatus.Location = new System.Drawing.Point(7, 32);
            this.lblStatus.Name = "lblStatus";
            this.lblStatus.Size = new System.Drawing.Size(141, 19);
            this.lblStatus.TabIndex = 13;
            this.lblStatus.Text = "Thông tin hiển thị";
            // 
            // btnKyTu
            // 
            this.btnKyTu.AutoSize = true;
            this.btnKyTu.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnKyTu.Location = new System.Drawing.Point(30, 71);
            this.btnKyTu.Margin = new System.Windows.Forms.Padding(4);
            this.btnKyTu.Name = "btnKyTu";
            this.btnKyTu.Size = new System.Drawing.Size(112, 33);
            this.btnKyTu.TabIndex = 12;
            this.btnKyTu.Text = "Tìm";
            this.btnKyTu.UseVisualStyleBackColor = true;
            this.btnKyTu.Click += new System.EventHandler(this.btnKyTu_Click_1);
            // 
            // btnSo
            // 
            this.btnSo.AutoSize = true;
            this.btnSo.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnSo.Location = new System.Drawing.Point(16, 69);
            this.btnSo.Margin = new System.Windows.Forms.Padding(4);
            this.btnSo.Name = "btnSo";
            this.btnSo.Size = new System.Drawing.Size(140, 33);
            this.btnSo.TabIndex = 11;
            this.btnSo.Text = "Khớp Barcode";
            this.btnSo.UseVisualStyleBackColor = true;
            this.btnSo.Click += new System.EventHandler(this.btnSo_Click_1);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Times New Roman", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.MidnightBlue;
            this.label5.Location = new System.Drawing.Point(13, 9);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(372, 22);
            this.label5.TabIndex = 9;
            this.label5.Text = "PHẦN MỀM KHỚP ID KHÁM SỨC KHOẺ";
            // 
            // btnBrowse
            // 
            this.btnBrowse.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnBrowse.Location = new System.Drawing.Point(354, 49);
            this.btnBrowse.Margin = new System.Windows.Forms.Padding(4);
            this.btnBrowse.Name = "btnBrowse";
            this.btnBrowse.Size = new System.Drawing.Size(65, 26);
            this.btnBrowse.TabIndex = 10;
            this.btnBrowse.Text = "Chọn";
            this.btnBrowse.UseVisualStyleBackColor = true;
            this.btnBrowse.Click += new System.EventHandler(this.btnBrowse_Click_1);
            // 
            // btnSetRow
            // 
            this.btnSetRow.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnSetRow.Location = new System.Drawing.Point(336, 80);
            this.btnSetRow.Margin = new System.Windows.Forms.Padding(4);
            this.btnSetRow.Name = "btnSetRow";
            this.btnSetRow.Size = new System.Drawing.Size(85, 33);
            this.btnSetRow.TabIndex = 13;
            this.btnSetRow.Text = "Cài đặt";
            this.btnSetRow.UseVisualStyleBackColor = true;
            this.btnSetRow.Click += new System.EventHandler(this.btnSetRow_Click_1);
            // 
            // dgvLoi
            // 
            this.dgvLoi.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvLoi.Location = new System.Drawing.Point(12, 252);
            this.dgvLoi.Name = "dgvLoi";
            this.dgvLoi.RowHeadersWidth = 51;
            this.dgvLoi.RowTemplate.Height = 24;
            this.dgvLoi.Size = new System.Drawing.Size(409, 150);
            this.dgvLoi.TabIndex = 14;
            // 
            // btnXoaLoi
            // 
            this.btnXoaLoi.Location = new System.Drawing.Point(146, 405);
            this.btnXoaLoi.Name = "btnXoaLoi";
            this.btnXoaLoi.Size = new System.Drawing.Size(128, 34);
            this.btnXoaLoi.TabIndex = 15;
            this.btnXoaLoi.Text = "Xoá DS lỗi";
            this.btnXoaLoi.UseVisualStyleBackColor = true;
            this.btnXoaLoi.Click += new System.EventHandler(this.btnXoaLoi_Click);
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 19F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(443, 443);
            this.Controls.Add(this.btnXoaLoi);
            this.Controls.Add(this.dgvLoi);
            this.Controls.Add(this.btnSetRow);
            this.Controls.Add(this.btnBrowse);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.txtColSo);
            this.Controls.Add(this.txtColKyTu);
            this.Controls.Add(this.txtStartRow);
            this.Controls.Add(this.txtFilePath);
            this.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.Name = "Form1";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "KHỚP BARCODE KHÁM SỨC KHOẺ";
            this.TopMost = true;
            this.Load += new System.EventHandler(this.Form1_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvLoi)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TextBox txtFilePath;
        private System.Windows.Forms.TextBox txtStartRow;
        private System.Windows.Forms.TextBox txtColKyTu;
        private System.Windows.Forms.TextBox txtColSo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label lblStatus;
        private System.Windows.Forms.Button btnKyTu;
        private System.Windows.Forms.Button btnSo;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Button btnBrowse;
        private System.Windows.Forms.Button btnSetRow;
        private System.Windows.Forms.Button btnauto;
        private System.Windows.Forms.CheckBox checkBox1;
        private System.Windows.Forms.Button btnstop;
        private System.Windows.Forms.DataGridView dgvLoi;
        private System.Windows.Forms.Button btnXoaLoi;
    }
}

