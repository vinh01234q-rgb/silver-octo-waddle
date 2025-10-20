
# silver-octo-waddle
using System;
using System.Linq;
using System.Windows.Forms;
using BUS;

namespace GUI
{
    public partial class frmBaoCao : Form
    {
        private CONGTYBUS ctyBUS = new CONGTYBUS();
        private NHANVIENBUS nvBUS = new NHANVIENBUS();

        public frmBaoCao()
        {
            InitializeComponent();
        }

        private void frmBaoCao_Load(object sender, EventArgs e)
        {
            cboCongTy.DataSource = ctyBUS.GetAll();
            cboCongTy.DisplayMember = "TenCty";
            cboCongTy.ValueMember = "MaCty";
        }

        private void btnXem_Click(object sender, EventArgs e)
        {
            string ma = cboCongTy.SelectedValue.ToString();

            var list = nvBUS.GetAll()
                .Where(nv => nv.MaCty == ma)
                .Select(nv => new
                {
                    nv.ID,
                    nv.HoTen,
                    nv.SoLanXN,
                    KetQua = nv.AmTinh ? "Âm Tính" : "Dương Tính"
                }).ToList();

            dgvBaoCao.DataSource = list;
        }
    }
}




namespace GUI
{
    partial class frmBaoCao
    {
        private System.ComponentModel.IContainer components = null;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            this.lblCongTy = new System.Windows.Forms.Label();
            this.cboCongTy = new System.Windows.Forms.ComboBox();
            this.btnXem = new System.Windows.Forms.Button();
            this.dgvBaoCao = new System.Windows.Forms.DataGridView();
            ((System.ComponentModel.ISupportInitialize)(this.dgvBaoCao)).BeginInit();
            this.SuspendLayout();
            // 
            // lblCongTy
            // 
            this.lblCongTy.AutoSize = true;
            this.lblCongTy.Location = new System.Drawing.Point(20, 20);
            this.lblCongTy.Name = "lblCongTy";
            this.lblCongTy.Size = new System.Drawing.Size(53, 13);
            this.lblCongTy.TabIndex = 0;
            this.lblCongTy.Text = "Công Ty:";
            // 
            // cboCongTy
            // 
            this.cboCongTy.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboCongTy.FormattingEnabled = true;
            this.cboCongTy.Location = new System.Drawing.Point(90, 17);
            this.cboCongTy.Name = "cboCongTy";
            this.cboCongTy.Size = new System.Drawing.Size(300, 21);
            this.cboCongTy.TabIndex = 1;
            // 
            // btnXem
            // 
            this.btnXem.Location = new System.Drawing.Point(410, 15);
            this.btnXem.Name = "btnXem";
            this.btnXem.Size = new System.Drawing.Size(75, 23);
            this.btnXem.TabIndex = 2;
            this.btnXem.Text = "Xem";
            this.btnXem.UseVisualStyleBackColor = true;
            this.btnXem.Click += new System.EventHandler(this.btnXem_Click);
            // 
            // dgvBaoCao
            // 
            this.dgvBaoCao.AllowUserToAddRows = false;
            this.dgvBaoCao.AllowUserToDeleteRows = false;
            this.dgvBaoCao.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvBaoCao.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvBaoCao.Location = new System.Drawing.Point(20, 60);
            this.dgvBaoCao.Name = "dgvBaoCao";
            this.dgvBaoCao.ReadOnly = true;
            this.dgvBaoCao.Size = new System.Drawing.Size(600, 300);
            this.dgvBaoCao.TabIndex = 3;
            // 
            // frmBaoCao
            // 
            this.ClientSize = new System.Drawing.Size(650, 400);
            this.Controls.Add(this.dgvBaoCao);
            this.Controls.Add(this.btnXem);
            this.Controls.Add(this.cboCongTy);
            this.Controls.Add(this.lblCongTy);
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Báo cáo xét nghiệm";
            this.Load += new System.EventHandler(this.frmBaoCao_Load);
            ((System.ComponentModel.ISupportInitialize)(this.dgvBaoCao)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        private System.Windows.Forms.Label lblCongTy;
        private System.Windows.Forms.ComboBox cboCongTy;
        private System.Windows.Forms.Button btnXem;
        private System.Windows.Forms.DataGridView dgvBaoCao;
    }
}
using System;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using BUS;
using DAL.Models;
namespace GUI
{
    public partial class frmXetNghiem : Form
    {
        private NHANVIENBUS nvBUS = new NHANVIENBUS();
        private CONGTYBUS ctyBUS = new CONGTYBUS();

        public frmXetNghiem()
        {
            InitializeComponent();
        }

        private void frmXetNghiem_Load(object sender, EventArgs e)
        {
            LoadData();
            ResetForm();
        }

        private void LoadData()
        {
            dgvNhanVien.DataSource = nvBUS.GetAll()
                .Select(x => new
                {
                    CMND_CCCD = x.ID,
                    HoTen = x.HoTen,
                    SoLanXN = x.SoLanXN,
                    KetQua = x.AmTinh ? "Âm Tính" : "+"
                }).ToList();

            cboCongTy.DataSource = ctyBUS.GetAll();
            cboCongTy.DisplayMember = "TenCty";
            cboCongTy.ValueMember = "MaCty";
        }

        private void ResetForm()
        {
            groupThongTin.Enabled = false;
            txtHoTen.Clear();
            txtSoLanXN.Text = "1";
            rdoAmTinh.Checked = true;
            if (cboCongTy.Items.Count > 0)
                cboCongTy.SelectedIndex = 0;
        }

        private void btnTim_Click(object sender, EventArgs e)
        {
            string id = txtID.Text.Trim();

            if (id.Length != 9 && id.Length != 12)
            {
                MessageBox.Show("Vui lòng nhập CCCD hoặc CMND");
                return;
            }

            if (!Regex.IsMatch(id, @"^\d+$"))
            {
                MessageBox.Show("ID chỉ là các ký tự số");
                return;
            }

            var nv = nvBUS.GetById(id);
            groupThongTin.Enabled = true;

            if (nv == null)
            {
                txtHoTen.Clear();
                txtSoLanXN.Text = "1";
                rdoAmTinh.Checked = true;
                if (cboCongTy.Items.Count > 0)
                    cboCongTy.SelectedIndex = 0;
            }
            else
            {
                txtHoTen.Text = nv.HoTen;
                txtSoLanXN.Text = (nv.SoLanXN + 1).ToString();
                if (nv.AmTinh)
                    rdoAmTinh.Checked = true;
                else
                    rdoDuongTinh.Checked = true;
                cboCongTy.SelectedValue = nv.MaCty;
            }
        }

        private void btnCapNhat_Click(object sender, EventArgs e)
        {
            string id = txtID.Text.Trim();
            var existing = nvBUS.GetById(id);

            NHANVIEN nv = new NHANVIEN
            {
                ID = id,
                HoTen = txtHoTen.Text.Trim(),
                SoLanXN = int.Parse(txtSoLanXN.Text),
                AmTinh = rdoAmTinh.Checked,
                MaCty = cboCongTy.SelectedValue.ToString()
            };

            bool ok;
            if (existing == null)
            {
                ok = nvBUS.Add(nv);
                MessageBox.Show(ok ? "Thêm mới thành công!" : "Thêm mới thất bại!");
            }
            else
            {
                ok = nvBUS.Update(nv);
                MessageBox.Show(ok ? "Cập nhật thành công!" : "Cập nhật thất bại!");
            }

            LoadData();
            ResetForm();
            txtID.Clear();
        }

        // ✅ F1: DS Dương tính
        private void mnuDuongTinh_Click(object sender, EventArgs e)
        {
            dgvNhanVien.DataSource = nvBUS.GetAll()
                .Where(x => x.AmTinh == false)
                .Select(x => new
                {
                    CMND_CCCD = x.ID,
                    HoTen = x.HoTen,
                    SoLanXN = x.SoLanXN,
                    KetQua = "+"
                }).ToList();
        }

        // ✅ F2: DS công ty test đủ
        private void mnuCongTyTestDu_Click(object sender, EventArgs e)
        {
            var result = nvBUS.GetCongTyTestDu()   // Lấy từ NHANVIENBUS
                .Select(cty => new
                {
                    cty.MaCty,
                    cty.TenCty,
                    SLNhanVienYeuCau = cty.SLNV,
                    SLNhanVienXN = cty.NHANVIENs.Count
                }).ToList();

            if (result.Count == 0)
            {
                MessageBox.Show("Không có công ty nào đã xét nghiệm đủ!", "Thông báo",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                dgvNhanVien.DataSource = result;
                dgvNhanVien.AutoGenerateColumns = true;
                dgvNhanVien.Refresh();
            }
        }


        // ✅ Ctrl+R: Báo cáo
        private void mnuBaoCao_Click(object sender, EventArgs e)
        {
            frmBaoCao f = new frmBaoCao();
            f.ShowDialog();
        }
    }
}namespace GUI
{
    partial class frmXetNghiem
    {
        private System.ComponentModel.IContainer components = null;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        private void InitializeComponent()
        {
            this.lblID = new System.Windows.Forms.Label();
            this.txtID = new System.Windows.Forms.TextBox();
            this.btnTim = new System.Windows.Forms.Button();
            this.groupThongTin = new System.Windows.Forms.GroupBox();
            this.rdoDuongTinh = new System.Windows.Forms.RadioButton();
            this.rdoAmTinh = new System.Windows.Forms.RadioButton();
            this.cboCongTy = new System.Windows.Forms.ComboBox();
            this.txtSoLanXN = new System.Windows.Forms.TextBox();
            this.txtHoTen = new System.Windows.Forms.TextBox();
            this.lblCongTy = new System.Windows.Forms.Label();
            this.lblKetQua = new System.Windows.Forms.Label();
            this.lblSoLanXN = new System.Windows.Forms.Label();
            this.lblHoTen = new System.Windows.Forms.Label();
            this.btnCapNhat = new System.Windows.Forms.Button();
            this.dgvNhanVien = new System.Windows.Forms.DataGridView();
            this.menuStrip1 = new System.Windows.Forms.MenuStrip();
            this.mnuDanhSach = new System.Windows.Forms.ToolStripMenuItem();
            this.mnuDuongTinh = new System.Windows.Forms.ToolStripMenuItem();
            this.mnuCongTyTestDu = new System.Windows.Forms.ToolStripMenuItem();
            this.mnuBaoCao = new System.Windows.Forms.ToolStripMenuItem();
            this.groupThongTin.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvNhanVien)).BeginInit();
            this.menuStrip1.SuspendLayout();
            this.SuspendLayout();
            // 
            // lblID
            // 
            this.lblID.AutoSize = true;
            this.lblID.Location = new System.Drawing.Point(30, 40);
            this.lblID.Name = "lblID";
            this.lblID.Size = new System.Drawing.Size(82, 13);
            this.lblID.TabIndex = 0;
            this.lblID.Text = "CCCD/CMND:";
            // 
            // txtID
            // 
            this.txtID.Location = new System.Drawing.Point(120, 37);
            this.txtID.Name = "txtID";
            this.txtID.Size = new System.Drawing.Size(200, 20);
            this.txtID.TabIndex = 1;
            // 
            // btnTim
            // 
            this.btnTim.Location = new System.Drawing.Point(340, 35);
            this.btnTim.Name = "btnTim";
            this.btnTim.Size = new System.Drawing.Size(75, 23);
            this.btnTim.TabIndex = 2;
            this.btnTim.Text = "Tìm";
            this.btnTim.UseVisualStyleBackColor = true;
            this.btnTim.Click += new System.EventHandler(this.btnTim_Click);
            // 
            // groupThongTin
            // 
            this.groupThongTin.Controls.Add(this.rdoDuongTinh);
            this.groupThongTin.Controls.Add(this.rdoAmTinh);
            this.groupThongTin.Controls.Add(this.cboCongTy);
            this.groupThongTin.Controls.Add(this.txtSoLanXN);
            this.groupThongTin.Controls.Add(this.txtHoTen);
            this.groupThongTin.Controls.Add(this.lblCongTy);
            this.groupThongTin.Controls.Add(this.lblKetQua);
            this.groupThongTin.Controls.Add(this.lblSoLanXN);
            this.groupThongTin.Controls.Add(this.lblHoTen);
            this.groupThongTin.Controls.Add(this.btnCapNhat);
            this.groupThongTin.Enabled = false;
            this.groupThongTin.Location = new System.Drawing.Point(30, 75);
            this.groupThongTin.Name = "groupThongTin";
            this.groupThongTin.Size = new System.Drawing.Size(600, 180);
            this.groupThongTin.TabIndex = 3;
            this.groupThongTin.TabStop = false;
            this.groupThongTin.Text = "Thông tin xét nghiệm";
            // 
            // rdoDuongTinh
            // 
            this.rdoDuongTinh.AutoSize = true;
            this.rdoDuongTinh.Location = new System.Drawing.Point(200, 110);
            this.rdoDuongTinh.Name = "rdoDuongTinh";
            this.rdoDuongTinh.Size = new System.Drawing.Size(80, 17);
            this.rdoDuongTinh.TabIndex = 5;
            this.rdoDuongTinh.TabStop = true;
            this.rdoDuongTinh.Text = "Dương Tính";
            this.rdoDuongTinh.UseVisualStyleBackColor = true;
            // 
            // rdoAmTinh
            // 
            this.rdoAmTinh.AutoSize = true;
            this.rdoAmTinh.Location = new System.Drawing.Point(120, 110);
            this.rdoAmTinh.Name = "rdoAmTinh";
            this.rdoAmTinh.Size = new System.Drawing.Size(67, 17);
            this.rdoAmTinh.TabIndex = 4;
            this.rdoAmTinh.TabStop = true;
            this.rdoAmTinh.Text = "Âm Tính";
            this.rdoAmTinh.UseVisualStyleBackColor = true;
            // 
            // cboCongTy
            // 
            this.cboCongTy.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboCongTy.FormattingEnabled = true;
            this.cboCongTy.Location = new System.Drawing.Point(120, 140);
            this.cboCongTy.Name = "cboCongTy";
            this.cboCongTy.Size = new System.Drawing.Size(300, 21);
            this.cboCongTy.TabIndex = 6;
            // 
            // txtSoLanXN
            // 
            this.txtSoLanXN.Location = new System.Drawing.Point(120, 80);
            this.txtSoLanXN.Name = "txtSoLanXN";
            this.txtSoLanXN.ReadOnly = true;
            this.txtSoLanXN.Size = new System.Drawing.Size(80, 20);
            this.txtSoLanXN.TabIndex = 3;
            // 
            // txtHoTen
            // 
            this.txtHoTen.Location = new System.Drawing.Point(120, 50);
            this.txtHoTen.Name = "txtHoTen";
            this.txtHoTen.Size = new System.Drawing.Size(300, 20);
            this.txtHoTen.TabIndex = 2;
            // 
            // lblCongTy
            // 
            this.lblCongTy.AutoSize = true;
            this.lblCongTy.Location = new System.Drawing.Point(40, 143);
            this.lblCongTy.Name = "lblCongTy";
            this.lblCongTy.Size = new System.Drawing.Size(53, 13);
            this.lblCongTy.TabIndex = 4;
            this.lblCongTy.Text = "Công Ty:";
            // 
            // lblKetQua
            // 
            this.lblKetQua.AutoSize = true;
            this.lblKetQua.Location = new System.Drawing.Point(40, 112);
            this.lblKetQua.Name = "lblKetQua";
            this.lblKetQua.Size = new System.Drawing.Size(50, 13);
            this.lblKetQua.TabIndex = 3;
            this.lblKetQua.Text = "Kết Quả:";
            // 
            // lblSoLanXN
            // 
            this.lblSoLanXN.AutoSize = true;
            this.lblSoLanXN.Location = new System.Drawing.Point(40, 83);
            this.lblSoLanXN.Name = "lblSoLanXN";
            this.lblSoLanXN.Size = new System.Drawing.Size(69, 13);
            this.lblSoLanXN.TabIndex = 2;
            this.lblSoLanXN.Text = "Số lần XN:";
            // 
            // lblHoTen
            // 
            this.lblHoTen.AutoSize = true;
            this.lblHoTen.Location = new System.Drawing.Point(40, 53);
            this.lblHoTen.Name = "lblHoTen";
            this.lblHoTen.Size = new System.Drawing.Size(47, 13);
            this.lblHoTen.TabIndex = 1;
            this.lblHoTen.Text = "Họ Tên:";
            // 
            // btnCapNhat
            // 
            this.btnCapNhat.Location = new System.Drawing.Point(450, 140);
            this.btnCapNhat.Name = "btnCapNhat";
            this.btnCapNhat.Size = new System.Drawing.Size(100, 25);
            this.btnCapNhat.TabIndex = 7;
            this.btnCapNhat.Text = "Cập nhật";
            this.btnCapNhat.UseVisualStyleBackColor = true;
            this.btnCapNhat.Click += new System.EventHandler(this.btnCapNhat_Click);
            // 
            // dgvNhanVien
            // 
            this.dgvNhanVien.AllowUserToAddRows = false;
            this.dgvNhanVien.AllowUserToDeleteRows = false;
            this.dgvNhanVien.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvNhanVien.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvNhanVien.Location = new System.Drawing.Point(30, 270);
            this.dgvNhanVien.Name = "dgvNhanVien";
            this.dgvNhanVien.ReadOnly = true;
            this.dgvNhanVien.Size = new System.Drawing.Size(600, 200);
            this.dgvNhanVien.TabIndex = 4;
            // 
            // menuStrip1
            // 
            this.menuStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.mnuDanhSach,
            this.mnuBaoCao});
            this.menuStrip1.Location = new System.Drawing.Point(0, 0);
            this.menuStrip1.Name = "menuStrip1";
            this.menuStrip1.Size = new System.Drawing.Size(680, 24);
            this.menuStrip1.TabIndex = 5;
            this.menuStrip1.Text = "menuStrip1";
            // 
            // mnuDanhSach
            // 
            this.mnuDanhSach.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.mnuDuongTinh,
            this.mnuCongTyTestDu});
            this.mnuDanhSach.Name = "mnuDanhSach";
            this.mnuDanhSach.Size = new System.Drawing.Size(77, 20);
            this.mnuDanhSach.Text = "Danh sách";
            // 
            // mnuDuongTinh
            // 
            this.mnuDuongTinh.Name = "mnuDuongTinh";
            this.mnuDuongTinh.ShortcutKeys = System.Windows.Forms.Keys.F1;
            this.mnuDuongTinh.Size = new System.Drawing.Size(235, 22);
            this.mnuDuongTinh.Text = "DS Dương Tính";
            this.mnuDuongTinh.Click += new System.EventHandler(this.mnuDuongTinh_Click);
            // 
            // mnuCongTyTestDu
            // 
            this.mnuCongTyTestDu.Name = "mnuCongTyTestDu";
            this.mnuCongTyTestDu.ShortcutKeys = System.Windows.Forms.Keys.F2;
            this.mnuCongTyTestDu.Size = new System.Drawing.Size(235, 22);
            this.mnuCongTyTestDu.Text = "DS Công ty đã test đủ";
            this.mnuCongTyTestDu.Click += new System.EventHandler(this.mnuCongTyTestDu_Click);
            // 
            // mnuBaoCao
            // 
            this.mnuBaoCao.Name = "mnuBaoCao";
            this.mnuBaoCao.ShortcutKeys = ((System.Windows.Forms.Keys)((System.Windows.Forms.Keys.Control | System.Windows.Forms.Keys.R)));
            this.mnuBaoCao.Size = new System.Drawing.Size(64, 20);
            this.mnuBaoCao.Text = "Báo cáo";
            this.mnuBaoCao.Click += new System.EventHandler(this.mnuBaoCao_Click);
            // 
            // frmXetNghiem
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(680, 500);
            this.Controls.Add(this.dgvNhanVien);
            this.Controls.Add(this.groupThongTin);
            this.Controls.Add(this.btnTim);
            this.Controls.Add(this.txtID);
            this.Controls.Add(this.lblID);
            this.Controls.Add(this.menuStrip1);
            this.MainMenuStrip = this.menuStrip1;
            this.Name = "frmXetNghiem";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Quản lý Xét Nghiệm SARS-CoV2";
            this.Load += new System.EventHandler(this.frmXetNghiem_Load);
            this.groupThongTin.ResumeLayout(false);
            this.groupThongTin.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvNhanVien)).EndInit();
            this.menuStrip1.ResumeLayout(false);
            this.menuStrip1.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label lblID;
        private System.Windows.Forms.TextBox txtID;
        private System.Windows.Forms.Button btnTim;
        private System.Windows.Forms.GroupBox groupThongTin;
        private System.Windows.Forms.Label lblHoTen;
        private System.Windows.Forms.Label lblSoLanXN;
        private System.Windows.Forms.Label lblKetQua;
        private System.Windows.Forms.Label lblCongTy;
        private System.Windows.Forms.TextBox txtHoTen;
        private System.Windows.Forms.TextBox txtSoLanXN;
        private System.Windows.Forms.ComboBox cboCongTy;
        private System.Windows.Forms.RadioButton rdoAmTinh;
        private System.Windows.Forms.RadioButton rdoDuongTinh;
        private System.Windows.Forms.Button btnCapNhat;
        private System.Windows.Forms.DataGridView dgvNhanVien;
        private System.Windows.Forms.MenuStrip menuStrip1;
        private System.Windows.Forms.ToolStripMenuItem mnuDanhSach;
        private System.Windows.Forms.ToolStripMenuItem mnuDuongTinh;
        private System.Windows.Forms.ToolStripMenuItem mnuCongTyTestDu;
        private System.Windows.Forms.ToolStripMenuItem mnuBaoCao;
    }
}



