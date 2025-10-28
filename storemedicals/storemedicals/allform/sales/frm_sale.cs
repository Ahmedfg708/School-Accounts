using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

using System.Data.SqlClient;
using storemedicals.allform.REPORTITEM;
using Microsoft.Reporting.WinForms;

namespace storemedicals.allform.sales
{
    public partial class frm_sale : Form
    {
        Data.DataAccesLayer dal = new Data.DataAccesLayer();
        CLS.cls_sale sal = new CLS.cls_sale();
        CLS.cls_company com = new CLS.cls_company();
        char dec = Convert.ToChar(CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator);
        DataTable dt,dt1 = new DataTable();
        int qty;
        string sumqty ;
      //  string compin = "";
        string wtim = "";
        string cach = "", bank = "", atm = "";

        
        //================

        //================


        public frm_sale()
        {
            InitializeComponent();
            btn_new.Focus();
            txt_userAdd.Text = Program.user_Name;
            //==================================
            addData();
            //=========================
            pnl_cust.Enabled = false;
            txt_cust_id.Text = "1";
            txt_cust_name.Text = "بدون زبون";
            txt_cust_phon.Clear();
            txt_cust_company.Clear();
            dgvitem_sal.Columns[0].Width = 50;
            dgvitem_sal.Columns[2].Width = 50;
            dgvitem_sal.Columns[3].Width = 50;
            dgvitem_sal.Columns[4].Width = 50;
            dgvitem_sal.Columns[5].Width = 50;
            dgvitem_sal.Columns[6].Width = 50;
            wtim = storemedicals.WOTIME.WTim;

            tex_atm.Text = "0";
            tex_bank.Text = "0";
            tex_cha.Text = "0";

        }

        private void btn_exit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void btn_new_Click(object sender, EventArgs e)
        {
            try { 
                txt_ord_id.Text = sal.sal_Maxid().Rows[0][0].ToString();
                btn_new.Enabled = false;
                btn_save.Enabled = true;
                txt_sal_dec.Text = "تصرف للسيد  " + txt_cust_name.Text;
                txt_barcod.Focus();
            }
            catch { return; }

        }

        private void rd_no_custmer_CheckedChanged(object sender, EventArgs e)
        {
            rd_add_custmer.Enabled = true;
            pnl_cust.Enabled = false;
            txt_cust_id.Text = "1";
            txt_cust_name.Text = "بدون زبون";
            txt_sal_dec.Text = "تصرف للسيد  " + txt_cust_name.Text;
            txt_cust_phon.Clear();
            txt_cust_company.Clear();
        }

        private void rd_add_custmer_CheckedChanged(object sender, EventArgs e)
        {
            rd_no_custmer.Enabled = true;
            rd_add_custmer.Enabled = true;
            pnl_cust.Enabled = true;
            txt_cust_id.Clear();
            txt_cust_name.Clear();
            txt_cust_phon.Clear();
            txt_cust_company.Clear();
        }

        private void btn_add_cust_Click(object sender, EventArgs e)
        {
            frm_custList fm = new frm_custList();
            try
            {
                fm.ShowDialog();
                txt_cust_id.Text = fm.dgv_cust.CurrentRow.Cells[0].Value.ToString();
                txt_cust_name.Text = fm.dgv_cust.CurrentRow.Cells[1].Value.ToString();
                txt_cust_phon.Text = fm.dgv_cust.CurrentRow.Cells[2].Value.ToString();
                txt_cust_company.Text = fm.dgv_cust.CurrentRow.Cells[6].Value.ToString();
                txt_sal_dec.Text = "تصرف للسيد  " + txt_cust_name.Text;
               
            }
            catch { return; }
        }

        private void frm_sale_Load(object sender, EventArgs e)
        {
            addData();
            txt_sal_dec.Text = "تصرف للسيد  " + txt_cust_name.Text;
           
          
        }

       
        private void btn_item_Click(object sender, EventArgs e)
        {
            frm_itemList fm = new frm_itemList();
            fm.ShowDialog();
            try
            {
                
                txt_item_id.Text = fm.dgvitem.CurrentRow.Cells[0].Value.ToString();
                txt_item_nam.Text = fm.dgvitem.CurrentRow.Cells[1].Value.ToString();
                txt_barcod.Text = fm.dgvitem.CurrentRow.Cells[2].Value.ToString();
                qty = Convert.ToInt32(fm.dgvitem.CurrentRow.Cells[3].Value.ToString());
                txt_sal_pric.Text = fm.dgvitem.CurrentRow.Cells[5].Value.ToString();
               

                txt_qunty.Text = "0";
                //btn_add_item.Focus();

                txt_qunty.Focus();
                txt_qunty.Select();
                txt_qunty.SelectAll();

                //btn_add_item_Click(sender,e);
            }
            catch { return; }
        }
    //=================
        private void calclaAmount()
        {
            try
            {

                if (txt_sal_pric.Text.Trim() != string.Empty && txt_qunty.Text.Trim() != string.Empty)
                {
                    double pric = Convert.ToDouble(txt_sal_pric.Text);
                    double qunty = Convert.ToDouble(txt_qunty.Text);
                    double reslet = pric * qunty;
                    txt_amount.Text = reslet.ToString();
                    txt_totalAmount.Text = reslet.ToString();

                }
            
            }
            catch { return; }
        
        }

        private void txt_sal_pric_TextChanged(object sender, EventArgs e)
        {
            calclaAmount();
        }

        private void txt_qunty_TextChanged(object sender, EventArgs e)
        {
            calclaAmount();
        }

        private void txt_qunty_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsDigit(e.KeyChar) && e.KeyChar != 8 && e.KeyChar != dec)
            {
                e.Handled = true;
            }
            //=================
            SqlCommand cmd = new SqlCommand("select ITEM_COUNT from ITEMS where ITEM_ID=@id", dal.con);
            cmd.Parameters.Add(new SqlParameter("@id", txt_item_id.Text));
            dal.open();
            SqlDataReader dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                txt_q.Text =dr.GetInt32(0).ToString();
            }
            dr.Close();
            dal.Close();
            //=================
        }

        private void txt_sal_pric_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsDigit(e.KeyChar) && e.KeyChar != 8 && e.KeyChar != dec)
            {
                e.Handled = true;
            }
        }

        private void txt_amount_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsDigit(e.KeyChar) && e.KeyChar != 8 && e.KeyChar != dec)
            {
                e.Handled = true;
            }
        }

        private void txt_totalAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsDigit(e.KeyChar) && e.KeyChar != 8 && e.KeyChar != dec)
            {
                e.Handled = true;
            }
        }

        private void txt_totalAmount_TextChanged(object sender, EventArgs e)
        {
            totalAmount();
        }

        private void txt_amount_TextChanged(object sender, EventArgs e)
        {
            calclaAmount();
            //txt_totalAmount.Text = txt_amount.Text;
        }

        private void txt_amount_KeyUp(object sender, KeyEventArgs e)
        {
            calclaAmount();
        }

        private void txt_totalAmount_KeyUp(object sender, KeyEventArgs e)
        {
            txt_totalAmount.Text = txt_amount.Text;
        }
    //================

        //================= دالة اجمالى  المبلغ
        private void totalAmount()
        {
            if (txt_amount.Text.Trim() != string.Empty && txt_qunty.Text.Trim() != string.Empty)
            {
                double pric = Convert.ToDouble(txt_sal_pric.Text);
                double qunty = Convert.ToDouble(txt_qunty.Text);
                double reslet = pric * qunty;
                txt_totalAmount.Text = reslet.ToString();

            }

        }

        private void حذفالسطرالمحددToolStripMenuItem_Click(object sender, EventArgs e)
        {
            
        }

        private void الشركةالتابعةللصنفToolStripMenuItem_Click(object sender, EventArgs e)
        {
            frm_compny_sal fm = new frm_compny_sal();
            try 
            {
                if (txt_item_id.Text != string.Empty)
                {
                    int id = Convert.ToInt32(txt_item_id.Text);
                     dt = new DataTable();
                    dt = com.GetAll_company_forSal(id);
                    if (dt.Rows.Count > 0)
                    {
                        fm.txt_itemid.Text = dt.Rows[0][0].ToString();
                        fm.txt_comp_name.Text = dt.Rows[0][1].ToString();
                        fm.txt_phon.Text = dt.Rows[0][2].ToString();
                        fm.txt_addres.Text = dt.Rows[0][3].ToString();
                        fm.ShowDialog();
                    }
                    else
                    { 
                        MessageBox.Show("هذا الصنف لم يتم اضافة شركة لة","تنبية",MessageBoxButtons.OK,MessageBoxIcon.Information);
                        return;
                    }
                    
                }
            }
            catch { return; }
        }
       
        private void txt_barcod_TextChanged(object sender, EventArgs e)
        {
            try
            {
                

                if (txt_barcod.Text.Trim() != string.Empty)
                {                  

                   
                    dt1 = sal.Get_barcod(txt_barcod.Text);
                    if (dt1.Rows.Count > 0)
                    {
                        txt_item_id.Text = dt1.Rows[0][0].ToString();
                        txt_item_nam.Text = dt1.Rows[0][1].ToString();
                        txt_barcod.Text = dt1.Rows[0][2].ToString();
                        txt_sal_pric.Text = dt1.Rows[0][5].ToString();
                        txt_qunty.Text = "0";

                        txt_qunty.Focus();
                        txt_qunty.Select();
                        txt_qunty.SelectAll();

                    }
                  
                }
           //====================================
            }catch(Exception ex){
                MessageBox.Show("خطا فى عملية جلب الباركود" + ex.ToString());
                return;
            }
           //========================        

        }

        private void btn_add_item_Click(object sender, EventArgs e)
        {
            string searchValue = txt_item_nam.Text;
            int rowIndex = -1;
            foreach (DataGridViewRow row in dgvitem_sal.Rows)
            {
                if (row.Cells[1].Value.ToString().Equals(searchValue))
                {
                    rowIndex = row.Index;
                    MessageBox.Show("خطاء في أسم الصنف لقد تمة اضافة في قائمة المبيعات", "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    txt_item_nam.Focus();
                    txt_item_nam.SelectAll();
                    return;
                }
               
            }
            if (txt_qunty.Text.Trim() == "0")
            {
                MessageBox.Show("خطاء لايمكن اضافة 0 في الكمية", "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Information);

                txt_qunty.Focus();
                txt_qunty.SelectAll();
                return;

            }

            if(txt_sal_pric.Text == string.Empty)
            {
                MessageBox.Show("خطاء يجب تحديد السعر  ", "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Error);

                txt_sal_pric.Focus();
                txt_sal_pric.SelectAll();
                return;

            }

            if (txt_item_id.Text == string.Empty)
            {
               // MessageBox.Show("خطاء لايمكن اضافة اصنافا فارغ", "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Information);

                return;
            }

           

            //==================================
            try
            {
                //======*************
                if (Convert.ToInt32(txt_qunty.Text) > Convert.ToInt32(txt_q.Text))
                {
                    MessageBox.Show("كمية الصنف المطلوبة اكبر من الكمية المجودة بالمخزن " + Environment.NewLine + "كمية الصنف الموجدة هى : " + txt_q.Text.ToString(), "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    txt_qunty.Focus();
                    txt_qunty.SelectAll();
                    return;
                }
                //==========*************
                // if (dgvitem_sal.Rows.Count > 0)
                // {
                // if (Convert.ToInt32(txt_qunty.Text) + Convert.ToInt32(sumqty.ToString()) > Convert.ToInt32(txt_q.Text))
                //    {
                //    MessageBox.Show("كمية الصنف المطلوبة اكبر من الكمية المجودة بالمخزن " + Environment.NewLine + "كمية الصنف الموجدة هى : " + txt_q.Text.ToString(), "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                //    txt_qunty.Focus();
                //   return;
                // }
                //  }
                //======************

                ////=========================sum_qty_item() ===== التاكد من الكمية qty
                //if (Convert.ToInt32(txt_qunty.Text) > qty)
                //{
                //    MessageBox.Show("كمية الصنف المطلوبة اكبر من الكمية المجودة بالمخزن " + Environment.NewLine + "كمية الصنف الموجدة هى : " + qty.ToString(), "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                //    txt_qunty.Focus();
                //    return;
                //}
                ////===========================
                ////============================== التاكد من الكمية 
                //if (dgvitem_sal.Rows.Count > 0)
                //{
                //    if (Convert.ToInt32(txt_qunty.Text) + Convert.ToInt32(sumqty.ToString()) > qty)
                //    {
                //        MessageBox.Show("كمية الصنف المطلوبة اكبر من الكمية المجودة بالمخزن " + Environment.NewLine + "كمية الصنف الموجدة هى : " + qty.ToString(), "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                //        txt_qunty.Focus();
                //        return;
                //    }
                //}

                //===========================
                DataRow row = dt.NewRow();
                row[0] = txt_item_id.Text;
                row[1] = txt_item_nam.Text;
                row[2] = txt_barcod.Text;
                row[3] = txt_qunty.Text;
                row[4] = txt_sal_pric.Text;
                row[5] = txt_amount.Text; ;
                row[6] = txt_totalAmount.Text;
                dt.Rows.Add(row);
                this.dgvitem_sal.DataSource = dt;
                totalSumdgv();
                //Sum_qty();
                Sum_qty_item();
                cleartxt();
                txt_barcod.Focus();
                //============================

            }
            catch { return; }

        
        //================================
        }

        private void txt_qunty_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter) 
            {
                btn_add_item_Click(sender, e);
            }
        }

        //====================
       private void addData()
        {
            try
            {
                dt = new DataTable();
                dt.Columns.Add("رقم الصنف");
                dt.Columns.Add("اسم الصنف");
                dt.Columns.Add("الباركود");
                dt.Columns.Add("الكمية");
                dt.Columns.Add("سعر البيع");
                dt.Columns.Add("المبلغ");
                dt.Columns.Add("الاجمالى");
                this.dgvitem_sal.DataSource = dt;
            }
            catch { return; }

        }
        
        //======================
       private void cleartxt()
        {
            txt_item_id.Clear();
            txt_qunty.Clear();
            txt_item_nam.Clear();
            txt_sal_pric.Clear();
            txt_amount.Clear();
            txt_barcod.Clear();
            txt_q.Clear();
            txt_totalAmount.Clear();
        }
        //======================
        
       private void clearAlltxt()
        {
            cleartxt();
            txt_ord_id.Clear();
            txt_cust_id.Clear();
            txt_cust_name.Clear();
            txt_cust_phon.Clear();
            txt_cust_company.Clear();
            txt_total_fatora.Clear();
            txt_q.Clear();

            dgvitem_sal.DataSource = null;
            dt.Clear();

            rd_no_custmer.Checked = true;
            txt_cust_id.Text = "1";
            txt_cust_name.Text = "بدون زبون";
            checkBox_cah.Checked = false;
            checkBox_bank.Checked = false;
            checkBox_atm.Checked = false;
            tex_cha.Text = "0";
            tex_bank.Text = "0";
            tex_atm.Text = "0";
            tex_cha.Enabled = false;
            tex_bank.Enabled = false;
            tex_atm.Enabled = false;
            cach = ""; bank = ""; atm = "";


        }
        //=================
       //==========================
       private void totalSumdgv()
       {
           try
           {
               if (dgvitem_sal.Rows.Count < 1)
               {
                   txt_total_fatora.Text = "0";
               }
               else
               {
                   txt_total_fatora.Text = (from DataGridViewRow row in dgvitem_sal.Rows
                                            where row.Cells[6].FormattedValue.ToString() != string.Empty
                                            select Convert.ToDouble(row.Cells[6].FormattedValue)).Sum().ToString();
               }

           }
           catch { return; }

       }
    //============================
       public void Sum_qty()
       {
           try
           {
               if (dgvitem_sal.Rows.Count < 1)
               {
                   sumqty = "0";
               }
               else
               {
                   for (int i = 0; i < dgvitem_sal.Rows.Count; i++)
                   {
                       sumqty = (from DataGridViewRow row in dgvitem_sal.Rows
                                 where row.Cells[3].FormattedValue.ToString() != string.Empty && dgvitem_sal.Rows[i].Cells[0].Value.ToString() == row.Cells[0].FormattedValue.ToString()
                                 select Convert.ToDouble(row.Cells[3].FormattedValue)).Sum().ToString();
                   }
               }

           }
           catch { return; }

       }
    //============================
       private void txt_barcod_KeyUp(object sender, KeyEventArgs e)
       {
           
       }

       private void txt_barcod_KeyDown(object sender, KeyEventArgs e)
       {
           if (txt_barcod.Text == string.Empty)
           {
               if (e.KeyCode == Keys.Enter)
               {
                  
                 btn_item_Click(sender, e);
               }
           }

         
       }

       private void dgvitem_sal_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
       {
           try
           {
               if (dgvitem_sal.Rows.Count < 1)
               {
                   return;
               }
               get_data_dgv();
               totalSumdgv();
               Sum_qty();
           }
           catch { return; }
           

       }
       
       private void get_data_dgv()
       {
           try 
           {
               txt_item_id.Text = this.dgvitem_sal.CurrentRow.Cells[0].Value.ToString();
               txt_item_nam.Text = this.dgvitem_sal.CurrentRow.Cells[1].Value.ToString();
               txt_barcod.Text = this.dgvitem_sal.CurrentRow.Cells[2].Value.ToString();
               txt_qunty.Text = this.dgvitem_sal.CurrentRow.Cells[3].Value.ToString();
               txt_sal_pric.Text = this.dgvitem_sal.CurrentRow.Cells[4].Value.ToString();
               txt_amount.Text = this.dgvitem_sal.CurrentRow.Cells[5].Value.ToString();
               txt_totalAmount.Text = this.dgvitem_sal.CurrentRow.Cells[6].Value.ToString();
               dgvitem_sal.Rows.RemoveAt(dgvitem_sal.CurrentRow.Index);
              
           }
           catch { return; }
       
       }

       private void حذفالسطرالمحددToolStripMenuItem_Click_1(object sender, EventArgs e)
       {
          
       }

       private void حذفالسطرالمحددToolStripMenuItem1_Click(object sender, EventArgs e)
       {
           try
           {
               if (dgvitem_sal.Rows.Count < 1)
               { 
                   return;
               }
               dgvitem_sal.Rows.RemoveAt(dgvitem_sal.CurrentRow.Index);
               Sum_qty();
               totalSumdgv();
           }
           catch { return; }
       }

       private void حذفالكلToolStripMenuItem_Click(object sender, EventArgs e)
       {
           try
           {
               if (dgvitem_sal.Rows.Count < 1)
               {
                   return;
               }
               dt.Clear();
               dgvitem_sal.DataSource = null;
               txt_total_fatora.Text = "0";
           }
           catch { return; }
       }

       private void btn_save_Click(object sender, EventArgs e)
       {
            int sum = 0;

            sum = Convert.ToInt32(tex_cha.Text) + Convert.ToInt32(tex_bank.Text) + Convert.ToInt32(tex_atm.Text);
         
            if(checkBox_atm.Checked == true && txt_cust_id.Text == Convert.ToString("1"))
            {
                MessageBox.Show("لا يمكن حفظ الفاتوره اجل بدون اسم", "خطاء", MessageBoxButtons.OK, MessageBoxIcon.Error);

                return;
               
            }

           if ( txt_ord_id.Text == string.Empty ||  txt_cust_id.Text == string.Empty || txt_cust_name.Text == string.Empty||dgvitem_sal.Rows.Count<1 ) 
           {
               MessageBox.Show("لايمكن ترك الحقول الخاصة بالفاتورة فارغة ","حقل اجبارى",MessageBoxButtons.OK,MessageBoxIcon.Information);
               return;
           }

            if (sum < Convert.ToInt32(txt_total_fatora.Text))
            {
                MessageBox.Show("خطاء قيمة الفاتورة اقل من أجمالي الفاتوره", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                return;
            }

            if (sum > Convert.ToInt32(txt_total_fatora.Text))
            {
                MessageBox.Show("خطاء قيمة الفاتورة اكبر من أجمالي الفاتوره", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                return;
            }


            if (checkBox_cah.Checked == false && checkBox_bank.Checked == false && checkBox_atm.Checked == false)
            {
                MessageBox.Show("من فضلك حدد نوع الكاش او بنكك او ATM","",MessageBoxButtons.OKCancel,MessageBoxIcon.Warning);
                return;
            }

            if(checkBox_cah.Checked == true && tex_cha.Text == Convert.ToString("0"))
            {
                MessageBox.Show("من فضلك حدد القيه", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                tex_cha.Focus();
                tex_cha.SelectAll();
 
                return;
            }

            if (checkBox_bank.Checked == true && tex_bank.Text == Convert.ToString("0"))
            {
                MessageBox.Show("من فضلك حدد القيه", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                tex_bank.Focus();
                tex_bank.SelectAll();

                return;
            }

            if (checkBox_atm.Checked == true && tex_atm.Text ==  Convert.ToString("0"))
            {
                MessageBox.Show("من فضلك حدد القيه", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                tex_atm.Focus();
                tex_atm.SelectAll();

                return;
            }

            if (wtim == "عام")
            {
                MessageBox.Show("لا يمكن أنشاء فاتورة بأسم هذا المستخدم", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
               
                return;
            }
         
            //============================

            try
           {
               sal.insert_itemorder(Convert.ToInt32(txt_ord_id.Text), txt_sal_dec.Text, date_sal.Value.ToString("yyyy-MM-dd"), Convert.ToInt32(txt_cust_id.Text), txt_userAdd.Text);
              //MessageBox.Show("تمت اضافة بيانات الفاتورة الرئيسية ","حفظ البيانات",MessageBoxButtons.OK,MessageBoxIcon.Information);
             //============================حفظ تفاصيل الفاتورة
                //dt.Columns.Add("رقم الصنف");
                //dt.Columns.Add("اسم الصنف");
                //dt.Columns.Add("الباركود");
                //dt.Columns.Add("الكمية");
                //dt.Columns.Add("سعر البيع");
                //dt.Columns.Add("المبلغ");
                //dt.Columns.Add("الاجمالى");
               try
               {
                    //  //cach = "", bank = "", atm = "";
                    for (int i = 0; i < dgvitem_sal.Rows.Count; i++)
                  {
                        //sal.insert_itemorder_Detail(
                        //   Convert.ToInt32(this.dgvitem_sal.Rows[i].Cells[0].Value.ToString()),
                        //   Convert.ToInt32(txt_ord_id.Text),
                        //   this.dgvitem_sal.Rows[i].Cells[1].Value.ToString(),
                        //  this.dgvitem_sal.Rows[i].Cells[2].Value.ToString(),
                        //  Convert.ToInt32(this.dgvitem_sal.Rows[i].Cells[3].Value.ToString()),
                        //  this.dgvitem_sal.Rows[i].Cells[4].Value.ToString(),
                        //  this.dgvitem_sal.Rows[i].Cells[5].Value.ToString(),
                        //  this.dgvitem_sal.Rows[i].Cells[6].Value.ToString()
                        // ,  wtim
                        //   );


                        SqlCommand cmd1 = new SqlCommand("INSERT INTO itemOrderDeail VALUES ('" + Convert.ToInt32(this.dgvitem_sal.Rows[i].Cells[0].Value.ToString()) + "' , '" + Convert.ToInt32(txt_ord_id.Text) + "' , '" + this.dgvitem_sal.Rows[i].Cells[1].Value.ToString() + "' , '" + this.dgvitem_sal.Rows[i].Cells[2].Value.ToString() + "' , '" + Convert.ToInt32(this.dgvitem_sal.Rows[i].Cells[3].Value.ToString()) + "' , '" + this.dgvitem_sal.Rows[i].Cells[4].Value.ToString() + "' , '" + this.dgvitem_sal.Rows[i].Cells[5].Value.ToString() + "' , '" + this.dgvitem_sal.Rows[i].Cells[6].Value.ToString() + "' , '" + wtim + "' ) ", dal.con);
                        dal.open();
                        cmd1.ExecuteNonQuery();

                        dal.Close();

                        int idin = 0;

                        idin = Convert.ToInt32(this.dgvitem_sal.Rows[i].Cells[0].Value.ToString());

                        SqlCommand cmd11 = new SqlCommand("update ITEMS set ITEM_COUNT =ITEM_COUNT-'" + this.dgvitem_sal.Rows[i].Cells[3].Value.ToString() + "' where ITEM_ID = '" + Convert.ToInt32(idin) + "' ", dal.con);

                        dal.open();
                        cmd11.ExecuteNonQuery();

                        dal.Close();
                        idin = 0;




                    }
                    //cach ,Convert.ToInt32(tex_cha.Text) , bank , Convert.ToInt32(tex_bank.Text),
                    //     atm , Convert.ToInt32(tex_atm.Text),

                    if (checkBox_atm.Checked == true)
                    {
                        
                        if (checkBox_cah.Checked == true || checkBox_bank.Checked == true)
                        {
                           
                            SqlCommand cmdtd = new SqlCommand("INSERT INTO tab_deble VALUES ('"+ txt_cust_name.Text + "' , '"+ Convert.ToInt32(txt_cust_id.Text) + "' , '"+ Convert.ToInt16(txt_ord_id.Text) + "' , '"+Convert.ToInt32(tex_atm.Text) +"' , '"+ date_sal.Value.ToString("yyyy-MM-dd") + "' ) ", dal.con);
                            dal.open();
                            cmdtd.ExecuteNonQuery();

                            dal.Close();

                            int totalpp = Convert.ToInt32(tex_cha.Text) + Convert.ToInt32(tex_bank.Text);

                            SqlCommand cmdtbp = new SqlCommand("INSERT INTO tab_deble_paid VALUES ('" + txt_cust_name.Text + "'," +
                   "'" + Convert.ToInt32(txt_cust_id.Text) + "' , '" + Convert.ToInt32(txt_ord_id.Text) + "'," +
                   "'" + Convert.ToInt32(totalpp) + "' , '" + Convert.ToInt32(tex_cha.Text) + "'," +
                   "'" + Convert.ToInt32(tex_bank.Text) + "' , '0', '" + date_sal.Value.ToString("yyyy-MM-dd") + "') "
                   , dal.con);

                            dal.open();
                            cmdtbp.ExecuteNonQuery();

                            dal.Close();

                        }
                        else
                        {

                            //'" + txt_ord_id.Text + "','" + cach + "','" + Convert.ToInt32(tex_cha.Text) + "','" + bank + "','" + Convert.ToInt32(tex_bank.Text) + "','" + atm + "','" + Convert.ToInt32(tex_atm.Text) + "' , '" + date_sal.Value.ToString("yyyy-MM-dd") + "' , '" + wtim + "' , '" + Convert.ToInt16(tex_bank.Text) + "'
                            SqlCommand cmd = new SqlCommand("INSERT INTO tab_deble VALUES ('" + txt_cust_name.Text + "'," +
                                "'" + Convert.ToInt32(txt_cust_id.Text) + "' , '" + Convert.ToInt16(txt_ord_id.Text) + "' , " +
                                "'" + Convert.ToInt32(tex_atm.Text) + "' , '" + date_sal.Value.ToString("yyyy-MM-dd") + "' )",
                                dal.con);
                            dal.open();
                            cmd.ExecuteNonQuery();

                            dal.Close();
                        }

                    }
                    
                       
                        else
                        {


                            SqlCommand cmd = new SqlCommand("INSERT INTO typ_money VALUES ('" + txt_ord_id.Text + "'" +
                                 ",'" + cach + "','" + Convert.ToInt32(tex_cha.Text) + "" +
                                 "','" + bank + "','" + Convert.ToInt32(tex_bank.Text) + "'" +
                                 ",'" + atm + "','" + Convert.ToInt32(tex_atm.Text) + "' " +
                                 ", '" + date_sal.Value.ToString("yyyy-MM-dd") + "' , '" + wtim + "' , 0 )", dal.con);

                            dal.open();
                            cmd.ExecuteNonQuery();

                            dal.Close();


                        

                    }

                  
                }
               catch(Exception ex)
                {
                    MessageBox.Show("خطاء في حظ الفاتوره \n"+ex.Message);
                        }
               //===============================حديث  البيع لعرض البيع اليومى
               try 
               {
                   frmMain.getmain.sumTotalForSal();
                   
               }
               catch { return; }

             //======================================
               MessageBox.Show("تم اضافة البيانات بنجاح", "تاكيد الحفظ ", MessageBoxButtons.OK, MessageBoxIcon.Information);
               DialogResult ms = MessageBox.Show("هل ترغب بطباعة هذة الفاورة", " تنبية ", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            //=======================
               if (ms == DialogResult.Yes)
               {
                   try
                   {
                        //   this.Cursor = Cursors.WaitCursor;
                        //   reportsprint.rep_sal.print_one_sal_forcrystal mysal= new reportsprint.rep_sal.print_one_sal_forcrystal();

                        //  int orderid = Convert.ToInt32(txt_ord_id.Text);
                        //  mysal.SetDataSource(sal.Get_All_Sal_printForcrystal2(orderid));

                        //  reportsprint.Rep.frm_purch_on fm = new reportsprint.Rep.frm_purch_on();
                        //  fm.crystalReportViewer1.ReportSource = mysal;

                        //  this.Cursor = Cursors.Hand;
                        //  fm.ShowDialog();

                        SqlCommand cmd = new SqlCommand("SELECT f.order_id  , f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount  , o.user_add FROM itemOrderDeail f JOIN dbo.itemorder o ON  f.order_id=o.ored_id  WHERE order_id = '" + txt_ord_id.Text + "' ", dal.con);
                        dal.open();
                        DataTable tbl = null;
                        tbl = new DataTable();
                        tbl.Load(cmd.ExecuteReader());

                        For_SALITM fr = new For_SALITM();
                        // FormRep_PR frm = new FormRep_PR();

                        //
                        ReportParameterCollection rpc = new ReportParameterCollection();

                        ReportDataSource rds = new ReportDataSource("DataSetREPOZE", tbl);
                        fr.reportViewer1.LocalReport.DataSources.Clear();
                        fr.reportViewer1.LocalReport.DataSources.Add(rds);
                        rpc.Add(new ReportParameter("ReportParameter_NAMRCUSTMR", txt_cust_name.Text));
                        rpc.Add(new ReportParameter("ReportParameterDeta", date_sal.Value.ToString("yyyy-MM-dd")));
                        fr.reportViewer1.LocalReport.SetParameters(rpc);
                        fr.reportViewer1.LocalReport.Refresh();

                        fr.ShowDialog();

                    }
                   catch (Exception ex)
                   {
                       MessageBox.Show("خطا فى طباعة التقرير" + ex.ToString());
                   }

               }
               clearAlltxt();
               btn_new.Enabled = true;
               btn_save.Enabled = false;

             //   rad_cash.Checked = false;
              //  rad_bank.Checked = false;
             //   rad_atm.Checked = false;
             

                dal.Close();
                btn_new.Focus();

           //====================
           }
           catch(Exception ex)
           {
               MessageBox.Show("خطا فى الفاتورةالرئيسية", ex.ToString());
               return;
           }
       }

       private void frm_sale_Activated(object sender, EventArgs e)
       {
           
       }

        private void rad_cash_CheckedChanged(object sender, EventArgs e)
        {
          
        }

        private void checkBox_cah_MouseClick(object sender, MouseEventArgs e)
        {
            //cach = "", bank = "", atm = "";
            if (checkBox_cah.Checked == true) 
            {
                if (txt_total_fatora.Text.Trim() == string.Empty)
                {
                    MessageBox.Show("خطاء يجب تحدد قيمة الفاتوره");
                    checkBox_cah.Checked =false;
                }
                else
                {
                    cach = "كاش";
                    tex_cha.Text = txt_total_fatora.Text;
                    tex_cha.Enabled = true;
                }
                }
        }

        private void checkBox_bank_MouseClick(object sender, MouseEventArgs e)
        {
            if(checkBox_bank.Checked == true)
            {
                if (txt_total_fatora.Text.Trim() == string.Empty)
                {
                    MessageBox.Show("خطاء يجب تحدد قيمة الفاتوره");
                    checkBox_bank.Checked = false;
                }
                else
                {

                    bank = "بنكك";
                    tex_bank.Text = txt_total_fatora.Text;
                    tex_bank.Enabled = true;
                }
            }
        }

        private void checkBox_atm_MouseClick(object sender, MouseEventArgs e)
        {
            if(checkBox_atm.Checked == true)
            {
                if (txt_total_fatora.Text.Trim() == string.Empty)
                {
                    MessageBox.Show("خطاء يجب تحدد قيمة الفاتوره");
                    checkBox_atm.Checked = false;
                }
                else
                {
                    atm = "ATM";
                    tex_atm.Text = txt_total_fatora.Text;
                    tex_atm.Enabled = true;
                }
            }
        }

        private void tex_cha_TextChanged(object sender, EventArgs e)
        {
            if(tex_cha.Text.Trim() == string.Empty)
            {
                tex_cha.Text = "0";
            }
        }

        private void tex_bank_TextChanged(object sender, EventArgs e)
        {
            if(tex_bank.Text.Trim() == string.Empty)
            {
                tex_bank.Text = "0";
            }
        }

        private void tex_atm_TextChanged(object sender, EventArgs e)
        {
            if(tex_atm.Text.Trim() == string.Empty)
            {
                tex_atm.Text = "0";
            }
        }

        private void rad_bank_CheckedChanged(object sender, EventArgs e)
        {
          
        }

        private void checkBox_cah_CheckedChanged(object sender, EventArgs e)
        {
            if(checkBox_cah.Checked == false)
            {
                checkBox_cah.Checked = false;
                tex_cha.Enabled = false;
                tex_cha.Text = "0";
                cach = "";
            }
        }

        private void checkBox_bank_CheckedChanged(object sender, EventArgs e)
        {
            if(checkBox_bank.Checked == false)
            {
                checkBox_bank.Checked = false;
                tex_bank.Enabled = false;
                tex_bank.Text = "0";
                bank = "";
            }
        }

        private void checkBox_atm_CheckedChanged(object sender, EventArgs e)
        {
            if(checkBox_atm.Checked == false)
            {
                checkBox_atm.Checked = false;
                tex_atm.Enabled = false;
                tex_atm.Text = "0";
                atm = "";

            }
        }

        private void date_sal_ValueChanged(object sender, EventArgs e)
        {
            DateTime dtnow = DateTime.Now;
            DateTime dtn ;

            date_sal.Value.ToString("yyyy-MM-dd");
            dtnow.ToString("yyyy-MM-dd");
            dtn = date_sal.Value;
            TimeSpan t = dtnow.Subtract(dtn);

            //< اقل
            if (t.Days >= 3 || t.Days <= 0)
            {
               // MessageBox.Show("قيه اليوم "+t.Days);
               date_sal.Value = dtnow;
                return;
            }
           // else 
            if (dtn.Month < dtnow.Month || dtn.Month > dtnow.Month || dtn.Year < dtnow.Year || dtn.Year > dtnow.Year)
            {
              //  MessageBox.Show("قيه ذياده ");
                date_sal.Value = dtnow;
                return;
            }
        }

        private void rad_atm_CheckedChanged(object sender, EventArgs e)
        {
           
        }

        //==============================chaek from item

        public string ch_item(String searchValue)
        {

             
            int rowIndex = -1;
            foreach (DataGridViewRow row in dgvitem_sal.Rows)
            {
                if (row.Cells[1].Value.ToString().Equals(searchValue))
                {
                    rowIndex = row.Index;
                    MessageBox.Show("خطا في الصنف");
                }
                return null;
            }

            return null;

        }

        //======================
        public void Sum_qty_item()
       {
           try
           {
               if (dgvitem_sal.Rows.Count < 1)
               {
                   sumqty = "0";
               }
               else
               {
                   for (int i = 0; i < dgvitem_sal.Rows.Count; i++)
                   {
                       sumqty = (from DataGridViewRow row in dgvitem_sal.Rows
                                 where row.Cells[3].FormattedValue.ToString() != string.Empty && dgvitem_sal.Rows[i].Cells[0].Value.ToString() == row.Cells[0].FormattedValue.ToString()
                                 select Convert.ToInt32(row.Cells[3].FormattedValue)).Sum().ToString();
                   }
               }

           }
           catch { return; }
           //=======================================
       }

    }
}
