using CrystalDecisions.CrystalReports.Engine;
using Microsoft.Reporting.WinForms;
using storemedicals.allform.REPORTITEM;
using storemedicals.allform.sales.report_saler;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Web.Caching;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Rebar;

namespace storemedicals.allform.sales
{
    public partial class sals_defe : Form
    {
        Data.DataAccesLayer dal = new Data.DataAccesLayer();
      
        public sals_defe()
        {
            InitializeComponent();
            tex_bank.Enabled = false;
            tex_cha.Enabled = false;
            tex_cha.Text = "0";
            tex_bank.Text = "0";
            textBo_nunmbok.Text = "0";
            settle_accounts.Text = "0";


        }

        public void test(){

            int i = 65;
            char c = Convert.ToChar(i);
            textBo_pr_voi.Text = Convert.ToString(c);

            }

        private void getdata_sele_rest_paidl()
        {
            try
            {

                SqlCommand cmd2 = new SqlCommand("SELECT sele_rest_paid from tab_deble_paid WHERE p_id_cus = '"+ txt_cust_id.Text+ "' ", dal.con);

                dal.open();
                DataTable tbi = null;

                tbi = new DataTable();

                tbi.Load(cmd2.ExecuteReader());



                if (tbi.Rows.Count != 0)
                {
                    object sumOb;
                    sumOb = tbi.Compute("Sum(sele_rest_paid)", string.Empty);

                    txt_sele_rest_paid.Text = Convert.ToString(sumOb);

                }
                else
                {
                    txt_sele_rest_paid.Text = "0";
                }

                dal.Close();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void totalSumdgv()
        {
            try
            {
                if (dgvitem_sal.Rows.Count < 1)
                {
                    txt_cust_company.Text = "0";
                }
                else
                {

                    txt_cust_company.Text = (from DataGridViewRow row in dgvitem_sal.Rows
                                      where row.Cells[4].FormattedValue.ToString() != string.Empty
                                      select Convert.ToDouble(row.Cells[4].FormattedValue)).Sum().ToString();

                    string formatted = string.Format(CultureInfo.InvariantCulture, "{0:N0}", Convert.ToInt64(txt_cust_company.Text));
                    txt_cust_company.Text = formatted;

                }

            }
            catch { return; }

        }

        private void Updatsele_rest()
        {
            try
            {
                int tot = Convert.ToInt32(textBo_vio.Text) - Convert.ToInt32(textBo_pr_voi.Text);
                SqlCommand cmd = new SqlCommand("update tab_deble set sele_rest = '" + Convert.ToInt32(tot) + "'  where order_id = '" + Convert.ToInt32(textBox2.Text) + "' ", dal.con);
                dal.open();
                cmd.ExecuteNonQuery();
                dal.Close();
                MessageBox.Show("تمة الحفظ");



            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void getdat()
        {
            try
            {
                //dat BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' AND '" + dateTimePicker1.Value.ToString("yyyy-MM-dd") + "'

                SqlCommand cmd = new SqlCommand("SELECT id, name_cust , id_cus  , order_id ,sele_rest , dat from tab_deble WHERE sele_rest > 0 and id_cus = '" + Convert.ToInt32(txt_cust_id.Text) + "'  ORDER BY order_id ASC ", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                dgvitem_sal.DataSource = tbl;

                dal.Close();

                totalSumdgv();
            }
            catch (Exception ex)
            {
                MessageBox.Show("tab_deble   " + ex.Message);
            }
        }

        private void getdat__paid()
        {
            try
            {
                //dat BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' AND '" + dateTimePicker1.Value.ToString("yyyy-MM-dd") + "'

                SqlCommand cmd = new SqlCommand("SELECT id, p_name_cust , p_id_cus  , p_order_id ,sele_rest_paid ,cash ,bank , settle_accounts ,  num_bok , p_dat from tab_deble_paid WHERE p_dat = '" + date_sal.Value.ToString("yyyy-MM-dd") + "'  and p_id_cus = '" + Convert.ToInt32(txt_cust_id.Text) + "'  ORDER BY p_order_id ASC ", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                dataGridView1.DataSource = tbl;

                dal.Close();

                //totalSumdgv();
            }
            catch (Exception ex)
            {
                MessageBox.Show(""+ex.Message);
            }
        }


        private void sals_defe_Load(object sender, EventArgs e)
        {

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
              // txt_cust_company.Text = fm.dgv_cust.CurrentRow.Cells[6].Value.ToString();
               // txt_sal_dec.Text = "تصرف للسيد  " + txt_cust_name.Text;

            }
            catch { return; }
        }

        private void txt_cust_id_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //dat BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' AND '" + dateTimePicker1.Value.ToString("yyyy-MM-dd") + "'
                
                SqlCommand cmd = new SqlCommand("SELECT id, name_cust , id_cus  , order_id ,sele_rest , dat from tab_deble WHERE sele_rest > 0 and id_cus = '" +Convert.ToInt32( txt_cust_id.Text) +"'  ORDER BY order_id ASC ", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                dgvitem_sal.DataSource = tbl;

                dal.Close();

                totalSumdgv();

                getdata_sele_rest_paidl();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void dgvitem_sal_MouseClick(object sender, MouseEventArgs e)
        {

            if (dgvitem_sal.Rows.Count < 1)
            {
                MessageBox.Show("لا يوجد بيانات", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                return;
            }
            try
            {
                textBox2.Text = (dgvitem_sal.CurrentRow.Cells[3].Value.ToString());
                textBo_name_cus.Text = (dgvitem_sal.CurrentRow.Cells[1].Value.ToString());
                textBo_vio.Text = (dgvitem_sal.CurrentRow.Cells[4].Value.ToString());

            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btn_save_Click(object sender, EventArgs e)
        {
            if(Convert.ToInt32(textBo_pr_voi.Text) > Convert.ToInt32(textBo_vio.Text))
            {
                MessageBox.Show("قيمة السداد اكبر من رقم الفاتوره المطلوبه", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                textBo_pr_voi.Focus();
                textBo_pr_voi.SelectAll();

                return;

            }
            if (textBo_pr_voi.Text == string.Empty)
            {
                MessageBox.Show("من فضلك حدد قيمة السداد", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                textBo_pr_voi.Focus();
                textBo_pr_voi.SelectAll();

                return;
            }

            int totalsum = 0;
            totalsum = Convert.ToInt32(tex_cha.Text) + Convert.ToInt32(tex_bank.Text) + Convert.ToInt32(settle_accounts.Text);
            if(totalsum > Convert.ToInt32(textBo_pr_voi.Text))
            {
                MessageBox.Show("المبلغ اكبر من قيمة السداد", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                textBo_pr_voi.Focus();
                textBo_pr_voi.SelectAll();
                return;
            }
            if (totalsum < Convert.ToInt32(textBo_pr_voi.Text))
           {

                MessageBox.Show("المبلغ اقل من قيمة السداد", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                textBo_pr_voi.Focus();
                textBo_pr_voi.SelectAll();
                return;
            }

            try
            {
                SqlCommand cmd = new SqlCommand("INSERT INTO tab_deble_paid VALUES ('"+ textBo_name_cus.Text + "'," +
                    "'"+Convert.ToInt32 (txt_cust_id.Text)+ "' , '"+ Convert.ToInt32 (textBox2.Text) + "'," +
                    "'"+Convert.ToInt32(textBo_pr_voi.Text) +"' , '"+Convert.ToInt32(tex_cha.Text) +"'," +
                    "'"+Convert.ToInt32(tex_bank.Text) +"' , '"+Convert.ToInt32(settle_accounts.Text) +"', '"+ textBo_nunmbok.Text + "', '"+ date_sal.Value.ToString("yyyy-MM-dd") + "') "
                    , dal.con);

                dal.open();
                cmd.ExecuteNonQuery();

                dal.Close();

                Updatsele_rest();
                getdat();
                getdat__paid();
                getdata_sele_rest_paidl();

                textBox2.Text = "";
                textBo_name_cus.Text = "";
                textBo_vio.Text = "";
                textBo_pr_voi.Text = "";
                tex_cha.Text = "0";
                tex_bank.Text = "0";
                textBo_nunmbok.Text = "0";
                settle_accounts.Text = "0";
                checkBox_cah.Checked = false;
                checkBox_bank.Checked = false;
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {


                SqlCommand cmd = new SqlCommand("select name_cust , sum(sele_rest) as 'sum' from tab_deble group by id_cus , name_cust order by id_cus ", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                Form_Reoprt_tab_deble_ALL fr = new Form_Reoprt_tab_deble_ALL();
                // FormRep_PR frm = new FormRep_PR();

                ReportDataSource rds = new ReportDataSource("DataSet1", tbl);
                fr.reportViewer1.LocalReport.DataSources.Clear();
                fr.reportViewer1.LocalReport.DataSources.Add(rds);
                fr.reportViewer1.LocalReport.Refresh();

                fr.ShowDialog();

                dal.Close();

            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void button6_Click(object sender, EventArgs e)
        {
            try
            {

                SqlCommand cmd = new SqlCommand("SELECT  name_cust , order_id ,sele_rest , dat from tab_deble WHERE sele_rest > 0 and id_cus = '" + Convert.ToInt32(txt_cust_id.Text) + "'  ORDER BY order_id ASC ", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

              //  dal.Close();

                Form_tabbb_deble fr = new Form_tabbb_deble();

                ReportDataSource rds = new ReportDataSource("DataSet1", tbl);
                fr.reportViewer1.LocalReport.DataSources.Clear();
                fr.reportViewer1.LocalReport.DataSources.Add(rds);
                fr.reportViewer1.LocalReport.Refresh();

                fr.ShowDialog();

                dal.Close();


            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (txt_cust_id.Text == string.Empty)
            {
                MessageBox.Show("خطاء يجب تحديد العميل  ", "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Error);
                btn_add_cust.Focus();
                btn_add_cust.Select();
                return;
            }
            try
            {

                SqlCommand cmd = new SqlCommand("SELECT o.ored_id , o.ored_date , o.user_add ,f.order_id , f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount ,t.name_cust , t.order_id , t.sele_rest , t.dat  from itemorder o JOIN itemOrderDeail f on o.ored_id = f.order_id JOIN tab_deble t on f.order_id = t.order_id where  t.sele_rest > 0 and t.id_cus = '" + Convert.ToInt32(txt_cust_id.Text) +"' ORDER BY o.ored_date ASC ", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                //  dal.Close();

                Form_ACC fr = new Form_ACC();

                ReportDataSource rds = new ReportDataSource("DataSet1", tbl);
                ReportParameterCollection rpc = new ReportParameterCollection();

                fr.reportViewer1.LocalReport.DataSources.Clear();
                fr.reportViewer1.LocalReport.DataSources.Add(rds);
                rpc.Add(new ReportParameter("ReportParameter_pp", txt_sele_rest_paid.Text));
                rpc.Add(new ReportParameter("ReportParameter_rest", txt_cust_company.Text));
                fr.reportViewer1.LocalReport.SetParameters(rpc);
                fr.reportViewer1.LocalReport.Refresh();

                fr.ShowDialog();

                dal.Close();

             


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            /*
            try
            {

                SqlCommand cmd = new SqlCommand("SELECT o.ored_id , o.ored_date , o.user_add ,f.order_id , f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount ,t.name_cust , t.order_id , t.sele_rest , t.dat , p.p_name_cust , p.p_order_id , p.sele_rest_paid ,p.cash , p.bank , p.num_bok , p.p_dat from itemorder o JOIN itemOrderDeail f on o.ored_id = f.order_id JOIN tab_deble t on f.order_id = t.order_id JOIN tab_deble_paid p on f.order_id =  p.p_order_id where  t.sele_rest > 0 AND t.sele_rest != f.Amount and t.id_cus = '" + Convert.ToInt32(txt_cust_id.Text) + "' ORDER BY o.ored_date ASC ", dal.con);
                SqlCommand cmd2 = new SqlCommand("select p_order_id , cash , bank , num_bok , sele_rest_paid , p_dat from tab_deble_paid where p_id_cus = '"+ Convert.ToInt32(txt_cust_id.Text) + "' ", dal.con);
                dal.open();
                DataTable tbl , tbl_p = null;
                tbl = new DataTable();
                tbl_p = new DataTable();
                tbl.Load(cmd.ExecuteReader());
                tbl_p.Load(cmd2.ExecuteReader());

                //  dal.Close();

                FormACC1 fr = new FormACC1();

                ReportDataSource rds = new ReportDataSource("DataSet1", tbl);
                ReportDataSource rds2 = new ReportDataSource("DataSet2", tbl_p);
                fr.reportViewer1.LocalReport.DataSources.Clear();
                fr.reportViewer1.LocalReport.DataSources.Add(rds);
              //  fr.reportViewer1.LocalReport.DataSources.Add(rds2);
                fr.reportViewer1.LocalReport.Refresh();

                fr.ShowDialog();

                dal.Close();


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            */


            try
            {
                // 1. إعداد وتنفيذ أمر SQL لجلب البيانات
                SqlCommand cmd2 = new SqlCommand("select p_order_id , cash , bank , settle_accounts , num_bok , " +
                "sele_rest_paid , p_dat from tab_deble_paid where p_id_cus = '" + Convert.ToInt32(txt_cust_id.Text) + "' and p_dat BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' and '" + dateTimePicker1.Value.ToString("yyyy-MM-dd") + "' ORDER BY p_order_id DESC ", dal.con);

                dal.open();
                DataTable tbl2 = new DataTable();
                tbl2.Load(cmd2.ExecuteReader());
                dal.Close();

                // 2. إنشاء كائن تقرير Crystal Report وتعيين مصدر البيانات
                ReportDocument crystalReport = new CrystalReport_test();

                // تأكد من تحديث المسار/الاسم لملف .rpt الفعلي
               // crystalReport.Load("C:\\Users\\HP\\Desktop\\storemedicals\\storemedicals\\allform\\REPORTITEM\\CrystalReport_test.rpt");

                // تعيين مصدر البيانات (الـ DataTable) للتقرير
                crystalReport.SetDataSource(tbl2);

                // 3. تعيين قيم المعلمات (Parameters)

                // المعلمة 1: اسم العميل
            //    crystalReport.SetParameterValue("ReportParameter_name_cus", txt_cust_name.Text);

                // المعلمة 2: تاريخ البدء
              //  crystalReport.SetParameterValue("ReportParameterb_DAT", dateTimePicker_s.Value.ToString("yyyy-MM-dd"));

                // المعلمة 3: تاريخ الانتهاء
                //crystalReport.SetParameterValue("ReportParameter_En_date", dateTimePicker1.Value.ToString("yyyy-MM-dd"));

                // 4. عرض التقرير في نموذج العارض
                Form_CrystalReport fr = new Form_CrystalReport();

                // افترض أن اسم الـ CrystalReportViewer في FormRepPBetwen هو crystalReportViewer1
                fr.crystalReportViewer1.ReportSource = crystalReport;
                fr.ShowDialog();
            }
            catch (Exception ex)
            {
                // التعامل مع الأخطاء
                MessageBox.Show("حدث خطأ: " + ex.Message);
            }



        }

        private void button4_Click(object sender, EventArgs e)
        {
            if(txt_cust_id.Text == string.Empty)
            {
                MessageBox.Show("خطاء يجب تحديد العميل  ", "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Error);
                btn_add_cust.Focus();
                btn_add_cust.Select();
                return;
            }

            try
            {

                //  SqlCommand cmd = new SqlCommand("SELECT r.ored_id , r.ored_date , r.user_add ,f.order_id , f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount ,t.name_cust , t.order_id , t.sele_rest , t.dat , p.p_name_cust , p.p_order_id , p.sele_rest_paid ,p.cash , p.bank , p.num_bok , p.p_dat from itemorder o JOIN itemOrderDeail f on o.ored_id = f.order_id JOIN tab_deble t on f.order_id = t.order_id JOIN tab_deble_paid p on f.order_id =  p.p_order_id where  t.sele_rest > 0 AND t.sele_rest != f.Amount and t.id_cus = '" + Convert.ToInt32(txt_cust_id.Text) + "' ORDER BY o.ored_date ASC ", dal.con);
                SqlCommand cmd = new SqlCommand("SELECT o.ored_id , o.ored_date , o.cust_id ,f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount ,t.sele_rest from itemorder o JOIN itemOrderDeail f on o.ored_id = f.order_id JOIN tab_deble t  on o.ored_id = t.order_id where o.cust_id = '" + txt_cust_id.Text+ "' AND  t.sele_rest > 0  ", dal.con);
                SqlCommand cmd2 = new SqlCommand("select p_order_id , cash , bank , settle_accounts , num_bok , " +
                "sele_rest_paid , p_dat from tab_deble_paid where p_id_cus = '"+ Convert.ToInt32(txt_cust_id.Text) + "' ", dal.con);
                dal.open();
                DataTable tbl , tbl2 = null;
                tbl = new DataTable();
                tbl2 = new DataTable();
                tbl.Load(cmd.ExecuteReader());
                 tbl2.Load(cmd2.ExecuteReader());

                //  dal.Close();

                //ReportParameter_total

                Form1_T fr = new Form1_T();

                  ReportDataSource rds = new ReportDataSource("DataSet1", tbl);
                ReportDataSource rds2 = new ReportDataSource("DataSet2", tbl2);
                ReportParameterCollection rpc = new ReportParameterCollection();

                fr.reportViewer1.LocalReport.DataSources.Clear();
                   fr.reportViewer1.LocalReport.DataSources.Add(rds);
                fr.reportViewer1.LocalReport.DataSources.Add(rds2);

                rpc.Add(new ReportParameter("ReportParameter_name_cus", txt_cust_name.Text));
                rpc.Add(new ReportParameter("ReportParameter_total", txt_cust_company.Text));
                fr.reportViewer1.LocalReport.SetParameters(rpc);
                fr.reportViewer1.LocalReport.Refresh();

                   fr.ShowDialog();

                dal.Close();


            }
            catch (Exception ex)
            {
                MessageBox.Show("iiiiiiii"+"\n"+ex.Message);
            }
        }

        private void checkBox_cah_MouseClick(object sender, MouseEventArgs e)
        {
            if (checkBox_cah.Checked == true)
            {
                if (textBo_pr_voi.Text.Trim() == string.Empty)
                {
                    MessageBox.Show("خطاء يجب تحدد قيمة الفاتوره");
                    checkBox_cah.Checked = false;
                }
                else
                {
                  
                    tex_cha.Text = textBo_pr_voi.Text;
                    tex_cha.Enabled = true;
                }
            }
        }

        private void checkBox_bank_MouseClick(object sender, MouseEventArgs e)
        {
            if (checkBox_bank.Checked == true)
            {
                if (textBo_pr_voi.Text.Trim() == string.Empty)
                {
                    MessageBox.Show("خطاء يجب تحدد قيمة الفاتوره");
                    checkBox_bank.Checked = false;
                }
                else
                {

                    tex_bank.Text = textBo_pr_voi.Text;
                    tex_bank.Enabled = true;
                }
            }
        }

        private void checkBox_cah_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox_cah.Checked == false)
            {
                checkBox_cah.Checked = false;
                tex_cha.Enabled = false;
                tex_cha.Text = "0";
               
            }
        }

        private void checkBox_bank_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox_bank.Checked == false)
            {
                checkBox_bank.Checked = false;
                tex_bank.Enabled = false;
                tex_bank.Text = "0";
               
            }
        }

        private void label9_Click(object sender, EventArgs e)
        {

        }

        private void button5_Click_1(object sender, EventArgs e)
        {
            if (txt_cust_id.Text == string.Empty)
            {
                MessageBox.Show("خطاء يجب تحديد العميل  ", "تنبية", MessageBoxButtons.OK, MessageBoxIcon.Error);
                btn_add_cust.Focus();
                btn_add_cust.Select();
                return;
            }

            try
            {

                SqlCommand cmd2 = new SqlCommand("select p_order_id , cash , bank , settle_accounts , num_bok , " +
               "sele_rest_paid , p_dat from tab_deble_paid where p_id_cus = '" + Convert.ToInt32(txt_cust_id.Text) + "' and p_dat BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' and '"+ dateTimePicker1.Value.ToString("yyyy-MM-dd") + "' ORDER BY p_order_id DESC ", dal.con);
                dal.open();
                DataTable tbl2 = null;
                tbl2 = new DataTable();
                tbl2.Load(cmd2.ExecuteReader());

                FormRepPBetwen fr = new FormRepPBetwen();


              
                ReportDataSource rds2 = new ReportDataSource("DataSetBetween", tbl2);
                ReportParameterCollection rpc = new ReportParameterCollection();

                fr.reportViewer1.LocalReport.DataSources.Clear();
                fr.reportViewer1.LocalReport.DataSources.Add(rds2);

                rpc.Add(new ReportParameter("ReportParameter_name_cus", txt_cust_name.Text));
                rpc.Add(new ReportParameter("ReportParameterb_DAT", dateTimePicker_s.Value.ToString("yyyy-MM-dd")));
                rpc.Add(new ReportParameter("ReportParameter_En_date", dateTimePicker1.Value.ToString("yyyy-MM-dd")));

                fr.reportViewer1.LocalReport.SetParameters(rpc);
                fr.reportViewer1.LocalReport.Refresh();
                fr.ShowDialog();

                dal.Close();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }

        private void settle_accounts_KeyPress(object sender, KeyPressEventArgs e)
        {
            //TextBox textBox = (TextBox)sender;

            // السماح بالأرقام، والنقطة، ومفاتيح التحكم
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // السماح بنقطة واحدة فقط
            if (e.KeyChar == '.' && settle_accounts.Text.Contains('.'))
            {
                e.Handled = true;
            }
        }

        private void tex_bank_KeyPress(object sender, KeyPressEventArgs e)
        {
         //   TextBox textBox = (TextBox)sender;

            // السماح بالأرقام، والنقطة، ومفاتيح التحكم
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // السماح بنقطة واحدة فقط
            if (e.KeyChar == '.' && tex_bank.Text.Contains('.'))
            {
                e.Handled = true;
            }
        }

        private void tex_cha_KeyPress(object sender, KeyPressEventArgs e)
        {
            //TextBox textBox = (TextBox)sender;

            // السماح بالأرقام، والنقطة، ومفاتيح التحكم
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // السماح بنقطة واحدة فقط
            if (e.KeyChar == '.' && tex_cha.Text.Contains('.'))
            {
                e.Handled = true;
            }
        }

        private void textBo_pr_voi_KeyPress(object sender, KeyPressEventArgs e)
        {
          //  TextBox textBox = (TextBox)sender;

            // السماح بالأرقام، والنقطة، ومفاتيح التحكم
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // السماح بنقطة واحدة فقط
            if (e.KeyChar == '.' && textBo_pr_voi.Text.Contains('.'))
            {
                e.Handled = true;
            }
        }
    }
}
