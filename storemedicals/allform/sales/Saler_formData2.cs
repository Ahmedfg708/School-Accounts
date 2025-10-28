using Microsoft.Reporting.WinForms;
using storemedicals.allform.REPORTITEM;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using WIA;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace storemedicals.allform.sales
{
    public partial class Saler_formData2 : Form
    {

        Data.DataAccesLayer dal = new Data.DataAccesLayer();

        int id_studan = 0;

        string idList = "";
        string id_item = "";

        ReportDataSource rds = null;




        public Saler_formData2()
        {
            InitializeComponent();

            foreach (DataGridViewColumn col in dgvitem.Columns)

            {

                col.DataPropertyName = col.Name.Replace("col_", "");

            }

            // foreach (DataGridViewColumn col in dataGVINVE.Columns)

            //   {

            //     col.DataPropertyName = col.Name.Replace("col_", "");

            //  }

            GetstudanAll();
            GetstudanAll___();

        }

        public void getMone()
        {
            List<int> idor = new List<int>();

            for (int i = 0; i < dgvitem.Rows.Count; i++)
            {


                idor.Add(Convert.ToInt32(this.dgvitem.Rows[i].Cells[1].Value.ToString()));

            }

               

            try
            {

                SqlCommand cmd = new SqlCommand("SELECT ITEM_NAME_AR , ITEM_ID  FROM ITEMS", dal.con);
                dal.open();

                SqlDataReader drd = cmd.ExecuteReader();

                while (drd.Read())
                {
                    string id = "";
                    comBoxNamStudan.Items.Add(drd["ITEM_NAME_AR"].ToString());
                    id = drd["ITEM_ID"].ToString();
                    id_studan = Convert.ToInt32(id);
                }

                drd.Close();
                dal.Close();

                

            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        public void GetstudanAll()
        {
            try
            {

                SqlCommand cmd = new SqlCommand("SELECT ITEM_NAME_AR , ITEM_ID  FROM ITEMS", dal.con);
                dal.open();

                SqlDataReader drd = cmd.ExecuteReader();

                while (drd.Read())
                {
                    string id = "";
                    comBoxNamStudan.Items.Add(drd["ITEM_NAME_AR"].ToString());
                    id = drd["ITEM_ID"].ToString();
                    id_studan = Convert.ToInt32(id);
                }

                drd.Close();
                dal.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        public void GetstudanAll___()
        {
            try
            {

                SqlCommand cmd = new SqlCommand("SELECT ITEM_NAME_AR , ITEM_ID  FROM ITEMS", dal.con);
                dal.open();

                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                comBoxNamStudan.Items.Add(tbl.Rows[0][0].ToString());

               // string id = tbl.Rows[0][1].ToString();
             //   MessageBox.Show(id);

                dal.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        public void getAllDataTYPMON()
        {

            List<string> idor = new List<string>();
            string paramList = "";

            for (int i = 0; i < dgvitem.Rows.Count; i++)
            {
                if (dgvitem.Rows[i].Cells[1].Value != null)
                    idor.Add(dgvitem.Rows[i].Cells[1].Value.ToString());
            }

            if (idor.Count == 0)
            {
                MessageBox.Show("لا توجد بيانات!");
                paramList = "0";
                
            }

            // تجهيز قائمة الـ Parameters
             paramList = string.Join(",", idor.Select((id, index) => "@id" + index));

            SqlCommand cmd = new SqlCommand(
                $"SELECT mo_cach AS 'قيمة الكاش', mo_bank AS 'قيمة بنكك', nuber_bokk AS 'رقم العملية', mo_atm AS 'إيصال' " +
                $"FROM typ_money " +
                $"WHERE order_id IN ({paramList}) AND dat BETWEEN @dateStart AND @dateEnd " +
                $"ORDER BY order_id ASC", dal.con);

            // إضافة قيم الـ Parameters
            for (int i = 0; i < idor.Count; i++)
            {
                cmd.Parameters.AddWithValue("@id" + i, idor[i]);
            }

            cmd.Parameters.AddWithValue("@dateStart", dateTimePicker_s.Value.Date);
            cmd.Parameters.AddWithValue("@dateEnd", dateTimePicker1.Value.Date);

            dal.open();

            DataTable tbl = new DataTable();
            tbl.Load(cmd.ExecuteReader());
            dataGridView1.DataSource = tbl;
            rds = new ReportDataSource("DataSet1", tbl);

            dal.Close();

            totalCACH();
            totalBANKK();

        }

        public void getAllDataTYPMONDATA()
        {
            try
            {
                SqlCommand cmd = new SqlCommand("SELECT mo_cach AS \"قيمة الكاش\", mo_bank AS \"قيمة بنكك\" , mo_atm AS \"قيمة ATM\" from typ_money  ORDER BY order_id ASC", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                dataGridView1.DataSource = tbl;

                dal.Close();

                totalCACH();
                totalBANKK();
               // totalATM();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }



        public void getTOTALDATA()
        {
            /*
            try
            {
                SqlCommand cmd = new SqlCommand("select  ty_cach,  SUM(mo_cach) total_cach, ty_bank  ,SUM(mo_bank) total_bank ,ty_atm , SUM(mo_bank) total_atm ,dat from typ_money where dat BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' AND '" + dateTimePicker1.Value.ToString("yyyy-MM-dd") + "' GROUP BY ty_cach , dat ,ty_bank ,ty_atm ", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                dataGVINVE.DataSource = tbl;

                dal.Close();

            
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            */
        }


        private void totalCACH()
        {

            try
            {

                if (dataGridView1.Rows.Count < 0)
                {
                    textBox3.Text = "0";
                }
                else
                {

                    textBox3.Text = (from DataGridViewRow row in dataGridView1.Rows
                                     where row.Cells[0].FormattedValue.ToString() != string.Empty
                                     select Convert.ToDouble(row.Cells[0].FormattedValue)).Sum().ToString();

                    string formatted = string.Format(CultureInfo.InvariantCulture, "{0:N0}", Convert.ToInt64(textBox3.Text));
                    textBox3.Text = formatted;

                   

                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }

        private void totalBANKK()
        {

            try
            {

                if (dataGridView1.Rows.Count < 0)
                {
                    textBox3.Text = "0";
                }
                else
                {

                    textBox2.Text = (from DataGridViewRow row in dataGridView1.Rows
                                     where row.Cells[1].FormattedValue.ToString() != string.Empty
                                     select Convert.ToDouble(row.Cells[1].FormattedValue)).Sum().ToString();

                    string formatted = string.Format(CultureInfo.InvariantCulture, "{0:N0}", Convert.ToInt64(textBox2.Text));
                    textBox2.Text = formatted;

                    

                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }

        private void totalATM()
        {

            try
            {


                if (dataGridView1.Rows.Count < 0)
                {
                    textBox1.Text = "0";
                }
                else
                {

                    textBox1.Text = (from DataGridViewRow row in dataGridView1.Rows
                                     where row.Cells[2].FormattedValue.ToString() != string.Empty
                                     select Convert.ToDouble(row.Cells[2].FormattedValue)).Sum().ToString();

                    string formatted = string.Format(CultureInfo.InvariantCulture, "{0:N0}", Convert.ToInt64(textBox1.Text));
                    textBox1.Text = formatted;

                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }



        public void getAllData()
        {
            try
            {
                SqlCommand cmd = new SqlCommand("SELECT o.ored_date , f.order_id  ,f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount  ,o.user_add FROM dbo.itemOrderDeail f JOIN dbo.itemorder o ON  f.order_id=o.ored_id", dal.con);
                dal.open();
                DataTable tbl = null;
                tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());

                dgvitem.DataSource = tbl;


                dal.Close();
                // sumDataGrad();
                totalSumdgv();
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
                if (dgvitem.Rows.Count < 1)
                {
                    tex_Total.Text = "0";
                }
                else
                {

                    tex_Total.Text = (from DataGridViewRow row in dgvitem.Rows
                                      where row.Cells[5].FormattedValue.ToString() != string.Empty
                                      select Convert.ToDouble(row.Cells[5].FormattedValue)).Sum().ToString();

                    string formatted = string.Format(CultureInfo.InvariantCulture, "{0:N0}", Convert.ToInt64(tex_Total.Text));
                    tex_Total.Text = formatted;

                   // double toa = Convert.ToDouble(tex_Total.Text) - Convert.ToDouble(textBox4.Text);
                    string formattedt = string.Format(CultureInfo.InvariantCulture, "{0:N0}", tex_Total.Text);
                    textBoxTOtal.Text = formattedt;

                }

            }
            catch { return; }

        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
        }

        private void comboBox1_KeyPress(object sender, KeyPressEventArgs e)
        {  
        }

        private void button2_Click(object sender, EventArgs e)
        {
            //OR o.ored_date BETWEEN '"+ dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' AND '"+ dateTimePicker1.Value.ToString("yyyy-MM-dd") + "'
            /*
                        try
                        {
                            SqlCommand cmd = new SqlCommand("SELECT o.cust_id , o.ored_date , f.order_id  ,f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount  ,o.user_add FROM dbo.itemOrderDeail f JOIN dbo.itemorder o ON  f.order_id=o.ored_id  WHERE  o.cust_id = '" + id_custmer + "' AND  o.ored_date BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' AND '" + dateTimePicker1.Value.ToString("yyyy-MM-dd") + "'  ", dal.con);
                            dal.open();
                            DataTable tbl = null;
                            tbl = new DataTable();
                            tbl.Load(cmd.ExecuteReader());

                            dgvitem.DataSource = tbl;


                            dal.Close();
                            // sumDataGrad();
                            totalSumdgv();
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(ex.Message);
                        }
                        */

            frm_itemList fm = new frm_itemList();
            fm.ShowDialog();
            try
            {
                id_item = fm.dgvitem.CurrentRow.Cells[0].Value.ToString();

                textBox_numberid.Text = fm.dgvitem.CurrentRow.Cells[1].Value.ToString();

            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message);

                return;
            }



        }

        private void btn_new_Click(object sender, EventArgs e)
        {
            getAllData();
            getAllDataTYPMONDATA();
        }

        private void btn_exit_Click(object sender, EventArgs e)
        {
            this.Close();
        }



        private void button3_Click(object sender, EventArgs e)
        {
            if(comBoxNamStudan.SelectedIndex == -1 && textBox_numberid.Text.Trim() == string.Empty)
            {
                MessageBox.Show("من فضلك حدد اسم الطالب او عن طريق رقم الكود", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                return;
            }
            try
            {
                SqlCommand cmd = new SqlCommand("SELECT o.ored_date , f.order_id  ,f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount  ,o.user_add FROM itemOrderDeail f JOIN dbo.itemorder o ON  f.order_id=o.ored_id  WHERE o.ored_date BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' AND '" + dateTimePicker1.Value.ToString("yyyy-MM-dd") + "' AND f.ITEM_NAME_AR ='"+ textBox_numberid.Text+ "'  ORDER BY f.order_id ASC ", dal.con);
                SqlCommand cmd2 = new SqlCommand("SELECT ITEM_COUNT from ITEMS WHERE ITEM_ID = '"+Convert.ToInt32(id_item) +"'  ", dal.con);

                //OR f.item_id = '"+ textBox_numberid.Text+ "'
                dal.open();
                DataTable tbl = null , tbiEX;
                tbl = new DataTable();
                tbiEX = new DataTable();


                tbl.Load(cmd.ExecuteReader());
                tbiEX.Load(cmd2.ExecuteReader());

                dgvitem.DataSource = tbl;

                if (tbiEX.Rows.Count != 0)
                {
                    object sumOb;
                    sumOb = tbiEX.Compute("Sum(ITEM_COUNT)", string.Empty);

                    textBox1.Text = Convert.ToString(sumOb);

                    string formatted_textBox1 = string.Format(CultureInfo.InvariantCulture, "{0:N0}", Convert.ToInt64(textBox1.Text));
                    textBox1.Text = formatted_textBox1;




                }
                else
                {
                    textBox1.Text = "0";
                }


                dal.Close();
                // sumDataGrad();
                totalSumdgv();
                getAllDataTYPMON();

                
               // getTOTALDATA();


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            try
            {
                FormRep_PR frm = new FormRep_PR();

                ReportDataSource rds = new ReportDataSource("DataSetORDER", dgvitem.DataSource);
                frm.reportViewer1.LocalReport.DataSources.Clear();
                frm.reportViewer1.LocalReport.DataSources.Add(rds);
                frm.reportViewer1.LocalReport.Refresh();

                frm.ShowDialog();

            }
            catch (Exception ex)
            {
                MessageBox.Show("خطاء في الطباعة \n" + ex.Message);
            }
        }

        private void dateTimePicker_s_ValueChanged(object sender, EventArgs e)
        {
            button3.PerformClick();
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            button3.PerformClick();
        }

        private void btn_print_one_Click(object sender, EventArgs e)
        {
            //
            if (dgvitem.Rows.Count < 1)
            {
                MessageBox.Show("لا يوجد بيانات الي الطباع", "تنبية ", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                return;
            }

          

            try
            {


                SqlCommand cmd = new SqlCommand("SELECT f.item_id , o.ored_date , f.order_id  ,f.ITEM_NAME_AR , f.ITEM_COUNT , f.ITEM_PRIC , f.Amount  ,o.user_add FROM itemOrderDeail f JOIN dbo.itemorder o ON  f.order_id=o.ored_id  WHERE o.ored_date BETWEEN '" + dateTimePicker_s.Value.ToString("yyyy-MM-dd") + "' AND '" + dateTimePicker1.Value.ToString("yyyy-MM-dd") + "' AND f.ITEM_NAME_AR ='" + textBox_numberid.Text + "'  ORDER BY f.order_id ASC ", dal.con);

                dal.open();
                DataTable tbl = new DataTable();
                tbl.Load(cmd.ExecuteReader());
                dal.Close();
                getAllDataTYPMON();
                Form_REP_DATE_BETT fr = new Form_REP_DATE_BETT();

                rds = new ReportDataSource("DataSet1", tbl);
                fr.reportViewer1.LocalReport.DataSources.Clear();
                fr.reportViewer1.LocalReport.DataSources.Add(rds);
                fr.reportViewer1.LocalReport.Refresh();

                ReportParameterCollection rpc = new ReportParameterCollection();

                rpc.Add(new ReportParameter("ReportParametedata", dateTimePicker_s.Value.ToString("yyyy-MM-dd")));
                rpc.Add(new ReportParameter("ReportParametedataen", dateTimePicker1.Value.ToString("yyyy-MM-dd")));

                rpc.Add(new ReportParameter("ReportParameterTOTALALL", textBoxTOtal.Text));
                rpc.Add(new ReportParameter("ReportParameter_mtba", textBox1.Text)); 
                fr.reportViewer1.LocalReport.SetParameters(rpc);
                fr.reportViewer1.RefreshReport();

                fr.ShowDialog();


                // FormRep_PR frm = new FormRep_PR();



            }
            catch (Exception ex)
            {
                MessageBox.Show("خطاء في الطباعة \n" + ex.Message);
            }
            //END
        }

        private void Saler_formData2_Load(object sender, EventArgs e)
        {

        }
    }
}
