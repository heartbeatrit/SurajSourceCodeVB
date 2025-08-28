using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;

namespace RTEvents
{
    public partial class RTEventsMain : Form
    {
        string mServer, mNature001, mnTfatSet, mTmpTable,  mTime, mCurrTime, mCurrDate, mCurrDay;
        DateTime mDate;
        SqlConnection conn = new SqlConnection();
        public RTEventsMain()
        {
            InitializeComponent();
        }

        public zkemkeeper.CZKEMClass axCZKEM1 = new zkemkeeper.CZKEMClass();


        #region Communication
        private bool bIsConnected = false;
        private int iMachineNumber = 1;

        private void btnConnect_Click(object sender, EventArgs e)
        {

        }

        private void btnRsConnect_Click(object sender, EventArgs e)
        {

        }

        #endregion

        #region RealTime Events

        private void axCZKEM1_OnFinger()
        {
            lbRTShow.Items.Add("RTEvent OnFinger Has been Triggered");
        }

        private void axCZKEM1_OnVerify(int iUserID)
        {
            lbRTShow.Items.Add("RTEvent OnVerify Has been Triggered,Verifying...");
            if (iUserID != -1)
            {
                lbRTShow.Items.Add("Verified OK,the UserID is " + iUserID.ToString());
            }
            else
            {
                lbRTShow.Items.Add("Verified Failed... ");
            }
        }

        private void axCZKEM1_OnAttTransactionEx(string sEnrollNumber, int iIsInValid, int iAttState, int iVerifyMethod, int iYear, int iMonth, int iDay, int iHour, int iMinute, int iSecond, int iWorkCode)
        {
            Grid.Columns[0].HeaderText = "";
            Grid.Columns[1].HeaderText = "Emp Id";
            Grid.Columns[2].HeaderText = "Date";
            Grid.Columns[3].HeaderText = "Time";
            Grid.Columns[0].Width = 0;

            string[] row = new string[] { "", sEnrollNumber, iDay.ToString() + "-" + iMonth.ToString() + "-" + iYear.ToString(), iHour.ToString() + ":" + iMinute.ToString() + ":" + iSecond.ToString() };
            Grid.Rows.Add(row);

            int mUserId=Convert.ToInt32(sEnrollNumber);
            string emp = sEnrollNumber ;
            string dt = iDay.ToString() + "-" + iMonth.ToString() + "-" + iYear.ToString();
            string abc = Convert.ToDateTime(dt).ToString("yyyy-MM-dd");
            mDate = Convert.ToDateTime(abc);

            string tm = iHour.ToString() + ":" + iMinute.ToString() + ":" + iSecond.ToString();
            mTime = Convert.ToDateTime(tm).ToString();

            mCurrDay = System.DateTime.Now.DayOfWeek.ToString();

            DateTime date = DateTime.Parse("" + System.DateTime.Now.AddDays(-1));
            mCurrDate = date.ToString("yyyy-MM-dd");
            try
                        {
                            conn.Open();
                            SqlDataAdapter da = new SqlDataAdapter();
                            

                            String insertData = "insert into [TmpAttData] (EmpId,ADate,ITime1,Flag) " +
                                                "VALUES ('" + emp + "','" + mDate + "','" + mTime + "','')";

                            SqlCommand cmd = new SqlCommand(insertData, conn);

                            da.InsertCommand = cmd;
                            cmd.ExecuteNonQuery();
                            cmd.Dispose();
                            conn.Close();
                        }
                        catch
                        {
                            lblMessage.Visible = false;
                        }
                       conn.Close();    
        }

        private void axCZKEM1_OnFingerFeature(int iScore)
        {
            if (iScore < 0)
            {
                lbRTShow.Items.Add("The quality of your fingerprint is poor");
            }
            else
            {
                lbRTShow.Items.Add("RTEvent OnFingerFeature Has been Triggered...Score:　" + iScore.ToString());
            }
        }

        private void axCZKEM1_OnEnrollFingerEx(string sEnrollNumber, int iFingerIndex, int iActionResult, int iTemplateLength)
        {
            if (iActionResult == 0)
            {
                lbRTShow.Items.Add("RTEvent OnEnrollFigerEx Has been Triggered....");
                lbRTShow.Items.Add(".....UserID: " + sEnrollNumber + " Index: " + iFingerIndex.ToString() + " tmpLen: " + iTemplateLength.ToString());
            }
            else
            {
                lbRTShow.Items.Add("RTEvent OnEnrollFigerEx Has been Triggered Error,actionResult=" + iActionResult.ToString());
            }
        }

        private void axCZKEM1_OnDeleteTemplate(int iEnrollNumber, int iFingerIndex)
        {
            lbRTShow.Items.Add("RTEvent OnDeleteTemplate Has been Triggered...");
            lbRTShow.Items.Add("...UserID=" + iEnrollNumber.ToString() + " FingerIndex=" + iFingerIndex.ToString());
        }

        private void axCZKEM1_OnNewUser(int iEnrollNumber)
        {
            lbRTShow.Items.Add("RTEvent OnNewUser Has been Triggered...");
            lbRTShow.Items.Add("...NewUserID=" + iEnrollNumber.ToString());
        }

        private void axCZKEM1_OnHIDNum(int iCardNumber)
        {
            lbRTShow.Items.Add("RTEvent OnHIDNum Has been Triggered...");
            lbRTShow.Items.Add("...Cardnumber=" + iCardNumber.ToString());
        }

        private void axCZKEM1_OnAlarm(int iAlarmType, int iEnrollNumber, int iVerified)
        {
            lbRTShow.Items.Add("RTEvnet OnAlarm Has been Triggered...");
            lbRTShow.Items.Add("...AlarmType=" + iAlarmType.ToString());
            lbRTShow.Items.Add("...EnrollNumber=" + iEnrollNumber.ToString());
            lbRTShow.Items.Add("...Verified=" + iVerified.ToString());
        }

        private void axCZKEM1_OnDoor(int iEventType)
        {
            lbRTShow.Items.Add("RTEvent Ondoor Has been Triggered...");
            lbRTShow.Items.Add("...EventType=" + iEventType.ToString());
        }

        private void axCZKEM1_OnEmptyCard(int iActionResult)
        {
            lbRTShow.Items.Add("RTEvent OnEmptyCard Has been Triggered...");
            if (iActionResult == 0)
            {
                lbRTShow.Items.Add("...Empty Mifare Card OK");
            }
            else
            {
                lbRTShow.Items.Add("...Empty Failed");
            }
        }

        private void axCZKEM1_OnWriteCard(int iEnrollNumber, int iActionResult, int iLength)
        {
            lbRTShow.Items.Add("RTEvent OnWriteCard Has been Triggered...");
            if (iActionResult == 0)
            {
                lbRTShow.Items.Add("...Write Mifare Card OK");
                lbRTShow.Items.Add("...EnrollNumber=" + iEnrollNumber.ToString());
                lbRTShow.Items.Add("...TmpLength=" + iLength.ToString());
            }
            else
            {
                lbRTShow.Items.Add("...Write Failed");
            }
        }

        private void rtTimer_Tick(object sender, EventArgs e)
        {
            if (axCZKEM1.ReadRTLog(iMachineNumber))
            {
                while (axCZKEM1.GetRTLog(iMachineNumber))
                {
                    ;
                }
            }
        }

        #endregion

        private void pictureBox1_Click(object sender, EventArgs e)
        {

        }

        private void lbRTShow_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void RTEventsMain_Load(object sender, EventArgs e)
        {
            string conStr = @"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\GeneralData.mdb;user id=;password=; Persist Security Info=False;";
            OleDbConnection con = new OleDbConnection(conStr);

            try
            {
                con.Open();
                OleDbCommand cmd1 = new OleDbCommand("Select * from Sqlserver", con);
                OleDbDataReader dr = cmd1.ExecuteReader();

                if (dr.Read())
                {
                    mServer = dr["servername"].ToString();
                    mNature001 = dr["nature001"].ToString();
                    mnTfatSet = dr["nTfatset"].ToString();
                }
                con.Close();
            }
            catch (Exception ex)
            {
                lblMessage.Visible = true;
            }

            conn.ConnectionString =
            "Data Source=" + mServer + ";" +
            "Initial Catalog=" + mNature001 + ";" +
            "User id=sa;" +
            "Password=;";


            try
            {
                conn.Open();
                SqlCommand cmd11 = new SqlCommand("Select name from sysobjects where name like '%TmpAttData%'", conn);
                SqlDataReader dr1 = cmd11.ExecuteReader();
                cmd11.Dispose();
                if (dr1.Read())
                {
                    mTmpTable = dr1["name"].ToString();
                }
                else
                {
                    dr1.Close();
                    SqlDataAdapter da1 = new SqlDataAdapter();

                    String insertData1 = "Create table TmpAttData (EmpId varchar(6),ADate datetime,ITime1 datetime,ITime2 datetime,ITime3 datetime,ITime4 datetime,ITime5 datetime,OTime1 datetime,OTime2 datetime,OTime3 datetime,OTime4 datetime,OTime5 datetime,Flag varchar(6)) ";

                    SqlCommand cmd1 = new SqlCommand(insertData1, conn);

                    da1.InsertCommand = cmd1;
                    cmd1.ExecuteNonQuery();
                    cmd1.Dispose();
                }
                conn.Close();
            }
            catch
            {
                lblMessage.Visible = false;
            }
        }

        private void btnConnect_Click_1(object sender, EventArgs e)
        {
            if (txtIP.Text.Trim() == "" || txtPort.Text.Trim() == "")
            {
                MessageBox.Show("IP and Port cannot be null", "Error");
                return;
            }
            int idwErrorCode = 0;

            Cursor = Cursors.WaitCursor;
            if (btnConnect.Text == "DisConnect")
            {
                axCZKEM1.Disconnect();

                this.axCZKEM1.OnFinger -= new zkemkeeper._IZKEMEvents_OnFingerEventHandler(axCZKEM1_OnFinger);
                this.axCZKEM1.OnVerify -= new zkemkeeper._IZKEMEvents_OnVerifyEventHandler(axCZKEM1_OnVerify);
                this.axCZKEM1.OnAttTransactionEx -= new zkemkeeper._IZKEMEvents_OnAttTransactionExEventHandler(axCZKEM1_OnAttTransactionEx);
                this.axCZKEM1.OnFingerFeature -= new zkemkeeper._IZKEMEvents_OnFingerFeatureEventHandler(axCZKEM1_OnFingerFeature);
                this.axCZKEM1.OnEnrollFingerEx -= new zkemkeeper._IZKEMEvents_OnEnrollFingerExEventHandler(axCZKEM1_OnEnrollFingerEx);
                this.axCZKEM1.OnDeleteTemplate -= new zkemkeeper._IZKEMEvents_OnDeleteTemplateEventHandler(axCZKEM1_OnDeleteTemplate);
                this.axCZKEM1.OnNewUser -= new zkemkeeper._IZKEMEvents_OnNewUserEventHandler(axCZKEM1_OnNewUser);
                this.axCZKEM1.OnHIDNum -= new zkemkeeper._IZKEMEvents_OnHIDNumEventHandler(axCZKEM1_OnHIDNum);
                this.axCZKEM1.OnAlarm -= new zkemkeeper._IZKEMEvents_OnAlarmEventHandler(axCZKEM1_OnAlarm);
                this.axCZKEM1.OnDoor -= new zkemkeeper._IZKEMEvents_OnDoorEventHandler(axCZKEM1_OnDoor);
                this.axCZKEM1.OnWriteCard -= new zkemkeeper._IZKEMEvents_OnWriteCardEventHandler(axCZKEM1_OnWriteCard);
                this.axCZKEM1.OnEmptyCard -= new zkemkeeper._IZKEMEvents_OnEmptyCardEventHandler(axCZKEM1_OnEmptyCard);

                bIsConnected = false;
                btnConnect.Text = "Connect";
                lblState.Text = "Current State:DisConnected";
                Cursor = Cursors.Default;
                return;
            }

            bIsConnected = axCZKEM1.Connect_Net(txtIP.Text, Convert.ToInt32(txtPort.Text));

            if (bIsConnected == true)
            {
                btnConnect.Text = "DisConnect";
                btnConnect.Refresh();
                lblState.Text = "Current State:Connected";
                iMachineNumber = 1;
                if (axCZKEM1.RegEvent(iMachineNumber, 65535))
                {
                    this.axCZKEM1.OnFinger += new zkemkeeper._IZKEMEvents_OnFingerEventHandler(axCZKEM1_OnFinger);
                    this.axCZKEM1.OnVerify += new zkemkeeper._IZKEMEvents_OnVerifyEventHandler(axCZKEM1_OnVerify);
                    this.axCZKEM1.OnAttTransactionEx += new zkemkeeper._IZKEMEvents_OnAttTransactionExEventHandler(axCZKEM1_OnAttTransactionEx);
                    this.axCZKEM1.OnFingerFeature += new zkemkeeper._IZKEMEvents_OnFingerFeatureEventHandler(axCZKEM1_OnFingerFeature);
                    this.axCZKEM1.OnEnrollFingerEx += new zkemkeeper._IZKEMEvents_OnEnrollFingerExEventHandler(axCZKEM1_OnEnrollFingerEx);
                    this.axCZKEM1.OnDeleteTemplate += new zkemkeeper._IZKEMEvents_OnDeleteTemplateEventHandler(axCZKEM1_OnDeleteTemplate);
                    this.axCZKEM1.OnNewUser += new zkemkeeper._IZKEMEvents_OnNewUserEventHandler(axCZKEM1_OnNewUser);
                    this.axCZKEM1.OnHIDNum += new zkemkeeper._IZKEMEvents_OnHIDNumEventHandler(axCZKEM1_OnHIDNum);
                    this.axCZKEM1.OnAlarm += new zkemkeeper._IZKEMEvents_OnAlarmEventHandler(axCZKEM1_OnAlarm);
                    this.axCZKEM1.OnDoor += new zkemkeeper._IZKEMEvents_OnDoorEventHandler(axCZKEM1_OnDoor);
                    this.axCZKEM1.OnWriteCard += new zkemkeeper._IZKEMEvents_OnWriteCardEventHandler(axCZKEM1_OnWriteCard);
                    this.axCZKEM1.OnEmptyCard += new zkemkeeper._IZKEMEvents_OnEmptyCardEventHandler(axCZKEM1_OnEmptyCard);
                }
            }
            else
            {
                axCZKEM1.GetLastError(ref idwErrorCode);
                MessageBox.Show("Unable to connect the device,ErrorCode=" + idwErrorCode.ToString(), "Error");
            }
            Cursor = Cursors.Default;
        
        }
    }
} 