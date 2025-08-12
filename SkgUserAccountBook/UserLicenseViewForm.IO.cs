using Skg.Applications.Haisui;
using Skg.Applications.Haisui.Data;
using Skg.Utility.Excel;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace SkgUserAccountBook
{
    /// <summary>
    /// ユーザライセンス管理フォームクラス
    /// </summary>
    public partial class UserLicenseViewForm
    {
        /// <summary>
        /// キー名とエクセルの桁インデックスの対応表。
        /// </summary>
        private Dictionary<string, int> m_DicHdrIdx = null;

        /// <summary>
        /// 登録済みの工事案件データリスト
        /// </summary>
        internal List<SkgLciData> RegisteredLciList { get; private set; }

        /// <summary>
        /// LCIファイルを選択（いまは一つだけ）
        /// </summary>
        /// <returns>選択したファイル名（キャンセル時は空文字）</returns>
        private string OpenFile_LCI()
        {
            // ファイル選択
            using (OpenFileDialog ofDlg = new OpenFileDialog())
            {
                //ofDlg.Filter = "ﾗｲｾﾝｽ申請ﾌｧｲﾙ (*.lca)|*.lca";
                ofDlg.Filter = "ﾗｲｾﾝｽ発行ﾌｧｲﾙ (*.lci)|*.lci";
                ofDlg.FilterIndex = 0;
                ofDlg.Title = "ライセンス発行ファイルを選択してください";
                ofDlg.Multiselect = false;

                if (ofDlg.ShowDialog(this) != DialogResult.OK)
                {
                    ofDlg.Dispose();
                    return "";
                }
                return ofDlg.FileName;
            }
        }

        /// <summary>
        /// エクセルファイル読込み処理。
        /// </summary>
        /// <param name="szExcelFile">ファイル名。</param>
        /// <returns>true : 成功。</returns>
        private bool ReadExcel(string szExcelFile)
        {
            SkgExcelOp opExcel = new SkgExcelOp(szExcelFile);
            opExcel.Open();
            string strTargetSheetName = "新ユーザー台帳_202306";
            opExcel.SelectSheet(strTargetSheetName);
            Object[,] celTable = null;
            celTable = opExcel.ReadCellRange();
            if (celTable == null)
            {
                MessageBox.Show("シートの内容が取得できません。");
                opExcel.Close();            // エクセルファイルはココで用済みなので閉じる。
                opExcel = null;
                return false;
            }
            if (opExcel != null)
            {
                opExcel.Close();    // Excel のプロセスを終了
                opExcel = null;
            }

            Debug.WriteLine(String.Format("celTable Row({0}), Col({1})", celTable.GetLength(0), celTable.GetLength(1)));

            // 施工計画データを取得する。
            // セルテーブルからデータテーブルを取得する
            int nRowStart = 1;
            //int nRowEnd = 287;  // celTable.GetLength(0);   // <---ADD__ByKin 2015/09/02 最終行はセル範囲を超えないように
            int nRowEnd = celTable.GetLength(0);   // <---ADD__ByKin 2015/09/02 最終行はセル範囲を超えないように
            DataTable dt = this.GetDataTable(celTable, nRowStart, nRowEnd);
            //DataTable dt = this.GetDataStringTable(celTable, nRowStart, nRowEnd);
            if (dt == null) return false;

            // カラムヘッダーを辞書にして、ヘッダーを削除する
            {
                // ヘッダ情報Dictionary作成
                DataRow row = this.GetHeaderRow(dt);
                if (row == null) return false;

                //this.m_DicHdrIdx = this.CreateHeaderDictionary(row);
                this.m_DicHdrIdx = this.CreateHeaderDictionary(row);       // 類推する

                dt.Rows.Remove(row);    // ヘッダー行を対象テーブルから除く
            }

            // データテーブルから施工計画データを取得する。
            List<SkgLciData> ddList = this.GetLciDataList(this.m_DicHdrIdx, dt);
            if (ddList == null) return false;

            // 読み込んだデータリストをDGVに設定する
            ddList.ForEach(lcid =>
            {
                this.AddLciDataToDGV(lcid);
                this.LicCount++;    // 必ず増分する
                lcid.SeqNo = this.LicCount; //通し番号を設定
            });

            // 登録済みデータリストを保持する
            this.RegisteredLciList = ddList;

            // 起動時のデータを保持
            this.LicStrListStart = new List<SkgLciDataString>();
            this.RegisteredLciList.ForEach(lic =>
            {
                this.LicStrListStart.Add(new SkgLciDataString(lic));
            });            

            return true;
        }

        /// <summary>
        /// 文字列のデータリストをGUIから取得する（csv保存用）
        /// </summary>
        /// <returns></returns>
        private List<SkgLciDataString> LciDataStringFromDGV()
        {
            List<SkgLciDataString> lciStrList = new List<SkgLciDataString>();

            foreach(DataGridViewRow row in this.dataGridView1.Rows)
            {
                if (row.Cells["No"].Value == null) continue;
                SkgLciDataString lciStr = new SkgLciDataString();
                lciStr.SeqNo = row.Cells["No"].Value.ToString();                        // 通し番号
                lciStr.ConstNo = row.Cells["ConstNo"].Value.ToString();                 // 工事番号
                lciStr.UserName = row.Cells["UserName"].Value.ToString();               // 受注者（社名）
                lciStr.ConstName = row.Cells["ConstName"].Value.ToString();             // 工事件名
                lciStr.ContractType = row.Cells["ContractType"].Value.ToString();       // 契約種別 =0:案件/=1:単契
                lciStr.SalesStaff = row.Cells["SalesStaff"].Value.ToString();           // 営業担当
                lciStr.StartDate = row.Cells["StartDate"].Value.ToString();             // 工期ー着手（開始日）
                lciStr.EndDate = row.Cells["EndDate"].Value.ToString();                 // 工期ー完成（終了日）
                lciStr.Month = row.Cells["Month"].Value.ToString();                     // 期間（月数）
                lciStr.LicEndDate = row.Cells["LicEndDate"].Value.ToString();           // ライセンス終了日
                lciStr.RemainDays = row.Cells["RemainDays"].Value.ToString();           // 残日数
                lciStr.Status = row.Cells["Status"].Value.ToString();                   // 状況
                lciStr.Amount = row.Cells["Amount"].Value.ToString();                   // 金額
                lciStr.Reported = row.Cells["Reported"].Value.ToString();               // 完成報告の有無（〇or空欄）
                lciStr.TankeiAmount = row.Cells["TankeiAmount"].Value.ToString();       // 工事金額請求書の金額
                lciStrList.Add(lciStr);
            }

            return lciStrList;
        }

        /// <summary>
        /// DataGridView にライセンス情報を追加する
        /// </summary>
        /// <param name="nRow">追加する行番号</param>
        /// <param name="licDataStr">工事ライセンス情報（すべて文字列）</param>
        private void AddLciDataStringToDGV(int nRow, SkgLciDataString licDataStr)
        {
            this.dataGridView1.Rows.Add();

            this.dataGridView1.Rows[nRow].Cells["No"].Value = licDataStr.SeqNo;                // 通し番号
            this.dataGridView1.Rows[nRow].Cells["ConstNo"].Value = licDataStr.ConstNo;                // 工事番号
            this.dataGridView1.Rows[nRow].Cells["UserName"].Value = licDataStr.UserName;              // 受注者（社名）
            this.dataGridView1.Rows[nRow].Cells["ConstName"].Value = licDataStr.ConstName;            // 工事件名
            this.dataGridView1.Rows[nRow].Cells["ContractType"].Value = licDataStr.ContractType;      // 契約種別 =0:案件/=1:単契
            this.dataGridView1.Rows[nRow].Cells["SalesStaff"].Value = licDataStr.SalesStaff;          // 営業担当
            this.dataGridView1.Rows[nRow].Cells["StartDate"].Value = licDataStr.StartDate;            // 工期ー着手（開始日）
            this.dataGridView1.Rows[nRow].Cells["EndDate"].Value = licDataStr.EndDate;                // 工期ー完成（終了日）
            this.dataGridView1.Rows[nRow].Cells["Month"].Value = licDataStr.Month;                    // 期間（月数）
            this.dataGridView1.Rows[nRow].Cells["LicEndDate"].Value = licDataStr.LicEndDate;          // ライセンス終了日
            this.dataGridView1.Rows[nRow].Cells["RemainDays"].Value = licDataStr.RemainDays;          // 残日数
            this.dataGridView1.Rows[nRow].Cells["Status"].Value = licDataStr.Status;                  // 状況
            this.dataGridView1.Rows[nRow].Cells["Amount"].Value = licDataStr.Amount;                  // 金額
            this.dataGridView1.Rows[nRow].Cells["Reported"].Value = licDataStr.Reported;              // 完成報告の有無（〇or空欄）
            this.dataGridView1.Rows[nRow].Cells["TankeiAmount"].Value = licDataStr.TankeiAmount;      // 工事金額請求書の金額
        }

        /// <summary>
        /// DataGridView にライセンス情報を追加する
        /// </summary>
        /// <param name="lcid">工事ライセンス情報</param>
        private void AddLciDataToDGV(SkgLciData lcid)
        {
            int nRow = this.LicCount;       // 追加する行番号
            this.dataGridView1.Rows.Add();

            this.dataGridView1.Rows[nRow].Cells["No"].Value = this.LicCount + 1;                // 通し番号
            this.dataGridView1.Rows[nRow].Cells["ConstNo"].Value = lcid.ConstNo;                // 工事番号
            this.dataGridView1.Rows[nRow].Cells["UserName"].Value = lcid.UserName;              // 受注者（社名）
            this.dataGridView1.Rows[nRow].Cells["ConstName"].Value = lcid.ConstName;            // 工事件名
            this.dataGridView1.Rows[nRow].Cells["ContractType"].Value = lcid.ContractType;      // 契約種別 =0:案件/=1:単契
            this.dataGridView1.Rows[nRow].Cells["SalesStaff"].Value = lcid.SalesStaff;          // 営業担当
            this.dataGridView1.Rows[nRow].Cells["StartDate"].Value = lcid.StartDate.ToShortDateString();            // 工期ー着手（開始日）
            this.dataGridView1.Rows[nRow].Cells["EndDate"].Value = lcid.EndDate.ToShortDateString();                // 工期ー完成（終了日）
            this.dataGridView1.Rows[nRow].Cells["Month"].Value = lcid.Month;                    // 期間（月数）
            this.dataGridView1.Rows[nRow].Cells["LicEndDate"].Value = lcid.LicEndDate.ToShortDateString();          // ライセンス終了日
            //this.dataGridView1.Rows[nRow].Cells["RemainDays"].Value = lcid.RemainDays;          // 残日数
            int nRemDays = this.LicRemainDays(lcid, this.dataGridView1.Rows[nRow].Cells["RemainDays"].Style); // 残日数によって文字色も変更
            this.dataGridView1.Rows[nRow].Cells["RemainDays"].Value = nRemDays;                    // 残日数
            this.dataGridView1.Rows[nRow].Cells["Status"].Value = lcid.Status;                  // 状況
            this.dataGridView1.Rows[nRow].Cells["Amount"].Value = lcid.Amount;                  // 金額
            this.dataGridView1.Rows[nRow].Cells["Reported"].Value = lcid.Reported ? "〇" : "";              // 完成報告の有無（〇or空欄）
            this.dataGridView1.Rows[nRow].Cells["TankeiAmount"].Value = lcid.TankeiAmount;      // 工事金額請求書の金額
        }

        /// <summary>
        /// ライセンス残日数を求める。残日数によって文字色も変更する。
        /// </summary>
        /// <param name="lcid"></param>
        /// <param name="style"></param>
        /// <returns>ライセンス残日数</returns>
        private int LicRemainDays(SkgLciData lcid, DataGridViewCellStyle style)
        {
            //int nRemainDays = (ctAdmin.EndDate - DateTime.Today).Days;
            int nRem = (this.EndOfLicence(lcid) - DateTime.Today).Days;
            style.ForeColor = Color.Black;
            if (nRem <= 30) style.ForeColor = Color.Red;
            return nRem;
        }

        /// <summary>
        /// ライセンス終了日を取得する。未設定の場合は完成日＋14日とする。
        /// </summary>
        /// <param name="lcid">工事情報</param>
        /// <returns>ライセンス終了日</returns>
        private DateTime EndOfLicence(SkgLciData lcid)
        {
            DateTime dtLicEnd = lcid.LicEndDate.Date;
            if (lcid.LicEndDate < new DateTime(2000, 1, 1)) dtLicEnd = lcid.EndDate.AddDays(14);
            return dtLicEnd;
        }

        /// <summary>
        /// データテーブルからLicデータのリストを作成する。
        /// </summary>
        /// <param name="dicHdrIdx">ヘッダー項目から作成した、行の内容分類用辞書(Dictionary)</param>
        /// <param name="dt">ファイルのデータテーブル。</param>
        /// <returns>Licデータのリスト。</returns>
        private List<SkgLciData> GetLciDataList(Dictionary<string, int> dicHdrIdx, DataTable dt)
        {
            List<SkgLciData> ddList = new List<SkgLciData>();
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                SkgLciData ddata = this.GetLciDataByRow(dicHdrIdx, dt.Rows[i]);
                if (ddata == null) continue;
                ddList.Add(ddata);
            }
            return ddList;
        }
        private List<SkgLciDataString> GetLciDataStringList(Dictionary<string, int> dicHdrIdx, DataTable dt)
        {
            List<SkgLciDataString> ddList = new List<SkgLciDataString>();
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                SkgLciDataString ddata = this.GetLciDataStringByRow(dicHdrIdx, dt.Rows[i]);
                if (ddata == null) continue;
                ddList.Add(ddata);
            }
            return ddList;
        }

        /// <summary>
        /// データテーブルの１行からLicデータを作成する
        /// </summary>
        /// <param name="dicHdrIdx">ヘッダー項目から作成した、行の内容分類用辞書(Dictionary)</param>
        /// <param name="row">ファイルの一行分のデータ。</param>
        /// <returns>Licデータのリスト。</returns>
        private SkgLciData GetLciDataByRow(Dictionary<string, int> dicHdrIdx, DataRow row)
        {
            SkgLciData lcid = new SkgLciData();

            if (dicHdrIdx.ContainsKey("工事番号") && !(row.ItemArray[dicHdrIdx["工事番号"]] is System.DBNull))
            {
                lcid.ConstNo = this.ToInt((string)row.ItemArray[dicHdrIdx["工事番号"]]);
            }
            else if(dicHdrIdx.ContainsKey("番号") && !(row.ItemArray[dicHdrIdx["番号"]] is System.DBNull))
            {
                lcid.SeqNo = this.ToInt((string)row.ItemArray[dicHdrIdx["番号"]]);
            }
            if (dicHdrIdx.ContainsKey("顧客名称") && !(row.ItemArray[dicHdrIdx["顧客名称"]] is System.DBNull))
            {
                lcid.UserName = (string)row.ItemArray[dicHdrIdx["顧客名称"]];
            }
            if (dicHdrIdx.ContainsKey("工事件名") && !(row.ItemArray[dicHdrIdx["工事件名"]] is System.DBNull))
            {
                lcid.ConstName = (string)row.ItemArray[dicHdrIdx["工事件名"]];
            }
            if (dicHdrIdx.ContainsKey("担当") && !(row.ItemArray[dicHdrIdx["担当"]] is System.DBNull))
            {
                lcid.SalesStaff = (string)row.ItemArray[dicHdrIdx["担当"]];
            }
            if (dicHdrIdx.ContainsKey("形態") && !(row.ItemArray[dicHdrIdx["形態"]] is System.DBNull))
            {
                lcid.ContractType = (string)row.ItemArray[dicHdrIdx["形態"]];
            }
            if (dicHdrIdx.ContainsKey("着手年月日") && !(row.ItemArray[dicHdrIdx["着手年月日"]] is System.DBNull))
            {
                lcid.StartDate = DateTime.Parse((string)row.ItemArray[dicHdrIdx["着手年月日"]]);
            }
            if (dicHdrIdx.ContainsKey("完成予定日") && !(row.ItemArray[dicHdrIdx["完成予定日"]] is System.DBNull))
            {
                lcid.EndDate = DateTime.Parse((string)row.ItemArray[dicHdrIdx["完成予定日"]]);
            }
            if (dicHdrIdx.ContainsKey("期間") && !(row.ItemArray[dicHdrIdx["期間"]] is System.DBNull))
            {
                lcid.Month = this.ToInt((string)row.ItemArray[dicHdrIdx["期間"]]);
            }
            if (dicHdrIdx.ContainsKey("ライセンス期日") && !(row.ItemArray[dicHdrIdx["ライセンス期日"]] is System.DBNull))
            {
                lcid.LicEndDate = DateTime.Parse((string)row.ItemArray[dicHdrIdx["ライセンス期日"]]);
            }
            //if (dicHdrIdx.ContainsKey("受注／精算金額") && !(row.ItemArray[dicHdrIdx["受注／精算金額"]] is System.DBNull))
            if (dicHdrIdx.ContainsKey("精算金額") && !(row.ItemArray[dicHdrIdx["精算金額"]] is System.DBNull))
            {
                lcid.Amount = this.ToInt((string)row.ItemArray[dicHdrIdx["精算金額"]]);
            }
            if (dicHdrIdx.ContainsKey("ライセンス残日数") && !(row.ItemArray[dicHdrIdx["ライセンス残日数"]] is System.DBNull))
            {
                lcid.RemainDays = this.ToInt((string)row.ItemArray[dicHdrIdx["ライセンス残日数"]]);
            }
            if (dicHdrIdx.ContainsKey("進捗状況") && !(row.ItemArray[dicHdrIdx["進捗状況"]] is System.DBNull))
            {
                lcid.Status = (string)row.ItemArray[dicHdrIdx["進捗状況"]];
            }
            if (dicHdrIdx.ContainsKey("完了報告") && !(row.ItemArray[dicHdrIdx["完了報告"]] is System.DBNull))
            {
                string strRep = (string)row.ItemArray[dicHdrIdx["完了報告"]];
                lcid.Reported = !String.IsNullOrWhiteSpace(strRep);     // 何か文字があれば完了とみなす
            }
            if (dicHdrIdx.ContainsKey("完成金額") && !(row.ItemArray[dicHdrIdx["完成金額"]] is System.DBNull))
            {
                lcid.TankeiAmount = this.ToInt((string)row.ItemArray[dicHdrIdx["完成金額"]]);
            }

            return lcid;
        }
        private SkgLciDataString GetLciDataStringByRow(Dictionary<string, int> dicHdrIdx, DataRow row)
        {
            SkgLciDataString lcid = new SkgLciDataString();

            if (dicHdrIdx.ContainsKey("工事番号") && !(row.ItemArray[dicHdrIdx["工事番号"]] is System.DBNull))
            {
                lcid.ConstNo = (string)row.ItemArray[dicHdrIdx["工事番号"]];
            }
            else if (dicHdrIdx.ContainsKey("番号") && !(row.ItemArray[dicHdrIdx["番号"]] is System.DBNull))
            {
                lcid.SeqNo = (string)row.ItemArray[dicHdrIdx["番号"]];
            }
            if (dicHdrIdx.ContainsKey("顧客名称") && !(row.ItemArray[dicHdrIdx["顧客名称"]] is System.DBNull))
            {
                lcid.UserName = (string)row.ItemArray[dicHdrIdx["顧客名称"]];
            }
            if (dicHdrIdx.ContainsKey("工事件名") && !(row.ItemArray[dicHdrIdx["工事件名"]] is System.DBNull))
            {
                lcid.ConstName = (string)row.ItemArray[dicHdrIdx["工事件名"]];
            }
            if (dicHdrIdx.ContainsKey("担当") && !(row.ItemArray[dicHdrIdx["担当"]] is System.DBNull))
            {
                lcid.SalesStaff = (string)row.ItemArray[dicHdrIdx["担当"]];
            }
            if (dicHdrIdx.ContainsKey("形態") && !(row.ItemArray[dicHdrIdx["形態"]] is System.DBNull))
            {
                lcid.ContractType = (string)row.ItemArray[dicHdrIdx["形態"]];
            }
            if (dicHdrIdx.ContainsKey("着手年月日") && !(row.ItemArray[dicHdrIdx["着手年月日"]] is System.DBNull))
            {
                lcid.StartDate = (string)row.ItemArray[dicHdrIdx["着手年月日"]];
            }
            if (dicHdrIdx.ContainsKey("完成予定日") && !(row.ItemArray[dicHdrIdx["完成予定日"]] is System.DBNull))
            {
                lcid.EndDate = (string)row.ItemArray[dicHdrIdx["完成予定日"]];
            }
            if (dicHdrIdx.ContainsKey("期間") && !(row.ItemArray[dicHdrIdx["期間"]] is System.DBNull))
            {
                lcid.Month = (string)row.ItemArray[dicHdrIdx["期間"]];
            }
            if (dicHdrIdx.ContainsKey("ライセンス期日") && !(row.ItemArray[dicHdrIdx["ライセンス期日"]] is System.DBNull))
            {
                lcid.LicEndDate = (string)row.ItemArray[dicHdrIdx["ライセンス期日"]];
            }
            //if (dicHdrIdx.ContainsKey("受注／精算金額") && !(row.ItemArray[dicHdrIdx["受注／精算金額"]] is System.DBNull))
            if (dicHdrIdx.ContainsKey("精算金額") && !(row.ItemArray[dicHdrIdx["精算金額"]] is System.DBNull))
            {
                lcid.Amount = (string)row.ItemArray[dicHdrIdx["精算金額"]];
            }
            if (dicHdrIdx.ContainsKey("ライセンス残日数") && !(row.ItemArray[dicHdrIdx["ライセンス残日数"]] is System.DBNull))
            {
                lcid.RemainDays = (string)row.ItemArray[dicHdrIdx["ライセンス残日数"]];
            }
            if (dicHdrIdx.ContainsKey("進捗状況") && !(row.ItemArray[dicHdrIdx["進捗状況"]] is System.DBNull))
            {
                lcid.Status = (string)row.ItemArray[dicHdrIdx["進捗状況"]];
            }
            if (dicHdrIdx.ContainsKey("完了報告") && !(row.ItemArray[dicHdrIdx["完了報告"]] is System.DBNull))
            {
                lcid.Reported = (string)row.ItemArray[dicHdrIdx["完了報告"]];   // 何か文字があれば完了とみなす
            }
            if (dicHdrIdx.ContainsKey("完成金額") && !(row.ItemArray[dicHdrIdx["完成金額"]] is System.DBNull))
            {
                lcid.TankeiAmount = (string)row.ItemArray[dicHdrIdx["完成金額"]];
            }

            return lcid;
        }

        /// <summary>
        /// セルテーブルから必要行範囲のデータテーブルを取得する。
        /// </summary>
        /// <param name="celTable"></param>
        /// <param name="nRowStart"></param>
        /// <param name="nRowEnd"></param>
        /// <returns></returns>
        private DataTable GetDataTable(object[,] celTable, int nRowStart, int nRowEnd)
        {
            System.Data.DataTable dt = new System.Data.DataTable();
            // Columnを作成
            for (int i = 1; i <= celTable.GetLength(1); i++)
            {
                dt.Columns.Add(String.Format("C{0}", i), typeof(string));
            }
            // Row を作成
            for (int i = nRowStart; i <= nRowEnd; i++)      // 必要なデータだけ
            {
                var row = dt.NewRow();
                for (int j = 1; j <= celTable.GetLength(1); j++)
                {
                    row[j - 1] = celTable[i, j];
                }
                if (this.IsTargetRow(row)) dt.Rows.Add(row);
                else if (this.IsHeaderRow(row)) dt.Rows.Add(row);
            }
            return dt;
        }

        /// <summary>
        ///読込んだ行がライセンス管理対象行か？
        /// </summary>
        /// <param name="row">Excel行</param>
        /// <returns>true：対象行</returns>
        private bool IsTargetRow(DataRow row)
        {
            const int UNAME = 2;
            const int S_DAY = 6;
            const int E_DAY = 7;
            //// 顧客名称があり、工事件名が正しいものが対象行　＜＜・・・工事件名のキーワード設定がむずかしい・・・
            //if (row.ItemArray[UNAME] is System.DBNull || row.ItemArray[3] is System.DBNull) return false;
            // 顧客名称があり、着手日、完成日が入力されている行が対象
            if (row.ItemArray[UNAME] is System.DBNull || row.ItemArray[S_DAY] is System.DBNull || row.ItemArray[E_DAY] is System.DBNull) return false;
            
            if (String.IsNullOrWhiteSpace(row.ItemArray[UNAME].ToString())) return false;
            if (String.IsNullOrWhiteSpace(row.ItemArray[S_DAY].ToString())) return false;
            if (String.IsNullOrWhiteSpace(row.ItemArray[E_DAY].ToString())) return false;

            return true;    // 日付の有効性まではチェックしない

            //string strConst = row.ItemArray[3].ToString();
            //return strConst.Contains("区") && strConst.Contains("配水") && strConst.Contains("工事");
        }

        private DataTable GetDataStringTable(string[,] celTable, int nRowStart, int nRowEnd)
        {
            System.Data.DataTable dt = new System.Data.DataTable();
            // Columnを作成
            for (int i = 1; i <= celTable.GetLength(1); i++)
            {
                dt.Columns.Add(String.Format("C{0}", i), typeof(string));
            }
            // Row を作成
            for (int i = nRowStart; i <= nRowEnd; i++)      // 必要なデータだけ
            {
                var row = dt.NewRow();
                for (int j = 1; j <= celTable.GetLength(1); j++)
                {
                    row[j - 1] = celTable[i, j];
                }
                dt.Rows.Add(row);
            }
            return dt;
        }

        /// <summary>
        /// Excelデータテーブルからヘッダー行を取得する。
        /// </summary>
        /// <param name="dt"></param>
        /// <returns></returns>
        internal DataRow GetHeaderRow(DataTable dt)
        {
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                if (this.IsHeaderRow(dt.Rows[i])) return dt.Rows[i];
            }
            return null;
        }

        /// <summary>
        /// この行にヘッダー文字列が含まれているかどうか？
        /// </summary>
        /// <param name="dataRow"></param>
        /// <returns></returns>
        private bool IsHeaderRow(DataRow dataRow)
        {
            List<string> list = new List<string>();
            for (int i = 0; i < dataRow.ItemArray.Length; i++)
            {
                if (dataRow.ItemArray[i] is System.DBNull) continue;
                list.Add((string)dataRow.ItemArray[i]);
            }

            if (list.Exists(s => s.Contains("番号"))
                && list.Exists(s => s.Contains("工事番号"))
                && list.Exists(s => s.Contains("顧客名称"))
                && list.Exists(s => s.Contains("工事件名"))) return true;
            return false;
        }

        /// <summary>
        /// ヘッダー文字列と列番号との対応Dictionaryを作成する。
        /// キーは固定文字列とする。ヘッダー文字列の内容から類推してキーを決定する。
        /// 類推の順序は重要・・・
        /// 例）まず"番号" があれば、"図面番号" または "給水番号" である。
        /// 　　　"図"があれば、"図面番号"、"給"があれば、"給水番号" になる。なければ"給水番号" とする。
        /// 　　　ルール：各項目について、Key0,Key1,Key2 を決めておく。
        /// 　　　　      その順に存在チェックし、Keyの組み合わせによって決定文字列を決める。
        /// </summary>
        /// <param name="row"></param>
        /// <returns></returns>
        private Dictionary<string, int> CreateHeaderDictionary(DataRow row)
        {
            Dictionary<string, int> dicHdrIdx = new Dictionary<string, int>();
            for (int i = 0; i < row.ItemArray.Length; i++)
            {
                if (row.ItemArray[i] is System.DBNull) continue;
                // ヘッダー項目の重複チェックは不要だが・・・
                if (dicHdrIdx.ContainsKey((string)row.ItemArray[i]))
                {
                    MessageBox.Show("ヘッダー項目に同一項目があります。スキップします。\n  項目：" + (string)row.ItemArray[i]);
                    continue;
                }
                #region デバッグ　→→→ ヘッダーを表示
                Debug.WriteLine(String.Format("Header Idx = {0:00}, Item = {1}", i, (string)row.ItemArray[i]));
                #endregion	//←←←　デバッグ

                // 類推して辞書を作成
                //dicHdrIdx.Add((string)row.ItemArray[i], i);
                this.CreateDictionaryByAnalogizeHeader((string)row.ItemArray[i], i, dicHdrIdx);
            }
            return dicHdrIdx;
        }
        /// <summary>
        /// エクセルのヘッダー行の文字列から類推して、項目名対カラム番号の辞書を作成する。
        /// </summary>
        /// <param name="strHeader">エクセルのヘッダー行の文字列。</param>
        /// <param name="idx">この項目のカラム番号インデックス。</param>
        /// <param name="dicHdrIdx">(I/O) 辞書。</param>
        private void CreateDictionaryByAnalogizeHeader(string strHeader, int idx, Dictionary<string, int> dicHdrIdx)
        {
            if (strHeader.IndexOf("工事番号") >= 0) dicHdrIdx.Add("工事番号", idx);
            else if (strHeader.IndexOf("番号") >= 0) dicHdrIdx.Add("番号", idx);
            else if (strHeader.IndexOf("顧客名称") >= 0) dicHdrIdx.Add("顧客名称", idx);
            else if (strHeader.IndexOf("工事件名") >= 0) dicHdrIdx.Add("工事件名", idx);
            else if (strHeader.IndexOf("担当") >= 0) dicHdrIdx.Add("担当", idx);
            else if (strHeader.IndexOf("形態") >= 0) dicHdrIdx.Add("形態", idx);
            else if (strHeader.IndexOf("着手年月日") >= 0) dicHdrIdx.Add("着手年月日", idx);
            else if (strHeader.IndexOf("完成予定日") >= 0) dicHdrIdx.Add("完成予定日", idx);
            else if (strHeader.IndexOf("期間") >= 0) dicHdrIdx.Add("期間", idx);
            else if (strHeader.IndexOf("ライセンス期日") >= 0) dicHdrIdx.Add("ライセンス期日", idx);
            else if (strHeader.IndexOf("精算金額") >= 0) dicHdrIdx.Add("精算金額", idx);
            else if (strHeader.IndexOf("残日数") >= 0) dicHdrIdx.Add("残日数", idx);
            else if (strHeader.IndexOf("進捗状況") >= 0) dicHdrIdx.Add("進捗状況", idx);
            else if (strHeader.IndexOf("完了報告") >= 0) dicHdrIdx.Add("完了報告", idx);
            else if (strHeader.IndexOf("完成金額") >= 0) dicHdrIdx.Add("完成金額", idx);
        }
        /// <summary>
        /// 文字列をInt32に変換
        /// </summary>
        /// <param name="strTarget"></param>
        /// <returns>失敗したら ＜ 0を返す。</returns>
        public int ToInt(string strTarget)
        {
            //int nData;
            //return Int32.TryParse(strTarget, out nData) ? nData : -1;
            Regex regex = new Regex(@"\d+");     // 数値（数値以外は無視）
            Match m = regex.Match(strTarget);
            int nData;
            return Int32.TryParse(m.Value, out nData) ? nData : -1;
        }
    }

}
