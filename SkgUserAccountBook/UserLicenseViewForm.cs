using Skg.Applications.Haisui;
using Skg.Applications.Haisui.Data;
using Skg.Data;
using Skg.Utility.Excel;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Formatters.Binary;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace SkgUserAccountBook
{
    /// <summary>
    /// ユーザライセンス管理フォームクラス
    /// </summary>
    public partial class UserLicenseViewForm : Form
    {
        /// <summary>
        /// ライセンス数
        /// </summary>
        private int LicCount { get; set; }

        /// <summary>
        /// CSVファイルのパス
        /// </summary>
        public string FilePath { get; private set; }
        /// <summary>
        /// Excelファイルのパス
        /// </summary>
        public string ExcelPath { get; private set; }
        /// <summary>
        /// Excelから起動したかどうか
        /// </summary>
        private bool IsLoadByExcel { get; set; }
        /// <summary>
        /// 起動時にグリッドビューに設定したデータ（文字列）
        /// </summary>
        internal List<SkgLciDataString> LicStrListStart { get; private set; }
        /// <summary>
        /// 保存時のパス
        /// </summary>
        public string SavePath { get; private set; }

        private ToolTip m_tooltip;

        /// <summary>
        /// コンストラクタ
        /// </summary>
        public UserLicenseViewForm()
        {
            InitializeComponent();

            this.btnReadLCI.Click += BtnReadLCI_Click;  // ライセンス追加（LCIファイル読込み）ボタン
            this.btnSave.Click += BtnSave_Click;        // 保存ボタン
            this.btnQuit.Click += BtnQuit_Click;        // 終了ボタン

            // ソートが正しくできるようにしておく
            this.dataGridView1.SortCompare += DataGridView1_SortCompare;

            this.Load += Form1_Load;

            this.LicCount = 0;

            // --->Remind__ByKin 2025/07/30 保存パスは定義ファイルで指定してもよい
            this.FilePath = @"\\192.168.61.18\skg\その他管理\SkgUserAccountBook\UserLisenceList.csv";
            //this.FilePath = @"\\SKG-145\Share\配水システム\ユーザー台帳プログラム\テストデータ\UserLisenceList.csv";

            // Excelを直接読み込んでみる
            this.ExcelPath = @"\\192.168.61.18\skg\その他管理\配水システム - ユーザー台帳.xlsx";
            //this.ExcelPath = @"\\SKG-145\Share\配水システム\ユーザー台帳プログラム\テストデータ\配水システム - ユーザー台帳 - 小.xlsx";

            this.SetupTooltip();
        }

        /// <summary>
        /// ツールチップのセットアップ
        /// </summary>
        private void SetupTooltip()
        {
            //ToolTipを作成する
            this.m_tooltip = new ToolTip();

            //ToolTipが表示されるまでの時間
            this.m_tooltip.InitialDelay = 0;
            ////ToolTipが表示されている時に、別のToolTipを表示するまでの時間
            //this.m_tooltip.ReshowDelay = 1000;
            //ToolTipを表示する時間
            //this.m_tooltip.AutoPopDelay = 0;
            //フォームがアクティブでない時でもToolTipを表示する
            this.m_tooltip.ShowAlways = true;

            // ツールチップを表示するコントロールを指定
            this.m_tooltip.SetToolTip(this.btnSave, "Shiftキーで上書き");     // 保存ボタン
        }

        /// <summary>
        /// ロード時の処理
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void Form1_Load(object sender, EventArgs e)
        {
            // 各セル上で、右クリック時のイベントハンドラ設定
            this.dataGridView1.CellMouseEnter += DataGridView1_CellMouseEnter;
            this.dataGridView1.CellMouseClick += DataGridView1_CellMouseClick;

            // 台帳ファイルデータの読込み（無い場合はもとのExcelファイルから読込む
            if (File.Exists(this.FilePath))
            {
                List<SkgLciDataString> licDataStrList = this.ReadCSV(this.FilePath);
                for (int i = 0; i < licDataStrList.Count; i++)
                {
                    this.AddLciDataStringToDGV(i, licDataStrList[i]);
                }
            }
            else if (File.Exists(this.ExcelPath))
            {
                string msg = String.Format("保存データが見つかりません。\n  {0}\n\nもとの台帳Excel\n  {1}\nをロードします・・・", this.FilePath, this.ExcelPath);
                if (MessageBox.Show(msg, "保存データ読込みエラー") == DialogResult.OK)
                {
                    this.ReadExcel(this.ExcelPath);
                }
                // csv保存しておく
                this.SaveCSV(this.FilePath, this.GetCsvRecord());
                MessageBox.Show("csv保存しました・・・\n " + this.FilePath);
            }

            // グリッドビューに設定後の状態を保持する
            this.LicStrListStart = this.LciDataStringFromDGV();

            // 読み込んだファイルパスをフォームタイトルに表示する
            this.Text += "　　" + this.FilePath;
        }

        /// <summary>
        /// 保存ボタンの処理
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void BtnSave_Click(object sender, EventArgs e)
        {
            // csv保存用文字列リストを作成する
            List<string> csvRecList = this.GetCsvRecord();

            // Shiftキーで上書き保存
            if (SkgUtility.IsModKeys(Keys.Shift))
            {
                this.SaveCSV(this.FilePath, csvRecList);
            }
            else
            {
                // 保存ダイアログを表示する
                this.SavePath = this.GetCSVPath(this.FilePath);
                if (String.IsNullOrEmpty(this.SavePath)) return;

                this.FilePath = this.SavePath;
                MessageBox.Show("保存します・・・\n" + this.FilePath);
                this.SaveCSV(this.FilePath, csvRecList);
            }

            // グリッドビューの状態を保持する
            this.LicStrListStart = this.LciDataStringFromDGV();
        }

        /// <summary>
        /// データグリッドビューをcsv用文字列リストにする
        /// </summary>
        /// <returns>csv用文字列リスト</returns>
        private List<string> GetCsvRecord()
        {
            // 文字列のデータリストも作成する（csv保存用）
            List<SkgLciDataString> lciDataStringList = this.LciDataStringFromDGV();

            List<string> recList = new List<string>();
            lciDataStringList.ForEach(lciDatStr => recList.Add(lciDatStr.ToCsvRecord()));

            return recList;
        }

        /// <summary>
        /// 「終了ボタンの処理
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void BtnQuit_Click(object sender, EventArgs e)
        {
            // 修正があれば警告を表示
            if (!this.IsModified()) 
            {
                this.Close();
                return;
            }

            if (MessageBox.Show("データが変更されています。保存しますか？", "終了時保存確認", MessageBoxButtons.YesNo) == DialogResult.No)
            {
                this.Close();
                return;
            }

            // csv保存して終了
            this.SaveCSV(this.FilePath, this.GetCsvRecord());

            this.Close();
        }

        /// <summary>
        /// 終了してよいかチェックする
        /// </summary>
        /// <returns>true：終了してよい</returns>
        private bool IsQuitOK()
        {
            return this.IsModified();
        }

        /// <summary>
        /// 修正箇所があるか？
        /// </summary>
        /// <returns>true：修正あり</returns>
        private bool IsModified()
        {
            // 現在の状態と起動時の状態を比較
            List<SkgLciDataString> nowDataStringList = this.LciDataStringFromDGV();
            // 1.追加／削除があるか
            if (this.LicStrListStart.Count != nowDataStringList.Count) return true;
            // 2.通し番号毎に差異チェック
            bool bDif = false;
            string msg = "";
            this.LicStrListStart.ForEach(lciS =>
            {
                // 通し番号の重複チェック
                var sameSeqNoList = nowDataStringList.FindAll(now => now.SeqNo == lciS.SeqNo);
                if (sameSeqNoList.Count > 1)
                {
                    msg = String.Format("番号が重複しています：\n");
                    sameSeqNoList.ForEach(same => msg += same.SeqNo + ", ");
                    MessageBox.Show(msg);
                    bDif = true;
                    return;
                }
                // 通し番号の変更チェック
                int nIdx = nowDataStringList.FindIndex(now => now.SeqNo == lciS.SeqNo);
                if (nIdx < 0)
                {
                    msg = String.Format("番号(No.)が見つかりません：\n" + lciS.SeqNo);
                    MessageBox.Show(msg);
                    bDif = true;
                    return;
                }
                // その他の項目の変更チェック
                if (lciS.IsDifferent(nowDataStringList[nIdx]))
                {
                    msg = String.Format("No. {0} のデータが変更されています。\n", lciS.SeqNo);
                    MessageBox.Show(msg);
                    bDif = true;
                    return;
                }
            });
            return bDif;
        }

        /// <summary>
        /// ソート用イベントハンドラ
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void DataGridView1_SortCompare(object sender, DataGridViewSortCompareEventArgs e)
        {
            //------ 2025/07/31（木）カラムの特定はindexにしておく
            //if (e.Column.HeaderText == "No."
            // || e.Column.HeaderText == "工事番号"
            // || e.Column.HeaderText == "期間（月）"
            // || e.Column.HeaderText == "残日数"
            // || e.Column.HeaderText == "受注／清算金額"
            // || e.Column.HeaderText == "（単契）工事完成金額")
            if (e.Column.Index == 0
             || e.Column.Index == 1
             || e.Column.Index == 8
             || e.Column.Index == 10
             || e.Column.Index == 12
             || e.Column.Index == 14)
            {
                //MessageBox.Show("ソートする");
                int nVal1 = 0;
                int.TryParse(e.CellValue1.ToString(), out nVal1);
                int nVal2 = 0;
                int.TryParse(e.CellValue2.ToString(), out nVal2);
                e.SortResult = nVal1 - nVal2;
                e.Handled = true;
            }
        }

        /// <summary>
        /// 保存ダイアログを表示して、保存するcsvファイルパスを取得する。
        /// </summary>
        /// <returns>csvファイルパス</returns>
        private string GetCSVPath(string strPathDefault)
        {
            string filePath = "";
            using (var sfd = new SaveFileDialog())
            {
                //	...フィルターを設定
                sfd.Filter = String.Format("csvファイル(*csv)|*csv");
                //	...フィルタ インデックスを設定
                sfd.FilterIndex = 0;
                //	...ダイアログのタイトル
                sfd.Title = "csvファイルに保存します。";
                //	...デフォルトフォルダの復元（InitialDirectoryが常に有効）
                sfd.RestoreDirectory = true;
                //	...上書き確認
                sfd.OverwritePrompt = true;
                // 初期フォルダの設定
                sfd.InitialDirectory = Path.GetDirectoryName(strPathDefault);
                sfd.DefaultExt = "csv";
                sfd.FileName = Path.GetFileName(strPathDefault);

                //	...ダイアログを表示
                var nRes = sfd.ShowDialog(this.ParentForm);
                if (nRes != DialogResult.OK) return "";
                filePath = sfd.FileName;
            }
            return filePath;
        }


        /// <summary>
        /// １行ごとの文字列リストをCSVファイルに保存する。
        /// </summary>
        /// <param name="strFilePath">iniファイルパス</param>
        /// <returns>=true:正常終了/=false:エラー終了</returns>
        private bool SaveCSV(string strFilePath, List<string> recList)
        {
            if (String.IsNullOrEmpty(strFilePath) || recList == null || recList.Count == 0) return false;

            try
            {
                // 上書き
                using (StreamWriter sw = new StreamWriter(strFilePath, false, Encoding.GetEncoding("Shift_JIS")))
                {
                    recList.ForEach(rec => sw.WriteLine(rec));
                    sw.Close();
                    sw.Dispose();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("SaveCSV Exception..." + ex.Message);
                return false;
            }

            return true;
        }

        /// <summary>
        /// CSVファイルを読み込み、ライセンスデータ（文字列）のリストを返す。
        /// </summary>
        /// <param name="filePath">CSVファイルパス</param>
        /// <returns>SkgLciDataStringのリスト</returns>
        private List<SkgLciDataString> ReadCSV(string filePath)
        {
            List<SkgLciDataString> licDataStrList = new List<SkgLciDataString>();
            try
            {
                using (FileStream fsCnv = new FileStream(filePath, FileMode.Open, FileAccess.Read))
                using (StreamReader sr = new StreamReader(fsCnv, Encoding.GetEncoding("Shift_JIS")))
                {
                    string readRec = "";
                    while (sr.Peek() != -1)
                    {
                        readRec = sr.ReadLine();
                        if (readRec.StartsWith("//")) continue; // コメント行除外
                        //if (this.IsCROnly(readRec)) continue;   // 改行のみは除外

                        SkgLciDataString licStr = new SkgLciDataString();
                        if (!licStr.SetCSVDataFromCSVRow(readRec)) continue;    // エラー
                        // 先頭の文字列を追加
                        licDataStrList.Add(licStr);
                    }
                    sr.Close();
                    sr.Dispose();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ReadCSV Exception..." + ex.Message);
                return null;
            }

            return licDataStrList;
        }

        private void DataGridView1_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex < 0 || e.RowIndex < 0) return;

            DataGridViewCell targetCell = this.dataGridView1[e.ColumnIndex, e.RowIndex];
            
            if (this.dataGridView1.Columns[e.ColumnIndex].Name == "SalesStaff")    // 営業担当
            {
                //if (this.SetCellTooltipText(targetCell, cdStList)) return;  // Setできた
                //targetCell.ToolTipText = "右クリックで選択リスト表示";

                // 選択リストを表示して、選択文字を設定する
                targetCell.Value = "小代田";    // テスト
            }
        }

        private void DataGridView1_CellMouseEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex < 0 || e.RowIndex < 0) return;

            DataGridViewCell targetCell = this.dataGridView1[e.ColumnIndex, e.RowIndex];
            if (targetCell.Value == null || String.IsNullOrEmpty(targetCell.Value.ToString())) return;

            if (this.dataGridView1.Columns[e.ColumnIndex].Name == "SalesStaff")    // 営業担当
            {
                //if (this.SetCellTooltipText(targetCell, cdStList)) return;  // Setできた
                //targetCell.ToolTipText = "右クリックで選択リスト表示";

                // 選択リストを表示して、選択文字を設定する
                //targetCell.Value = "小代田";    // テスト
            }

        }

        /// <summary>
        /// ライセンスファイル読込み　ボタンクリック処理
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void BtnReadLCI_Click(object sender, EventArgs e)
        {
            // LCIファイルを選択（いまは一つだけ）
            string strFilePath = this.OpenFile_LCI();
            if (String.IsNullOrEmpty(strFilePath)) return;

            // LCAファイルを読込み、配水工事情報オブジェクトを生成する
            SkgConstAdmin hsiConstAdmin = new SkgConstAdmin();
            string strSerial = string.Empty;

            // 読込
            using (FileStream fs = new FileStream(strFilePath, FileMode.Open, FileAccess.Read))
            {
                BinaryFormatter bf = new BinaryFormatter();

                hsiConstAdmin = (SkgConstAdmin)bf.Deserialize(fs);
                // ... 復号化が必要
                strSerial = Util.DecryptString((string)bf.Deserialize(fs), "");
            }

            // UIへ設定
            // ... 工事情報
            this.SetConstData(hsiConstAdmin);
            this.LicCount++;
        }

        /// <summary>
        /// 配水工事情報をUIへ設定する
        /// </summary>
        /// <param name="hsiConstAdmin"></param>
        private void SetConstData(SkgConstAdmin hsiConstAdmin)
        {
            if (this.IsAlreadyExistsData(hsiConstAdmin))
            {
                MessageBox.Show("入力済みのデータです。");
                return;
            }
            //this.SetConstDataToListView(hsiConstAdmin);
            this.AddConstDataToDGV(hsiConstAdmin);
        }

        /// <summary>
        /// LCIデータの案件はすでに登録済みか？
        /// </summary>
        /// <param name="constData">LCIデータ読込み後の工事案件データ</param>
        /// <returns>true：登録済み</returns>
        private bool IsAlreadyExistsData(SkgConstAdmin constData)
        {
            // 登録済みリストと比較する。案件名、着手日、完成日。（顧客名称は元受けと違う場合があるため対象外）
            // ※案件名は空白文字が半角／全角の違いがある場合に備えて、空白をすべて削除してから比較する
            //int nIdx = this.RegisteredLciList.FindIndex(regLci => regLci.ConstName == constData.ConstName && regLci.StartDate.Date == constData.StartDate.Date && regLci.EndDate.Date == constData.EndDate.Date);
            //int nIdx = this.RegisteredLciList.FindIndex(regLci => Regex.Replace(regLci.ConstName, @"\s", "")
            //                                                   == Regex.Replace(constData.ConstName, @"\s", "")
            //           && regLci.StartDate.Date == constData.StartDate.Date
            //           && regLci.EndDate.Date == constData.EndDate.Date);
            //int nIdx = this.RegisteredLciList.FindIndex(regLci => String.Concat(regLci.ConstName.Where(x => !Char.IsWhiteSpace(x)))
            //int nIdx = this.RegisteredLciList.FindIndex(regLci => String.Concat(regLci.ConstName.Where(x => !Char.IsWhiteSpace(x)))
            //                                                   == String.Concat(constData.ConstName.Where(x => !Char.IsWhiteSpace(x)))
            //           && regLci.StartDate.Date == constData.StartDate.Date
            //           && regLci.EndDate.Date == constData.EndDate.Date);
            List<SkgLciDataString> nowDataStringList = this.LciDataStringFromDGV();
            int nIdx = nowDataStringList.FindIndex(regLci => String.Concat(regLci.ConstName.Where(x => !Char.IsWhiteSpace(x)))
                                                          == String.Concat(constData.ConstName.Where(x => !Char.IsWhiteSpace(x)))
                       && regLci.StartDate == constData.StartDate.Date.ToString()
                       && regLci.EndDate == constData.EndDate.Date.ToString());
            return nIdx >= 0;
        }

        /// <summary>
        /// DataGridView にライセンス情報を追加する
        /// </summary>
        /// <param name="hsiConstAdmin">工事ライセンス情報</param>
        private void AddConstDataToDGV(SkgConstAdmin hsiConstAdmin)
        {
            //int nRow = this.LicCount;       // 追加する行番号
            int nRow = this.LicStrListStart.Count;       // 追加する行番号＝データ数
            this.dataGridView1.Rows.Add();
            //this.dataGridView1.Rows[nRow].Cells["No"].Value = this.LicCount + 1;               // 通し番号
            this.dataGridView1.Rows[nRow].Cells["No"].Value = this.LicStrListStart.Count + 1;               // 通し番号
            this.dataGridView1.Rows[nRow].Cells["ConstNo"].Value = hsiConstAdmin.ConstNumber;  // 工事番号
            this.dataGridView1.Rows[nRow].Cells["UserName"].Value = hsiConstAdmin.Contractor;  // 受注者（社名）※注意※下請けの場合あり
            this.dataGridView1.Rows[nRow].Cells["ConstName"].Value = hsiConstAdmin.ConstName;  // 工事件名
            this.dataGridView1.Rows[nRow].Cells["ContractType"].Value = hsiConstAdmin.ContractType == 0 ? "案件" : "単契";  // 契約種別 =0:案件/=1:単契
            this.dataGridView1.Rows[nRow].Cells["SalesStaff"].Value = "";                      // 営業担当
            DateTime dtStart = hsiConstAdmin.StartDate.Date;    // 日付部分のみ
            DateTime dtEnd   = hsiConstAdmin.EndDate.Date;      // 日付部分のみ
            this.dataGridView1.Rows[nRow].Cells["StartDate"].Value = dtStart.ToShortDateString();  // 工期ー着手（開始日）
            this.dataGridView1.Rows[nRow].Cells["EndDate"].Value = dtEnd.ToShortDateString();      // 工期ー完成（終了日）
            this.dataGridView1.Rows[nRow].Cells["Month"].Value = this.TermMonths(dtStart, dtEnd);  // 期間（月数）
            this.dataGridView1.Rows[nRow].Cells["LicEndDate"].Value = this.EndOfLicence(hsiConstAdmin).ToShortDateString(); // ライセンス終了日
            int nRemDays = this.LicRemainDays(hsiConstAdmin, this.dataGridView1.Rows[nRow].Cells["RemainDays"].Style); // 残日数によって文字色も変更
            this.dataGridView1.Rows[nRow].Cells["RemainDays"].Value = nRemDays;                    // 残日数
            this.dataGridView1.Rows[nRow].Cells["Status"].Value = nRemDays > 0 ? "進行中" : "完了"; // 状況
            this.dataGridView1.Rows[nRow].Cells["Amount"].Value = "";                              // 金額
            this.dataGridView1.Rows[nRow].Cells["Reported"].Value = "";                            // 完成報告の有無（〇✖）
            this.dataGridView1.Rows[nRow].Cells["TankeiAmount"].Value = "";                        // 工事金額請求書の金額
        }

        /// <summary>
        /// ライセンス残日数を求める。残日数によって文字色も変更する。
        /// </summary>
        /// <param name="ctAdmin"></param>
        /// <param name="style"></param>
        /// <returns>ライセンス残日数</returns>
        private int LicRemainDays(SkgConstAdmin ctAdmin, DataGridViewCellStyle style)
        {
            //int nRemainDays = (ctAdmin.EndDate - DateTime.Today).Days;
            int nRem = (this.EndOfLicence(ctAdmin) - DateTime.Today).Days;
            style.ForeColor = Color.Black;
            if (nRem <= 30) style.ForeColor = Color.Red;
            return nRem;
        }

        /// <summary>
        /// ライセンス終了日を取得する。未設定の場合は完成日＋14日とする。
        /// </summary>
        /// <param name="ctAdmin">工事情報</param>
        /// <returns>ライセンス終了日</returns>
        private DateTime EndOfLicence(SkgConstAdmin ctAdmin)
        {
            DateTime dtLicEnd = ctAdmin.LicenceEnd.Date;
            if (ctAdmin.LicenceEnd < new DateTime(2000, 1, 1)) dtLicEnd = ctAdmin.EndDate.AddDays(14);
            return dtLicEnd;
        }

        /// <summary>
        /// 開始日～終了日間の月数を求める。
        /// </summary>
        /// <param name="startDate">開始日</param>
        /// <param name="endDate">終了日</param>
        /// <returns>月数</returns>
        private int TermMonths(DateTime startDate, DateTime endDate)
        {
            int months = (endDate.Year - startDate.Year) * 12 + (endDate.Month - startDate.Month);
            if (endDate.Day < startDate.Day) months--;
            return months;
        }
    }
}
