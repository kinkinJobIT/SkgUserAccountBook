using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization;
using System.Text;
using System.Threading.Tasks;

namespace SkgUserAccountBook
{
    /// <summary>
    /// ライセンスデータ(LCI)クラス
    /// </summary>
    internal class SkgLciDataString
    {
        //>>>-------------------------------------------------------------->>>//
        #region プロパティ＆フィールド
        //>>>-------------------------------------------------------------->>>//

        /// <summary>
        /// 通し番号
        /// </summary>
        [DataMember]
        internal string SeqNo { get; set; }
        /// <summary>
        /// 工事番号
        /// </summary>
        [DataMember]
        internal string ConstNo { get; set; }
        /// <summary>
        /// 顧客名称
        /// </summary>
        [DataMember]
        internal string UserName { get; set; }
        /// <summary>
        /// 工事件名
        /// </summary>
        [DataMember]
        internal string ConstName { get; set; }
        /// <summary>
        /// 担当
        /// </summary>
        [DataMember]
        internal string SalesStaff { get; set; }
        /// <summary>
        /// 形態
        /// </summary>
        [DataMember]
        internal string ContractType { get; set; }
        /// <summary>
        /// 着手年月日
        /// </summary>
        [DataMember]
        internal string StartDate { get; set; }
        /// <summary>
        /// 完成予定日
        /// </summary>
        [DataMember]
        internal string EndDate { get; set; }
        /// <summary>
        /// 期間（月）
        /// </summary>
        [DataMember]
        internal string Month { get; set; }
        /// <summary>
        /// ライセンス期日
        /// </summary>
        [DataMember]
        internal string LicEndDate { get; set; }
        /// <summary>
        /// 受注／精算金額
        /// </summary>
        [DataMember]
        internal string Amount { get; set; }
        /// <summary>
        /// ライセンス残日数
        /// </summary>
        [DataMember]
        internal string RemainDays { get; set; }
        /// <summary>
        /// 進捗状況（進行中／完了）
        /// </summary>
        [DataMember]
        internal string Status { get; set; }
        /// <summary>
        /// 完了報告（済み＝true）
        /// </summary>
        [DataMember]
        internal string Reported { get; set; }
        /// <summary>
        /// 工事完成金額（単契）
        /// </summary>
        [DataMember]
        internal string TankeiAmount { get; set; }
        #endregion //プロパティ＆フィールド
        //<<<==============================================================<<<//

        internal SkgLciDataString()
        {
            this.SeqNo = "";
            this.Amount = "";
            this.ConstNo = "";
            this.Month = "";
            this.RemainDays = "";
            this.TankeiAmount = "";
            this.ContractType = "";
            this.ConstName = "";
            this.UserName = "";
            this.SalesStaff = "";
            this.Status = "";
            this.StartDate = "";
            this.EndDate = "";
            this.LicEndDate = "";
            this.Reported = "";
        }

        /// <summary>
        /// 各項目の差異があるか？
        /// </summary>
        /// <param name="skgLciDataString">同型のオブジェクト</param>
        /// <returns>true＝差異あり</returns>
        internal bool IsDifferent(SkgLciDataString src)
        {
            return (this.SeqNo != src.SeqNo
             || this.ConstNo != src.ConstNo
             || this.UserName != src.UserName
             || this.ConstName != src.ConstName
             || this.ContractType != src.ContractType
             || this.SalesStaff != src.SalesStaff
             || this.StartDate != src.StartDate
             || this.EndDate != src.EndDate
             || this.Month != src.Month
             || this.LicEndDate != src.LicEndDate
             || this.RemainDays != src.RemainDays
             || this.Status != src.Status
             || this.Amount != src.Amount
             || this.Reported != src.Reported
             || this.TankeiAmount != src.TankeiAmount);
        }

        /// <summary>
        /// SkgLciDataを元にするコンストラクタ
        /// </summary>
        /// <param name="src">SkgLciDataオブジェクト</param>
        internal SkgLciDataString(SkgLciData src)
        {
            this.SeqNo = src.SeqNo.ToString();
            this.ConstNo = src.ConstNo.ToString();
            this.UserName = src.UserName.ToString();
            this.ConstName = src.ConstName.ToString();
            this.ContractType = src.ContractType.ToString();
            this.SalesStaff = src.SalesStaff.ToString();
            this.StartDate = src.StartDate.ToShortDateString();
            this.EndDate = src.EndDate.ToShortDateString();
            this.Month = src.Month.ToString();
            this.LicEndDate = src.LicEndDate.ToShortDateString();
            this.RemainDays = src.RemainDays.ToString();
            this.Status = src.Status.ToString();
            this.Amount = src.Amount.ToString();
            this.Reported = src.Reported.ToString();
            this.TankeiAmount = src.TankeiAmount.ToString();
        }

        /// <summary>
        /// CSV１レコードを設定する
        /// </summary>
        /// <param name="readRec">CSV１レコードの文字列</param>
        /// <returns>true：成功</returns>
        internal bool SetCSVDataFromCSVRow(string readRec)
        {
            // カンマで区切って
            string[] splittedResult = readRec.Split(',');
            if (splittedResult.Length < 15) return false;

            this.SeqNo = splittedResult[0];
            this.ConstNo = splittedResult[1];
            this.UserName = splittedResult[2];
            this.ConstName = splittedResult[3];
            this.ContractType = splittedResult[4];
            this.SalesStaff = splittedResult[5];
            this.StartDate = splittedResult[6];
            this.EndDate = splittedResult[7];
            this.Month = splittedResult[8];
            this.LicEndDate = splittedResult[9];
            this.RemainDays = splittedResult[10];
            this.Status = splittedResult[11];
            this.Amount = splittedResult[12];
            this.Reported = splittedResult[13];
            this.TankeiAmount = splittedResult[14];

            return true;
        }

        /// <summary>
        /// データをカンマ区切りの文字列に変換する。
        /// </summary>
        /// <returns>カンマ区切りの文字列。</returns>
        public string ToCsvRecord()
        {
            // ※重要※　並びは、
            // 通し番号、工事番号、顧客名所、工事件名、契約種別、着手年月日、完了年月日、期間（月）、ライセンス終了日、残日数、進捗状況、受注／精算金額、完了報告、工事完成金額、の順
            return String.Format("{0},{1},{2},{3},{4},{5},{6},{7},{8},{9},{10},{11},{12},{13},{14}"
            , this.SeqNo
            , this.ConstNo
            , this.UserName
            , this.ConstName
            , this.ContractType
            , this.SalesStaff
            , this.StartDate
            , this.EndDate
            , this.Month
            , this.LicEndDate
            , this.RemainDays
            , this.Status
            , this.Amount
            , this.Reported
            , this.TankeiAmount
                                );
        }
    }
}
