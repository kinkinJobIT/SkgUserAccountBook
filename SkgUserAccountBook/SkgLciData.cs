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
    internal class SkgLciData
    {
        //>>>-------------------------------------------------------------->>>//
        #region プロパティ＆フィールド
        //>>>-------------------------------------------------------------->>>//

        /// <summary>
        /// 通し番号
        /// </summary>
        [DataMember]
        internal int SeqNo { get; set; }
        /// <summary>
        /// 工事番号
        /// </summary>
        [DataMember]
        internal int ConstNo { get; set; }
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
        internal DateTime StartDate { get; set; }
        /// <summary>
        /// 完成予定日
        /// </summary>
        [DataMember]
        internal DateTime EndDate { get; set; }
        /// <summary>
        /// 期間（月）
        /// </summary>
        [DataMember]
        internal int Month { get; set; }
        /// <summary>
        /// ライセンス期日
        /// </summary>
        [DataMember]
        internal DateTime LicEndDate { get; set; }
        /// <summary>
        /// 受注／精算金額
        /// </summary>
        [DataMember]
        internal int Amount { get; set; }
        /// <summary>
        /// ライセンス残日数
        /// </summary>
        [DataMember]
        internal int RemainDays { get; set; }
        /// <summary>
        /// 進捗状況（進行中／完了）
        /// </summary>
        [DataMember]
        internal string Status { get; set; }
        /// <summary>
        /// 完了報告（済み＝true）
        /// </summary>
        [DataMember]
        internal bool Reported { get; set; }
        /// <summary>
        /// 工事完成金額（単契）
        /// </summary>
        [DataMember]
        internal int TankeiAmount { get; set; }
        #endregion //プロパティ＆フィールド
        //<<<==============================================================<<<//

        internal SkgLciData()
        {
            this.SeqNo = 0;
            this.Amount = 0;
            this.ConstNo = 0;
            this.Month = 0;
            this.RemainDays = 0;
            this.TankeiAmount = 0;
            this.ContractType = "";
            this.ConstName = "";
            this.UserName = "";
            this.SalesStaff = "";
            this.Status = "";
            this.StartDate = DateTime.Today;
            this.EndDate = DateTime.Today;
            this.LicEndDate = DateTime.Today;
            this.Reported = false;
        }

        /// <summary>
        /// データをカンマ区切りの文字列にして返す。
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
            , this.StartDate.Date
            , this.EndDate.Date
            , this.Month
            , this.LicEndDate.Date
            , this.RemainDays
            , this.Status
            , this.Amount
            , this.Reported
            , this.TankeiAmount
                                );
        }
    }
}
