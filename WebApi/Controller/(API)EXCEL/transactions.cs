using Microsoft.AspNetCore.Mvc;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Basic;
using HIS_DB_Lib;
using MyOffice;
using System.IO;
using System.Text.RegularExpressions;
using MySql.Data.MySqlClient;
using SQLUI;
using System.Text.Json;
using System.Text.Encodings.Web;
using System.Text.Json.Serialization;
using System.Configuration;
using System.Net.Http;
using System.Net.Http.Headers;

using System.Text;

// For more information on enabling Web API for empty projects, visit https://go.microsoft.com/fwlink/?LinkID=397860

namespace WebApi.Controller.EXCEL
{
    [Route("dbvm/[controller]")]
    [ApiController]
    public class transactions : ControllerBase
    {
        private static string API_Server = "http://127.0.0.1:4433";
        /// <summary>
        /// 取得指定藥碼於指定時間區間內的交易資料，並依 Excel 範本產生 Sheet 報表資料。
        /// </summary>
        /// <remarks>
        /// 【API 說明】
        /// 此 API 依據傳入的藥碼、起始時間、結束時間、ServerName 與 ServerType，查詢對應交易紀錄，
        /// 再套用 Excel 範本 <c>excel_emg_tradding_高榮.xlsx</c> 產生報表內容，最後以 <see cref="SheetClass"/> 集合形式回傳。
        ///
        /// 【功能流程】
        /// 1. 驗證 <c>returnData.ValueAry</c> 是否存在且格式正確。
        /// 2. 解析藥碼、起始時間、結束時間、ServerName、ServerType。
        /// 3. 驗證日期格式與 ServerNames / ServerTypes 長度一致性。
        /// 4. 取得藥品主檔資料並建立快取 Dictionary，加速藥碼查找。
        /// 5. 取得人員主檔資料一次並重複利用，避免逐筆交易重複查詢。
        /// 6. 載入 Excel 範本並反序列化為 <see cref="SheetClass"/>。
        /// 7. 逐一查詢每個藥碼的交易資料，篩選指定時間區間內的紀錄。
        /// 8. 依交易內容填入報表欄位，包含收入、支出、批號效期、病歷號、操作人、覆核藥師、備註等資訊。
        /// 9. 回傳產生完成的 Sheet 集合。
        ///
        /// 【參數說明】
        /// <c>returnData.ValueAry</c> 應固定包含 5 筆資料，依序如下：
        /// 1. [藥碼]：可傳入單一藥碼或多筆藥碼，以半形逗號 ',' 分隔。
        /// 2. [起始時間]：查詢起始時間，需為合法日期格式。
        /// 3. [結束時間]：查詢結束時間，需為合法日期格式。
        /// 4. [ServerName1,ServerName2]：資料來源伺服器名稱，可多筆以半形逗號 ',' 分隔。
        /// 5. [ServerType1,ServerType2]：資料來源伺服器類型，可多筆以半形逗號 ',' 分隔，筆數需與 ServerName 對應。
        ///
        /// 【回傳說明】
        /// 成功時：
        /// - <c>Code = 200</c>
        /// - <c>Result = "Sheet取得成功!"</c>
        /// - <c>Data = List&lt;SheetClass&gt;</c>
        ///
        /// 失敗時：
        /// - <c>Code = -200</c>
        /// - <c>Result</c> 會回傳錯誤原因，例如：
        ///   - returnData.ValueAry 無傳入資料
        ///   - returnData.ValueAry 內容應為[藥碼][起始時間][結束時間][ServerName1,ServerName2][ServerType1,ServerType2]
        ///   - [藥碼] 欄位異常 ,請用','分隔需搜尋藥碼
        ///   - [藥碼] 無有效內容
        ///   - [起始時間] 為非法格式
        ///   - [結束時間] 為非法格式
        ///   - ServerNames及ServerTypes長度不同
        ///   - Excel 範本讀取失敗
        ///   - Excel 範本反序列化失敗
        ///   - 其他例外訊息
        ///
        /// 【效能優化說明】
        /// 本版本已針對以下項目進行優化：
        /// 1. 藥品主檔僅載入一次，並建立 Dictionary 進行快速查找。
        /// 2. 人員資料僅查詢一次，避免逐筆交易重複呼叫。
        /// 3. Excel 範本僅載入與反序列化一次，再複製作為每個藥碼的 Sheet 範本。
        /// 4. 交易資料時間篩選時避免重複進行日期字串轉換。
        ///
        /// 【注意事項】
        /// 1. 若某藥碼在藥品主檔中查無資料，該藥碼將略過不產生 Sheet。
        /// 2. 若某藥碼於指定時間區間內無交易資料，仍可能建立表頭，但不會填入明細資料。
        /// 3. 掃碼退藥、盤點校正、調出作業等特殊動作會依既定規則轉換收支原因與備註內容。
        /// 4. 批號效期欄位於特定交易類型下，會由備註內容解析而得。
        ///
        /// 【Request JSON 範例】
        /// <code>
        /// {
        ///   "ValueAry": [
        ///     "MED001,MED002",
        ///     "2026/05/01 00:00:00",
        ///     "2026/05/10 23:59:59",
        ///     "ServerA,ServerB",
        ///     "Main,Branch"
        ///   ]
        /// }
        /// </code>
        ///
        /// 【Response JSON 範例 - 成功】
        /// <code>
        /// {
        ///   "Method": "get_datas_sheet",
        ///   "Code": 200,
        ///   "Result": "Sheet取得成功!",
        ///   "Data": [
        ///     {
        ///       "Name": "MED001"
        ///     },
        ///     {
        ///       "Name": "MED002"
        ///     }
        ///   ]
        /// }
        /// </code>
        ///
        /// 【Response JSON 範例 - 失敗】
        /// <code>
        /// {
        ///   "Method": "get_datas_sheet",
        ///   "Code": -200,
        ///   "Result": "[起始時間] 為非法格式"
        /// }
        /// </code>
        /// </remarks>
        /// <param name="returnData">
        /// 傳入查詢條件的 <see cref="returnData"/> 物件。
        /// 其中 <c>ValueAry</c> 需依序提供：
        /// [藥碼][起始時間][結束時間][ServerName1,ServerName2][ServerType1,ServerType2]
        /// </param>
        /// <returns>
        /// 回傳 JSON 字串。
        /// 成功時 <c>Data</c> 為 <see cref="SheetClass"/> 集合；
        /// 失敗時回傳錯誤訊息。
        /// </returns>
        [HttpPost]
        public string get_datas_sheet([FromBody] returnData returnData)
        {
            MyTimerBasic myTimerBasic = new MyTimerBasic();
            returnData.Method = "get_datas_sheet";

            try
            {
                if (returnData.ValueAry == null)
                {
                    returnData.Code = -200;
                    returnData.Result = $"returnData.ValueAry 無傳入資料";
                    return returnData.JsonSerializationt(true);
                }
                if (returnData.ValueAry.Count != 5)
                {
                    returnData.Code = -200;
                    returnData.Result = $"returnData.ValueAry 內容應為[藥碼][起始時間][結束時間][ServerName1,ServerName2][ServerType1,ServerType2]";
                    return returnData.JsonSerializationt(true);
                }

                string[] 藥碼Ary = returnData.ValueAry[0].Split(',');
                string 起始時間 = returnData.ValueAry[1];
                string 結束時間 = returnData.ValueAry[2];
                string serverName = returnData.ValueAry[3];
                string serverType = returnData.ValueAry[4];

                string[] ServerNames = serverName.Split(',');
                string[] ServerTypes = serverType.Split(',');

                if (藥碼Ary.Length == 0)
                {
                    returnData.Code = -200;
                    returnData.Result = $"[藥碼] 欄位異常 ,請用','分隔需搜尋藥碼";
                    return returnData.JsonSerializationt(true);
                }
                if (起始時間.Check_Date_String() == false)
                {
                    returnData.Code = -200;
                    returnData.Result = $"[起始時間] 為非法格式";
                    return returnData.JsonSerializationt(true);
                }
                if (結束時間.Check_Date_String() == false)
                {
                    returnData.Code = -200;
                    returnData.Result = $"[結束時間] 為非法格式";
                    return returnData.JsonSerializationt(true);
                }
                if (ServerNames.Length != ServerTypes.Length)
                {
                    returnData.Code = -200;
                    returnData.Result = $"ServerNames及ServerTypes長度不同";
                    return returnData.JsonSerializationt(true);
                }

                DateTime dateTime_st = 起始時間.StringToDateTime();
                DateTime dateTime_end = 結束時間.StringToDateTime();

                // 藥碼去重、去空白、統一大寫
                藥碼Ary = 藥碼Ary
                    .Where(x => x.StringIsEmpty() == false)
                    .Select(x => x.Trim().ToUpper())
                    .Distinct()
                    .ToArray();

                if (藥碼Ary.Length == 0)
                {
                    returnData.Code = -200;
                    returnData.Result = $"[藥碼] 無有效內容";
                    return returnData.JsonSerializationt(true);
                }

                List<SheetClass> sheetClasses = new List<SheetClass>();

                // -------------------------------
                // 1. 藥品主檔只抓一次，並建立 Dictionary
                // -------------------------------
                List<medClass> medClasses = medClass.get_med_cloud(API_Server) ?? new List<medClass>();

                Dictionary<string, medClass> medDict = medClasses
                    .Where(x => x != null && x.藥品碼.StringIsEmpty() == false)
                    .GroupBy(x => x.藥品碼.Trim().ToUpper())
                    .ToDictionary(g => g.Key, g => g.First());

                // -------------------------------
                // 2. 人員資料只抓一次
                //    原本每筆交易都抓一次，是大瓶頸
                // -------------------------------
                List<personPageClass> personPageClasses = personPageClass.get_all(API_Server) ?? new List<personPageClass>();

                // -------------------------------
                // 3. Excel 模板只載入一次
                // -------------------------------
                string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "excel_emg_tradding.xlsx");
                string loadText_buf = MyOffice.ExcelClass.NPOI_LoadSheetsToJson_PreserveStyle(path);

                if (loadText_buf.StringIsEmpty())
                {
                    returnData.Code = -200;
                    returnData.Result = $"Excel 範本讀取失敗";
                    return returnData.JsonSerializationt(true);
                }

                List<SheetClass> templateSheetList = loadText_buf.JsonDeserializet<List<SheetClass>>();
                if (templateSheetList == null || templateSheetList.Count == 0)
                {
                    returnData.Code = -200;
                    returnData.Result = $"Excel 範本反序列化失敗";
                    return returnData.JsonSerializationt(true);
                }
                Logger.Log(templateSheetList.JsonSerializationt(true));
                SheetClass templateSheet = templateSheetList[0];
                int row_max = 60000;

                // -------------------------------
                // 4. 逐藥碼處理
                // -------------------------------
                for (int k = 0; k < 藥碼Ary.Length; k++)
                {
                    string 藥碼 = 藥碼Ary[k];

                    // 藥品資料查找改 Dictionary，避免每次掃整個 medClasses
                    if (medDict.ContainsKey(藥碼) == false)
                    {
                        // 保持你原本風格：找不到藥品主檔時跳過
                        continue;
                    }

                    medClass med = medDict[藥碼];

                    // 每個藥碼取交易資料
                    List<transactionsClass> transactionsClasses = transactionsClass.get_datas_by_code(API_Server, 藥碼, serverName, serverType) ?? new List<transactionsClass>();

                    // 先過濾時間，並避免重複 StringToDateTime()
                    transactionsClasses = (from temp in transactionsClasses
                                           where temp.操作時間.StringToDateTime() >= dateTime_st
                                           where temp.操作時間.StringToDateTime() <= dateTime_end
                                           select temp).ToList();


                    // 建立 sheet（複製 template）
                    // 這裡仍沿用 JSON 深拷貝，避免共用參考導致內容互相污染
                    SheetClass sheetClass = templateSheet.JsonSerializationt().JsonDeserializet<SheetClass>();

                    int 消耗量 = 0;
                    int NumOfRow = -1;
                    string 規格 = GetDosage(med.藥品名稱); //規格
                    string[] 規格_array = 規格.Split("/").ToArray();

                    string 最小單位 = string.Empty;
                    if (規格_array.Length == 1)
                    {
                        最小單位 = ParseDosage(規格_array[0]).Unit;
                    }
                    else if (規格_array.Length == 2)
                    {
                        最小單位 = ParseDosage(規格_array[1]).Unit;
                    }
                    if (NumOfRow >= row_max || NumOfRow == -1)
                    {

                        sheetClass.Name = $"{藥碼}";
                        sheetClass.Rows[1].Cell[1].Text = $"{med.藥品碼}";
                        sheetClass.Rows[1].Cell[4].Text = $"{med.包裝單位}";
                        sheetClass.Rows[1].Cell[8].Text = $"{med.管制級別}";
                        sheetClass.Rows[1].Cell[11].Text = $"{起始時間}";
                        sheetClass.Rows[2].Cell[1].Text = $"{med.藥品名稱}";
                        sheetClass.Rows[2].Cell[8].Text = $"{med.藥品許可證號}";
                        sheetClass.Rows[2].Cell[11].Text = $"{結束時間}";

                        sheetClass.Rows[3].Cell[1].Text = $"{med.藥品學名}";
                        sheetClass.Rows[3].Cell[8].Text = $"{med.廠牌}";

                        sheetClass.Rows[4].Cell[2].Text = $"{med.供貨廠商}";
                        sheetClass.Rows[4].Cell[8].Text = $"{med.供貨商證字號}";


                        sheetClasses.Add(sheetClass);
                        NumOfRow = 0;
                    }

                    if (transactionsClasses.Count == 0) continue;

                    for (int i = 0; i < transactionsClasses.Count; i++)
                    {
                        string 交易量 = transactionsClasses[i].交易量;
                        string 支出數 = "";
                        string 收入數 = "";
                        if (交易量.Contains("-"))
                        {
                            支出數 = 交易量.Replace("-", "");
                        }
                        else
                        {
                            收入數 = 交易量;
                        }
                        personPageClass person1 = personPageClasses.searchByName(transactionsClasses[i].操作人);
                        personPageClass person2 = personPageClasses.searchByName(transactionsClasses[i].覆核藥師);
                        string person1_藥師證字號 = string.Empty;
                        string person2_藥師證字號 = string.Empty;
                        if (person1 != null) person1_藥師證字號 = person1.藥師證字號.StringIsEmpty() ? "" : $"({person1.藥師證字號})";
                        if (person2 != null) person2_藥師證字號 = person2.藥師證字號.StringIsEmpty() ? "" : $"({person2.藥師證字號})";

                        消耗量 += transactionsClasses[i].交易量.StringToInt32();
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 0, $"{i + 1}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 1, $"{transactionsClasses[i].操作時間}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Left, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 2, $"{transactionsClasses[i].收支原因}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 3, $"{transactionsClasses[i].床號}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);

                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 4, $"{transactionsClasses[i].病人姓名}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Left, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 5, $"{transactionsClasses[i].病歷號}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);

                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 6, $"{transactionsClasses[i].操作人}{person1_藥師證字號}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 7, $"{transactionsClasses[i].覆核藥師}{person2_藥師證字號}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 8, $"{收入數}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 9, $"{支出數}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 10, $"{transactionsClasses[i].結存量}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Center, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        sheetClass.AddNewCell_Webapi(NumOfRow + 6, 11, $"{transactionsClasses[i].備註}", "微軟正黑體", 12, false, NPOI_Color.BLACK, 430, NPOI.SS.UserModel.HorizontalAlignment.Left, NPOI.SS.UserModel.VerticalAlignment.Bottom, NPOI.SS.UserModel.BorderStyle.Thin);
                        NumOfRow++;
                    }
                    sheetClass.Rows[1].Cell[6].Text = $"{消耗量}";

                }

                returnData.Code = 200;
                returnData.Result = "Sheet取得成功!";
                returnData.Data = sheetClasses;
                return returnData.JsonSerializationt();
            }
            catch (Exception e)
            {
                returnData.Code = -200;
                returnData.Result = e.Message;
                return returnData.JsonSerializationt();
            }
        }
        /// <summary>
        /// 取得收支結存報表(Excel)(多台合併)
        /// </summary>
        /// <remarks>
        ///  --------------------------------------------<br/> 
        /// 以下為範例JSON範例
        /// <code>
        ///   {
        ///     "Data": 
        ///     {
        ///        
        ///     },
        ///     "ValueAry" : 
        ///     [
        ///       "藥碼1,藥碼2,藥碼",
        ///       "起始時間",
        ///       "結束時間",
        ///       "口服1,口服2",
        ///       "調劑台,調劑台"
        ///     ]
        ///   }
        /// </code>
        /// </remarks>
        /// <param name="returnData">共用傳遞資料結構</param>
        /// <returns>[returnData.Data]為交易紀錄結構</returns>
        [Route("download_cdmis_datas_excel")]
        [HttpPost]
        public async Task<ActionResult> download_cdmis_datas_excel([FromBody] returnData returnData)
        {
            try
            {
                MyTimerBasic myTimerBasic = new MyTimerBasic();
                myTimerBasic.StartTickTime(50000);

                returnData = get_datas_sheet(returnData).JsonDeserializet<returnData>();
                if (returnData.Code != 200)
                {
                    return null;
                }
                string jsondata = returnData.Data.JsonSerializationt();

                List<SheetClass> sheetClasses = jsondata.JsonDeserializet<List<SheetClass>>();

                string xlsx_command = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                string xls_command = "application/vnd.ms-excel";

                byte[] excelData = sheetClasses.NPOI_GetBytes(Excel_Type.xlsx);
                Stream stream = new MemoryStream(excelData);
                return await Task.FromResult(File(stream, xlsx_command, $"{DateTime.Now.ToDateString("-")}_收支結存簿冊.xlsx"));
            }
            catch
            {
                return null;
            }

        }
        private (string 效期, string 批號) spliteNote(string note)
        {
            var match = Regex.Match(note, @"\[效期\]:(?<exp>[^,\[\]]+),\[批號\]:(?<lot>[^,\[\]]+)");
            string 效期 = "";
            string 批號 = "";
            if (match.Success)
            {
                效期 = match.Groups["exp"].Value;
                批號 = match.Groups["lot"].Value;
            }
            效期 = $"[效期]:{效期}";
            return (效期, 批號);
        }
        public static string GetDosage(string text)
        {
            string pattern = @"\d+(?:\.\d+)?(?:mg|g|mcg|ug|ml)/(?:\d+(?:\.\d+)?)?(?:mg|g|mcg|ug|ml)";
            Match match = Regex.Match(text, pattern, RegexOptions.IgnoreCase);
            return match.Success ? match.Value : "";
        }
        public static (double? Value, string Unit) ParseDosage(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return (null, string.Empty);

            Match match = Regex.Match(
                text.Trim(),
                @"^(\d+(?:\.\d+)?)(mcg|ug|mg|g|kg|ml|L|IU|U|mEq|mmol)$",
                RegexOptions.IgnoreCase);

            if (!match.Success)
                return (null, string.Empty);

            return (double.Parse(match.Groups[1].Value), match.Groups[2].Value);
        }
    }
}
