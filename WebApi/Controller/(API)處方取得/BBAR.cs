using Basic;
using HIS_DB_Lib;
using Microsoft.AspNetCore.Mvc;
using MySqlX.XDevAPI.Common;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;


// For more information on enabling Web API for empty projects, visit https://go.microsoft.com/fwlink/?LinkID=397860

namespace DB2VM_API.Controller._API_處方取得
{
    [Route("api/[controller]")]
    [ApiController]
    public class BBAR : ControllerBase
    {
        static public string API_Server = "http://127.0.0.1:4433";
        [HttpGet]
        public string get_order(string? BarCode)
        {
            MyTimerBasic myTimerBasic = new MyTimerBasic();
            returnData returnData = new returnData();
            try
            {
                //string folderPath = @"./rx_30";
                //string[] files = Directory.GetFiles(folderPath);
                string filePath = Path.Combine(AppContext.BaseDirectory, "rx_30", BarCode);
                string data = Basic.MyFileStream.LoadFileAllText(filePath, "utf-8");
                //string data = Basic.MyFileStream.LoadFileAllText(@$"./rx_30/{BarCode}", "utf-8");
                returnData = data.JsonDeserializet<returnData>();
                PrescriptionSet prescriptionSets = returnData.Data.ObjToClass<PrescriptionSet>();

                Prescription eff_order = prescriptionSets.有效處方.FirstOrDefault();
                if (eff_order == null)
                {
                    returnData.Code = -200;
                    returnData.Result = "取得失敗";
                    return returnData.JsonSerializationt(true);
                }
                List<DrugOrder> drugOrders = eff_order.處方;
                string 藥袋類型 = eff_order.藥袋類型;
                string 病人姓名 = eff_order.病人姓名;
                string 醫師代碼 = eff_order.醫師代碼;
                string 年齡 = eff_order.年齡;
                string 性別 = eff_order.性別;
                string 科別 = eff_order.科別;
                string 懷孕 = eff_order.懷孕;
                List<diseaseClass> diseases = eff_order.diseaseClasses;
                List<labResultClass> labResultClasses = eff_order.labResultClasses;
                string 病歷號 = "82822040";
                if (labResultClasses != null && labResultClasses.Count > 0)
                    病歷號 = labResultClasses[0].病歷號;

                List<OrderClass> orderClasses = new List<OrderClass>();
                string now = DateTime.Now.ToDateTimeString();
                int 批序 = 0;
                foreach (var item in drugOrders)
                {
                    OrderClass orderClass = new OrderClass
                    {
                        PRI_KEY = BarCode,
                        藥袋條碼 = BarCode,
                        開方日期 = now,
                        病歷號 = 病歷號,
                        領藥號 = "7777",
                        病人姓名 = 病人姓名 == "False" ? "鴻森智能" : "ANDY",
                        醫師代碼 = 醫師代碼 == "False" ? "李陳勳" : "鴻森智能",
                        藥品碼 = item.藥品碼,
                        藥品名稱 = item.藥品名稱,
                        單次劑量 = item.單次劑量,
                        頻次 = item.頻次,
                        交易量 = $"-{item.交易量}",
                        費用別 = item.費用別,
                        天數 = item.天數,
                        科別 = 科別,
                        狀態 = "未過帳",
                        備註 = 懷孕 == "True" ? "懷孕" : "",
                        藥袋類型 = 藥袋類型,
                        批序 = 批序.ToString()

                    };
                    批序 += 1;
                    orderClasses.Add(orderClass);
                }
                suspiciousRxLogClass suspiciousRxLogClasses = new suspiciousRxLogClass();
                returnData returnData_lab = labResultClass.add(API_Server, labResultClasses);
                MyTimerBasic myTimerBasic_suspiciousRxLoge = new MyTimerBasic();
                returnData returnData_order = OrderClass.update_order_list(API_Server, orderClasses);
                if (returnData_order.Code != 200) return orderClasses.JsonSerializationt(true);
                List<suspiciousRxLogClass> suspiciousRxLoges = suspiciousRxLogClass.get_by_barcode(API_Server, orderClasses[0].藥袋條碼);
                if (suspiciousRxLoges.Count == 0)
                {

                    suspiciousRxLogClasses = new suspiciousRxLogClass()
                    {
                        GUID = Guid.NewGuid().ToString(),
                        藥袋條碼 = orderClasses[0].藥袋條碼,
                        加入時間 = DateTime.Now.ToDateTimeString(),
                        病歷號 = orderClasses[0].病歷號,
                        科別 = orderClasses[0].科別,
                        醫生姓名 = orderClasses[0].醫師代碼,
                        開方時間 = orderClasses[0].開方日期,
                        藥袋類型 = orderClasses[0].藥袋類型,
                        狀態 = enum_suspiciousRxLog_status.未辨識.GetEnumName(),
                        調劑時間 = DateTime.Now.ToDateTimeString(),
                        提報時間 = DateTime.MinValue.ToDateTimeString(),
                        處理時間 = DateTime.MinValue.ToDateTimeString(),
                        性別 = 性別,
                        年齡 = 年齡,
                        diseaseClasses = diseases
                    };
                    suspiciousRxLogClass.add(API_Server, suspiciousRxLogClasses);
                }

                return returnData_order.JsonSerializationt(true);
            }
            catch (Exception ex)
            {
                returnData.Code = -200;
                returnData.Result = $"Exception:{ex.Message}";
                return returnData.JsonSerializationt(true);
            }
        }
        [HttpGet("FADC")]
        public string FADC(string? BarCode)
        {
            returnData returnData = chemotherapyOrderClass.get_by_barcode(API_Server, BarCode);
            return returnData.JsonSerializationt(true);
        }
        [HttpGet("order")]
        public string order(string? BarCode)
        {
            List<OrderClass> orderClasses = OrderClass.get_by_barcode(API_Server, BarCode);
            List<string> guids = orderClasses.Select(x => x.GUID).ToList();
            returnData returnData_orderConfig = orderConfigClass.get_by_orderGUID(API_Server, guids);
            List<orderConfigClass> orderConfigClasses = returnData_orderConfig.Data.ObjToClass<List<orderConfigClass>>();
            foreach(var item in orderClasses)
            {
                List<orderConfigClass> orderConfigs = orderConfigClasses.Where(x => x.Order_GUID == item.GUID).ToList();
                item.orderConfig = orderConfigs;
            }
            returnData returnData = new returnData();
            returnData.Data = orderClasses;
            returnData.Code = 200;
            returnData.Result = $"取得藥袋條碼{BarCode}處方資料共{orderClasses.Count}筆";
            return returnData.JsonSerializationt(true);
        }

    }

}
