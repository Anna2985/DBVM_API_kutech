using Basic;
using HIS_DB_Lib;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using MyOffice;
using NPOI.SS.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.XSSF.UserModel;
using SQLUI;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data;
using System.IO;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using H_Pannel_lib;

// For more information on enabling Web API for empty projects, visit https://go.microsoft.com/fwlink/?LinkID=397860

namespace DBVM_API.Controller._API_疫苗冰箱
{
    [Route("api/[controller]")]
    [ApiController]
    public class vaccine : ControllerBase
    {
        [HttpPost]
        public async Task<string> excel_upload_local(returnData returnData)
        {
            MyTimerBasic myTimerBasic = new MyTimerBasic();
            myTimerBasic.StartTickTime(50000);

            try
            {
                
                // 你要讀的「伺服器本機」Excel 路徑
                //string filePath = @"C:\data\cloud_drug.xlsx";
                string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "疫苗冰箱.xlsx");

                if (!System.IO.File.Exists(filePath))
                {
                    returnData.Code = -200;
                    returnData.Result = $"檔案不存在: {filePath}";
                    return returnData.JsonSerializationt(true);
                }

                string extension = Path.GetExtension(filePath);
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

                byte[] fileBytes = await System.IO.File.ReadAllBytesAsync(filePath);

                System.Data.DataTable dt = ExcelClass.NPOI_LoadFile(fileBytes, extension);
                dt = dt.ReorderTable(new enum_疫苗());

                if (dt == null)
                {
                    returnData.Code = -200;
                    returnData.Result = "文件表頭無效!";
                    return returnData.JsonSerializationt(true);
                }

                List<object[]> list_value = dt.DataTableToRowList();
                if (list_value.Count == 0)
                {
                    returnData.Code = -200;
                    returnData.Result = "文件內容不得為空";
                    return returnData.JsonSerializationt(true);
                }
                Random rnd = new Random();
                
                List<DeviceBasic> deviceBasics = new List<DeviceBasic>();
                for (int i =0; i < list_value.Count(); i++)
                {
                    DeviceBasic deviceBasic = new DeviceBasic();
                    deviceBasic.Scientific_Name = list_value[i][(int)enum_疫苗.英文藥名一]?.ToString().Trim();
                    deviceBasic.Name = list_value[i][(int)enum_疫苗.中文藥名]?.ToString().Trim();

                    deviceBasic.Code = list_value[i][(int)enum_疫苗.藥碼]?.ToString().Trim();
                    deviceBasic.ChineseName = list_value[i][(int)enum_疫苗.中文說明]?.ToString().Trim();
                    deviceBasic.CustomText1 = list_value[i][(int)enum_疫苗.公費自費]?.ToString().Trim();           
                    deviceBasic.Inventory = rnd.Next(1, 31).ToString();
                    deviceBasics.Add(deviceBasic);
                }

                returnData.Data = deviceBasics;
                returnData.Code = 200;
                returnData.TimeTaken = myTimerBasic.ToString();
                returnData.Result = $"取得資料共<{deviceBasics.Count}>筆";
                return returnData.JsonSerializationt(true);
            }
            catch (Exception e)
            {
                returnData.Code = -200;
                returnData.Result = e.Message;
                return returnData.JsonSerializationt(true);
            }
        }
        public enum enum_疫苗
        {
            ATC碼,    
            藥碼,
            健保碼, 
            中文藥名,
            英文藥名一,
            英文藥名二,   
            公費自費,   
            中文說明
        }
    }
}

