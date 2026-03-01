using Basic;
using Google.Protobuf.WellKnownTypes;
using HIS_DB_Lib;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using MyOffice;
using MySql.Data.MySqlClient;
using SQLUI;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

// For more information on enabling Web API for empty projects, visit https://go.microsoft.com/fwlink/?LinkID=397860

namespace DBVM_API.Controller._API_EXCEL
{
    [Route("api/[controller]")]
    [ApiController]
    public class trading : ControllerBase
    {
        [HttpPost]
        public async Task<string> excel_upload_extra([FromForm] IFormFile file)
        {
            var formFile = Request.Form.Files.FirstOrDefault();

            if (formFile == null)
            {
                throw new Exception("文件不能為空");
            }
            string extension = Path.GetExtension(formFile.FileName); // 获取文件的扩展名
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);


            List<medClass> medClasses = medClass.get_med_cloud("http://127.0.0.1:4433");
            List<medClass> medClasses_buf = new List<medClass>();

            List<transactionsClass> transactionsClasses = new List<transactionsClass>();
            using (MemoryStream memoryStream = new MemoryStream())
            {
                await formFile.CopyToAsync(memoryStream);
                System.Data.DataTable dt = ExcelClass.NPOI_LoadFile(memoryStream.ToArray(), extension);
                List<object[]> list_value = dt.DataTableToRowList();
                string 庫存量 = list_value[0][(int)enum_交易紀錄匯入.結存量].ObjectToString().Trim();
                string 日期 = list_value[0][(int)enum_交易紀錄匯入.日期].ObjectToString().Trim();
                DateTime dateTime_init = 日期.StringToDateTime();
                for (int i = 0; i < list_value.Count; i++)
                {
                    string 領藥號 = list_value[i][(int)enum_交易紀錄匯入.領藥號].ObjectToString().Trim();
                    string 收入 = list_value[i][(int)enum_交易紀錄匯入.收入].ObjectToString().Trim();
                    if (領藥號.StringIsEmpty() && 收入.StringIsEmpty()) continue;
                    string 調劑量 = list_value[i][(int)enum_交易紀錄匯入.調劑量].ObjectToString().Trim();
                    
                    transactionsClass transactions = new transactionsClass();
                    transactions.藥品碼 = list_value[i][(int)enum_交易紀錄匯入.藥品碼].ObjectToString();
                    medClasses_buf = medClasses.Where(temp => temp.藥品碼 == transactions.藥品碼).ToList();
                    transactions.藥品名稱 = medClasses_buf.Count > 0 ? medClasses_buf[0].藥品名稱 : "";
                    transactions.動作 = 收入.StringIsEmpty() ? "掃碼領藥" : "掃碼退藥";
                    transactions.領藥號 = 領藥號;
                    transactions.庫存量 = 庫存量;
                    transactions.交易量 = 收入.StringIsEmpty() ? $"-{調劑量}" : $"{收入}";
                    string 結存量 = (庫存量.StringToDouble() + transactions.交易量.StringToDouble()).ToString();
                    transactions.結存量 = 結存量;
                    庫存量 = 結存量;
                    transactions.病歷號 = list_value[i][(int)enum_交易紀錄匯入.病歷號].ObjectToString().Trim();
                    string 操作時間 = string.Empty;
                    string 日期_ = list_value[i][(int)enum_交易紀錄匯入.日期].ObjectToString().Trim();
                   
                    if (日期 != 日期_) 日期 = 日期_;
                    DateTime dateTime = 日期.StringToDateTime();
                    if (dateTime_init.Date == dateTime.Date)
                    {
                        dateTime_init = dateTime_init.AddMinutes(10);

                    }
                    else 
                    {
                        dateTime_init = dateTime;
                    }
                    transactions.操作時間 = dateTime_init.ToDateTimeString();
                    transactions.開方時間 = dateTime_init.ToDateTimeString();

                    transactionsClasses.Add(transactions);

                }

            }

            transactionsClass.add("http://127.0.0.1:4433", transactionsClasses,"A7","調劑台");
            return "OK";
        }

        public enum enum_交易紀錄匯入
        {
            日期,
            收入,
            領藥號,
            病歷號,
            調劑量,
            結存量,
            藥品碼
        }
    }
}
