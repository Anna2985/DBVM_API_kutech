using System;
using Basic;
using HIS_DB_Lib;
namespace ConsoleApp_medPageCloud
{
    class Program
    {
        static void Main(string[] args)
        {
            Console.WriteLine("藥檔更新開始");
            string url = "http://127.0.0.1:4433/api/med_cart/update_data";
            string json_in = new returnData().JsonSerializationt();
            string json = Basic.Net.WEBApiPostJson(url, json_in);
            Console.WriteLine("藥檔更新結束");
           
        }
    }
}
