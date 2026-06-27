using Business.Common;
using Business.DataObject;
using Business.Logic;
using SNS.Filter;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Web;
using System.Web.Mvc;
using Excel = Microsoft.Office.Interop.Excel;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class SurfaceWaterScheduleController : Controller
    {
        SurfaceWaterLogic surfaceWaterLogic = new SurfaceWaterLogic();

        public string excelFilePath = System.Web.HttpContext.Current.Server.MapPath("~/Report/SurfaceWater.xlsx");

        // GET: SurfaceWaterSchedule
        public ActionResult Index()
        {
            return View();
        }

        #region Report
        public ActionResult Report(List<int> surfaceIds)
        {
            Log.PrintLog("SW : Report Method Start");
            //KillSpecificExcelFileProcess(excelFilePath);
            if (surfaceIds != null)
            {
                List<SurfaceWaterScheduleFormReportModel> swFormModelsLists = new List<SurfaceWaterScheduleFormReportModel>();
                SurfaceWaterScheduleModel surfaceWaterModel = new SurfaceWaterScheduleModel();

                var surfaceIdsString = string.Join(",", surfaceIds);

                if (surfaceIdsString.Length > 0 && surfaceIdsString.Length < 8000)
                {
                    Log.PrintLog("SW : Data collection start from database");
                    var list = surfaceWaterLogic.SurfaceReport(surfaceIdsString);
                    Log.PrintLog("SW : Data collection end from database"); ;
                    var uniqueListVillage = list.Select(q => q.villageName).Distinct();

                    foreach (var itemCode in uniqueListVillage)
                    {
                        int count = 0;
                        bool printed = false;
                        bool headerPrint = false;
                        List<SurfaceWaterScheduleFormReportModel> swFormModelList = list.Where(x => x.villageName == itemCode).ToList();
                        foreach (var item1 in swFormModelList)
                        {
                            if (count <= 2)
                            {
                                IsOpened(excelFilePath);
                                Log.PrintLog("SW : Excel Process start for open, write and close");
                                surfaceWaterModel.OpenExcel();
                                surfaceWaterModel.AddDataToExcel(item1, count, headerPrint);
                                surfaceWaterModel.closeExcel();
                                Log.PrintLog("SW : Excel Process end for open, write and close");

                                if (count == 2)
                                {
                                    printed = true;
                                    PrintMyExcelFile();
                                    //IsOpened(excelFilePath);
                                    //surfaceWaterModel.OpenExcel();
                                    //surfaceWaterModel.ClearExcel();
                                    //surfaceWaterModel.closeExcel();
                                    count = -1;
                                }
                                else
                                {
                                    printed = false;
                                    headerPrint = false;
                                }
                                count++;
                            }
                        }
                        if (printed == false)
                        {
                            PrintMyExcelFile();
                            //IsOpened(excelFilePath);
                            //surfaceWaterModel.OpenExcel();
                            //surfaceWaterModel.ClearExcel();
                            //surfaceWaterModel.closeExcel();
                            count = -1;
                        }
                    }
                }               
            }
            Log.PrintLog("SW : Report Method End");
            return RedirectToAction("Index", "SurfaceWater");
        }
        #endregion

        //static string outPutDirectory = Path.GetDirectoryName(Assembly.GetExecutingAssembly().CodeBase);
        //static string pathUrl = Path.Combine(outPutDirectory, "SurfaceWater.xlsx");
        //public string excelFilePath = new Uri(pathUrl).LocalPath;
        //public string excelFilePath = System.Web.HttpContext.Current.Server.MapPath("~/Report/SurfaceWater.xlsx");

        #region Print_Fun
        void PrintMyExcelFile()
        {
            Log.PrintLog("SW : Printing Started From Printer");
            IsOpened(excelFilePath);
            Excel.Application excelApp = new Excel.Application();

            // Open the Workbook:
            Excel.Workbook wb = excelApp.Workbooks.Open(
                excelFilePath,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            // Get the first worksheet.
            // (Excel uses base 1 indexing, not base 0.)
            Excel.Worksheet ws = (Excel.Worksheet)wb.Worksheets[1];

            // Print out 1 copy to the default printer:
            ws.PrintOut(
                Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            // Cleanup:
            GC.Collect();
            GC.WaitForPendingFinalizers();

            Marshal.FinalReleaseComObject(ws);

            wb.Close(false, Type.Missing, Type.Missing);
            Marshal.FinalReleaseComObject(wb);

            excelApp.Quit();
            Marshal.FinalReleaseComObject(excelApp);
            Log.PrintLog("SW : Printing Ended From Printer");
        }
        #endregion

        #region Process Kill
        private void KillSpecificExcelFileProcess(string excelFileName)
        {
            var processes = from p in System.Diagnostics.Process.GetProcessesByName("EXCEL")
                            select p;

            foreach (var process in processes)
            {
                //if (process.MainWindowTitle == "Microsoft Excel - " + "VillageSchedule.xlsx")
                process.Kill();
            }
        }
        #endregion

        #region IsExcelOpened
        static bool IsOpened(string wbook)
        {
            try
            {
                Stream s = System.IO.File.Open(wbook, FileMode.Open, FileAccess.Read, FileShare.None);
                s.Close();
                return false;
            }
            catch (Exception)
            {
                return true;
            }
        }
        #endregion
    }
}