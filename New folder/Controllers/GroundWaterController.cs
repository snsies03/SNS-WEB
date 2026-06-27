using Business.DataObject;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;
using Business.Logic;
using System.Threading.Tasks;
using System.Net;
using System.Reflection;
using SNS.Filter;
using System.Drawing.Printing;
using Business.Common;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class GroundWaterController : BaseController
    {
        GroundWaterLogic groundWaterLogic = new GroundWaterLogic();
        ListItemLogic listItemLogic = new ListItemLogic();
        CommonLogic commonLogic = new CommonLogic();

        public string excelFilePath = System.Web.HttpContext.Current.Server.MapPath("~/Report/GroundWater.xlsx");

        // GET: GroundWater
        public ActionResult Index()
        {
            try
            {
                GetDataListItem();
                return View();

            }
            catch (Exception)
            {
                throw;
            }
        }

        [HttpPost]
        public ActionResult Index(GroundWaterScheduleFormModel gwModel)
        {
            try
            {
                gwModel.createdDate = commonLogic.GetCurrectTimeStamp();
                gwModel.updatedDate = commonLogic.GetCurrectTimeStamp();
                var currentUserId = CurrentSession.userId;
                gwModel.createdById = currentUserId;
                gwModel.districtName = commonLogic.GetDistrictNameByDistrictCode((int)gwModel.districtCode);
                gwModel.villageName = commonLogic.GetVillageNameByVillageCode((int)gwModel.villageCode);
                gwModel.blockName = commonLogic.GetBlockNameByBlockCode((int)gwModel.blockCode);
                var result = groundWaterLogic.InsertGWDetail(gwModel);
                TempData["Result"] = result;

                return RedirectToAction("GWList");
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }

        [HttpGet]
        public ActionResult Edit(int id)
        {
            GetDataListItem();
            GroundWaterScheduleFormModel gwModel = new GroundWaterScheduleFormModel();
            gwModel = groundWaterLogic.GetGwDetailsById(id);
            return View(gwModel);
        }

        [HttpPost]
        public ActionResult Edit(GroundWaterScheduleFormModel model)
        {
            model.updatedDate = commonLogic.GetCurrectTimeStamp();
            model.updatedById = CurrentSession.userId;
            model.districtName = commonLogic.GetDistrictNameByDistrictCode((int)model.districtCode);
            model.villageName = commonLogic.GetVillageNameByVillageCode((int)model.villageCode);
            model.blockName = commonLogic.GetBlockNameByBlockCode((int)model.blockCode);
            int result = groundWaterLogic.UpdateGwForm(model);
            TempData["isUpdated"] = result;
            return RedirectToAction("GWList");
        }

        [HttpPost]
        public ActionResult IsLockUnlock(int Id, Boolean lockUnlock)
        {
            long currentUpdatedTimeStamp = commonLogic.GetCurrectTimeStamp();
            int updatedById = CurrentSession.userId;
            groundWaterLogic.IsLockUnlock(Id, lockUnlock, currentUpdatedTimeStamp, updatedById);
            return Json(new { StatusCode = HttpStatusCode.OK }, JsonRequestBehavior.AllowGet);
        }

        public void GetDataListItem()
        {
            List<CommonModels> list_commonModel = new List<CommonModels>();
            list_commonModel = commonLogic.GetCommonDetails();
            ViewBag.Zone = listItemLogic.getZoneList();
            ViewBag.gwSchemeType = list_commonModel.Where(x => x.flag == "gwSchemeType");
            ViewBag.gwTypeOfDugWell = list_commonModel.Where(x => x.flag == "gwTypeOfDugWell");
            ViewBag.gwTypeOfTubeWell = list_commonModel.Where(x => x.flag == "gwTypeOfTubeWell");
            ViewBag.OwnershipCode = list_commonModel.Where(x => x.flag == "OwnershipCode");
            ViewBag.SocialStatus = list_commonModel.Where(x => x.flag == "SocialStatus");
            ViewBag.gender = list_commonModel.Where(x => x.flag == "gender");
            ViewBag.YearOfCommissioning = list_commonModel.Where(x => x.flag == "YearOfCommissioning");
            ViewBag.MajorSourceOfFinance = list_commonModel.Where(x => x.flag == "MajorSourceOfFinance");
            ViewBag.CurrentStatusOfScheme = list_commonModel.Where(x => x.flag == "CurrentStatusOfScheme");
            ViewBag.gwResonForTempNotinUse = list_commonModel.Where(x => x.flag == "gwResonForTempNotinUse");
            ViewBag.gwResonForPermaNotinUse = list_commonModel.Where(x => x.flag == "gwResonForPermaNotinUse");
            ViewBag.WaterDistriMethod = list_commonModel.Where(x => x.flag == "WaterDistriMethod");
            ViewBag.TypesOfLiftingDevice = list_commonModel.Where(x => x.flag == "TypesOfLiftingDevice");
            ViewBag.SourceOfEnergy = list_commonModel.Where(x => x.flag == "SourceOfEnergy");
            ViewBag.SchemeLocation = list_commonModel.Where(x => x.flag == "SchemeLocation");
            ViewBag.ReasonsForUnderUtilisation = list_commonModel.Where(x => x.flag == "ReasonsForUnderUtilisation");
            ViewBag.ReasonsforSchemeinCommandArea = list_commonModel.Where(x => x.flag == "ReasonsforSchemeinCommandArea");
            ViewBag.RechargeOfGroundWater = list_commonModel.Where(x => x.flag == "RechargeOfGroundWater");
            ViewBag.SchemeIsUnderUtilised = list_commonModel.Where(x => x.flag == "SchemeIsUnderUtilised");
            ViewBag.gwReasonsForUnderUtilisation = list_commonModel.Where(x => x.flag == "gwReasonsForUnderUtilisation"); 
            ViewBag.WbEncroactedMeasure = list_commonModel.Where(x => x.flag == "WbEncroactedMeasure");
            ViewBag.gwSourceOfFinace = list_commonModel.Where(x => x.flag == "gwSourceOfFinace"); 
            ViewBag.gwCurrentStatusOfScheme = list_commonModel.Where(x => x.flag == "gwCurrentStatusOfScheme");
            ViewBag.gwSourceOfEnergy = list_commonModel.Where(x => x.flag == "gwSourceOfEnergy");
        }
        #region Listing
        public ActionResult GWList()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            ViewBag.currentUserId = currentUserRoleId;
            ViewBag.Result = TempData["Result"];
            ViewBag.isUpdated = TempData["isUpdated"];
            //var currentUserId = CurrentSession.userId;
            //var currentUserRoleId = CurrentSession.UserTypeId;
            //ViewBag.currentUserId = currentUserRoleId;
            //ViewBag.Zone = listItemLogic.getZoneList();
            return View();
        }
        [HttpPost]
        public async Task<ActionResult> GetGWList(string zoneName = null, string districtName = null, string tehsilName = null, List<int> villageCode = null, int? statusCode = 0)
        {
            var draw = Request.Form.GetValues("draw").FirstOrDefault();
            var start = Request.Form.GetValues("start").FirstOrDefault();
            var length = Request.Form.GetValues("length").FirstOrDefault();
            string search = Request.Form.GetValues("search[value]").FirstOrDefault();
            var sortColumn = Request.Form.GetValues("columns[" + Request.Form.GetValues("order[0][column]").FirstOrDefault() + "][name]").FirstOrDefault();
            var sortColumnDir = Request.Form.GetValues("order[0][dir]").FirstOrDefault();

            string zone = string.Empty, district = string.Empty, tehsil = string.Empty, village = string.Empty;
            int? status = 0;

            if (zoneName == "Please select" || zoneName == "")
                zone = null;
            else
                zone = zoneName;

            if (districtName == "Please select" || districtName == "")
                district = null;
            else
                district = districtName;

            if (tehsilName == "Please select" || tehsilName == "")
                tehsil = null;
            else
                tehsil = tehsilName;

            if (villageCode != null)
            {
                var villageList = string.Join(", ", villageCode);
                village = villageList;
            }
            else
                village = null;

            if (statusCode != null)
            {
                status = statusCode;
            }
            else
                status = 0;

            var pageList = new PageList()
            {
                SortCol = Convert.ToInt32(sortColumn),
                SortDir = sortColumnDir,
                DisplayLength = Convert.ToInt32(length),
                GetAll = false,
                Search = search,
                ZoneName = zone,
                districtName = district,
                tehsilName = tehsil,
                VillageCode = village,
                statusCode = status,
            };

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;

            if (!string.IsNullOrEmpty(zone) && !string.IsNullOrEmpty(district) && !string.IsNullOrEmpty(tehsil))
            {
                var result = await groundWaterLogic.GetAllGW(pageList);

                if (result.StatusCode == HttpStatusCode.OK)
                {
                    long recordsTotal = 0;
                    if (result.ListObject.Any()) recordsTotal = result.ListObject.FirstOrDefault().totalCount;

                    var jsonResult = Json(new { draw = draw, recordsFiltered = recordsTotal, recordsTotal = recordsTotal, data = result.ListObject }, JsonRequestBehavior.AllowGet);
                    jsonResult.MaxJsonLength = int.MaxValue;
                    return jsonResult;
                }
            }

            return Json(new { draw = draw, recordsFiltered = 0, recordsTotal = 0, data = string.Empty }, JsonRequestBehavior.AllowGet);
            //return Json(new { error = "errorStatus:404" }, JsonRequestBehavior.AllowGet);
        }
        #endregion

        #region report
        [HttpPost]
        public ActionResult Report(List<int> groundIds)
        {
            List<GroundWaterSchedulereportModel> list = new List<GroundWaterSchedulereportModel>();
            if (groundIds != null)
            {
                var groundIdsString = string.Join(",", groundIds);
                if (groundIdsString.Length > 0 && groundIdsString.Length < 8000)
                    list = groundWaterLogic.GroundWaterReport(groundIdsString);
                else
                    return new HttpStatusCodeResult(400, "You can only select Max, 1000 checkbox to be checked.");
            }
            #region working code
            //Log.PrintLog("GW : Report Method Start");
            //KillSpecificExcelFileProcess(excelFilePath);
            //if (groundIds != null)
            //{
            //    List<GroundWaterSchedulereportModel> gwFormModelLists = new List<GroundWaterSchedulereportModel>();
            //    GroundWaterModel groundWaterModel = new GroundWaterModel();
            //    var groundIdsString = string.Join(",", groundIds);
            //    if(groundIdsString.Length > 0 && groundIdsString.Length < 8000)
            //    {
            //        Log.PrintLog("GW : Data collection start from database");
            //        var list = groundWaterLogic.GroundWaterReport(groundIdsString);
            //        Log.PrintLog("GW : Data collection end from database");
            //        var uniqueListVillage = list.Select(q => q.villageName).Distinct();

            //        foreach (var itemCode in uniqueListVillage)
            //        {
            //            int count = 0;
            //            bool printed = false;
            //            bool headerPrint = false;

            //            //Log.PrintLog("gwUniqueVillageWiseList foreach Start");
            //            List<GroundWaterSchedulereportModel> gwUniqueVillageWiseList = list.Where(x => x.villageName == itemCode).ToList();
            //            foreach (var item1 in gwUniqueVillageWiseList)
            //            {
            //                if (count <= 7)
            //                {
            //                    IsOpened(excelFilePath);
            //                    Log.PrintLog("GW : Excel Process start for open, write and close");
            //                    groundWaterModel.OpenExcel();                                
            //                    groundWaterModel.AddDataToExcel(item1, count, headerPrint);
            //                    groundWaterModel.closeExcel();
            //                    Log.PrintLog("GW : Excel Process end for open, write and close");
            //                    if (count == 7)
            //                    {
            //                        printed = true;
            //                        PrintMyExcelFile();
            //                        //groundWaterModel.OpenExcel();
            //                        //groundWaterModel.ClearExcel();
            //                        //groundWaterModel.closeExcel();
            //                        //IsOpened(excelFilePath);
            //                        count = -1;
            //                    }
            //                    else
            //                    {
            //                        printed = false;
            //                        headerPrint = false;
            //                    }
            //                    count++;
            //                }
            //            }
            //            //Log.PrintLog("gwUniqueVillageWiseList foreach End");
            //            if (printed == false)
            //            {
            //                PrintMyExcelFile();
            //                //groundWaterModel.OpenExcel();
            //                //groundWaterModel.ClearExcel();
            //                //groundWaterModel.closeExcel();
            //                //IsOpened(excelFilePath);
            //                count = -1;
            //            }
            //        }
            //        //Log.PrintLog("uniqueListVillage foreach End");
            //    }
            //    else
            //    {

            //    }
            //}
            //KillSpecificExcelFileProcess(excelFilePath);
            //Log.PrintLog("GW : Report Method End");
            //return RedirectToAction("Index");
            #endregion
            return PartialView("Report", list);
        }
        #endregion

        //static string outPutDirectory = Path.GetDirectoryName(Assembly.GetExecutingAssembly().CodeBase);
        //static string pathUrl = Path.Combine(outPutDirectory, "GroundWaters.xlsx");
        //public string excelFilePath = new Uri(pathUrl).LocalPath;
        //public string excelFilePath = System.Web.HttpContext.Current.Server.MapPath("~/Report/GroundWater.xlsx");

        #region Print_Fun
        void PrintMyExcelFile()
        {
            Log.PrintLog("GW : Printing Started From Printer");
            //IsOpened(excelFilePath);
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
            Log.PrintLog("GW : Printing Ended From Printer");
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

        [HttpPost]
        public ActionResult GetDistrict(int id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<DistrictModel> districtList = new List<DistrictModel>();
            districtList = listItemLogic.GetDistrictByZoneId(id, currentUserId, currentUserRoleId);
            return Json(districtList);

            //List<DistrictModel> districtList = new List<DistrictModel>();
            //districtList = listItemLogic.GetDistrictByZoneId(id);
            //return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetBlocksByDistrictId(int id)
        {
            List<ZoneModel> districtList = new List<ZoneModel>();
            districtList = listItemLogic.GetBlockByDistrictId(id);
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetVillageByBlockId(int id)
        {
            List<ZoneModel> villageList = new List<ZoneModel>();
            villageList = listItemLogic.GetVillageByBlockId(id);
            return Json(villageList);
        }
    }
}