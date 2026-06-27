using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using Business.DataObject;
using Business.Logic;
using System.Threading.Tasks;
using System.Net;
using System.Reflection;
using System.IO;
using SNS.Filter;
using System.Drawing.Printing;
using System.Web.UI;
using Business.Common;

namespace SNS.Controllers
{
    public class VillageScheduleController : BaseController
    {
        VillageLogic villageLogic = new VillageLogic();
        ListItemLogic listItemLogic = new ListItemLogic();
        CommonLogic commonLogic = new CommonLogic();

        public string excelFilePath = System.Web.HttpContext.Current.Server.MapPath("~/Report/VillageSchedule.xlsx");
        // GET: VillageSchedule
        public ActionResult Index()
        {
            GetDataListItem();
            return View();
        }
        [HttpPost]
        public ActionResult Index(VillageScheduleFormModel vsModel)
        {
            vsModel.createdDate = commonLogic.GetCurrectTimeStamp();
            vsModel.updatedDate = commonLogic.GetCurrectTimeStamp();
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            vsModel.createdById = currentUserId;
            vsModel.districtName = commonLogic.GetDistrictNameByDistrictCode((int)vsModel.districtCode);
            vsModel.villageName = commonLogic.GetVillageNameByVillageCode((int)vsModel.villageCode);
            vsModel.blockName = commonLogic.GetBlockNameByBlockCode((int)vsModel.blockCode);
            var result = villageLogic.InsertVSDetail(vsModel);
            TempData["Result"] = result;
            return RedirectToAction("VSList");
        }

        public ActionResult GetVillageNameByDisBlockVillIds(int districtId, int blockId, int villageId)
        {
            try
            {
                int result = villageLogic.GetVillageCodeByDisBlockVillIds(districtId, blockId, villageId);
                return Json(result);

            }
            catch (Exception ex)
            {
                return Json(ex);
            }
        }

        [HttpGet]
        public ActionResult Edit(int id)
        {
            GetDataListItem();
            VillageScheduleFormModel model = new VillageScheduleFormModel();
            model = villageLogic.GetVsDetailsById(id);
            return View(model);
        }

        [HttpPost]
        public ActionResult Edit(VillageScheduleFormModel vsModel)
        {
            vsModel.updatedDate = commonLogic.GetCurrectTimeStamp();
            vsModel.updatedById = CurrentSession.userId;
            vsModel.districtName = commonLogic.GetDistrictNameByDistrictCode((int)vsModel.districtCode);
            vsModel.villageName = commonLogic.GetVillageNameByVillageCode((int)vsModel.villageCode);
            vsModel.blockName = commonLogic.GetBlockNameByBlockCode((int)vsModel.blockCode);
            int result = villageLogic.UpdateVsForm(vsModel);
            TempData["IsUpdated"] = result;
            return RedirectToAction("VSList");

        }

        [HttpPost]
        public ActionResult IsLockUnlock(int Id, Boolean lockUnlock)
        {
            long currentUpdatedTimeStamp = commonLogic.GetCurrectTimeStamp();
            int updatedById = CurrentSession.userId;
            villageLogic.IsLockUnlock(Id, lockUnlock, currentUpdatedTimeStamp, updatedById);
            return Json(new { StatusCode = HttpStatusCode.OK }, JsonRequestBehavior.AllowGet);
        }

        public void GetDataListItem()
        {
            List<CommonModels> listcommonModel = new List<CommonModels>();
            listcommonModel = commonLogic.GetCommonDetails();
            ViewBag.Zone = listItemLogic.getZoneList();
            ViewBag.VillageType = listcommonModel.Where(x => x.flag == "VillageType");
            ViewBag.MajorMinor = listcommonModel.Where(x => x.flag == "SchemeIsUnderUtilised");
            ViewBag.VillageWUA = listcommonModel.Where(x => x.flag == "VillageWUA");
        }

        #region List
        public ActionResult VSList()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            ViewBag.currentUserId = currentUserRoleId;
            ViewBag.Result = TempData["Result"];
            ViewBag.IsUpdated = TempData["IsUpdated"];
            return View();
        }
        [HttpPost]
        public async Task<ActionResult> GetVSList(string zoneName = null, string districtName = null, string tehsilName = null, List<int> villageCode = null)
        {
            var draw = Request.Form.GetValues("draw").FirstOrDefault();
            var start = Request.Form.GetValues("start").FirstOrDefault();
            var length = Request.Form.GetValues("length").FirstOrDefault();
            string search = Request.Form.GetValues("search[value]").FirstOrDefault();
            var sortColumn = Request.Form.GetValues("columns[" + Request.Form.GetValues("order[0][column]").FirstOrDefault() + "][name]").FirstOrDefault();
            var sortColumnDir = Request.Form.GetValues("order[0][dir]").FirstOrDefault();

            string zone = string.Empty, district = string.Empty, tehsil = string.Empty, village = string.Empty;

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
            };

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;


            if (!string.IsNullOrEmpty(zone) && !string.IsNullOrEmpty(district) && !string.IsNullOrEmpty(tehsil))
            {
                var result = await villageLogic.GetAllVS(pageList);

                if (result.StatusCode == HttpStatusCode.OK)
                {
                    long recordsTotal = 0;
                    if (result.ListObject.Any()) recordsTotal = result.ListObject.FirstOrDefault().totalCount;

                    return Json(new { draw = draw, recordsFiltered = recordsTotal, recordsTotal = recordsTotal, data = result.ListObject }, JsonRequestBehavior.AllowGet);
                }
            }

            return Json(new { draw = draw, recordsFiltered = 0, recordsTotal = 0, data = string.Empty }, JsonRequestBehavior.AllowGet);
            //return Json(new { error = "errorStatus:404" }, JsonRequestBehavior.AllowGet);
        }
        #endregion

        #region Report
        [HttpPost]
        public ActionResult Report(List<int> villageIds)
        {
            //Log.PrintLog("VS : Report Method Start");
            //if (IsOpened(excelFilePath) == true)
            //{
            //    KillSpecificExcelFileProcess(excelFilePath);
            //}

            List<VillageScheduleReportModel> list = new List<VillageScheduleReportModel>();
            if (villageIds != null)
            {
                var villageIdsString = string.Join(",", villageIds);
                if (villageIdsString.Length > 0 && villageIdsString.Length < 8000)
                    list = villageLogic.VillageReport(villageIdsString);
                else
                    return new HttpStatusCodeResult(400, "You can only select Max, 1000 checkbox to be checked.");
            }

            //VillageScheduleModel _villageScheduleModel = new VillageScheduleModel();
            //foreach (var item in villageIds)
            //{
            //    Log.PrintLog("VS : Data collection start from database - Excel Process start for open, write and close");
            //    _villageScheduleModel.OpenExcel();
            //  _villageScheduleModel.AddDataToExcel(villageLogic.VillageReport(item));
            //    _villageScheduleModel.closeExcel();
            //    Log.PrintLog("VS : Data collection start from database - Excel Process End for open, write and close");
            //    PrintMyExcelFile();
            //}

            Log.PrintLog("VS : Report Method End");
            return PartialView("Report", list);
        }

        //static string outPutDirectory = Path.GetDirectoryName(Assembly.GetExecutingAssembly().CodeBase);
        //static string pathUrl = Path.Combine(outPutDirectory, "VillageSchedule.xlsx");
        //public string excelFilePath = new Uri(pathUrl).LocalPath;
        //public string excelFilePath = System.Web.HttpContext.Current.Server.MapPath("~/Report/VillageSchedule.xlsx");

        void PrintMyExcelFile()
        {
            Log.PrintLog("VS : Report Method Start");
            //KillSpecificExcelFileProcess(excelFilePath);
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

            //Print out 1 copy to the default printer:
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
            Log.PrintLog("VS : Report Method End");
            //KillSpecificExcelFileProcess(excelFilePath);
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
