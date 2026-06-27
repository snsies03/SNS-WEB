using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using Business.DataObject;
using System.Threading.Tasks;
using System.Net;
using Business.Logic;
using System.Reflection;
using System.IO;
using SNS.Filter;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class UrbanScheduleController : BaseController
    {
        UrbanScheduleLogic urbanScheduleLogic = new UrbanScheduleLogic();
        CommonLogic commonLogic = new CommonLogic();
        ListItemLogic listItemLogic = new ListItemLogic();

        public ActionResult Index()
        {
            return View();
        }

        public ActionResult Edit(int id)
        {
            List<UrbanScheduleFormModel> urbanModelList = new List<UrbanScheduleFormModel>();
            urbanModelList = urbanScheduleLogic.GetTownListByUsId(id);
            return View("Edit", urbanModelList);
        }

        [HttpPost]
        public ActionResult Edit(List<UrbanScheduleFormModel> urbanModelList)
        {
            if (urbanModelList.Count > 0)
            {
                int result = urbanScheduleLogic.UpdateUrbanScheduleList(urbanModelList, CurrentSession.userId);
                if(result == 1)
                    return Json(new { result = "Success", url = Url.Action("USList", "UrbanSchedule") });
            }
            return Json(new { result = "Unsuccess", url = Url.Action("Edit", "UrbanSchedule") });
        }

        [HttpPost]
        public ActionResult IsLockUnlock(int Id, Boolean lockUnlock)
        {
            long currentUpdatedTimeStamp = commonLogic.GetCurrectTimeStamp();
            int updatedById = CurrentSession.userId;
            urbanScheduleLogic.IsLockUnlock(Id, lockUnlock, currentUpdatedTimeStamp, updatedById);
            return Json(new { StatusCode = HttpStatusCode.OK }, JsonRequestBehavior.AllowGet);
        }

        #region List
        public ActionResult USList()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.currentUserId = currentUserRoleId;
            ViewBag.Zone = listItemLogic.getZoneList();
            return View();
        }
        [HttpPost]
        public async Task<ActionResult> GetUSList(string zoneName = null, string districtName = null, string townName = null, List<int> wardCode = null)
        {
            var draw = Request.Form.GetValues("draw").FirstOrDefault();
            var start = Request.Form.GetValues("start").FirstOrDefault();
            var length = Request.Form.GetValues("length").FirstOrDefault();
            string search = Request.Form.GetValues("search[value]").FirstOrDefault();
            var sortColumn = Request.Form.GetValues("columns[" + Request.Form.GetValues("order[0][column]").FirstOrDefault() + "][name]").FirstOrDefault();
            var sortColumnDir = Request.Form.GetValues("order[0][dir]").FirstOrDefault();

            string zone = string.Empty, district = string.Empty, town = string.Empty, ward = string.Empty;

            if (zoneName == "Please select" || zoneName == "")
                zone = null;
            else
                zone = zoneName;

            if (districtName == "Please select" || districtName == "")
                district = null;
            else
                district = districtName;

            if (townName == "Please select" || townName == "")
                town = null;
            else
                town = townName;

            if (wardCode != null)
            {
                var WardList = string.Join(", ", wardCode);
                ward = WardList;
            }
            else
                ward = null;

            var pageList = new PageList()
            {
                SortCol = Convert.ToInt32(sortColumn),
                SortDir = sortColumnDir,
                DisplayLength = Convert.ToInt32(length),
                GetAll = false,
                Search = search,
                ZoneName = zone,
                districtName = district,
                townName = town,
                WardCode = ward,
            };

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;

            if (!string.IsNullOrEmpty(zone) && !string.IsNullOrEmpty(district) && !string.IsNullOrEmpty(town))
            {
                var result = await urbanScheduleLogic.GetAllUS(pageList);

                if (result.StatusCode == HttpStatusCode.OK)
                {
                    long recordsTotal = 0;
                    if (result.ListObject.Any()) recordsTotal = result.ListObject.FirstOrDefault().totalCount;

                    return Json(new { draw = draw, recordsFiltered = recordsTotal, recordsTotal = recordsTotal, data = result.ListObject}, JsonRequestBehavior.AllowGet);
                }
            }

            return Json(new { draw = draw, recordsFiltered = 0, recordsTotal = 0, data = string.Empty }, JsonRequestBehavior.AllowGet);
            //return Json(new { error = "errorStatus:404" }, JsonRequestBehavior.AllowGet);
        }
        #endregion

        public ActionResult Report()
        {
            UrbanScheduleModel ex = new UrbanScheduleModel();
            ex.OpenExcel();
            ex.AddDataToExcel();
            ex.closeExcel();
            PrintMyExcelFile();
            return View();
        }

        static string outPutDirectory = Path.GetDirectoryName(Assembly.GetExecutingAssembly().CodeBase);
        static string pathUrl = Path.Combine(outPutDirectory, "UrbanSchedule.xlsx");
        public string excelFilePath = new Uri(pathUrl).LocalPath;

        void PrintMyExcelFile()
        {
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
        }

        [HttpPost]
        public ActionResult GetDistrict(int id)
        {
            List<DistrictModel> districtList = new List<DistrictModel>();
            districtList = listItemLogic.GetDistrictByZoneId(id);
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetTownsByDistrictId(int id)
        {
            List<ZoneModel> townLists = new List<ZoneModel>();
            townLists = listItemLogic.GetTownsByDistrictId(id);
            return Json(townLists.GroupBy(x => x.townName));
        }

        [HttpPost]
        public ActionResult GetWardByTownId(int id)
        {
            List<ZoneModel> wardList = new List<ZoneModel>();
            wardList = listItemLogic.GetWardByTownId(id);
            return Json(wardList);
        }
    }
}