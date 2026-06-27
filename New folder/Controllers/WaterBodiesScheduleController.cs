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
using Business.Common;
using System.Configuration;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class WaterBodiesScheduleController : BaseController
    {
        WaterBodiesLogic WaterBodiesLogic = new WaterBodiesLogic();
        ListItemLogic listItemLogic = new ListItemLogic();
        CommonLogic commonLogic = new CommonLogic();

        public ActionResult Index()
        {
            GetDataListItem();
            return View();
        }
        [HttpPost]
        public ActionResult Index(WaterBodiesScheduleModel wbModel)
        {
            try
            {
                wbModel.createdDate = commonLogic.GetCurrectTimeStamp();
                wbModel.updatedDate = commonLogic.GetCurrectTimeStamp();
                var currentUserId = CurrentSession.userId;
                var currentUserRoleId = CurrentSession.UserTypeId;
                wbModel.createdById = currentUserId;
                wbModel.districtName = commonLogic.GetDistrictNameByDistrictCode((int)wbModel.districtCode);
                if (wbModel.villageCode != null || wbModel.blockName != null)
                {
                    wbModel.blockName = commonLogic.GetBlockNameByBlockCode((int)wbModel.blockCode);
                    wbModel.villageName = commonLogic.GetVillageNameByVillageCode((int)wbModel.villageCode);
                }
                else if (wbModel.wardNo != null || wbModel.townCode != null)
                {
                    wbModel.wardName = commonLogic.GetWardNameByWardCode((int)wbModel.wardNo);
                    wbModel.townName = commonLogic.GetTownNameByTownCode((int)wbModel.townCode);
                }
                var result = WaterBodiesLogic.InsertWBetail(wbModel);
                TempData["Result"] = result;

                if ((result.Equals(DBNull.Value) ? 0 : Convert.ToInt32(result)) > 0 && wbModel.file != null && !string.IsNullOrEmpty(wbModel.Latitude) && !string.IsNullOrEmpty(wbModel.Longitude))
                {
                    string fileName = Path.GetFileName(wbModel.file.FileName);
                    string baseUrl = Request.Url.Scheme + "://" + Request.Url.Authority + Request.ApplicationPath.TrimEnd('/') + "/";
                    string filepath = "~/Content/image/";

                    if (!Directory.Exists(filepath))
                        Directory.CreateDirectory(filepath);

                    string newFileName = result + Path.GetExtension(fileName);
                    var path = Path.Combine(Server.MapPath(filepath), newFileName);
                    wbModel.file.SaveAs(path);

                    string ImageUrl = baseUrl + "Content/image/" + newFileName;
                    if (!Directory.Exists(ImageUrl))
                        WaterBodiesLogic.InsertImage(result, wbModel.Latitude, wbModel.Longitude, ImageUrl);
                }

                return RedirectToAction("WSList");
            }
            catch (Exception ex)
            {
                return RedirectToAction("Index");
            }
        }

        public ActionResult Edit(int id)
        {
            GetDataListItem();
            WaterBodiesScheduleModel model = new WaterBodiesScheduleModel();
            model = WaterBodiesLogic.GetWBDetailsById(id);
            return View(model);
        }
        [HttpPost]
        public ActionResult Edit(WaterBodiesScheduleModel model)
        {
            model.districtName = commonLogic.GetDistrictNameByDistrictCode((int)model.districtCode);
            model.updatedDate= commonLogic.GetCurrectTimeStamp();
            model.updatedById= CurrentSession.userId;
            if (model.villageCode != null || model.blockName != null)
            {
                model.blockName = commonLogic.GetBlockNameByBlockCode((int)model.blockCode);
                model.villageName = commonLogic.GetVillageNameByVillageCode((int)model.villageCode);
            }
            else if (model.wardNo != null || model.townCode != null)
            {
                model.wardName = commonLogic.GetWardNameByWardCode((int)model.wardNo);
                model.townName = commonLogic.GetTownNameByTownCode((int)model.townCode);
            }
            var result = WaterBodiesLogic.UpdateWaterBodyForm(model);
            TempData["isUpdated"] = result;
            return RedirectToAction("WSList");
        }
        public void GetDataListItem()
        {
            List<CommonModels> list_commonModel = new List<CommonModels>();
            ViewBag.Zone = listItemLogic.getZoneList();
            list_commonModel = commonLogic.GetCommonDetails();
            ViewBag.wbTypes = list_commonModel.Where(x => x.flag == "wbTypes");
            ViewBag.wbLocation = list_commonModel.Where(x => x.flag == "wbLocation");
            ViewBag.wbOwner = list_commonModel.Where(x => x.flag == "wbOwner");
            ViewBag.wbIsUsed = list_commonModel.Where(x => x.flag == "wbIsUsed");
            ViewBag.wbUsedFor = list_commonModel.Where(x => x.flag == "wbUsedFor");
            ViewBag.reasonforNotUseWB = list_commonModel.Where(x => x.flag == "reasonforNotUseWB");
            ViewBag.natureOfWB = list_commonModel.Where(x => x.flag == "natureOfWB");
            ViewBag.wbManMadeType = list_commonModel.Where(x => x.flag == "wbManMadeType");
            ViewBag.wbFilledUpStorage = list_commonModel.Where(x => x.flag == "wbFilledUpStorage");
            ViewBag.wbFillingStatus = list_commonModel.Where(x => x.flag == "wbFillingStatus ");
            ViewBag.wbWUA = list_commonModel.Where(x => x.flag == "wbWUA");
            ViewBag.regionInWUA = list_commonModel.Where(x => x.flag == "regionInWUA");
            ViewBag.wbTypesOfReserve = list_commonModel.Where(x => x.flag == "wbTypesOfReserve");
            ViewBag.wbDipSip = list_commonModel.Where(x => x.flag == "wbDipSip");
            ViewBag.isWbEncroached = list_commonModel.Where(x => x.flag == "isWbEncroached");
            ViewBag.isWbAreaEncroached = list_commonModel.Where(x => x.flag == "isWbAreaEncroached");
            ViewBag.forVillageOrCity = list_commonModel.Where(x => x.flag == "forVillageOrCity");
            ViewBag.IsWBUnderRepair = list_commonModel.Where(x => x.flag == "IsWBUnderRepair");
            ViewBag.WbEncroactedMeasure = list_commonModel.Where(x => x.flag == "WbEncroactedMeasure");
        }


        [HttpPost]
        public ActionResult IsLockUnlock(int Id, Boolean lockUnlock)
        {
            long currentUpdatedTimeStamp = commonLogic.GetCurrectTimeStamp();
            int updatedById = CurrentSession.userId;
            WaterBodiesLogic.IsLockUnlock(Id, lockUnlock, currentUpdatedTimeStamp, updatedById);
            return Json(new { StatusCode = HttpStatusCode.OK }, JsonRequestBehavior.AllowGet);
        }


        #region List
        public ActionResult WSList()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.currentUserId = currentUserRoleId;
            ViewBag.Zone = listItemLogic.getZoneList();
            ViewBag.Result = TempData["Result"];
            ViewBag.isUpdated = TempData["isUpdated"];
            return View();
        }

        [HttpPost]
        public async Task<ActionResult> GetWSList(string zoneName = null, string districtName = null, string tehsilName = null, List<int> villageCode = null, string townName = null, List<int> wardCode = null)
        {
            var draw = Request.Form.GetValues("draw").FirstOrDefault();
            var start = Request.Form.GetValues("start").FirstOrDefault();
            var length = Request.Form.GetValues("length").FirstOrDefault();
            string search = Request.Form.GetValues("search[value]").FirstOrDefault();
            var sortColumn = Request.Form.GetValues("columns[" + Request.Form.GetValues("order[0][column]").FirstOrDefault() + "][name]").FirstOrDefault();
            var sortColumnDir = Request.Form.GetValues("order[0][dir]").FirstOrDefault();

            string zone = string.Empty, district = string.Empty, tehsil = string.Empty, village = string.Empty, town = string.Empty, ward = string.Empty;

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

            if (townName == "Please select" || townName == "")
                town = null;
            else
                town = townName;

            if (wardCode != null)
            {
                var wardList = string.Join(", ", wardCode);
                ward = wardList;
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
                tehsilName = tehsil,
                VillageCode = village,
                townName = town,
                WardCode = ward,
            };

            if (!string.IsNullOrEmpty(zone) && !string.IsNullOrEmpty(district) && !string.IsNullOrEmpty(tehsil) || !string.IsNullOrEmpty(town))
            {
                var result = await WaterBodiesLogic.GetAllWS(pageList);

                if (result.StatusCode == HttpStatusCode.OK)
                {
                    long recordsTotal = 0;
                    if (result.ListObject.Any()) recordsTotal = result.ListObject.FirstOrDefault().totalCount;

                    var jsonResult = Json(new { draw = draw, recordsFiltered = recordsTotal, recordsTotal = recordsTotal, data = result.ListObject }, JsonRequestBehavior.AllowGet);
                    jsonResult.MaxJsonLength = int.MaxValue;
                    return jsonResult;
                }
            }

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;

            return Json(new { draw = draw, recordsFiltered = 0, recordsTotal = 0, data = string.Empty }, JsonRequestBehavior.AllowGet);
            //return Json(new { error = "errorStatus:404" }, JsonRequestBehavior.AllowGet);
        }
        #endregion

        #region report
        //public ActionResult Report()
        //{
        //    WaterBodySchedule ex = new WaterBodySchedule();
        //    ex.OpenExcel();
        //    ex.AddDataToExcel();
        //    ex.closeExcel();
        //    //PrintMyExcelFile();
        //    return View();
        //}
        #endregion

        // [HttpPost]
        //public ActionResult Report(List<int> WbIds)
        //{
        //    List<WaterBodiesScheduleFormReport> list = new List<WaterBodiesScheduleFormReport>();
        //    if (WbIds != null)
        //    {
        //        var villageIdsString = string.Join(",", WbIds);
        //        if (villageIdsString.Length > 0 && villageIdsString.Length < 8000)
        //        {
        //            list = WaterBodiesLogic.WaterBodyReport(villageIdsString);
        //        }
        //    }
        //    Log.PrintLog("VS : Report Method End");
        //    //return PartialView("Report", list);
        //    return View("WSList");
        //}

        static string outPutDirectory = Path.GetDirectoryName(Assembly.GetExecutingAssembly().CodeBase);
        static string pathUrl = Path.Combine(outPutDirectory, "WaterBodies.xlsx");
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

        [HttpPost]
        public ActionResult GetTownsByDistrictId(int id)
        {
            List<ZoneModel> townList = new List<ZoneModel>();
            townList = listItemLogic.GetTownsByDistrictId(id);
            return Json(townList.GroupBy(x => x.districtName));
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