using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using Business.DataObject;
using System.Threading.Tasks;
using Business.Logic;
using System.Net;
using SNS.Filter;
using Business.Common;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class SurfaceWaterController : BaseController
    {
        SurfaceWaterLogic surfaceWaterLogic = new SurfaceWaterLogic();
        ListItemLogic listItemLogic = new ListItemLogic();
        CommonLogic commonLogic = new CommonLogic();
        // GET: SurfaceWater
        public ActionResult Index()
        {
            try
            {
                dataListItem();
                return View();
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        [HttpPost]
        public ActionResult Index(SurfaceWaterScheduleFormModel swModel)
        {
            try
            {
                swModel.createdDate = commonLogic.GetCurrectTimeStamp();
                swModel.updatedDate = commonLogic.GetCurrectTimeStamp();
                swModel.districtName = commonLogic.GetDistrictNameByDistrictCode((int)swModel.districtCode);
                swModel.villageName = commonLogic.GetVillageNameByVillageCode((int)swModel.villageCode);
                swModel.blockName = commonLogic.GetBlockNameByBlockCode((int)swModel.blockCode);
                var result = surfaceWaterLogic.InsertSwDeatil(swModel);
                TempData["Result"] = result;
                return RedirectToAction("SWList");
            }
            catch (Exception ex)
            {

                throw ex;
            }

        }

        [HttpGet]
        public ActionResult Edit(int id)
        {
            dataListItem();
            SurfaceWaterScheduleFormModel swModel = new SurfaceWaterScheduleFormModel();
            swModel = surfaceWaterLogic.GetSwDetailsById(id);
            return View(swModel);
        }

        [HttpPost]
        public ActionResult Edit(SurfaceWaterScheduleFormModel swModel)
        {
            swModel.updatedDate = commonLogic.GetCurrectTimeStamp();
            swModel.updatedById = CurrentSession.userId;
            swModel.districtName = commonLogic.GetDistrictNameByDistrictCode((int)swModel.districtCode);
            swModel.villageName = commonLogic.GetVillageNameByVillageCode((int)swModel.villageCode);
            swModel.blockName = commonLogic.GetBlockNameByBlockCode((int)swModel.blockCode);
            int result = surfaceWaterLogic.UpdateSwForm(swModel);
            TempData["isUpdated"] = result;
            return RedirectToAction("SWList");
        }

        [HttpPost]
        public ActionResult IsLockUnlock(int Id, Boolean lockUnlock)
        {
            long currentUpdatedTimeStamp = commonLogic.GetCurrectTimeStamp();
            int updatedById= CurrentSession.userId; 
            surfaceWaterLogic.IsLockUnlock(Id, lockUnlock, currentUpdatedTimeStamp, updatedById);
            return Json(new { StatusCode = HttpStatusCode.OK }, JsonRequestBehavior.AllowGet);
        }

        #region List
        public ActionResult SWList()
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
        public async Task<ActionResult> GetSWList(string zoneName = null, string districtName = null, string tehsilName = null, List<int> villageCode = null, int? statusCode = 0)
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
                var result = await surfaceWaterLogic.GetAllSW(pageList);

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

        #region Report
        public ActionResult Report(List<int> surfaceIds)
        {
            List<SurfaceWaterScheduleFormReportModel> list = new List<SurfaceWaterScheduleFormReportModel>();
            if (surfaceIds != null)
            {
                var surfaceIdsString = string.Join(",", surfaceIds);
                if (surfaceIdsString.Length > 0 && surfaceIdsString.Length < 8000)
                    list = surfaceWaterLogic.SurfaceReport(surfaceIdsString);
                else
                    return new HttpStatusCodeResult(400, "You can only select Max, 1000 checkbox to be checked.");
            }
            return PartialView("Report", list);
        }
        #endregion

        public void dataListItem()
        {
            ViewBag.Zone = listItemLogic.getZoneList();
            List<CommonModels> list_commonModel = new List<CommonModels>();
            list_commonModel = commonLogic.GetCommonDetails();
            ViewBag.swSchemeType = list_commonModel.Where(x => x.flag == "swSchemeType");
            ViewBag.swSurfaceFlowScheme = list_commonModel.Where(x => x.flag == "swSurfaceFlowScheme");
            ViewBag.swSurfaceLiftcheme = list_commonModel.Where(x => x.flag == "swSurfaceLiftcheme");
            ViewBag.OwnershipCode = list_commonModel.Where(x => x.flag == "OwnershipCode");
            ViewBag.SocialStatus = list_commonModel.Where(x => x.flag == "SocialStatus");
            ViewBag.gender = list_commonModel.Where(x => x.flag == "gender");
            ViewBag.YearOfCommissioning = list_commonModel.Where(x => x.flag == "YearOfCommissioning");
            ViewBag.MajorSourceOfFinance = list_commonModel.Where(x => x.flag == "MajorSourceOfFinance");
            ViewBag.CurrentStatusOfScheme = list_commonModel.Where(x => x.flag == "CurrentStatusOfScheme");
            ViewBag.swResonForTempNotinUse = list_commonModel.Where(x => x.flag == "swResonForTempNotinUse");
            ViewBag.swResonForPermaNotinUse = list_commonModel.Where(x => x.flag == "swResonForPermaNotinUse");
            ViewBag.WaterDistriMethod = list_commonModel.Where(x => x.flag == "WaterDistriMethod");
            ViewBag.TypesOfLiftingDevice = list_commonModel.Where(x => x.flag == "TypesOfLiftingDevice");
            ViewBag.SourceOfEnergy = list_commonModel.Where(x => x.flag == "SourceOfEnergy");
            ViewBag.SchemeLocation = list_commonModel.Where(x => x.flag == "SchemeLocation");
            ViewBag.ReasonsForUnderUtilisation = list_commonModel.Where(x => x.flag == "ReasonsForUnderUtilisation");
            ViewBag.ReasonsforSchemeinCommandArea = list_commonModel.Where(x => x.flag == "ReasonsforSchemeinCommandArea");
            ViewBag.RechargeOfGroundWater = list_commonModel.Where(x => x.flag == "RechargeOfGroundWater");
            ViewBag.SchemeIsUnderUtilised = list_commonModel.Where(x => x.flag == "SchemeIsUnderUtilised");
            ViewBag.swFilledUpStorage = list_commonModel.Where(x => x.flag == "swFilledUpStorage");
            ViewBag.swStatusOfFilleing = list_commonModel.Where(x => x.flag == "swStatusOfFilleing");
            ViewBag.isMajorMedium = list_commonModel.Where(x => x.flag == "isMajorMedium");
            ViewBag.gwReasonsForUnderUtilisation = list_commonModel.Where(x => x.flag == "gwReasonsForUnderUtilisation");
        }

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