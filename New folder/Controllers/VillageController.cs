using Business.DataObject;
using Business.Logic;
using SNS.Filter;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class VillageController : BaseController
    {
        VillageLogic villageLogic = new VillageLogic();
        ListItemLogic listItemLogic = new ListItemLogic();
        // GET: District
        public ActionResult Index()
        {
            dataListItem();
            return View();
        }

        [HttpPost]
        public async Task<ActionResult> GetAllVillage(string zoneName = null, string districtName = null, string tehsilName = null)
        {
            var draw = Request.Form.GetValues("draw").FirstOrDefault();
            var start = Request.Form.GetValues("start").FirstOrDefault();
            var length = Request.Form.GetValues("length").FirstOrDefault();
            string search = Request.Form.GetValues("search[value]").FirstOrDefault();
            var sortColumn = Request.Form.GetValues("columns[" + Request.Form.GetValues("order[0][column]").FirstOrDefault() + "][name]").FirstOrDefault();
            var sortColumnDir = Request.Form.GetValues("order[0][dir]").FirstOrDefault();

            string zone = string.Empty, district = string.Empty, tehsil = string.Empty;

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

            if (CurrentSession.UserTypeId != 1 && zoneName == null)
            {
                var currentUserId = CurrentSession.userId;
                var currentUserRoleId = CurrentSession.UserTypeId;
                var zoneId = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
                ViewBag.currentUserId = currentUserRoleId;
                zone = zoneId.FirstOrDefault().zoneName.ToString();
                var districtList = listItemLogic.GetDistrictByZoneId(zoneId.FirstOrDefault().zoneId, currentUserId, currentUserRoleId);
                district = districtList.Where(x => x.isAssign == true && x.isOwner == true).Select(z => z.districtName).FirstOrDefault();
            }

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
            };

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;

            var result = await villageLogic.GetAllVillage(pageList);

                if (result.StatusCode == HttpStatusCode.OK)
                {
                    long recordsTotal = 0;
                    if (result.ListObject.Any()) recordsTotal = result.ListObject.FirstOrDefault().totalCount;

                //return Json(new { draw = draw, recordsFiltered = recordsTotal, recordsTotal = recordsTotal, data = result.ListObject }, JsonRequestBehavior.AllowGet);

                var jsonResult = Json(new { draw = draw, recordsFiltered = recordsTotal, recordsTotal = recordsTotal, data = result.ListObject }, JsonRequestBehavior.AllowGet);
                jsonResult.MaxJsonLength = int.MaxValue;
                return jsonResult;

            }
            //return Json(new { error = "errorStatus:404" }, JsonRequestBehavior.AllowGet);
            var jsonResult1 = Json(new { error = "errorStatus:404" }, JsonRequestBehavior.AllowGet);
            jsonResult1.MaxJsonLength = int.MaxValue;
            return jsonResult1;
        }

        public void dataListItem()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            ViewBag.currentUserId = currentUserRoleId;

            //ViewBag.Zone = listItemLogic.getZoneList();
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
            //List<ZoneModel> districtList = new List<ZoneModel>();
            //districtList = listItemLogic.GetBlockByDistrictId(id);
            //return Json(districtList);
            List<int> ids = new List<int>();
            ids.Add(id);

            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<ZoneModel> districtList = new List<ZoneModel>();
            districtList = listItemLogic.GetBlockByDistrictId(ids, currentUserId, currentUserRoleId);
            return Json(districtList);
        }
    }
}