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
    public class WardController : BaseController
    {
        WardLogic wardLogic = new WardLogic();
        ListItemLogic listItemLogic = new ListItemLogic();
        // GET: District
        public ActionResult Index()
        {
            dataListItem();
            return View();
        }

        [HttpPost]
        public async Task<ActionResult> GetAllWard(string zoneName = null, string districtName = null)
        {
            var draw = Request.Form.GetValues("draw").FirstOrDefault();
            var start = Request.Form.GetValues("start").FirstOrDefault();
            var length = Request.Form.GetValues("length").FirstOrDefault();
            string search = Request.Form.GetValues("search[value]").FirstOrDefault();
            var sortColumn = Request.Form.GetValues("columns[" + Request.Form.GetValues("order[0][column]").FirstOrDefault() + "][name]").FirstOrDefault();
            var sortColumnDir = Request.Form.GetValues("order[0][dir]").FirstOrDefault();

            string zone = string.Empty, district = string.Empty;

            if (zoneName == "Please select" || zoneName == "")
                zone = null;
            else
                zone = zoneName;

            if (districtName == "Please select" || districtName == "")
                district = null;
            else
                district = districtName;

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
            };

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;

            var result = await wardLogic.GetAllWard(pageList);

            if (result.StatusCode == HttpStatusCode.OK)
            {
                long recordsTotal = 0;
                if (result.ListObject.Any()) recordsTotal = result.ListObject.FirstOrDefault().totalCount;

                return Json(new { draw = draw, recordsFiltered = recordsTotal, recordsTotal = recordsTotal, data = result.ListObject }, JsonRequestBehavior.AllowGet);
            }

            return Json(new { error = "errorStatus:404" }, JsonRequestBehavior.AllowGet);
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
            List<ZoneModel> districtList = new List<ZoneModel>();
            districtList = listItemLogic.GetBlockByDistrictId(id);
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetTownByBlockId(int id)
        {
            List<ZoneModel> townList = new List<ZoneModel>();
            townList = listItemLogic.GetTownbyBlockId(id);
            return Json(townList);
        }
    }
}