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
    public class DistrictController : BaseController
    {
        DistrictLogic districtLogic = new DistrictLogic();
        ListItemLogic listItemLogic = new ListItemLogic();
        // GET: District
        public ActionResult Index()
        {
            dataListItem();
            return View();
        }

        [HttpPost]
        public async Task<ActionResult> GetDistrictList(string zoneName = null)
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
          
            if(CurrentSession.UserTypeId != 1)
            {
                var currentUserId = CurrentSession.userId;
                var currentUserRoleId = CurrentSession.UserTypeId;
                var zoneId = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
                ViewBag.currentUserId = currentUserRoleId;
                zone = zoneId.FirstOrDefault().zoneName.ToString();
            }

            var pageList = new PageList()
            {
                SortCol = Convert.ToInt32(sortColumn),
                SortDir = sortColumnDir,
                DisplayLength = Convert.ToInt32(length),
                GetAll = false,
                Search = search,
                ZoneName = zone
            };

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;

            var result = await districtLogic.GetAllDistrict(pageList);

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
            List<DistrictModel> districtList = new List<DistrictModel>();
            districtList = listItemLogic.GetDistrictByZoneId(id);
            return Json(districtList);
        }
    }
}