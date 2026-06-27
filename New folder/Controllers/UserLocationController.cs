using Business.DataAccess;
using Business.DataObject;
using Business.Logic;
using SNS.Filter;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    //API Key for GOOGLE Map : AIzaSyBQB9XtmAQVvDIiBYmRptPMA19e_iV9C3s
    [SessionExpireFilter]
    public class UserLocationController : BaseController
    {
        ListItemLogic listItemLogic = new ListItemLogic();
        CommonLogic commonLogic = new CommonLogic();

        public ActionResult Index()
        {
            GetDataListItem();
            return View();
        }

        [HttpPost]
        public ActionResult GetUserLocation(List<int> UserId)
        {
            List<UserLocation> userLocation = new List<UserLocation>();
            string markers = string.Empty;
            var groundIdsString = string.Join(",", UserId);
            userLocation = commonLogic.GetUserLocation(UserId, "Single");
            if(groundIdsString != null)
            {
                int i = 0;
                int o = (userLocation.Count - 1);
                markers = "[";
                foreach (var item in userLocation)
                {
                    //// Google Map Bind Used
                    //markers += "{";
                    //markers += string.Format("'title': '{0}',", item.Name);
                    //markers += string.Format("'lat': '{0}',", item.Latitude);
                    //markers += string.Format("'lng': '{0}',", item.Longitude);
                    //markers += string.Format("'description': '{0}'", "Name : " + item.Name + " <br/> " + "Phone : " + item.phoneNumber1 + " <br/> " + "Time : " + CommonDataAccess.JavaTimeStampToDateTime(item.TimesTamps).ToString("hh:mm tt") + " <br/> <input type=" + "button" + " value=" + "Log" + " id=" + item.UserId + " onclick=" + "locationDetailsModel(" + item.UserId + ")" + ">");
                    //markers += "}";
                    //if (i != o)
                    //    markers += ",";
                    //i++;

                    // Bing Map Bind Used
                    markers += "{";
                    markers += string.Format("'latitude': '{0}',", item.Latitude);
                    markers += string.Format("'longitude': '{0}',", item.Longitude);
                    markers += string.Format("'altitude': '{0}',", "0");
                    markers += string.Format("'altitudeReference': '{0}',", "-1");
                    markers += string.Format("'title': '{0}',", item.Name);
                    markers += string.Format("'description': '{0}'", "Name : " + item.Name + " <br/> " + "Phone : " + item.phoneNumber1 + " <br/> " + "Time : " + CommonDataAccess.JavaTimeStampToDateTime(item.TimesTamps).ToString("hh:mm tt") + " <br/> <input type=" + "button" + " value=" + "Log" + " id=" + item.UserId + " onclick=" + "locationDetailsModel(" + item.UserId + ")" + ">");
                    markers += "}";
                    if (i != o)
                        markers += ",";
                    i++;
                }
                markers += "]";
                return Json(new { data = markers.Replace("'", "\"") }, JsonRequestBehavior.AllowGet);
            }
            else
            {
                markers = "[";
                markers += "]";
                return Json(new { data = markers.Replace("'", "\"") }, JsonRequestBehavior.AllowGet);
            }
        }

        [HttpPost]
        public ActionResult GetUserLocationDetails(List<int> UserId)
        {
            List<UserLocation> userLocation = new List<UserLocation>();

            if (UserId[0] > 0)
            {
                userLocation = commonLogic.GetUserLocation(UserId, "Multiple");
                if (userLocation.Count > 0)
                    return Json(new { data = userLocation }, JsonRequestBehavior.AllowGet);
            }

            return Json(new { data = string.Empty }, JsonRequestBehavior.AllowGet);
        }

        #region DropdownList Data Bind
        public void GetDataListItem()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.currentUserId = currentUserRoleId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
        }

        [HttpPost]
        public ActionResult GetDistrict(int id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<DistrictModel> districtList = new List<DistrictModel>();
            districtList = listItemLogic.GetDistrictByZoneId(id, currentUserId, currentUserRoleId);
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetBlocksByDistrictId(int id, string type)
        {
            if(type == "Enumerator")
            {
                List<ZoneModel> districtList = new List<ZoneModel>();
                districtList = listItemLogic.GetBlockByDistrictId(id);
                return Json(districtList);
            }
            else
            {
                List<UsersDetails> userList = new List<UsersDetails>();
                userList = listItemLogic.GetDistrictHeadByDistrictId(id);
                return Json(userList);
            }
        }

        [HttpPost]
        public ActionResult GetVillageByBlockId(int id)
        {
            List<ZoneModel> villageList = new List<ZoneModel>();
            villageList = listItemLogic.GetVillageByBlockId(id);
            return Json(villageList);
        }

        [HttpPost]
        public ActionResult GetTownsByDistrictId(int id, string type)
        {
            if (type == "Enumerator")
            {
                List<ZoneModel> townList = new List<ZoneModel>();
                townList = listItemLogic.GetTownsByDistrictId(id);
                return Json(townList.GroupBy(x => x.districtName));
            }
            else
            {
                List<UsersDetails> userList = new List<UsersDetails>();
                userList = listItemLogic.GetDistrictHeadByDistrictId(id);
                return Json(userList);
            }

        }

        [HttpPost]
        public ActionResult GetWardByTownId(int id)
        {
            List<ZoneModel> wardList = new List<ZoneModel>();
            wardList = listItemLogic.GetWardByTownId(id);
            return Json(wardList);
        }

        [HttpPost]
        public ActionResult GetEnumeratorsByBlockIdAndTownId(List<int> ids, int usertype, string flag)
        {
            List<UsersDetails> userList = new List<UsersDetails>();
            if(ids != null)
            {
                var strIds = String.Join(",", ids);
                userList = listItemLogic.GetEnumeratorsByBlockIdAndTownId(strIds, usertype, flag);
                return Json(userList);
            }
            return Json(userList);
        }
        #endregion
    }
}