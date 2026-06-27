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
    [SessionExpireFilter]
    public class ZoneController : BaseController
    {
        // Object
        ListItemLogic listItemLogic = new ListItemLogic();
        ZoneLogic zoneLogic = new ZoneLogic();

        public ActionResult Index(string searchtext = "", string sortcolumn = "zoneName", string iconclass = "icon-sort-amount-asc", int pageno = 1, int showrecord = 5)
        {
            try
            {
                //string url = HttpContext.CurrentHandler.ProcessRequest.ToString();
                string url2 = Request.Url.Authority;


                List<ZoneModel> zoneList = new List<ZoneModel>();

                string orderby = "";
                if (iconclass == "icon-sort-amount-asc")
                    orderby = "asc";
                else
                    orderby = "desc";
                
                ViewBag.searchtext = searchtext;
                ViewBag.sortcolumn = sortcolumn;
                ViewBag.iconclass = iconclass;
                ViewBag.pageno = pageno;             
                ViewBag.showrecord = showrecord;

                var currentUserId = CurrentSession.userId;
                var currentUserRoleId = CurrentSession.UserTypeId;
                var zoneId = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
                ViewBag.currentUserId = currentUserRoleId;

                //zoneList = zoneLogic.getZoneRecord(searchtext.Trim(), sortcolumn, orderby, pageno, showrecord);
                if(CurrentSession.UserTypeId != 1)
                {
                    zoneList = zoneLogic.getZoneRecord(zoneId.FirstOrDefault().zoneId.ToString(), sortcolumn, orderby, pageno, showrecord);
                }
                else
                {
                    zoneList = zoneLogic.getZoneRecord(searchtext.Trim(), sortcolumn, orderby, pageno, showrecord);
                }
                ViewBag.noofpage = ZoneModel.PageNo;
                return View(zoneList);
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }      

        public ActionResult Create()
        {
            dataListItem();
            return View();
        }

        [HttpPost]
        public ActionResult Create(ZoneModel _zoneModel)
        {
            try
            {
                if (ModelState.IsValid)
                    zoneLogic.addZone(_zoneModel);
                return RedirectToAction("Index");
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        public ActionResult Edit(int zoneId)
        {
            dataListItem();
            ZoneModel _zoneModel;

            _zoneModel = zoneLogic.getZoneDetails(zoneId);
            return View(_zoneModel);
        }

        [HttpPost]
        public ActionResult Edit(ZoneModel _zoneModel)
        {
            try
            {
                if (ModelState.IsValid)
                   zoneLogic.updateZone(_zoneModel);
                return RedirectToAction("Index");
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }


        public ActionResult Delete(int zoneId, int districtId = 0)
        {
            try
            {
                if (ModelState.IsValid)
                    zoneLogic.deleteZone(zoneId, districtId);
                return RedirectToAction("Index");
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        // Common Method
        public void dataListItem()
        {
            ViewBag.Zone = listItemLogic.getZoneList();
            ViewBag.District = listItemLogic.getDistrictList();
        }
    }
}