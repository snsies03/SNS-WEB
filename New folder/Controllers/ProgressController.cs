using Business.Common;
using Business.DataObject;
using Business.Logic;
using SNS.Models;
using SNS.ProgressReport;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    public class ProgressController : BaseController
    {
        ListItemLogic listItemLogic = new ListItemLogic();
        DataTable dataTable = new DataTable();

        public ActionResult Index()
        {
            if (CurrentSession != null)
            {
                var currentUserId = CurrentSession.userId;
                var currentUserRoleId = CurrentSession.UserTypeId;
                ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
                ViewBag.currentUserId = currentUserRoleId;
                return View();
            }
            else
            {
                return RedirectToAction("Login", "Login");
            }
        }

        [HttpPost]
        public ActionResult Index(ProgressModel progressModel)
        {
            try
            {
                ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(CurrentSession.userId, CurrentSession.UserTypeId);
                ViewBag.currentUserId = CurrentSession.UserTypeId;
                if (ModelState.IsValid)
                {
                    byte[] filecontent = ProgressReportDessign.ExportExcel(progressModel);
                    ProgressReportContains.closeLoader = true;
                    return File(filecontent, ProgressReportDessign.ExcelContentType, "Mi6ProgressReport.xlsx");
                }
                return View();
            }
            catch (Exception)
            {
                return RedirectToAction("Index");
            }
        }
    }
}