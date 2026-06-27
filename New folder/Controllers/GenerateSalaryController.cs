using Business.DataObject;
using Business.Logic;
using SNS.ProgressReport;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    public class GenerateSalaryController : BaseController
    {
        GenerateSalaryLogic generateSalaryLogic = new GenerateSalaryLogic();
        ListItemLogic listItemLogic = new ListItemLogic();

        public ActionResult Index()
        {
            var CurrentUserId = CurrentSession.userId;
            var CurrentUserTypeId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(CurrentSession.userId, CurrentSession.UserTypeId);
            ViewBag.currentUserId = CurrentSession.UserTypeId;
            return View();
        }

        [HttpPost]
        public async Task<ActionResult> Index(int enumeratorId)
        {
            var draw = Request.Form.GetValues("draw").FirstOrDefault();
            var start = Request.Form.GetValues("start").FirstOrDefault();
            var length = Request.Form.GetValues("length").FirstOrDefault();
            string search = Request.Form.GetValues("search[value]").FirstOrDefault();
            var sortColumn = Request.Form.GetValues("columns[" + Request.Form.GetValues("order[0][column]").FirstOrDefault() + "][name]").FirstOrDefault();
            var sortColumnDir = Request.Form.GetValues("order[0][dir]").FirstOrDefault();

            var pageList = new PageList()
            {
                SortCol = Convert.ToInt32(sortColumn),
                SortDir = sortColumnDir,
                DisplayLength = Convert.ToInt32(length),
                GetAll = false,
                Search = search,
                Id = enumeratorId,
            };

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;

            if (enumeratorId > 0)
            {
                var result = await generateSalaryLogic.GetAllGS(pageList);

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
        }

        [HttpPost]
        public ActionResult GetUserDetails(int userid)
        {
            GenerateSalaryModel generateSalary = new GenerateSalaryModel();
            generateSalary = generateSalaryLogic.GetUserSalaryDetails(userid);
            return Json(generateSalary);
        }

        [HttpPost]
        public JsonResult InsertSalary(GenerateSalaryModel generateSalaryModel)
        {
            int result = 0;
            //formCollection frm
            //GenerateSalaryModel model = new GenerateSalaryModel();
            //model.userId = Convert.ToInt32(formCollection["userId"]);
            result = generateSalaryLogic.InsertSalaryDetails(generateSalaryModel, CurrentSession.userId);
            ViewBag.Result = result;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(CurrentSession.userId, CurrentSession.UserTypeId);
            ViewBag.currentUserId = CurrentSession.UserTypeId;
            return Json(result);
        }

        [HttpGet]
        public ActionResult ExportSalarySummary(string months)
        {
            try
            {
                if (!string.IsNullOrEmpty(months))
                {
                    byte[] filecontent = SalarySummaryDessign.ExportExcel(months);
                    return File(filecontent, SalarySummaryDessign.ExcelContentType, "SalarySummar.xlsx");
                }
                return RedirectToAction("Index");
            }
            catch (Exception ex)
            {
                return RedirectToAction("Index");
            }
        }

        [HttpPost]
        public ActionResult GetDistrict(int id)
        {
            List<DistrictModel> districtList = new List<DistrictModel>();
            if (CurrentSession.UserTypeId != 3)
                districtList = listItemLogic.GetDistrictByZoneId(id, CurrentSession.userId, CurrentSession.UserTypeId);
            else
                districtList = listItemLogic.GetDistrictByDistrictHeadId(id, CurrentSession.userId, CurrentSession.UserTypeId);
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetEnumeratorByDistrictIdAndUsertype(int Id, int userType)
        {
            List<UsersDetails> usersDetails = new List<UsersDetails>();
            if (Id > 0 && userType > 0)
            {
                usersDetails = listItemLogic.GetEnumeratorByDistrictIdAndUsertype(Id, userType, CurrentSession.UserTypeId);
            }
            return Json(usersDetails);
        }
    }
}