
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using SNS.Models;
using SNS.Filter;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class ReportController : Controller
    {
        // GET: Report
        public ActionResult Index()
        {
            //ExcelSheet.ReadExistingExcel();
            Excelcs ex = new Excelcs();
            ex.openExcel();
            ex.addDataToExcel("ગુજરાત");
            ex.closeExcel();
            return View();
        }
    }
}