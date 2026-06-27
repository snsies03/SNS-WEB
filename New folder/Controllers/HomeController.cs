using SNS.Filter;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class HomeController : Controller
    {
        // GET: Home
        public ActionResult Index()
        {
            string url = Request.Url.Authority;

            return View();
        }
    }
}