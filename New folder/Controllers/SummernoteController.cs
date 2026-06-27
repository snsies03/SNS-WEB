using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    public class SummernoteController : Controller
    {
        // GET: Summernote
        public ActionResult Index()
        {
            string url = Request.Url.Authority;

            return View();
        }
    }
}