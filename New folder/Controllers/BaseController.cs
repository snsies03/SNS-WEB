using Business.Common;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    public class BaseController : Controller
    {
        public AppSession CurrentSession
        {
            get { return (Session["CurrentSession"] as AppSession); }
        }


        protected ActionResult RedirectToLocal(string returnUrl)
        {
            if (Url.IsLocalUrl(returnUrl))
            {
                return Redirect(returnUrl);
            }

            return RedirectToAction("Login", "Account");
        }

        //public ActionResult HandleHttpError(HttpStatusCode statusCode)
        //{
        //    if (statusCode == HttpStatusCode.Unauthorized)
        //    {
        //        return RedirectToAction("LogOut", "Home");
        //    }
        //    return null;
        //}

    }
}