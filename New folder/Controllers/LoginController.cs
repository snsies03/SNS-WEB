using Business.Common;
using Business.DataObject;
using Business.Logic;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Linq;
using System.Net.Mail;
using System.Web;
using System.Web.Mvc;
using System.Web.Security;

namespace SNS.Controllers
{
    public class LoginController : BaseController
    {
        UserLogic user = new UserLogic();

        public new AppSession CurrentSession
        {
            get { return (Session["CurrentSession"] as AppSession); }
            set { Session["CurrentSession"] = value; }
        }

        public ActionResult Login()
        {
            return View();
        }

        [HttpPost]
        public ActionResult Login(UsersDetails userModel, string returnUrl)
        {
            if(!string.IsNullOrEmpty(userModel.PhoneNumber1) && !string.IsNullOrEmpty(userModel.Password))
            {
                UsersDetails isValidUser = user.AuthorizeUser(userModel.PhoneNumber1, userModel.Password, userModel.type);
                if(isValidUser.UserId > 0)
                {
                    CurrentSession = new AppSession { emailId = isValidUser.Email, UserTypeId = isValidUser.UserRoleId, name = isValidUser.Name, userId = isValidUser.UserId };
                    return returnUrl != null ? RedirectToLocal(returnUrl) : RedirectToAction("Index", "Home");
                }
            }
            else
            {
                return RedirectToAction("Login","Login");
            }

            //if (username == "admin" && password == "admin")
            //{
            //    //Session["userName"] = username;
            //    //Session["userId"] = 1;

            //    CurrentSession = new AppSession { emailId = userModel.Email, fkUserTypesId = 1, name = username, userId = 1 };
            //    return returnUrl != null ? RedirectToLocal(returnUrl) : RedirectToAction("NewUser", "Account");

            //    //return RedirectToAction("NewUser");
            //}
            return View(userModel);
        }

        [HttpGet]
        public ActionResult LogOut()
        {
            FormsAuthentication.SignOut();
            Session.Abandon();
            return RedirectToAction("Login", "Login");
        }

        public ActionResult ForgotPassword()
        {
            return View();
        }

        [NonAction]
        public void SendVerificationLinkEmail(string emailID, string activationCode, string emailFor = "VerifyAccount")
        {
            //reference link : http://www.dotnetawesome.com/2017/11/part-3-implement-forgot-password-aspnet-mvc.html

            var verifyUrl = ConfigurationManager.AppSettings["localUrl"] + "/Login/" + emailFor + "/" + activationCode;
            var link = Request.Url.AbsoluteUri.Replace(Request.Url.PathAndQuery, verifyUrl);

            var fromEmail = new System.Net.Mail.MailAddress("mi6sns@gmail.com", "SNS Mail");
            var toEmail = new System.Net.Mail.MailAddress(emailID);
            var fromEmailPassword = "sns@3210"; // Replace with actual password

            string subject = "";
            string body = "";
            if (emailFor == "VerifyAccount")
            {
                subject = "Your account is successfully created!";
                body = "<br/><br/>We are excited to tell you that your SNS Mail account is" +
                    " successfully created. Please click on the below link to verify your account" +
                    " <br/><br/><a href='" + link + "'>" + link + "</a> ";
            }
            else if (emailFor == "ResetPassword")
            {
                subject = "Reset Password";
                body = "Hi,<br/><br/>We got request for reset your account password. Please click on the below link to reset your password" +
                    "<br/><br/><a href=" + link + ">Reset Password link</a>";
            }


            var smtp = new System.Net.Mail.SmtpClient
            {
                Host = "smtp.gmail.com",
                Port = 587,
                EnableSsl = true,
                DeliveryMethod = System.Net.Mail.SmtpDeliveryMethod.Network,
                UseDefaultCredentials = false,
                Credentials = new System.Net.NetworkCredential(fromEmail.Address, fromEmailPassword)
            };

            using (var message = new MailMessage(fromEmail, toEmail)
            {
                Subject = subject,
                Body = body,
                IsBodyHtml = true
            })
                smtp.Send(message);
        }

        [HttpPost]
        public ActionResult ForgotPassword(string EmailID)
        {
            //Verify Email ID
            //Generate Reset password link 
            //Send Email 
            string message = "";
            bool status = false;

            UsersDetails usersDetails = user.checkUser(EmailID);
            if (usersDetails.UserId > 0)
            {
                string resetCode = Guid.NewGuid().ToString();
                SendVerificationLinkEmail(EmailID, resetCode, "ResetPassword");
                user.insertResetPasswordCode(usersDetails.UserId, resetCode);
                message = "Reset password link has been sent to your email id.";
            }
            else
            {
                message = "Account not found";
            }

            ViewBag.Message = message;
            return View();
        }

        public ActionResult ResetPassword(string id)
        {
            //Verify the reset password link
            //Find account associated with this link
            //redirect to reset password page
            if (string.IsNullOrWhiteSpace(id))
            {
                return HttpNotFound();
            }

            UsersDetails usersDetails = user.checkPassCode(id);
            if (usersDetails != null)
            {
                ResetPasswordModel model = new ResetPasswordModel();
                model.ResetCode = id;
                return View(model);
            }
            else
            {
                return HttpNotFound();
            }
        }

        [HttpPost]
        [ValidateAntiForgeryToken]
        public ActionResult ResetPassword(ResetPasswordModel model)
        {
            var message = "";
            if (ModelState.IsValid)
            {
                user.resetPassword(model.NewPassword, model.ResetCode);
                message = "New password updated successfully";
            }
            else
            {
                message = "Something invalid";
            }
            ViewBag.Message = message;
            return View(model);
        }

    }
}