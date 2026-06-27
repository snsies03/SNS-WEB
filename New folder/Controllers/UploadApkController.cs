using Business.DataObject;
using Business.Logic;
using SNS.Filter;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class UploadApkController : Controller
    {
        UploadApkLogic uploadApkLogic = new UploadApkLogic();

        // GET: UploadApk
        public ActionResult Index()
        {
            ViewBag.Version = GetApkVersion();
            return View();
        }

        [HttpPost]
        public ActionResult Upload(HttpPostedFileBase file)
        {
            try
            {
                if (file.ContentLength > 0)
                {
                    string path = Path.Combine(Server.MapPath("~/Content/apk/"));
                    if (!Directory.Exists(path))
                        Directory.CreateDirectory(path);

                    string fileName = Path.GetFileName(file.FileName);

                    if(!string.IsNullOrEmpty(fileName))
                    {
                        bool KnowExtension = false;
                        if (Path.GetExtension(fileName) == ".apk" || Path.GetExtension(fileName) == ".APK")
                            KnowExtension = true;

                        if (KnowExtension)
                        {
                            ViewBag.Version = GetApkVersion();

                            string newFileName = string.Empty;

                            newFileName = fileName.Replace(".apk",string.Empty).Replace(".APK",string.Empty) + "_" + (Convert.ToInt32(ViewBag.Version) + 1) + Path.GetExtension(fileName);

                            path = Path.Combine(Server.MapPath("~/Content/apk/"), newFileName);
                            file.SaveAs(path);

                            string baseUrl = Request.Url.Scheme + "://" + Request.Url.Authority + Request.ApplicationPath.TrimEnd('/') + "/";
                            path = baseUrl + "/Content/apk/" + newFileName;

                            if (!Directory.Exists(path))
                            {
                                string result = uploadApkLogic.UploadFilePath(path);

                                if (result == "Success")
                                    ViewBag.Message = "File Uploaded Successfully!!";
                                else
                                    ViewBag.Message = "File Not Uploaded, Please Re Upload !!";
                            }
                            else
                                ViewBag.Message = "File Not Uploaded, Please Re Upload !!";
                        }
                        else
                        {
                            ViewBag.Message = "Please Choose Another Apk File, This Apk File Format Is Not Valid !!";
                        }
                    }
                }
            }
            catch
            {
                ViewBag.Message = "File upload failed!!";
            }
            finally
            {
                ViewBag.Version = GetApkVersion();
            }
            return RedirectToAction("Index");
        }

        public ActionResult Download()
        {
            try
            {
                UploadApkModel uploadApkModel = new UploadApkModel();
                uploadApkModel = uploadApkLogic.GetApkVersion();
                if (!string.IsNullOrEmpty(uploadApkModel.path))
                {
                    string fileName = Path.GetFileName(uploadApkModel.path);
                    FileInfo fileInfo = new FileInfo(Server.MapPath("~/Content/apk/") + fileName);
                    Response.Cache.SetCacheability(HttpCacheability.NoCache);
                    Response.Clear();
                    Response.ContentType = "application/octet-stream";
                    Response.AddHeader("Content-Disposition", "attachment;filename=" + fileInfo.Name);
                    Response.AddHeader("Content-Length", fileInfo.Length.ToString());
                    Response.Flush();
                    Response.WriteFile(fileInfo.FullName);
                    Response.End();
                    return null;
                }
                else
                    return RedirectToAction("Index", "Home");
            }
            catch (Exception ex)
            {
                return RedirectToAction("Index", "Home");
            }
        }

        private int GetApkVersion()
        {
            int Version = 0;
            UploadApkModel uploadApkModel = new UploadApkModel();
            try
            {
                uploadApkModel = uploadApkLogic.GetApkVersion();
                Version = uploadApkModel.version;
            }
            catch (Exception ex)
            {
                ex.ToString();
            }
            return Version;
        }
    }
}