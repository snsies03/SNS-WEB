using Business.DataObject;
using Business.Logic;
using SNS.Filter;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using System.Web.Security;

namespace SNS.Controllers
{
    [SessionExpireFilter]
    public class AccountController : BaseController
    {
        UserLogic user = new UserLogic();
        ListItemLogic listItemLogic = new ListItemLogic();
        ZoneLogic zoneLogic = new ZoneLogic();
        BlockLogic blockLogic = new BlockLogic();
        public ActionResult Index()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            ViewBag.currentUserId = currentUserRoleId;
            return View();
        }

        [HttpPost]
        public ActionResult Index(UsersModel usersModel)
        {
            if (Request.Files.Count >= 1)
            {
                var file = Request.Files[0];
                var ImgBytes = new Byte[file.ContentLength];
                file.InputStream.Read(ImgBytes, 0, file.ContentLength);
                var base64String = Convert.ToBase64String(ImgBytes, 0, ImgBytes.Length);
                usersModel._usersDetails.Photo = base64String;
            }

            //user.InsertUserDetails(usersModel._usersDetails, usersModel._userBankDetails, CurrentSession.userId, usersModel.ZoneModel.zoneId, usersModel.DistrictId, usersModel.BlockId, usersModel.VillageId);

            string isInserted = user.InsertUserDetails(usersModel, CurrentSession.userId);
            ViewBag.Inserted = isInserted;
            TempData["isInserted"] = isInserted;
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);

            //dataListItem();
            //if (ModelState.IsValid)
            //{
            //    user.insertUser(usersModel);
            //}
            if (isInserted== "Success")
            {
                return RedirectToAction("UserList");
            }
            else
            {
                return View("Index");
            }
        }

        public void dataListItem()
        {
            ViewBag.Zone = listItemLogic.getZoneList();
            //ViewBag.District = listItemLogic.getDistrictList();
            ViewBag.ZoneData = zoneLogic.getZoneData();
            ViewBag.bockList = blockLogic.getBlockList();
            //    ViewBag.wardList = listItemLogic.getWardList();
            //   ViewBag.villageList = listItemLogic.getVillageList();
        }

        [HttpPost]
        public ActionResult GetDistrict(int id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<DistrictModel> districtList = new List<DistrictModel>();
            if (CurrentSession.UserTypeId != 3)
                districtList = listItemLogic.GetDistrictByZoneId(id, currentUserId, currentUserRoleId);
            else
                districtList = listItemLogic.GetDistrictByDistrictHeadId(id, currentUserId, currentUserRoleId);
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetBlocksByDistrictId(List<int> id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<ZoneModel> districtList = new List<ZoneModel>();
            districtList = listItemLogic.GetBlockByDistrictId(id, currentUserId, currentUserRoleId);
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetVillageByBlockId(List<int> id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<ZoneModel> villageList = new List<ZoneModel>();
            villageList = listItemLogic.GetVillageByBlockId(id, currentUserId, currentUserRoleId);
            return Json(villageList);
        }

        [HttpPost] // Bhavesh Change Edit View Disable Issue Regard - 03-07-2019
        public ActionResult GetVillageByBlockIdAssignOrNot(List<int> id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<ZoneModel> villageList = new List<ZoneModel>();
            villageList = listItemLogic.GetVillageByBlockIdAssignOrNot(id, currentUserId, currentUserRoleId);
            return Json(villageList);
        }

        [HttpPost]
        public ActionResult GettownByBlockId(List<int> id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<ZoneModel> villageList = new List<ZoneModel>();
            villageList = listItemLogic.GetTownByBlockId(id, currentUserId, currentUserRoleId);
            return Json(villageList);
        }

        [HttpPost]
        public ActionResult GettownByDistrictId(List<int> id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<ZoneModel> villageList = new List<ZoneModel>();
            villageList = listItemLogic.GetTownByDistrictIdAssignOrNot(id, currentUserId, currentUserRoleId);
            return Json(villageList);
        }

        [HttpPost] // Bhavesh Change Edit View Disable Issue Regard - 03-07-2019
        public ActionResult GetTownByDistrictIdAssignOrNot(List<int> id)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<ZoneModel> villageList = new List<ZoneModel>();
            villageList = listItemLogic.GetTownByDistrictIdAssignOrNot(id, currentUserId, currentUserRoleId);
            return Json(villageList);
        }

        public ActionResult UserList()
        {
            ViewBag.isInserted = TempData["isInserted"];
            ViewBag.isUpdated = TempData["isUpdated"];
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.currentUserId = currentUserRoleId;
            ViewBag.GetZone = listItemLogic.GetZoneByUserId_Role(CurrentSession.userId, CurrentSession.UserTypeId);
            //ViewBag.GetZone = listItemLogic.getZoneList();
            return View();
        }

        //isZone is used for checkBox & zoneCode is Used for Zone dropdown
        public ActionResult getUserListByFilter(bool isZone, bool isDistrict, bool isEmulator, int isStatus, int zoneCode, int districtCode)
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            List<UsersLists> usersList = user.getUsersByFilter(currentUserId, currentUserRoleId, isZone, isDistrict, isEmulator, zoneCode, districtCode);

            if (isStatus != 0)
                return Json(usersList.Where(x => x.Status == isStatus));
            else
                return Json(usersList.Where(x => x.Status == 1 || x.Status == 2).OrderBy(x => x.Status));
        }

        public ActionResult performActiononUser(string actionType, int userId, bool isSmartApprove = false)
        {
            if (actionType == "btnApprove")
            {
                UsersModel usersModel = new UsersModel();
                usersModel._usersDetails = user.getUserbyId(userId);

                if (usersModel._usersDetails.IsSmartPhone == true)
                {
                    user.updateUserStatus(userId, actionType);
                    return Json(true);
                }
                else if (usersModel._usersDetails.IsSmartPhone == false & isSmartApprove == true)
                {
                    user.updateUserStatus(userId, actionType);
                    return Json(true);
                }
                else
                    return Json(false);
            }
            else
            {
                user.updateUserStatus(userId, actionType);
                return Json(true);
            }
        }

        public ActionResult UserSuspendActive(string actionType, int userId, string reason)
        {
            int result = user.UserSuspendActive(actionType, userId, reason, CurrentSession.userId);
            return Json(result.Equals(0) ? false : true, JsonRequestBehavior.AllowGet);
        }

        public ActionResult viewUser(int userId)
        {
            //UsersDetails usersDetails = new UsersDetails();
            //usersDetails = user.getUserbyId(userId);
            //UserBankDetails userBankDetails = user.getBankbyUserId(userId);
            UsersModel usersModel = new UsersModel();
            usersModel._usersDetails = user.getUserbyId(userId);
            usersModel._userBankDetails = user.getBankbyUserId(userId);
            usersModel._userExpense = user.getUserExpenseByUserId(userId);
            //usersModel._userRoles = user.getRolebyUserId(userId);
            usersModel.blockList = user.getRolebyUserId(userId);

            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            //ViewBag.zoneId = usersModel._userRoles.ZoneId;
            var zone = listItemLogic.GetZoneByUserId_Role(usersModel._usersDetails.UserId, usersModel._usersDetails.UserRoleId); ;
            ViewBag.zoneId = zone.Select(x => x.zoneId).FirstOrDefault();
            ViewBag.currentUserId = usersModel._usersDetails.UserRoleId;

            ViewBag.userStatus = usersModel._usersDetails.Status;
            ViewBag.userId = usersModel._usersDetails.UserId;
            ViewBag.userRoleId = usersModel._usersDetails.UserRoleId;
            ViewBag.image = usersModel._usersDetails.Photo;
            ViewBag.GetUserActiveSuspendHistory = user.GetActiveSuspendUserHistoryByid(userId);
            return View(usersModel);
        }

        public ActionResult changePassword()
        {
            return View();
        }

        [HttpPost]
        public ActionResult changePassword(string oldPassword, string newPassword, string confirmPassword)
        {
            if(!string.IsNullOrEmpty(oldPassword) && !string.IsNullOrEmpty(newPassword) == !string.IsNullOrEmpty(confirmPassword))
            {
                var currentUserId = CurrentSession.userId;
                var currentUserRoleId = CurrentSession.UserTypeId;
                bool result = user.updatePassword(oldPassword, newPassword, currentUserId);
                if(result == true)
                {
                    FormsAuthentication.SignOut();
                    Session.Abandon();
                }
                return Json(result);
            }
            return Json(false);
        }

        public ActionResult EditUser(int userId)
        {
            //Bhavesh Change - 03-07-2019
            ZoneModel.userCode = userId;

            UsersModel usersModel = new UsersModel();
            usersModel._usersDetails = user.getUserbyId(userId);
            usersModel._userBankDetails = user.getBankbyUserId(userId);
            usersModel._userExpense = user.getUserExpenseByUserId(userId);
            //usersModel._userRoles = user.getRolebyUserId(userId);
            usersModel.blockList = user.getRolebyUserId(userId);
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            //ViewBag.zoneId = usersModel._userRoles.ZoneId;
            var zone = listItemLogic.GetZoneByUserId_Role(usersModel._usersDetails.UserId, usersModel._usersDetails.UserRoleId); ;
            ViewBag.zoneId = zone.Select(x => x.zoneId).FirstOrDefault();
            ViewBag.currentUserId = usersModel._usersDetails.UserRoleId;
            //Bhavesh Change
            ViewBag.currentUserRoleId = currentUserRoleId;
            ViewBag.userId = usersModel._usersDetails.UserId;
            ViewBag.userRoleId = usersModel._usersDetails.UserRoleId;
            return View(usersModel);
        }

        [HttpPost]
        public ActionResult EditUser(UsersModel usersModel, int userId)
        {
            if (Request.Files.Count >= 1)
            {
                var file = Request.Files[0];
                var ImgBytes = new Byte[file.ContentLength];
                file.InputStream.Read(ImgBytes, 0, file.ContentLength);
                var base64String = Convert.ToBase64String(ImgBytes, 0, ImgBytes.Length);
                usersModel._usersDetails.Photo = base64String;
            }

            string isUpdated = user.EditUserDetails(usersModel, CurrentSession.userId);
            //user.EditUserDetails(usersModel, CurrentSession.userId);
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            TempData["isUpdated"] = isUpdated;
            if (isUpdated=="Record has been Updated")
            {
                return RedirectToAction("UserList");
            }
            else
            {
                //return Redirect("~/Account/EditUser?userId=" + userId + "");
                ViewBag.isUpdated = isUpdated;
                return EditUser(userId);
            }
        }

        [HttpPost]
        public ActionResult getDistrictByUserId(int userId, int zoneId, int userRoleId)
        {
            List<DistrictModel> districtList = new List<DistrictModel>();
            districtList = listItemLogic.GetDistrictByZoneId(zoneId, userId, userRoleId, "view");
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult getBlockByUserId(int userId, List<int> districtId, int userRoleId)
        {
            List<ZoneModel> districtList = new List<ZoneModel>();
            districtList = listItemLogic.GetBlockByDistrictId(districtId, userId, userRoleId, "view");
            return Json(districtList);
        }

        [HttpPost]
        public ActionResult GetVillageByUserId(int userId, List<int> blockId, int userRoleId)
        {
            List<ZoneModel> villageList = new List<ZoneModel>();
            villageList = listItemLogic.GetVillageByuserId(blockId, userId, userRoleId, "view");
            return Json(villageList);
        }

        [HttpPost]
        public ActionResult CheckPhoneNumber(string PhoneNumber)
        {
            return Json(new { response = string.Empty }, JsonRequestBehavior.AllowGet);
        }
    }
}