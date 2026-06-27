using Business.DataObject;
using Business.Logic;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace SNS.Controllers
{
    public class CheckBlockController : BaseController
    {
        CheckBlockLogic checkBlockLogic = new CheckBlockLogic();
        ListItemLogic listItemLogic = new ListItemLogic();

        // GET: BlockModule
        public ActionResult Index()
        {
            return View();
        }

        #region Listing 
        public ActionResult GetCheckBlock()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            ViewBag.currentUserId = currentUserRoleId;
            return View();
        }

        [HttpPost]
        public async Task<ActionResult> GetCheckBlock(string zoneName = null, string districtName = null, string tehsilName = null, string townName = null)
        {
            var draw = Request.Form.GetValues("draw").FirstOrDefault();
            var start = Request.Form.GetValues("start").FirstOrDefault();
            var length = Request.Form.GetValues("length").FirstOrDefault();
            string search = Request.Form.GetValues("search[value]").FirstOrDefault();
            var sortColumn = Request.Form.GetValues("columns[" + Request.Form.GetValues("order[0][column]").FirstOrDefault() + "][name]").FirstOrDefault();
            var sortColumnDir = Request.Form.GetValues("order[0][dir]").FirstOrDefault();

            string zone = string.Empty, district = string.Empty, tehsil = string.Empty, village = string.Empty, town = string.Empty, ward = string.Empty;

            if (zoneName == "Please select" || zoneName == "")
                zone = null;
            else
                zone = zoneName;

            if (districtName == "Please select" || districtName == "")
                district = null;
            else
                district = districtName;

            if (tehsilName == "Please select" || tehsilName == "")
                tehsil = null;
            else
                tehsil = tehsilName;

            if (townName == "Please select" || townName == "")
                town = null;
            else
                town = townName;

            var pageList = new PageList()
            {
                SortCol = Convert.ToInt32(sortColumn),
                SortDir = sortColumnDir,
                DisplayLength = Convert.ToInt32(length),
                GetAll = false,
                Search = search,
                ZoneName = zone,
                districtName = district,
                tehsilName = tehsil,
                VillageCode = village,
                townName = town,
                WardCode = ward,
            };

            if (!string.IsNullOrEmpty(zone) && !string.IsNullOrEmpty(district) && !string.IsNullOrEmpty(tehsil) || !string.IsNullOrEmpty(town))
            {
                var result = await checkBlockLogic.GetCheckBlock(pageList);

                if (result.StatusCode == HttpStatusCode.OK)
                {
                    long recordsTotal = 0;
                    if (result.ListObject.Any()) recordsTotal = result.ListObject.FirstOrDefault().totalCount;

                    var jsonResult = Json(new { draw = draw, recordsFiltered = recordsTotal, recordsTotal = recordsTotal, data = result.ListObject }, JsonRequestBehavior.AllowGet);
                    jsonResult.MaxJsonLength = int.MaxValue;
                    return jsonResult;
                }
            }

            pageList.DisplayStart = start != null ? Convert.ToInt32(start) : 0;

            return Json(new { draw = draw, recordsFiltered = 0, recordsTotal = 0, data = string.Empty }, JsonRequestBehavior.AllowGet);
        }
        #endregion

        #region Add
        public ActionResult Add()
        {
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            return View();
        }

        [HttpPost]
        public ActionResult Add(BlockCheck blockCheck)
        {
            if (Request.Files.Count >= 1)
            {
                for (int i = 0; i <= (Request.Files.Count -1); i++)
                {
                    var file = Request.Files[i];
                    var ImgBytes = new Byte[file.ContentLength];
                    file.InputStream.Read(ImgBytes, 0, file.ContentLength);
                    var base64String = Convert.ToBase64String(ImgBytes, 0, ImgBytes.Length);
                    if (i == 0)
                        blockCheck.frontImage1 = base64String;
                    else if (i == 1)
                        blockCheck.backImage1 = base64String;
                    else if (i == 2)
                        blockCheck.frontImage2 = base64String;
                    else if (i == 3)
                        blockCheck.backImage2 = base64String;
                }
                checkBlockLogic.InsertBlockCheck(blockCheck, CurrentSession.userId);
            }
            return RedirectToAction("GetCheckBlock");
        }
        #endregion

        #region Edit
        public ActionResult Edit(int id)
        {
            BlockCheck blockCheck = new BlockCheck();
            var currentUserId = CurrentSession.userId;
            var currentUserRoleId = CurrentSession.UserTypeId;
            ViewBag.Zone = listItemLogic.GetZoneByUserId_Role(currentUserId, currentUserRoleId);
            blockCheck = checkBlockLogic.GetBlockCheck(id);
            List<int> BlockId = new List<int>();
            if (blockCheck.blockId > 0)
                BlockId.Add(blockCheck.blockId);
            ViewBag.villageList = listItemLogic.GetVillageByBlockId(BlockId, currentUserId, currentUserRoleId);
            ViewBag.wardList = listItemLogic.GetWardByTownId(blockCheck.townId);
            return View(blockCheck);
        }

        [HttpPost]
        public ActionResult Edit(BlockCheck blockCheck)
        {
            if (Request.Files.Count >= 1)
            {
                for (int i = 0; i <= (Request.Files.Count - 1); i++)
                {
                    var file = Request.Files[i];
                    var ImgBytes = new Byte[file.ContentLength];
                    file.InputStream.Read(ImgBytes, 0, file.ContentLength);
                    var base64String = Convert.ToBase64String(ImgBytes, 0, ImgBytes.Length);
                    if (i == 0)
                        blockCheck.frontImage1 = base64String;
                    else if (i == 1)
                        blockCheck.backImage1 = base64String;
                    else if (i == 2)
                        blockCheck.frontImage2 = base64String;
                    else if (i == 3)
                        blockCheck.backImage2 = base64String;
                }

                if (blockCheck.frontImage1 == "" && BlockCheck.frontImage1String != "")
                    blockCheck.frontImage1 = BlockCheck.frontImage1String;

                if (blockCheck.backImage1 == "" && BlockCheck.frontImage1String != "")
                    blockCheck.backImage1 = BlockCheck.backImage1String;

                if (blockCheck.frontImage2 == "" && BlockCheck.frontImage1String != "")
                    blockCheck.frontImage2 = BlockCheck.frontImage2String;

                if (blockCheck.backImage2 == "" && BlockCheck.frontImage1String != "")
                    blockCheck.backImage2 = BlockCheck.backImage2String;

                checkBlockLogic.UpdateBlockCheck(blockCheck, CurrentSession.userId);

                BlockCheck.frontImage1String = string.Empty;
                BlockCheck.backImage1String = string.Empty;
                BlockCheck.frontImage2String = string.Empty;
                BlockCheck.backImage2String = string.Empty;
            }
            return RedirectToAction("GetCheckBlock");
        }
        #endregion

        #region DropDownBind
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
            List<ZoneModel> blockList = new List<ZoneModel>();
            List<ZoneModel> blockModelList = new List<ZoneModel>();
            blockList = listItemLogic.GetBlockByDistrictId(id, currentUserId, currentUserRoleId);

            // isAdded Block Disable Using Block Data
            List<BlockCheck> blockChecksList = new List<BlockCheck>();
            blockChecksList = checkBlockLogic.GetBlockCheckRecord();

            foreach (var item in blockList)
            {
                var checkAdded = blockChecksList.Where(x => x.blockId == item.blockCode).FirstOrDefault();
                if (checkAdded != null)
                {
                    item.isadded = true;
                }
                blockModelList.Add(item);
            }

            return Json(blockModelList);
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

        [HttpPost]
        public ActionResult GetTownsByDistrictId(int id)
        {
            List<ZoneModel> townList = new List<ZoneModel>();
            List<ZoneModel> townModelList = new List<ZoneModel>();
            townList = listItemLogic.GetTownsByDistrictId(id);

            // isAdded Block Disable Using Town Data
            List<BlockCheck> TownChecksList = new List<BlockCheck>();
            TownChecksList = checkBlockLogic.GetBlockCheckRecord();

            foreach (var item in townList)
            {
                var checkAdded = TownChecksList.Where(x => x.townId == item.townCode).FirstOrDefault();
                if (checkAdded != null)
                {
                    item.isadded = true;
                }
                townModelList.Add(item);
            }

            return Json(townModelList.GroupBy(x => x.districtName));
        }

        [HttpPost]
        public ActionResult GetWardByTownId(int id)
        {
            List<ZoneModel> wardList = new List<ZoneModel>();
            wardList = listItemLogic.GetWardByTownId(id);
            return Json(wardList);
        }
        #endregion DropDownBind
    }
}