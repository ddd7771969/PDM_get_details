using EPDM.Interop.epdm;
using Infragistics;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using static System.Net.WebRequestMethods;



namespace SenderMail
{
    [Guid("6E9F56E4-B648-47C6-B43F-C4A29C6F404E")]
    [ComVisible(true)]
    public class ChangeStateNotification : IEdmAddIn5
    {
        //private enum Commands_e
        //{
        //    GetFileIds
        //}

        public void GetAddInInfo(ref EdmAddInInfo poInfo, IEdmVault5 poVault, IEdmCmdMgr5 poCmdMgr)
        {
            try
            {
                poInfo.mbsAddInName = "SenderMail 39";
                poInfo.mbsCompany = "Company";
                poInfo.mbsDescription = "Раздача прав и отправка сообщений. Версия от 25/04/25";
                poInfo.mlAddInVersion = 36;

                poInfo.mlRequiredVersionMajor = 32;
                poInfo.mlRequiredVersionMinor = 1;

                //poCmdMgr.AddCmd((int)Commands_e.GetFileIds, "ID");

                poCmdMgr.AddHook(EdmCmdType.EdmCmd_PostState);

                poCmdMgr.AddHook(EdmCmdType.EdmCmd_PreState);

                poCmdMgr.AddHook(EdmCmdType.EdmCmd_CardButton);

                poCmdMgr.AddHook(EdmCmdType.EdmCmd_PostUnlock);

                poCmdMgr.AddHook(EdmCmdType.EdmCmd_PostAddFolder);

            }
            catch (COMException ex)
            {
                MessageBox.Show("HRESULT = 0x" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }


        string mUserName = string.Empty;
        public void OnCmd(ref EdmCmd poCmd, ref EdmCmdData[] ppoData)
        {
            try
            {
                PpoDataM.ppoData = ppoData;
                PpoDataM.poCmd = poCmd;

                var vault1 = new EdmVault5();
                var vault2 = (IEdmVault7)vault1;
                var UsrMgr = (IEdmUserMgr7)vault2;


                vault1.Login("admin", "1110", "PDM");
                //vault1.LoginAuto("PDM", 0);
                IEdmUser5 User = UsrMgr.GetLoggedInUser();
                mUserName = User.Name;


                //var index = 0;

                //if (poCmd.mlCmdID == 0)
                //{
                //    foreach (EdmCmdData AffectedFile in ppoData)
                //    {
                //        if (((EdmCmdData)ppoData.GetValue(index)).mlObjectID1 == 0)
                //        {
                //            vault1.MsgBox(0, "ID папки " + AffectedFile.mbsStrData1 + " - " + AffectedFile.mlObjectID2, EdmMBoxType.EdmMbt_OKOnly, "ID");
                //        }

                //        else
                //        {
                //            vault1.MsgBox(0, "ID файла " + AffectedFile.mbsStrData1 + " - " + AffectedFile.mlObjectID1, EdmMBoxType.EdmMbt_OKOnly, "ID");
                //        }

                //        index++;
                //    }  

                //}


                switch (poCmd.meCmdType)
                {
                    case EdmCmdType.EdmCmd_PostState:
                        OnCmdPostState(ref ppoData, vault2, vault1);
                        break;
                    case EdmCmdType.EdmCmd_PreState:
                        OnCmdPreState(ref poCmd, ref ppoData, vault2, vault1);
                        break;
                    case EdmCmdType.EdmCmd_CardButton:
                        if (poCmd.mbsComment == "SenderMail2")
                        {
                            if (mUserName == "VedKon1" || mUserName == "VedKon2" || mUserName == "VedKon3" || mUserName == "Admin" || mUserName == "Dich")
                            {
                                if (MessageBox.Show("Будет выполнена раздача прав по всем проектам. Это займет несколько минут. Продолжить?", "Раздача прав", MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    SetGlobalProjectPermission(vault2, vault1);
                                }
                            }
                            else
                            {
                                MessageBox.Show("У вас нет прав для выполнения команды!", "Раздача прав");
                            }
                        }
                        //SetPermission
                        if (poCmd.mbsComment == "SetPermission")
                        {
                            PpoDataM.CommandButton = "SetPermission";

                            if (mUserName == "VedKon1" || mUserName == "VedKon2" || mUserName == "VedKon3" || mUserName == "Admin" || mUserName == "Dich")
                            {

                                IEdmFolder5 ppoRetParentFolder = default;
                                IEdmFile7 aFile = default;

                                foreach (EdmCmdData AffectedFile in ppoData)
                                {
                                    string FilePath = AffectedFile.mbsStrData2;
                                    aFile = (IEdmFile17)vault2.GetFileFromPath(FilePath, out ppoRetParentFolder);
                                }

                                if (aFile != null)
                                {
                                    if (aFile.IsLocked)
                                    {
                                        MessageBox.Show("Зарегистрируйте файл!", "Раздача прав");
                                        return;
                                    }

                                    var enumVar = aFile.GetEnumeratorVariable();
                                    enumVar.GetVar("Konstruktor", "@", out object vKonstruktor);

                                    enumVar.Flush();

                                    IEdmState5 State = aFile.CurrentState;


                                    string FileName = aFile.Name.Replace(".SLDASM", "");
                                    FileName = FileName.Replace(".sldasm", "");

                                    var SetKon = new Combo(vault1, vault2, ppoData, vKonstruktor, GetKonstruktors(UsrMgr), ppoRetParentFolder, State, aFile, FileName);
                                    SetKon.Show();
                                }
                            }
                            else
                            {
                                MessageBox.Show("У вас нет прав для выполнения команды!", "Раздача прав");
                            }
                        }
                        else if (poCmd.mbsComment == "UpdatePermission")
                        {
                            if (mUserName == "VedKon1" || mUserName == "VedKon2" || mUserName == "VedKon3" || mUserName == "Admin" || mUserName == "Dich")
                            {

                                IEdmFolder5 FolderModel = default;
                                IEdmFile7 aFile = default;

                                foreach (EdmCmdData AffectedFile in ppoData)
                                {
                                    string FilePath = AffectedFile.mbsStrData2;
                                    aFile = (IEdmFile17)vault2.GetFileFromPath(FilePath, out FolderModel);
                                }

                                if (aFile != null)
                                {
                                    if (aFile.IsLocked)
                                    {
                                        vault1.MsgBox(0, "Файл разрегистрирован пользователем " + aFile.LockedByUser.Name, EdmMBoxType.EdmMbt_OKOnly | EdmMBoxType.EdmMbt_Icon_Information, "Обновление прав");
                                        return;
                                    }

                                    var enumVar = aFile.GetEnumeratorVariable();
                                    enumVar.GetVar("Konstruktor", "@", out object vKonstruktor);

                                    enumVar.Flush();


                                    if (vKonstruktor != null)
                                        if (vKonstruktor.ToString() != "")
                                        {
                                            string Kons = vKonstruktor.ToString();

                                            string FileName = aFile.Name.Replace(".SLDASM", "");
                                            FileName = FileName.Replace(".sldasm", "");

                                            //Главная модель - \PDM\Проекты\Проект\Изделие\Модель
                                            SetFolderModeltPermission(vault1, FolderModel, Kons);

                                            //Содержимое модели - \PDM\Проекты\Проект\Изделие\Модель\Изделие
                                            IEdmFolder5 FolderModelContent = FolderModel.GetSubFolder(FileName);
                                            if (FolderModelContent != null)
                                            {
                                                SetFolderProductContentPermission(vault1, FolderModelContent, Kons);
                                            }

                                            //Папка изделия \PDM\Проекты\Проект\Изделие
                                            IEdmFolder5 FolderProduct = FolderModel.ParentFolder;
                                            if (FolderProduct != null)
                                                SetFolderModeltPermission(vault1, FolderProduct, Kons);


                                            //Папка проекта \PDM\Проекты\Проект
                                            IEdmFolder5 FolderProject = FolderProduct.ParentFolder;
                                            if (FolderProject != null)
                                                SetFolderProjectPermission(vault1, FolderProject, Kons);


                                            //Папка замера \PDM\Проекты\Проект\Изделие\Замер                  
                                            IEdmFolder5 FolderZamer = FolderProduct.GetSubFolder("Замер");
                                            if (FolderZamer != null)
                                            {
                                                SetFolderZamerPermission(vault1, FolderZamer, Kons);

                                                List<string> Measurers = new List<string>();
                                                Measurers = GetMeasurers(UsrMgr);

                                                foreach (string UserName in Measurers)
                                                {
                                                    SetFolderZamerPermissionForMeasures(vault1, FolderZamer, UserName);
                                                }
                                            }



                                            //Папка чертеж \PDM\Проекты\Проект\Изделие\Чертеж                        
                                            IEdmFolder5 FolderDrawing = FolderProduct.GetSubFolder("Чертеж");
                                            if (FolderDrawing != null)
                                                SetFolderDrawingPermission(vault1, FolderDrawing, Kons);


                                            //Папка чертеж \PDM\Проекты\Проект\Изделие\Смежник                        
                                            IEdmFolder5 FolderSubcontractor = vault1.GetFolderFromPath(FolderProduct.LocalPath + @"\Смежник");
                                            if (FolderSubcontractor != null)
                                                SetFolderProjectPermission(vault1, FolderSubcontractor, Kons);

                                            vault1.MsgBox(0, "Обновление прав завершено!", EdmMBoxType.EdmMbt_OKOnly | EdmMBoxType.EdmMbt_Icon_Information, "Обновление прав");

                                        }
                                        else
                                        {
                                            vault1.MsgBox(0, "Конструктор на найден", EdmMBoxType.EdmMbt_OKOnly | EdmMBoxType.EdmMbt_Icon_Information, "Обновление прав");
                                            return;
                                        }
                                    else
                                    {

                                        IEdmFolder5 FolderProduct = FolderModel.ParentFolder;
                                        if (FolderProduct != null)
                                        {
                                            //Папка замера \PDM\Проекты\Проект\Изделие\Замер                  
                                            IEdmFolder5 FolderZamer = FolderProduct.GetSubFolder("Замер");
                                            if (FolderZamer != null)
                                            {
                                                List<string> Measurers = new List<string>();
                                                Measurers = GetMeasurers(UsrMgr);

                                                foreach (string UserName in Measurers)
                                                {
                                                    SetFolderZamerPermissionForMeasures(vault1, FolderZamer, UserName);
                                                }
                                                vault1.MsgBox(0, "Обновление прав замерщиков завершено!", EdmMBoxType.EdmMbt_OKOnly | EdmMBoxType.EdmMbt_Icon_Information, "Обновление прав");
                                            }
                                        }

                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("У вас нет прав для выполнения команды!", "Раздача прав");
                            }
                        }
                        if (poCmd.mbsComment == "GetReport")
                        {
                            IEdmFolder5 ppoRetParentFolder = default;
                            IEdmFile7 aFile = default;


                            foreach (EdmCmdData AffectedFile in ppoData)
                            {
                                string FilePath = AffectedFile.mbsStrData2;
                                aFile = (IEdmFile17)vault2.GetFileFromPath(FilePath, out ppoRetParentFolder);
                            }

                            if (aFile != null)
                            {
                                //GetReport(vault1, aFile);
                                PpoDataM.vault1 = vault1;
                                PpoDataM.aFile = aFile;

                                var userCtl = new LoadBOM();
                                userCtl.Show();

                            }
                            else
                            {
                                vault1.MsgBox(0, "Выберите файл для загрузки отчета!", EdmMBoxType.EdmMbt_OKOnly | EdmMBoxType.EdmMbt_Icon_Information, "Отчет");
                            }

                        }

                        break;
                    case EdmCmdType.EdmCmd_PreCopy:
                        OnCmdPreCopy(ref poCmd, ref ppoData);
                        break;
                    case EdmCmdType.EdmCmd_PreGet:
                        OnCmdPreGet(ref poCmd, ref ppoData, vault2, User);
                        break;
                    case EdmCmdType.EdmCmd_PostUnlock:
                        OnCmdPostUnlock(ref ppoData);
                        break;
                    case EdmCmdType.EdmCmd_PostAddFolder:
                        //IEdmFolder5 FolderZamer1 = default;

                        //foreach (EdmCmdData AffectedFile in ppoData)
                        //{
                        //    FolderZamer1 = vault1.GetFolderFromPath(AffectedFile.mbsStrData1);

                        //    if (FolderZamer1 != null)
                        //        if (FolderZamer1.Name == "Замер")
                        //        {
                        //            List<string> Measurers = new List<string>();
                        //            Measurers = GetMeasurers(UsrMgr);

                        //            foreach (string UserName in Measurers)
                        //            {
                        //                SetFolderZamerPermissionForMeasures(vault1, FolderZamer1, UserName);
                        //            }
                        //        }
                        //}
                        break;

                    default:
                        //    ((EdmVault5)(poCmd.mpoVault)).MsgBox(poCmd.mlParentWnd, "Был выдан неизвестный тип команды.");
                        break;
                }
            }
            catch (COMException ex)
            {
                MessageBox.Show("HRESULT = 0x" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        public void GetReport(IEdmVault5 vault1, IEdmFile7 aFile)
        {
            try
            {
                BOM bom = default;
                bom = new BOM() { dNameComponent = aFile.Name };


                var vault2 = (IEdmVault11)vault1;


                // Get named BOMs and their versions for the selected file
                aFile.GetDerivedBOMs(out EdmBomInfo[] derivedBOMs);

                // Get a BOM view with the specified layout
                IEdmBomMgr2 bomMgr = (IEdmBomMgr2)vault2.CreateUtility(EdmUtility.EdmUtil_BomMgr);
                EdmBomLayout2 ppoRetLayout = default;
                bomMgr.GetBomLayouts2(out EdmBomLayout2[] ppoRetLayouts);
                int i = 0;
                int arrSize = ppoRetLayouts.Length;

                IEdmBomView3 bomView = null;

                while (i < arrSize)
                {
                    ppoRetLayout = ppoRetLayouts[i];
                    if (ppoRetLayout.mbsLayoutName == "Спецификация")
                    {
                        bomView = (IEdmBomView3)aFile.GetComputedBOM(ppoRetLayout.mbsLayoutName, 0, "", (int)EdmBomFlag.EdmBf_AsBuilt + (int)EdmBomFlag.EdmBf_ShowSelected);
                    }
                    i++;
                }

                // Display BOM view row and column information
                IEdmBomCell ppoRow = default;
                bomView.GetRows(out object[] ppoRows);

                arrSize = ppoRows.Length;


                i = 0;

                while (i < arrSize)
                {
                    ppoRow = (IEdmBomCell)ppoRows[i];


                    int level = ppoRow.GetTreeLevel();

                    if (ppoRow.GetPathName() == @"C:\PDM\Проекты\01-Роза Росса\01.05.18.Остров\Модель\01.05.18.Остров\0114.01.СБ.SLDASM")
                        Console.WriteLine("");


                    object oQty;
                    ppoRow.GetVar(0, EdmBomColumnType.EdmBomCol_RefCount, out oQty, out _, out _, out _);

                    int qty = Convert.ToInt32(oQty);

                    var FilePath = ppoRow.GetPathName();
                    IEdmFile7 aFileInBom = (IEdmFile17)vault2.GetFileFromPath(FilePath, out var ppoRetParentFolder);


                    EdmStrLst5 cfgList = aFileInBom.GetConfigurations();
                    IEdmPos5 posCFG = cfgList.GetHeadPosition();

                    string cfgName = cfgList.GetNext(posCFG);

                    if (cfgName == "@")
                        cfgName = cfgList.GetNext(posCFG);

                    var enumVar = aFileInBom.GetEnumeratorVariable();
                    enumVar.GetVar("SWOODCP_PanelLength", cfgName, out var SWOODCP_PanelLength);
                    enumVar.GetVar("SWOODCP_PanelWidth", cfgName, out var SWOODCP_PanelWidth);
                    enumVar.GetVar("SWOODCP_Ext_Core_Panel", cfgName, out var SWOODCP_Ext_Core_Panel);
                    enumVar.GetVar("SWOODCP_Ext_Core_Waste", cfgName, out var SWOODCP_Ext_Core_Waste);
                    enumVar.GetVar("SWOODCP_CoreStockMaterial", cfgName, out var SWOODCP_CoreStockMaterial);


                    string CoreStockMaterial = string.Empty;

                    int k = 0;
                    double Square = 0.00;

                    CoreStockMaterial = SWOODCP_CoreStockMaterial.ToString();

                    switch (level)
                    {
                        case 1:
                            bom.SubNodes.Add(new BOM() { dCoreStockMaterial = CoreStockMaterial, dSquare = Square * qty });
                            break;
                        case 2:
                            break;
                        case 3:
                            break;
                        case 4:
                            break;
                        case 5:
                            break;
                        case 6:
                            break;

                    }


                    i++;
                }

                int h = 0;

                while (h < bom.SubNodes.Count)
                {
                    Console.WriteLine(bom.SubNodes[h].dCoreStockMaterial + " " + bom.SubNodes[h].dSquare);
                    h++;
                }



            }
            catch (COMException ex)
            {
                MessageBox.Show("HRESULT = 0x" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        public void SetFolderModeltPermission(EdmVault5 vault1, IEdmFolder5 Folder, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = Folder.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;


            permission.mlEdmRightFlag = (int)EdmRightFlags.EdmRight_None;
            List<EdmFolderPermission> listPermissionsNone = new List<EdmFolderPermission>();
            listPermissionsNone.Add(permission);

            EdmFolderPermission[] ePermissionsNone = listPermissionsNone.ToArray();
            userMgrU.SetFolderPermissions(ePermissionsNone);


            permission.mlEdmRightFlag =
                (int)EdmRightFlags.EdmRight_Read |
                (int)EdmRightFlags.EdmRight_ShowWorkingVersion |
                (int)EdmRightFlags.EdmRight_IncrementRevision |
                (int)EdmRightFlags.EdmRight_OverwriteLatestVersion |
                (int)EdmRightFlags.EdmRight_Lock |
                (int)EdmRightFlags.EdmRight_MaySeeComputedBOM |
                (int)EdmRightFlags.EdmRight_BomActivate;


            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
        }
        public void SetFolderProductContentPermission(EdmVault5 vault1, IEdmFolder5 FolderTask, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = FolderTask.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;

            Debug.Print(FolderTask.LocalPath);

            permission.mlEdmRightFlag =
                (int)EdmRightFlags.EdmRight_Read |
                (int)EdmRightFlags.EdmRight_ShowWorkingVersion |
                (int)EdmRightFlags.EdmRight_Lock |
                (int)EdmRightFlags.EdmRight_OverwriteLatestVersion |
                (int)EdmRightFlags.EdmRight_RecoverTrash |
                (int)EdmRightFlags.EdmRight_AddFolder |
                (int)EdmRightFlags.EdmRight_RenameFolder |
                (int)EdmRightFlags.EdmRight_Add |
                (int)EdmRightFlags.EdmRight_Rename |
                (int)EdmRightFlags.EdmRight_MoveFolder |
                (int)EdmRightFlags.EdmRight_MoveFile |
                (int)EdmRightFlags.EdmRight_Delete |
                (int)EdmRightFlags.EdmRight_DeleteFolder |
                (int)EdmRightFlags.EdmRight_IncrementRevision;

            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>
            {
                permission
            };

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
        }
        public void SetFolderZamerPermission(EdmVault5 vault1, IEdmFolder5 FolderTask, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = FolderTask.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;

            permission.mlEdmRightFlag =
                (int)EdmRightFlags.EdmRight_Read |
                (int)EdmRightFlags.EdmRight_ShowWorkingVersion |
                (int)EdmRightFlags.EdmRight_Lock |
                (int)EdmRightFlags.EdmRight_OverwriteLatestVersion |
                (int)EdmRightFlags.EdmRight_IncrementRevision;

            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
        }
        public void SetFolderZamerPermissionForMeasures(EdmVault5 vault1, IEdmFolder5 FolderTask, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = FolderTask.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;

            permission.mlEdmRightFlag =
                (int)EdmRightFlags.EdmRight_Lock |
                (int)EdmRightFlags.EdmRight_OverwriteLatestVersion |
                (int)EdmRightFlags.EdmRight_RecoverTrash |
                (int)EdmRightFlags.EdmRight_AddFolder |
                (int)EdmRightFlags.EdmRight_RenameFolder |
                (int)EdmRightFlags.EdmRight_Add |
                (int)EdmRightFlags.EdmRight_Rename |
                (int)EdmRightFlags.EdmRight_MoveFolder |
                (int)EdmRightFlags.EdmRight_MoveFile |
                (int)EdmRightFlags.EdmRight_Delete |
                (int)EdmRightFlags.EdmRight_DeleteFolder |
                (int)EdmRightFlags.EdmRight_IncrementRevision;

            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
        }
        public void SetFolderDrawingPermission(EdmVault5 vault1, IEdmFolder5 FolderTask, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = FolderTask.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;

            permission.mlEdmRightFlag =
                (int)EdmRightFlags.EdmRight_Read |
                (int)EdmRightFlags.EdmRight_ShowWorkingVersion |
                (int)EdmRightFlags.EdmRight_Lock |
                (int)EdmRightFlags.EdmRight_RecoverTrash |
                (int)EdmRightFlags.EdmRight_Add |
                (int)EdmRightFlags.EdmRight_MoveFile |
                (int)EdmRightFlags.EdmRight_OverwriteLatestVersion |
                (int)EdmRightFlags.EdmRight_Delete |
                (int)EdmRightFlags.EdmRight_DeleteFolder |
                (int)EdmRightFlags.EdmRight_IncrementRevision;

            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
        }
        private List<string> GetKonstruktors(IEdmUserMgr7 UsrMgr)
        {
            try
            {
                IEdmUser9 user;
                IEdmUserGroup8 UserGroup = (IEdmUserGroup8)UsrMgr.GetUserGroup("Конструктор");

                IEdmPos5 UserPos = default(IEdmPos5);
                UserPos = UserGroup.GetFirstUserPosition();

                List<string> Kons = new List<string>() { };

                while (!UserPos.IsNull)
                {
                    user = (IEdmUser9)UserGroup.GetNextUser(UserPos);

                    Kons.Add(user.Name);
                }


                UserGroup = (IEdmUserGroup8)UsrMgr.GetUserGroup("Главный конструктор");
                UserPos = UserGroup.GetFirstUserPosition();

                while (!UserPos.IsNull)
                {
                    user = (IEdmUser9)UserGroup.GetNextUser(UserPos);

                    Kons.Add(user.Name);
                }

                Kons.Sort();

                return Kons;

            }
            catch (COMException ex)
            {
                MessageBox.Show("HRESULT = 0x" + ex.ErrorCode.ToString("X") + ex.Message);
                return null;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return null;
            }
        }
        private List<string> GetMeasurers(IEdmUserMgr7 UsrMgr)
        {
            try
            {
                IEdmUser9 user;
                IEdmUserGroup8 UserGroup = (IEdmUserGroup8)UsrMgr.GetUserGroup("Замерщик");

                IEdmPos5 UserPos = default(IEdmPos5);
                UserPos = UserGroup.GetFirstUserPosition();

                List<string> Measurers = new List<string>() { };

                while (!UserPos.IsNull)
                {
                    user = (IEdmUser9)UserGroup.GetNextUser(UserPos);

                    Measurers.Add(user.Name);
                }

                Measurers.Sort();

                return Measurers;

            }
            catch (COMException ex)
            {
                MessageBox.Show("HRESULT = 0x" + ex.ErrorCode.ToString("X") + ex.Message);
                return null;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return null;
            }
        }
        public void OnCmdPostUnlock(ref EdmCmdData[] ppoData)
        {
            var vault1 = new EdmVault5();
            var vault2 = (IEdmVault7)vault1;

            vault1.LoginAuto("PDM", 0);


            //string StatusAssembly = null;
            try
            {
                foreach (EdmCmdData AffectedFile in ppoData)
                {
                    var Path = AffectedFile.mbsStrData1;

                    if (Path.Contains("Замер"))
                    {
                        var file = (IEdmFile17)vault2.GetFileFromPath(Path, out IEdmFolder5 ppoRetFolder);

                        var varEnum = (IEdmEnumeratorVariable5)ppoRetFolder.ParentFolder;
                        varEnum.GetVar("Konstruktor", "", out object varKonstruktor);
                        varEnum.GetVar("Major", "", out object varMajor);
                        varEnum.GetVar("Disigner", "", out object varDisigner);


                        IEdmUserMgr5 userMgr;
                        userMgr = (IEdmUserMgr5)vault2;

                        IEdmUser5 Konstruktor = null;
                        IEdmUser5 Major = null;
                        IEdmUser5 Major_1 = null;
                        IEdmUser5 Disigner = null;

                        var curUser = userMgr.GetLoggedInUser().Name;

                        var FileName = file.Name.Replace(".SLDASM", "");
                        FileName = FileName.Replace(".sldasm", "");
                        FileName = FileName.Replace(".sldprt", "");
                        FileName = FileName.Replace(".SLDPRT", "");

                        if (varKonstruktor != null)
                        {
                            Konstruktor = userMgr.GetUser(varKonstruktor.ToString());
                        }

                        if (varMajor != null)
                        {
                            Major = userMgr.GetUser(varMajor.ToString());
                        }

                        if (varDisigner != null)
                        {
                            Disigner = userMgr.GetUser(varDisigner.ToString());
                        }

                        var admin = userMgr.GetUser("admin");

                        var htmlBody = "<html><body>" +
                                    "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span> Файл замера " + FileName + " был изменен " + curUser + "</span></a>" +
                                    "</body></html>";


                        if (admin != null)
                            admin.SendMsg(FileName, htmlBody);

                        if (FileName != "01.99.98.Тестовое изделие.ГЧ")
                        {
                            if (Konstruktor != null)
                                Konstruktor.SendMsg(FileName, htmlBody);

                            if (Major != null)
                            {
                                Major.SendMsg(FileName, htmlBody);

                                if (Major.Name != "VedKon1")
                                {
                                    Major_1 = userMgr.GetUser("VedKon1");

                                    if (Major_1 != null)
                                        Major_1.SendMsg(FileName, htmlBody);
                                }
                            }

                            if (Disigner != null)
                                Disigner.SendMsg(FileName, htmlBody);
                        }
                    }
                    else
                    {
                        //var aFile = (IEdmFile17)vault2.GetFileFromPath(Path, out IEdmFolder5 ppoRetFolder);


                        //EdmStrLst5 cfgList = aFile.GetConfigurations();
                        //IEdmPos5 pos = cfgList.GetHeadPosition();

                        //string cfgName = cfgList.GetNext(pos);

                        //string ext = Path.Substring(Path.Length - 6).ToUpper();

                        //if (ext != "SLDDRW")
                        //{
                        //    if (cfgName == "@")
                        //        cfgName = cfgList.GetNext(pos);
                        //}
                        //else
                        //    cfgName = "@";



                        //var varEnum = (IEdmEnumeratorVariable5)ppoRetFolder.ParentFolder;

                        //varEnum.GetVar("Тип", cfgName, out object Type);
                        //varEnum.Flush();


                        //if (Type != null)
                        //{
                        //    if(Type.ToString() == "Изделие")
                        //    {
                        //        var LogPath = @"C:\PDM\EFICAD\DAT\Logs\" + mUserName + ".csv";

                        //        List<String> lines = new List<String>();
                        //        if (File.Exists(LogPath))
                        //        {
                        //            DateTime Finish = DateTime.Now;


                        //            using (StreamReader reader = new StreamReader(LogPath))
                        //            {
                        //                String line;

                        //                while ((line = reader.ReadLine()) != null)
                        //                {

                        //                    String[] split = line.Split(';');

                        //                    if (split[0] == Path)
                        //                        if (split.Count() == 5)
                        //                        {
                        //                            DateTime start = DateTime.Parse(split[4]);
                        //                            line = line + ";" + Finish + ";" + Finish.Subtract(start).Seconds.ToString() + ";" + aFile.ID;
                        //                        }

                        //                    lines.Add(line);

                        //                }
                        //            }


                        //            using (System.IO.StreamWriter outfile = new System.IO.StreamWriter(LogPath))
                        //            {
                        //                outfile.Write(String.Join(System.Environment.NewLine, lines.ToArray()));
                        //            }

                        //        }
                        //    }    
                        //}

                    }
                }

                CreateDXF(ref ppoData, vault1);


            }


            catch (COMException ex)
            {
                MessageBox.Show("SenderMail \n HRESULT = 0x" + ex.ErrorCode.ToString("X") + "\n" + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("SenderMail \n HRESULT = 0x" + ex.Message);
            }
        }
        // Helper method to get a task by name

        public void CreateDXF(ref EdmCmdData[] ppoData, IEdmVault5 vault5)
        {
            try
            {

                EdmTaskInfo TaskInfo = default;
                IEdmVault20 vault20 = (IEdmVault20)vault5;
                IEdmVault7 vault7 = (IEdmVault7)vault5;

                IEdmTaskMgr TaskMgr = default;
                TaskMgr = (IEdmTaskMgr)vault20.CreateUtility(EdmUtility.EdmUtil_TaskMgr);
                System.Array Tasks = TaskMgr.GetTasks();

                foreach (EdmTaskInfo task in Tasks)
                {
                    if (task.mbsTaskName == "Convert DXF")
                        TaskInfo = task;
                }



                List<string> lst = new List<string> { };

                foreach (EdmCmdData AffectedFile in ppoData)
                {
                    var Path = AffectedFile.mbsStrData1;
                    if (Path.Contains(@"\Замер\") || Path.Contains(@"\SWOODDesign\\Hardwares\"))
                        continue;

                    var file = (IEdmFile17)vault7.GetFileFromPath(Path, out IEdmFolder5 ppoRetFolder);
                    var FileName = file.Name;
                    var ext = FileName.Substring(FileName.LastIndexOf(".") + 1).ToUpper();

                    if (ext != "SLDPRT")
                        continue;

                    lst.Add(Path);

                }

                EdmSelItem2[] selection = new EdmSelItem2[lst.Count];

                int counter = 0;

                if (lst.Count > 0)
                {
                    foreach (string item in lst)
                    {
                        IEdmFolder5 parentFolder = null;
                        IEdmFile5 file = vault20.GetFileFromPath(item, out parentFolder);
                        selection[counter].mlID = file.ID;
                        selection[counter].mlParentID = parentFolder.ID;
                        selection[counter].mlVersion = file.CurrentVersion;
                        selection[counter].meType = EdmObjectType.EdmObject_File;
                        counter++;
                    }

                    TaskMgr.RunTask(TaskInfo, selection, 0);
                }


            }
            catch (COMException ex)
            {
                MessageBox.Show("CreateDXF \n HRESULT = 0x" + ex.ErrorCode.ToString("X") + "\n" + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("CreateDXF \n HRESULT = 0x" + ex.Message);
            }
        }
        public void OnCmdPreGet(ref EdmCmd poCmd, ref EdmCmdData[] ppoData, IEdmVault7 vault2, IEdmUser5 LoggedUser)
        {
            foreach (EdmCmdData AffectedFile in ppoData)
            {
                var FilePath = AffectedFile.mbsStrData1;
                var aFile = (IEdmFile17)vault2.GetFileFromPath(FilePath, out _);

                if (aFile.IsLocked)
                {
                    var LockByUser = aFile.LockedByUser;

                    if (LockByUser.Name == LoggedUser.Name)
                    {

                        if (MessageBox.Show("Выбранный файл\n\n" + aFile.Name + "\n\nвами разрегистрирован и изменен!\n\nПри получении последней версии файла из хранилища, внесенные изменения будут утрачены. " +
                            "\n\nПродолжить?", "Получение последней версии", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation) == DialogResult.No)
                        {
                            poCmd.mbCancel = 1;
                        }
                    }

                }
            }
        }
        public void SetGlobalProjectPermission(IEdmVault7 vault2, EdmVault5 vault1)
        {
            var UsrMgr = (IEdmUserMgr7)vault2;
            var KonstruktorGroup = UsrMgr.GetUserGroup("Конструктор");

            IEdmPos5 UserPos = default(IEdmPos5);
            UserPos = KonstruktorGroup.GetFirstUserPosition();

            while (!UserPos.IsNull)
            {
                var blSetProjectsPermissions = false;

                IEdmUser5 Kons = default(IEdmUser5);
                Kons = KonstruktorGroup.GetNextUser(UserPos);

                //var msg = "Конструктору " + Kons.Name + " будут предоставлены права к папкам" + "\n";
                //var msgOut = "У конструктора " + Kons.Name + " будут отозваны права к папкам" + "\n";

                IEdmFolder5 aFolderProjects = vault2.GetFolderFromPath(@"C:\PDM\Проекты");
                var posProjects = aFolderProjects.GetFirstSubFolderPosition();

                while (!posProjects.IsNull)
                {
                    var blSetProjectPermissions = false;

                    IEdmFolder5 FolderProject = aFolderProjects.GetNextSubFolder(posProjects);

                    IEdmFolder7 FolderTasks = (IEdmFolder7)vault2.GetFolderFromPath(FolderProject.LocalPath);

                    var varEnumProjectPreffix = (IEdmEnumeratorVariable5)FolderProject;
                    object varProjectPreffix = null;
                    varEnumProjectPreffix.GetVar("Project preffix", "", out varProjectPreffix);

                    var posTask = FolderProject.GetFirstSubFolderPosition();
                    var i = 0;//счетчик задач в проекте

                    var ProjectRoomPath = "";
                    if (varProjectPreffix != null)
                    {
                        ProjectRoomPath = FolderProject.LocalPath + "\\" + varProjectPreffix + "_000";
                    }

                    //MessageBox.Show(ProjectRoomPath);


                    while (!posTask.IsNull)
                    {
                        IEdmFolder5 FolderTask = FolderTasks.GetNextSubFolder(posTask);

                        var varEnumKonstruktor = (IEdmEnumeratorVariable5)FolderTask;
                        object varKonstruktor = null;
                        varEnumKonstruktor.GetVar("Konstruktor", "", out varKonstruktor);

                        if (varKonstruktor != null)
                        {
                            if (varKonstruktor.ToString() == Kons.Name)
                            {

                                if (blSetProjectsPermissions == false)
                                {
                                    //msg = msg + aFolderProjects.LocalPath + "\n";
                                    //Предоставление прав к папке Проекты
                                    SetFolderProjectsPermission(vault1, aFolderProjects, Kons.Name);
                                    blSetProjectsPermissions = true;
                                }

                                if (blSetProjectPermissions == false)
                                {
                                    //msg = msg + FolderProject.LocalPath + "\n";
                                    //Предоставление прав к папке проекта
                                    SetFolderProjectPermission(vault1, FolderProject, Kons.Name);
                                    blSetProjectPermissions = true;
                                }

                                //msg = msg + FolderTask.LocalPath + ":" + "\n";
                                //Предоставление прав к папке задачи проекта
                                SetFolderTaskPermission(vault1, FolderTask, Kons.Name);
                                i++;
                            }
                            else
                            {
                                //msgOut = msgOut + FolderTask.LocalPath + "\n";                            
                                UncheckFolderTaskPermission(vault1, FolderTask, Kons.Name);
                            }
                        }
                        else
                        {
                            UncheckFolderTaskPermission(vault1, FolderTask, Kons.Name);
                        }
                    }
                    if (i == 0)//если нет задач в проекте 
                    {
                        UncheckFolderTaskPermission(vault1, FolderProject, Kons.Name);
                    }
                    else
                    {
                        IEdmFolder5 aFolderRoomProject = vault2.GetFolderFromPath(ProjectRoomPath);
                        if (aFolderRoomProject != null)
                        {
                            SetFolderProjectPermission(vault1, aFolderRoomProject, Kons.Name);
                        }
                    }
                }
                //MessageBox.Show(msgOut);
                //MessageBox.Show(msg);
            }

            MessageBox.Show("Раздача прав завершена");
        }
        public void UncheckFolderTaskPermission(EdmVault5 vault1, IEdmFolder5 FolderTask, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = FolderTask.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;

            permission.mlEdmRightFlag = (int)EdmRightFlags.EdmRight_None;

            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);

        }
        public void SetFolderProjectsPermission(EdmVault5 vault1, IEdmFolder5 aFolderProjects, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = aFolderProjects.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;
            permission.mlEdmRightFlag = (int)EdmRightFlags.EdmRight_Read | (int)EdmRightFlags.EdmRight_ShowWorkingVersion;
            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
            //blSetProjectsPermissions = true;
        }
        public void SetFolderProjectPermission(EdmVault5 vault1, IEdmFolder5 aFolderProjects, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = aFolderProjects.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;
            permission.mlEdmRightFlag = (int)EdmRightFlags.EdmRight_Read |
                (int)EdmRightFlags.EdmRight_ShowWorkingVersion |
                (int)EdmRightFlags.EdmRight_BomActivate |
                (int)EdmRightFlags.EdmRight_MaySeeComputedBOM;
            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
        }
        public void SetFolderTaskPermission(EdmVault5 vault1, IEdmFolder5 FolderTask, string User)
        {
            IEdmVault8 vault8;
            vault8 = (IEdmVault8)vault1;
            IEdmUserMgr7 userMgrU = (IEdmUserMgr7)vault8;
            IEdmUser5 cUser;
            cUser = userMgrU.GetUser(User);
            EdmFolderPermission permission = default;

            permission.mlFolderID = FolderTask.ID;
            permission.mlOwnerID = cUser.ID;
            permission.meOwnerType = EdmObjectType.EdmObject_User;

            permission.mlEdmRightFlag = (int)EdmRightFlags.EdmRight_Read |
                (int)EdmRightFlags.EdmRight_ShowWorkingVersion |
            (int)EdmRightFlags.EdmRight_MaySeeComputedBOM |
(int)EdmRightFlags.EdmRight_BomActivate;

            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
        }
        public void OnCmdPostState(ref EdmCmdData[] ppoData, IEdmVault7 vault2, EdmVault5 vault1)
        {
            IEdmFolder5 ppoRetParentFolder;
            IEdmEnumeratorVariable5 enumVar;
            IEdmUserMgr5 userMgr;
            userMgr = (IEdmUserMgr5)vault2;
            IEdmUser5 user;

            object product = null;
            object project = null;
            string FilePath;
            string MailText;
            string htmlBody;
            string FileName;
            string ex;

            user = userMgr.GetLoggedInUser();

            var MailSender = "<br/><br/>" + user.Name;

            foreach (EdmCmdData AffectedFile in ppoData)
            {

                FilePath = AffectedFile.mbsStrData1;
                IEdmFile7 aFile = (IEdmFile17)vault2.GetFileFromPath(FilePath, out ppoRetParentFolder);

                enumVar = aFile.GetEnumeratorVariable();
                enumVar.GetVar("Тип", "@", out product);

                if (product != null && product.ToString().Contains("зделие"))
                {

                    enumVar.GetVar("Project preffix", "@", out var ProjectPreffix);

                    string sProjectPreffix = default;

                    if (ProjectPreffix != null)
                        sProjectPreffix = ProjectPreffix.ToString();

                    var CurrentVersion = aFile.CurrentVersion;

                    ex = FilePath.Substring(FilePath.Length - 6, 6);
                    enumVar.GetVar("Project Name", "@", out project);

                    object vDsigner = null;
                    enumVar.GetVar("Disigner", "@", out vDsigner);

                    object vManager = null;
                    enumVar.GetVar("Manager", "@", out vManager);

                    object vMeasurer = null;
                    enumVar.GetVar("Measurer", "@", out vMeasurer);

                    object vKonstruktor = null;
                    enumVar.GetVar("Konstruktor", "@", out vKonstruktor);

                    object vMajor = null;
                    enumVar.GetVar("Major", "@", out vMajor);

                    object vAssignedFromTasksList = null;
                    enumVar.GetVar("AssignedFromTasksList", "@", out vAssignedFromTasksList);

                    var admin = userMgr.GetUser("admin");
                    var HeadOfProduction = userMgr.GetUser("DirPro");
                    var Head = userMgr.GetUser("Dir");

                    IEdmUser5 Konstruktor = default;
                    IEdmUser5 Major = default;

                    if (vKonstruktor != null)
                    {
                        Konstruktor = userMgr.GetUser(vKonstruktor.ToString());
                    }

                    if (vMajor != null)
                    {
                        Major = userMgr.GetUser(vMajor.ToString());
                    }

                    FileName = aFile.Name.Replace(".SLDASM", "");
                    FileName = FileName.Replace(".sldasm", "");

                    var r = ppoRetParentFolder.Name;
                    var f = ppoRetParentFolder.ParentFolder.Name;
                    var p = ppoRetParentFolder.ParentFolder.ParentFolder.Name;

                    var imagePDF = @"C:\PDM\EFICAD\DAT\Запросы\document-pdf-icon.png";
                    var imageAssemly = @"C:\PDM\EFICAD\DAT\Запросы\PNG_ASSEMBLY_32.png";
                    var imageAssemblyWeb = @"C:\PDM\EFICAD\DAT\Запросы\PNG_ASSEMBLY_3DCC_40.png";
                    var imageAssemblyFolder = @"C:\PDM\EFICAD\DAT\Запросы\PNG_FOLDER_32.png";
                    var imageAssemblyExcelFolder = @"C:\PDM\EFICAD\DAT\Запросы\PNG_TABLE_EXCEL_BOM_40.png";

                    string hyperPDF = "http://89.222.175.224:8080/SOLIDWORKSPDM/PDM/Проекты/" + p.Replace(" ", "%20") + "/" + f.Replace(" ", "%20") + "/03.Чертеж";
                    string hyperModel = "http://89.222.175.224:8080/SOLIDWORKSPDM/PDM/Проекты/" + p.Replace(" ", "%20") + "/" + f.Replace(" ", "%20") + "/02.Модель";

                    var opehHyperLinkPDF = "<br/>" + "<a href =\"" + hyperPDF + "\"> Открыть в браузере папку с чертежем PDF <img src =\"" + imagePDF + "\" width=\"32\" height=\"32\"> </a>";


                    var opehHyperLinkModel = "<br/>" + "<a href =\"" + hyperModel + "\"> Открыть в браузере папку с моделью <img src =\"" + imageAssemblyWeb + "\" width=\"32\" height=\"32\"> </a>";

                    var OpenModel = "<br/>" + "<a href = \"conisio://PDM/open?projectid=" + ppoRetParentFolder.ID + "&documentid=" + aFile.ID + "&objecttype=1\">" + "Открыть модель в Solidworks <img src =\"" + imageAssemly + "\" width=\"32\" height=\"32\"></a><br/>";
                    var OpenFolder = "<br/>" + "<a href = \"conisio://PDM/explore?projectid=" + ppoRetParentFolder.ID + "&documentid=" + aFile.ID + "&objecttype=1\">" + "Открыть папку в проводнике <img src =\"" + imageAssemblyFolder + "\" width=\"32\" height=\"32\"></a>";


                    IEdmFolder5 FolderDrawingContetnt = vault1.GetFolderFromPath(ppoRetParentFolder.ParentFolder.LocalPath + @"\03.Чертеж");
                    Debug.Print(FolderDrawingContetnt.LocalPath);

                    //Enumerate the files in the folder
                    IEdmPos5 FilePos = default;
                    FilePos = FolderDrawingContetnt.GetFirstFilePosition();
                    var hh = FilePos.IsNull;
                    IEdmFile5 file = default;
                    int FileID = default;

                    string OpenFolderExcel = default;

                    if (!FilePos.IsNull)
                    {
                        file = FolderDrawingContetnt.GetNextFile(FilePos);

                        if (file != null)
                        {
                            FileID = file.ID;
                            OpenFolderExcel = "<br/>" + "<a href = \"conisio://PDM/explore?projectid=" + FolderDrawingContetnt.ID + "&documentid=" + FileID + "&objecttype=1\">" + "Открыть папку c файлами Excel в проводнике <img src =\"" + imageAssemblyExcelFolder + "\" width=\"32\" height=\"32\"></a>";
                        }
                    }

                    switch (AffectedFile.mbsStrData2)
                    {
                        case "В разработке":
                            {
                                if (AffectedFile.mlLongData1 == 10)
                                {
                                    htmlBody = "<html><body>" +
                                "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span> Изделие " + " " + FileName + " возвращено на доработку" + " </span></a>" +
                                "</body></html>";

                                    MailText = htmlBody + OpenFolder + OpenModel + opehHyperLinkPDF + opehHyperLinkModel + MailSender;

                                    //admin.SendMsg(sProjectPreffix + ". " + FileName + ". Изменение изделия ", MailText);

                                    if (FileName != "01.99.98.Тест")
                                    {

                                        Major?.SendMsg(sProjectPreffix + ". " + FileName + ". Изменение изделия ", MailText);


                                        if (user.Name != "VedKon1")
                                        {
                                            var GlKon1 = userMgr.GetUser("VedKon1");
                                            GlKon1?.SendMsg(sProjectPreffix + ". " + FileName + ". Изменение изделия ", MailText);
                                        }

                                        Konstruktor.SendMsg(sProjectPreffix + ". " + FileName + ". Изменение изделия ", MailText);

                                        IEdmUser5 designer;
                                        designer = userMgr.GetUser(vDsigner.ToString());

                                        IEdmUser5 manager;
                                        manager = userMgr.GetUser(vManager.ToString());

                                        IEdmUser5 measurer;
                                        measurer = userMgr.GetUser(vMeasurer.ToString());

                                        if (designer != null)
                                            designer.SendMsg(sProjectPreffix + ". " + FileName + ". Изменение изделия ", MailText);


                                        if (manager != null)
                                        {
                                            manager.SendMsg(sProjectPreffix + ". " + FileName + ". Изменение изделия ", MailText);
                                        }

                                        if (measurer != null)
                                        {

                                            measurer.SendMsg(sProjectPreffix + ". " + FileName + ". Изменение изделия ", MailText);
                                        }

                                        if (user.Name != "VedKon1")
                                        {
                                            var GlKon1 = userMgr.GetUser("VedKon1");
                                            GlKon1?.SendMsg(sProjectPreffix + ". " + FileName + ". Изменение изделия ", MailText);
                                        }
                                    }
                                }

                                DeleteFile(FolderDrawingContetnt, vault1);

                            }
                            break;
                        case "Утвержден":
                            {
                                htmlBody = "<html><body>" +
                                "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span> Изделие " + " " + FileName + " " + " утверждено и готово к производству</span></a>" +
                                "</body></html>";

                                MailText = htmlBody + OpenFolder + OpenModel + opehHyperLinkPDF + opehHyperLinkModel + MailSender;

                                //admin.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);

                                if (FileName != "01.99.98.Тест")
                                {

                                    if (Major != null)
                                    {
                                        Major.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);

                                        if (Major.Name != "VedKon1")
                                        {
                                            IEdmUser5 Major_1 = userMgr.GetUser("VedKon1");
                                            Major_1?.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);
                                        }
                                    }

                                    if (user.Name != "VedKon1")
                                    {
                                        var GlKon1 = userMgr.GetUser("VedKon1");
                                        GlKon1?.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);
                                    }

                                    if (!user.Name.Contains("DirPro"))
                                        HeadOfProduction.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);

                                    if (user.Name.Contains("DirPro"))
                                        Head.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);

                                    Konstruktor.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);

                                    IEdmUser5 Snab = userMgr.GetUser("Snab1");
                                    IEdmUser5 Klad = userMgr.GetUser("Klad1");

                                    Snab?.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", htmlBody + OpenFolderExcel + OpenFolder + OpenModel + opehHyperLinkPDF + opehHyperLinkModel + MailSender);
                                    Klad?.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", htmlBody + OpenFolderExcel + OpenFolder + OpenModel + opehHyperLinkPDF + opehHyperLinkModel + MailSender);


                                    if (vDsigner != null)
                                    {
                                        IEdmUser5 designer;
                                        designer = userMgr.GetUser(vDsigner.ToString());
                                        if (designer != null)
                                            designer.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);
                                    }

                                    if (vManager != null)
                                    {
                                        IEdmUser5 manager;
                                        manager = userMgr.GetUser(vManager.ToString());
                                        if (manager != null)
                                            manager.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);
                                    }

                                    if (vMeasurer != null)
                                    {
                                        IEdmUser5 measurer;
                                        measurer = userMgr.GetUser(vMeasurer.ToString());
                                        if (measurer != null)
                                            measurer.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", MailText);
                                    }
                                }
                                else
                                {
                                    //admin.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение изделия ", htmlBody + OpenFolderExcel + OpenFolder + OpenModel + opehHyperLinkPDF + opehHyperLinkModel + MailSender);
                                }

                                MoveFile(FolderDrawingContetnt, vault1);

                            }
                            break;
                    }

                    enumVar.Flush();




                    break;
                }
            }

            GC.Collect();
        }
        private void MoveFile(IEdmFolder5 FolderDrawingContetnt, EdmVault5 vault1)
        {
            try
            {
                string PathFolderRKD = FolderDrawingContetnt.LocalPath.Replace("03.Чертеж", "04.РКД");
                IEdmFolder5 FolderRKD = vault1.GetFolderFromPath(PathFolderRKD);

                if (FolderRKD != null)
                {
                    var searchLockedFiles = (IEdmSearch7)vault1.CreateSearch();
                    searchLockedFiles.SetToken(EdmSearchToken.Edmstok_FindFolders, false);
                    searchLockedFiles.SetToken(EdmSearchToken.Edmstok_FindFiles, true);
                    searchLockedFiles.SetToken(EdmSearchToken.Edmstok_Unlocked, true);

                    searchLockedFiles.StartFolderID = FolderDrawingContetnt.ID;
                    searchLockedFiles.FindUnlockedFiles = true;
                    searchLockedFiles.FindLockedFiles = false;

                    IEdmSearchResult5 resultLockedFiles = searchLockedFiles.GetFirstResult();

                    if(resultLockedFiles != null)
                    {
                        //IEdmFile5 file = vault1.GetFileFromPath(resultLockedFiles.Path, out IEdmFolder5 ppoFolder);

                        //IEdmFile6 fileToMove = (IEdmFile6)file;
                        //fileToMove.Move(0, FolderDrawingContetnt.ID, FolderRKD.ID, 0);
                        //file = vault1.GetFileFromPath(resultLockedFiles.Path, out ppoFolder);

                        IEdmFile5 file = vault1.GetFileFromPath(resultLockedFiles.Path, out var ppoFolder);

                        int ID = FolderRKD.AddFile(0, resultLockedFiles.Path);


                        IEdmFile5 aFile = FolderRKD.GetFile(file.Name);
                        if (aFile != null)
                            aFile.UnlockFile(0, "Скопировано и Зарегистрировано при утверждении", (int)EdmAddFlag.EdmAdd_Simple);


                        while ((resultLockedFiles != null))
                        {
                            resultLockedFiles = searchLockedFiles.GetNextResult();

                            if (resultLockedFiles != null)
                            {
                                file = vault1.GetFileFromPath(resultLockedFiles.Path, out ppoFolder);

                                ID = FolderRKD.AddFile(0, resultLockedFiles.Path);

                                aFile = FolderRKD.GetFile(file.Name);
                                if (aFile != null)
                                    aFile.UnlockFile(0, "Скопировано и Зарегистрировано при утверждении", (int)EdmAddFlag.EdmAdd_Simple);

                            }
                        }
                    }

                }


            }
            catch (COMException ex)
            {
                MessageBox.Show("MoveFile: \n" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("MoveFile: \n" + ex.Message);
            }
        }
        private void DeleteFile(IEdmFolder5 FolderDrawingContetnt, EdmVault5 vault1)
        {
            try
            {

                string PathFolderRKD = FolderDrawingContetnt.LocalPath.Replace("03.Чертеж", "04.РКД");
                IEdmFolder5 FolderRKD = vault1.GetFolderFromPath(PathFolderRKD);

                if (FolderRKD != null)
                {
                    var searchLockedFiles = (IEdmSearch7)vault1.CreateSearch();
                    searchLockedFiles.SetToken(EdmSearchToken.Edmstok_FindFolders, false);
                    searchLockedFiles.SetToken(EdmSearchToken.Edmstok_FindFiles, true);
                    searchLockedFiles.SetToken(EdmSearchToken.Edmstok_Unlocked, true);

                    searchLockedFiles.StartFolderID = FolderRKD.ID;
                    searchLockedFiles.FindUnlockedFiles = true;
                    searchLockedFiles.FindLockedFiles = false;

                    IEdmSearchResult5 resultLockedFiles = searchLockedFiles.GetFirstResult();

                    if(resultLockedFiles != null)
                    {
                        IEdmFile5 file = vault1.GetFileFromPath(resultLockedFiles.Path, out IEdmFolder5 ppoFolder);

                        ppoFolder.DeleteFile(0, file.ID, true);

                        while ((resultLockedFiles != null))
                        {
                            resultLockedFiles = searchLockedFiles.GetNextResult();

                            if (resultLockedFiles != null)
                            {
                                file = vault1.GetFileFromPath(resultLockedFiles.Path, out ppoFolder);

                                ppoFolder.DeleteFile(0, file.ID, true);
                            }
                        }
                    }
                }
            }
            catch (COMException ex)
            {
                MessageBox.Show("DeleteFile: \n" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("DeleteFile: \n" + ex.Message);
            }
        }
        public void OnCmdPreState(ref EdmCmd poCmd, ref EdmCmdData[] ppoData, IEdmVault7 vault2, EdmVault5 vault1)
        {
            var fileDPath = string.Empty;

            try
            {

                foreach (EdmCmdData AffectedFile in ppoData)
                {
                    var FilePath = AffectedFile.mbsStrData1;

                    var aFile = (IEdmFile17)vault2.GetFileFromPath(FilePath, out IEdmFolder5 ppoRetParentFolder);

                    fileDPath = FilePath;

                    var enumVar = aFile.GetEnumeratorVariable();
                    object product = null;

                    enumVar.GetVar("Тип", "@", out product);

                    if (product != null && product.ToString().Contains("зделие"))
                    {
                        var FileName = aFile.Name.Replace(".SLDASM", "");
                        FileName = FileName.Replace(".sldasm", "");

                        enumVar.GetVar("Project preffix", "@", out var ProjectPreffix);

                        string sProjectPreffix = default(string);

                        if (ProjectPreffix != null)
                            sProjectPreffix = ProjectPreffix.ToString();

                        var r = ppoRetParentFolder.Name;
                        var f = ppoRetParentFolder.ParentFolder.Name;
                        var p = ppoRetParentFolder.ParentFolder.ParentFolder.Name;

                        var imagePDF = @"C:\PDM\EFICAD\DAT\Запросы\document-pdf-icon.png";
                        var imageAssemly = @"C:\PDM\EFICAD\DAT\Запросы\PNG_ASSEMBLY_32.png";
                        var imageAssemblyWeb = @"C:\PDM\EFICAD\DAT\Запросы\PNG_ASSEMBLY_3DCC_40.png";
                        var imageAssemblyFolder = @"C:\PDM\EFICAD\DAT\Запросы\PNG_FOLDER_32.png";


                        string OpenModel = "<br/>" + "<a href = \"conisio://PDM/open?projectid=" + ppoRetParentFolder.ID + "&documentid=" + aFile.ID + "&objecttype=1\">" + "Открыть модель в Solidworks <img src =\"" + imageAssemly + "\" width=\"32\" height=\"32\"></a><br/>";
                        string OpenFolder = "<br/>" + "<a href = \"conisio://PDM/explore?projectid=" + ppoRetParentFolder.ID + "&documentid=" + aFile.ID + "&objecttype=1\">" + "Открыть папку в проводнике <img src =\"" + imageAssemblyFolder + "\" width=\"32\" height=\"32\"></a>";

                        string hyperPDF = "http://89.222.175.224:8080/SOLIDWORKSPDM/PDM/Проекты/" + p.Replace(" ", "%20") + "/" + f.Replace(" ", "%20") + "/03.Чертеж";
                        string hyperModel = "http://89.222.175.224:8080/SOLIDWORKSPDM/PDM/Проекты/" + p.Replace(" ", "%20") + "/" + f.Replace(" ", "%20") + "/02.Модель";

                        var opehHyperLinkPDF = "<br/>" + "<a href =\"" + hyperPDF + "\"> Открыть в браузере папку с чертежем PDF <img src =\"" + imagePDF + "\" width=\"32\" height=\"32\"> </a>";
                        var opehHyperLinkModel = "<br/>" + "<a href =\"" + hyperModel + "\"> Открыть в браузере папку с моделью <img src =\"" + imageAssemblyWeb + "\" width=\"32\" height=\"32\"> </a>";

                        switch (AffectedFile.mbsStrData2)
                        {
                            case "Утвержден":
                                {

                                    var UpFoder = ppoRetParentFolder.ParentFolder;
                                    var RoomPath = UpFoder.LocalPath + "\\Замер\\" + FileName + ".ГЧ.SLDPRT";
                                    var roomFile = (IEdmFile17)vault2.GetFileFromPath(RoomPath, out var ppoRetParentFolderRoom);

                                    if (roomFile == null)
                                    {
                                        RoomPath = UpFoder.LocalPath + "\\Замер\\" + FileName + ".ГЧ.SLDASM";
                                        roomFile = (IEdmFile17)vault2.GetFileFromPath(RoomPath, out ppoRetParentFolderRoom);
                                    }

                                    IEdmState5 CurentState = default;

                                    if (roomFile != null)
                                    {
                                        CurentState = roomFile.CurrentState;
                                    }


                                    if (CurentState != null)
                                        if (CurentState.Name != "Фактическое")
                                        {
                                            MessageBox.Show("Файл помещения находится в состоянии - " + CurentState.Name + "! Требуется фактическое состояние файла", "Ошибка перехода");
                                            poCmd.mbCancel = 1;
                                            return;
                                        }


                                    IEdmUserMgr5 userMgr;
                                    userMgr = (IEdmUserMgr5)vault2;
                                    var HeadOfProduction = userMgr.GetUser("DirPro");
                                    var Admin = userMgr.GetUser("Admin");

                                    enumVar.GetVar("Project Name", "@", out var project);

                                    var user = userMgr.GetLoggedInUser();

                                    var MailSender = "<br/><br/>" + user.Name;


                                    var htmlBody = "<html><body>" +
                                        "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span> Изделие " + " " + FileName + " " + " утверждено " + MailSender + ".<br/> </span></a> Для запуска в производство требуется Ваше утверждение изделия. </body></html>";

                                    var MailText = htmlBody + OpenFolder + OpenModel + opehHyperLinkPDF + opehHyperLinkModel + MailSender;


                                    //Admin.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение РКД изделия", MailText);

                                    if (FileName != "01.99.98.Тест")
                                    {
                                        if (user.Name != "VedKon1")
                                        {
                                            var VedKon1 = userMgr.GetUser("VedKon1");
                                            VedKon1?.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение РКД изделия", MailText);
                                        }

                                        HeadOfProduction.SendMsg(project.ToString() + ". " + FileName + ". Утверждение РКД изделия ", MailText);
                                    }



                                }
                                break;
                            case "В разработке_":
                                {
                                    FilePath = AffectedFile.mbsStrData1;
                                    aFile = (IEdmFile17)vault2.GetFileFromPath(FilePath, out ppoRetParentFolder);

                                    enumVar = aFile.GetEnumeratorVariable();

                                    object vKonstruktorTask = null;
                                    enumVar.GetVar("Konstruktor", "@", out vKonstruktorTask);

                                    IEdmUserMgr5 userMgr;
                                    userMgr = (IEdmUserMgr5)vault2;


                                    if (vKonstruktorTask != null)
                                        if (!string.IsNullOrWhiteSpace(vKonstruktorTask.ToString()))
                                        {
                                            var MailSender = "<p></p><p></p>" + userMgr.GetLoggedInUser().Name;

                                            var htmlBody = "<html><body>" +
                                            "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span> С вас снята задача разработки изделия " + " " + FileName + " </span></a>" +
                                            "</body></html>";

                                            var MailText = htmlBody + MailSender;

                                            var Konstruktor = userMgr.GetUser(vKonstruktorTask.ToString());

                                            Konstruktor.SendMsg(sProjectPreffix + ". " + FileName + ". Отмена задачи ", MailText);

                                            //Главная модель - \PDM\Проекты\Проект\Изделие\Модель
                                            IEdmFolder5 FolderModel = ppoRetParentFolder;
                                            UncheckFolderTaskPermission(vault1, FolderModel, vKonstruktorTask.ToString());

                                            //Содержимое модели - \PDM\Проекты\Проект\Изделие\Модель\Изделие
                                            IEdmFolder5 FolderModelContetnt = vault1.GetFolderFromPath(FolderModel.LocalPath + @"\" + FileName);
                                            if (FolderModelContetnt != null)
                                                UncheckFolderTaskPermission(vault1, FolderModelContetnt, vKonstruktorTask.ToString());

                                            //Главная модель - \PDM\Проекты\Проект\Изделие
                                            IEdmFolder5 FolderProduct = FolderModel.ParentFolder;
                                            UncheckFolderTaskPermission(vault1, FolderProduct, vKonstruktorTask.ToString());

                                            //Чертеж - \PDM\Проекты\Проект\Изделие\Чертеж
                                            IEdmFolder5 FolderDrawing = vault1.GetFolderFromPath(FolderProduct.LocalPath + @"\Чертеж");
                                            if (FolderDrawing != null)
                                                UncheckFolderTaskPermission(vault1, FolderDrawing, vKonstruktorTask.ToString());

                                            //Замер - \PDM\Проекты\Проект\Изделие\Замер
                                            IEdmFolder5 Foldermeasure = vault1.GetFolderFromPath(FolderProduct.LocalPath + @"\Замер");
                                            if (Foldermeasure != null)
                                                UncheckFolderTaskPermission(vault1, Foldermeasure, vKonstruktorTask.ToString());

                                            //Смежник - \PDM\Проекты\Проект\Изделие\Смежник
                                            IEdmFolder5 FolderSubcontractor = vault1.GetFolderFromPath(FolderProduct.LocalPath + @"\Смежник");
                                            if (FolderSubcontractor != null)
                                                UncheckFolderTaskPermission(vault1, FolderSubcontractor, vKonstruktorTask.ToString());



                                            if (userMgr.GetLoggedInUser().Name != "VedKon1")
                                            {
                                                htmlBody = "<html><body>" +
                                                "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span> Сотрудник " + userMgr.GetLoggedInUser().Name + " снял задачу " + FileName +
                                                " с конструктора " + Konstruktor + " </span></a>" +
                                                "</body></html>";

                                                MailText = htmlBody + MailSender;

                                                var GlKon1 = userMgr.GetUser("VedKon1");
                                                GlKon1?.SendMsg(sProjectPreffix + ". " + FileName + ". Утверждение РКД изделия", MailText);
                                            }
                                        }
                                }
                                break;
                        }
                        enumVar.Flush();
                    }
                }

                GC.Collect();
            }


            catch (COMException ex)
            {
                MessageBox.Show("OnCmdPreState: \n" + "HRESULT = 0x - " + ex.ErrorCode.ToString("X") + "\n" + ex.Message + "\n" + fileDPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        private void UpdateVariableValue(IEdmFile5 file, string Variable, string Value)
        {
            try
            {
                EdmStrLst5 conf = file.GetConfigurations();
                var EnumFile = (IEdmEnumeratorVariable8)file.GetEnumeratorVariable();
                var aPos = conf.GetHeadPosition();
                string confName;

                while (!aPos.IsNull)
                {
                    confName = conf.GetNext(aPos);
                    EnumFile.SetVar(Variable, confName, Value);
                }

                EnumFile.Flush();
                EnumFile.CloseFile(false);

            }
            catch (COMException ex)
            {
                MessageBox.Show("UpdateVariableValue: \n" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("UpdateVariableValue: \n" + ex.Message);
            }
        }
        public void OnCmdPreCopy(ref EdmCmd poCmd, ref EdmCmdData[] ppoData)
        {
            MessageBox.Show("Копирование файлов запрещено!");

            foreach (EdmCmdData AffectedFile in ppoData)
            {
                var DestinationFilePath = AffectedFile.mbsStrData2;
                MessageBox.Show(DestinationFilePath);


                if (!DestinationFilePath.Contains("C:\\PDM"))
                {
                    MessageBox.Show("Копирование файлов из хранилища запрещено!");
                    poCmd.mbCancel = 1;
                }
            }
        }


    }
}
