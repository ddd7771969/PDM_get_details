using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows;
using EPDM.Interop.epdm;
using Microsoft.VisualBasic;


namespace SenderMail
{
    /// <summary>
    /// Логика взаимодействия для Combo.xaml
    /// </summary>
    public partial class Combo : Window
    {
        IEdmVault7 vault7;
        EdmVault5 vault5;
        IEdmFolder5 FolderModel;
        IEdmState5 CurrentState5;
        IEdmFile7 aFile7;
        object oCurentKonstruktor;
        string FileName = default;

        public Combo(IEdmVault5 vault1, IEdmVault7 vault2, EdmCmdData[] ppoData, object CurentKonstruktor,
             List<string> Kons, IEdmFolder5 ppoRetParentFolder, IEdmState5 CurrentState, IEdmFile7 aFile, string fileName)
        {
            InitializeComponent();
            Konstruktors.ItemsSource = Kons;
            vault7 = vault2;
            vault5 = (EdmVault5)vault1;
            FolderModel = ppoRetParentFolder;
            CurrentState5 = CurrentState;
            aFile7 = aFile;
            oCurentKonstruktor = CurentKonstruktor;
            FileName = fileName;
        }

        private void Konstruktors_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            SetKonstruktor.IsEnabled = true;
        }

        private void GroupUncheckPermission(IEdmFolder5 ppoRetParentFolder)
        {
            string functionReturnValue = null;
            try
            {
                IEdmVault8 vault;
                EdmVault5 vault1;

                vault1 = new EdmVault5();
                vault = (IEdmVault8)vault1;

                vault1.LoginAuto("PDM", 0);

                IEdmUserMgr7 UsrMgr;
                IEdmUserGroup8 UserGroup;
                UsrMgr = (IEdmUserMgr7)vault;

                IEdmUser9 user;

                UserGroup = (IEdmUserGroup8)UsrMgr.GetUserGroup("Конструктор");

                //Get group members
                functionReturnValue = "";
                string Users = "";
                IEdmPos5 UserPos = default(IEdmPos5);
                UserPos = UserGroup.GetFirstUserPosition();

                while (!UserPos.IsNull)
                {
                    user = (IEdmUser9)UserGroup.GetNextUser(UserPos);
                    UncheckFolderTaskPermission(vault1, ppoRetParentFolder, user.Name);

                    //Users = Users + " " + user.Name + "\n";
                }
                functionReturnValue = Users;

            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                MessageBox.Show("HRESULT = 0x" + ex.ErrorCode.ToString("X") + "\n" + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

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

            permission.mlEdmRightFlag =
                (int)EdmRightFlags.EdmRight_Read |
                (int)EdmRightFlags.EdmRight_BomActivate |
                (int)EdmRightFlags.EdmRight_MaySeeComputedBOM |
                (int)EdmRightFlags.EdmRight_ShowWorkingVersion;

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
                (int)EdmRightFlags.EdmRight_Lock |
                (int)EdmRightFlags.EdmRight_BomActivate |
                (int)EdmRightFlags.EdmRight_MaySeeComputedBOM;

            List<EdmFolderPermission> listPermissions = new List<EdmFolderPermission>();
            listPermissions.Add(permission);

            EdmFolderPermission[] ePermissions = listPermissions.ToArray();
            userMgrU.SetFolderPermissions(ePermissions);
        }
        public void SetFolderModeltPermission(EdmVault5 vault1, IEdmFolder5 FolderTask, string User)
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
                (int)EdmRightFlags.EdmRight_IncrementRevision |
                (int)EdmRightFlags.EdmRight_OverwriteLatestVersion |
                (int)EdmRightFlags.EdmRight_Lock |
                (int)EdmRightFlags.EdmRight_BomActivate |
                (int)EdmRightFlags.EdmRight_MaySeeComputedBOM;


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
        private void SetKonstruktor_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string NewKons = Konstruktors.Text;
                this.Visibility = Visibility.Hidden;

                if (!String.IsNullOrEmpty(NewKons))
                {
                    IEdmUserMgr5 userMgr = (IEdmUserMgr5)vault7;
                    IEdmUser5 Konstruktor = userMgr.GetUser(NewKons);

                    if (Konstruktor != null)
                    {
                        //Главная модель - \PDM\Проекты\Проект\Изделие\Модель
                        SetFolderModeltPermission(vault5, FolderModel, NewKons);


                        //Содержимое модели - \PDM\Проекты\Проект\Изделие\Модель\Изделие
                        IEdmFolder5 FolderModelContent = FolderModel.GetSubFolder(FileName);
                        if (FolderModelContent != null)
                        {
                            SetFolderProductContentPermission(vault5, FolderModelContent, NewKons);
                        }

                        //Папка изделия \PDM\Проекты\Проект\Изделие
                        IEdmFolder5 FolderProduct = FolderModel.ParentFolder;
                        if (FolderProduct != null)
                            SetFolderModeltPermission(vault5, FolderProduct, NewKons);

                        //Папка проекта \PDM\Проекты\Проект
                        IEdmFolder5 FolderProject = FolderProduct.ParentFolder;
                        if (FolderProject != null)
                            SetFolderProjectPermission(vault5, FolderProject, NewKons);


                        //Папка замера \PDM\Проекты\Проект\Изделие\Замер                  
                        IEdmFolder5 FolderZamer = FolderProduct.GetSubFolder("Замер");
                        if (FolderZamer != null)
                            SetFolderZamerPermission(vault5, FolderZamer, NewKons);


                        //Папка чертеж \PDM\Проекты\Проект\Изделие\Чертеж                        
                        IEdmFolder5 FolderDrawing = FolderProduct.GetSubFolder("Чертеж");
                        if (FolderDrawing != null)
                            SetFolderDrawingPermission(vault5, FolderDrawing, NewKons);


                        //Папка чертеж \PDM\Проекты\Проект\Изделие\Смежник                        
                        IEdmFolder5 FolderSubcontractor = vault5.GetFolderFromPath(FolderProduct.LocalPath + @"\Смежник");
                        if (FolderSubcontractor != null)
                            SetFolderProjectPermission(vault5, FolderSubcontractor, NewKons);


                        var varEnumFolderTask = (IEdmEnumeratorVariable5)FolderModel.ParentFolder;
                        varEnumFolderTask.SetVar("Konstruktor", "", Konstruktor.Name, true);

                        varEnumFolderTask = (IEdmEnumeratorVariable5)FolderModel;
                        varEnumFolderTask.SetVar("Konstruktor", "", NewKons, true);

                        varEnumFolderTask.Flush();

                        IEdmFile5 file5 = (IEdmFile5)aFile7;

                        file5.LockFile(FolderModel.ID, 0);

                        var EnumFile = (IEdmEnumeratorVariable8)aFile7.GetEnumeratorVariable();
                        var conf = aFile7.GetConfigurations();
                        var aPos = conf.GetHeadPosition();

                        while (!aPos.IsNull)
                        {
                            var confName = conf.GetNext(aPos);
                            EnumFile.SetVar("AssignedFromTasksList", confName, 1);
                            EnumFile.SetVar("Konstruktor", confName, NewKons);
                        }

                        EnumFile.Flush();
                        EnumFile.CloseFile(false);


                        file5.UnlockFile(0, "Изменение свойств задачи из карточки изделия при назначении конструктора", (int)(EdmUnlockFlag.EdmUnlock_IgnoreReferences
                            | EdmUnlockFlag.EdmUnlock_Simple | EdmUnlockFlag.EdmUnlock_IgnoreCorruptFile));

                       
                        
                        Debug.Print(aFile7.GetLocalPath(FolderModel.ID));


                        if (CurrentState5.Name == "В ожидании разработки")
                        {
                            if (!aFile7.IsLocked)
                                aFile7.ChangeState("Назначен конструктору", FolderModel.ID, "Назначен конструктору из карточки изделия", 0);



                            var aFile = (IEdmFile7)FolderModel.GetFile(FileName + ".ПКД.SLDDRW");
                            if (aFile != null)
                                if (aFile.CurrentState.Name == "В ожидании разработки")
                                    if (!aFile.IsLocked)
                                        aFile.ChangeState("Назначен конструктору", FolderModel.ID, "Назначен конструктору из карточки изделия", 0);

                            aFile = (IEdmFile7)FolderModel.GetFile(FileName + ".РКД.SLDDRW");
                            if (aFile != null)
                                if (aFile.CurrentState.Name == "В ожидании разработки")
                                    if (!aFile.IsLocked)
                                        aFile.ChangeState("Назначен конструктору", FolderModel.ID, "Назначен конструктору из карточки изделия", 0);

                        }

                        var user = userMgr.GetLoggedInUser();

                        var MailSender = "<br/><br/>" + user.Name;

                        var enumVar = aFile7.GetEnumeratorVariable();
                        enumVar.GetVar("Project Name", "@", out var project);
                        enumVar.Flush();

                        var htmlBody = "<html><body>" + "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span> Вам назначена новая задача " + " " + FileName + " " + " </span></a>" + "</body></html>";

                        var imageAssemly = @"C:\europeum Add-In\SolidDna.CustomProperties\PNG\PNG_ASSEMBLY_32.png";
                        var imageAssemblyFolder = @"C:\europeum Add-In\SolidDna.CustomProperties\PNG\PNG_FOLDER_32.png";

                        var OpenModel = "<br/>" + "<a href = \"conisio://PDM/open?projectid=" + FolderModel.ID + "&documentid=" + aFile7.ID + "&objecttype=1\">" + "Открыть модель в Solidworks <img src =\"" + imageAssemly + "\" width=\"32\" height=\"32\"></a><br/>";
                        var OpenFolder = "<br/>" + "<a href = \"conisio://PDM/explore?projectid=" + FolderModel.ID + "&documentid=" + aFile7.ID + "&objecttype=1\">" + "Открыть папку в проводнике <img src =\"" + imageAssemblyFolder + "\" width=\"32\" height=\"32\"></a>";


                        var MailText = htmlBody + OpenFolder + OpenModel + MailSender;

                        Konstruktor.SendMsg(project.ToString() + ". " + FileName + ". Новая задача ", MailText);

                        if (oCurentKonstruktor != null)
                            if (oCurentKonstruktor.ToString() != NewKons)

                            {
                                var CurKon = userMgr.GetUser(oCurentKonstruktor.ToString());

                                if (CurKon != null)
                                {
                                    if (FolderModelContent != null)
                                        UncheckFolderTaskPermission(vault5, FolderModelContent, CurKon.Name);


                                    if (FolderProduct != null)
                                        UncheckFolderTaskPermission(vault5, FolderProduct, CurKon.Name);


                                    if (FolderZamer != null)
                                        UncheckFolderTaskPermission(vault5, FolderZamer, CurKon.Name);

                                    if (FolderDrawing != null)
                                        UncheckFolderTaskPermission(vault5, FolderDrawing, CurKon.Name);

                                    if (FolderSubcontractor != null)
                                        UncheckFolderTaskPermission(vault5, FolderSubcontractor, CurKon.Name);

                                    UncheckFolderTaskPermission(vault5, FolderModel.ParentFolder, CurKon.Name);
                                    UncheckFolderTaskPermission(vault5, FolderModel, CurKon.Name);


                                    MailSender = "<p></p><p></p>" + user.Name;

                                    htmlBody = "<html><body>" +
                                   "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span> С вас снята задача разработки изделия " + " " + FileName + " </span></a>" +
                                   "</body></html>";

                                    MailText = htmlBody + MailSender;

                                    CurKon.SendMsg(FileName + ". Отмена задачи ", MailText);
                                }
                            }

                        FolderModel.Refresh();

                        MessageBox.Show("Раздача прав завершена!", "Раздача прав");
                    }
                    else
                    {
                        MessageBox.Show("Конструктор не найден!", "Раздача прав");
                    }

                    if (PpoDataM.CommandButton == "SetPermission")
                        PpoDataM.CommandButton = "";

                }
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                MessageBox.Show("HRESULT = 0x" + ex.ErrorCode.ToString("X") + "\n" + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        private void btnCancel_Click(object sender, RoutedEventArgs e)
        {

            if (aFile7.CurrentState.Name != "В ожидании разработки")
                if (aFile7.CurrentState.Name == "Назначен конструктору")
                    if (vault5.MsgBox(0, "Вернуть изделие в Ожидание разработки?", EdmMBoxType.EdmMbt_OKCancel | EdmMBoxType.EdmMbt_Icon_Question, "Назначение конструктора") == EdmMBoxResult.EdmMbr_OK)
                    {
                        aFile7.ChangeState("В ожидании разработки", FolderModel.ID, "", 0);
                        this.Visibility = Visibility.Hidden;
                    }


            this.Visibility = Visibility.Hidden;

        }
    }
}
