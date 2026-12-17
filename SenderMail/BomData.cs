using EPDM.Interop.epdm;
//using static System.Net.WebRequestMethods;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.Excel;
using netDxf;
using netDxf.Collections;
using netDxf.Entities;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Shapes;


namespace SenderMail
{
    public class BomData : ObservableModel
    {

        private readonly BackgroundWorker _worker;
        private bool _isInProgress;
        string strMSG;

        int LevelCounter_1 = 0;
        int LevelCounter_2 = 0;
        int LevelCounter_3 = 0;
        int LevelCounter_4 = 0;
        int LevelCounter_5 = 0;

        public bool IsInProgress
        {
            get
            {
                return this._isInProgress;
            }
            set
            {
                if (this._isInProgress != value)
                {
                    this._isInProgress = value;
                    this.OnPropertyChanged("IsInProgress");
                }
            }
        }

        private double _currentProgress;
        public double CurrentProgress
        {
            get
            {
                return this._currentProgress;
            }
            set
            {
                if (this._currentProgress != value)
                {
                    this._currentProgress = value;
                    this.OnPropertyChanged("CurrentProgress");
                }
            }
        }

        private string _currentProgressError;
        public string CurrentProgressError
        {
            get
            {
                return this._currentProgressError;
            }
            set
            {
                if (this._currentProgressError != value)
                {
                    this._currentProgressError = value;
                    this.OnPropertyChanged("CurrentProgressError");
                }
            }
        }

        private object _currentProgressFormatted;
        public object CurrentProgressFormatted
        {
            get
            {
                return this._currentProgressFormatted;
            }
            set
            {
                if (this._currentProgressFormatted != value)
                {
                    this._currentProgressFormatted = value;
                    this.OnPropertyChanged("CurrentProgressFormatted");
                }
            }
        }

        private object _currentProgressIsFinish;

        public object CurrentProgressIsFinish
        {
            get
            {
                return this._currentProgressIsFinish;
            }
            set
            {
                if (this._currentProgressIsFinish != value)
                {
                    this._currentProgressIsFinish = value;
                    this.OnPropertyChanged("CurrentProgressIsFinish");
                }
            }
        }

        private System.Collections.ObjectModel.ObservableCollection<BomData> _data;
        public System.Collections.ObjectModel.ObservableCollection<BomData> Data
        {
            get
            {
                return this._data;
            }
            set
            {
                if (this._data != value)
                {
                    this._data = value;
                    this.OnPropertyChanged("Data");
                }
            }
        }
        private void WorkerProgressChanged(object sender, ProgressChangedEventArgs e)
        {

            CurrentProgress = (double)e.ProgressPercentage / 100;
            CurrentProgressFormatted = string.Format(strMSG + "{0}%", e.ProgressPercentage);

        }
        private void WorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            IsInProgress = false;
            CurrentProgressIsFinish = Visibility.Visible;
            CurrentProgressError = e.Result.ToString();
            //this.Data = new ObservableCollection<FileRemainer>((List<FileRemainer>)e.Result);

        }

        public BomData()
        {
            _worker = new BackgroundWorker() { WorkerReportsProgress = true };
            _worker.DoWork += new DoWorkEventHandler(WorkerDoWork);
            _worker.ProgressChanged += new ProgressChangedEventHandler(WorkerProgressChanged);
            _worker.RunWorkerCompleted += new RunWorkerCompletedEventHandler(WorkerCompleted);
            if (!_worker.IsBusy)
            {
                IsInProgress = true;
                CurrentProgressIsFinish = Visibility.Hidden;
                _worker.RunWorkerAsync();
            }
        }

        public static void ConvertDxfToPng(string dxfFilePath, string pngFilePath, int width, int height, bool Rotate, IEdmVault5 vault)
        {
            DxfDocument dxfDocument = default(DxfDocument);

            IEdmFolder5 folder;
            IEdmFile5 file = vault.GetFileFromPath(dxfFilePath, out folder);

            if (file != null)
            {
                var currentVersion = file.CurrentVersion;
                var localVersion = file.GetLocalVersionNo(folder.ID);

                if (currentVersion != localVersion)
                {
                    IEdmEnumeratorVersion5 verEnum = default(IEdmEnumeratorVersion5);
                    verEnum = (IEdmEnumeratorVersion5)file;

                    IEdmVersion5 ver = default(IEdmVersion5);
                    ver = verEnum.GetVersion(currentVersion);

                    ver.GetFileCopy(0, folder.ID);

                }
            }


            if (File.Exists(dxfFilePath))
            {
                dxfDocument = DxfDocument.Load(dxfFilePath);

                if (dxfDocument == null)
                {
                    throw new Exception("Failed to load DXF document.");
                }

            }
            else

                return;

            if (File.Exists(pngFilePath))
                File.Delete(pngFilePath);

            using (Bitmap bitmap = new Bitmap(width, height))
            {
                using (Graphics graphics = Graphics.FromImage(bitmap))
                {
                    // Clear the background
                    graphics.Clear(Color.White);

                    // Here you would have a method to render DXF entities

                    DrawingEntities Ventity = (DrawingEntities)dxfDocument.Entities;

                    foreach (EntityObject entity in Ventity.All)
                    {
                        RenderEntity(graphics, entity);
                    }
                }

                if (Rotate)
                    bitmap.RotateFlip(RotateFlipType.Rotate90FlipNone);


                // Save the bitmap as PNG
                bitmap.Save(pngFilePath, ImageFormat.Png);
            }
        }
        private static void RenderEntity(Graphics graphics, EntityObject entity)
        {
            // Implement rendering for different entity types like Line, Circle, etc.
            if (entity is netDxf.Entities.Line line)
            {
                using (Pen pen = new Pen(Color.Black))
                {
                    graphics.DrawLine(pen, (float)line.StartPoint.X, (float)line.StartPoint.Y, (float)line.EndPoint.X, (float)line.EndPoint.Y);
                }
            }
            else if (entity is Circle circle)
            {
                using (Pen pen = new Pen(Color.Black))
                {
                    graphics.DrawEllipse(pen, (float)(circle.Center.X - circle.Radius), (float)(circle.Center.Y - circle.Radius), (float)(circle.Radius * 2), (float)(circle.Radius * 2));
                }
            }
            else if (entity is Polyline2D polyline)
            {
                using (Pen pen = new Pen(Color.Black, 1))
                {
                    PointF[] points = new PointF[polyline.Vertexes.Count];
                    for (int i = 0; i < polyline.Vertexes.Count; i++)
                    {
                        points[i] = new PointF((float)polyline.Vertexes[i].Position.X, (float)polyline.Vertexes[i].Position.Y);
                    }
                    graphics.DrawLines(pen, points);
                }
            }
        }


        static List<List<string>> OptimizeCutting(int BOARDL, List<int> parts)
        {
            // Сортируем заготовки по убыванию длины
            parts.Sort((a, b) => b.CompareTo(a));

            List<List<string>> result = new List<List<string>>();
            List<int> remainingParts = new List<int>(parts);

            while (remainingParts.Count > 0)
            {
                List<string> currentCut = new List<string>();
                int remainingLength = BOARDL;

                var sucsess = false;

                for (int i = 0; i < remainingParts.Count; i++)
                {
                    if (remainingParts[i] <= remainingLength)
                    {
                        currentCut.Add(remainingParts[i].ToString());
                        remainingLength -= remainingParts[i] + 4;
                        remainingParts.RemoveAt(i);
                        i--;
                        sucsess = true;
                    }
                    if(i>=0)
                        if(remainingParts[i] > BOARDL)
                        {
                            currentCut.Add(remainingParts[i].ToString()  + " - длина детали превышает размер хлыста");
                            remainingParts.RemoveAt(i);
                            i--;
                            result.Add(currentCut);
                        }
                }
                if(sucsess)
                    if (currentCut.Count > 0)
                    {
                        result.Add(currentCut);
                    }
            }

            return result;
        }

        BOM bom = default;
        bomParts Parts = default;
        bomMaterials bomM = default;
        bomCutting Cutting = default;


        private void WorkerDoWork(object sender, DoWorkEventArgs e)
        {
            try
            {

                IEdmVault5 vault1 = PpoDataM.vault1;
                var vault2 = (IEdmVault11)vault1;

                IEdmFile7 aFile = PpoDataM.aFile;

                bom = new BOM() { dNameComponent = aFile.Name };

                bomM = new bomMaterials() { };
                Cutting = new bomCutting() { };
                Parts = new bomParts() { };

                var ParentFile = aFile.Name;

                ParentFile = ParentFile.Substring(0, ParentFile.Length - 7);

                // Get a BOM view with the specified layout
                IEdmBomMgr2 bomMgr = (IEdmBomMgr2)vault2.CreateUtility(EdmUtility.EdmUtil_BomMgr);

                bomMgr.GetBomLayouts2(out EdmBomLayout2[] ppoRetLayouts);

                int i = 0;
                int arrSize = ppoRetLayouts.Length;

                IEdmBomView3 bomView = null;

                var version = aFile.CurrentVersion;


                EdmStrLst5 cfgList = aFile.GetConfigurations();
                IEdmPos5 posCFG = cfgList.GetHeadPosition();

                string configName = cfgList.GetNext(posCFG);

                if (configName == "@")
                    configName = cfgList.GetNext(posCFG);



                bomView = (IEdmBomView3)aFile.GetComputedBOM("Спецификация", version, configName, 0);

                object[] ppoRows = default;


                // Display BOM view row and column information
                IEdmBomCell ppoRow = default;
                bomView.GetRows(out ppoRows);

                arrSize = ppoRows.Length;

                if (arrSize == 0 )
                {
                    configName = cfgList.GetNext(posCFG);
                    bomView = (IEdmBomView3)aFile.GetComputedBOM("Спецификация", version, configName, 0);
                    bomView.GetRows(out ppoRows);
                    arrSize = ppoRows.Length;
                }
                   

                i = 0;

                while (i < arrSize)
                {
                    ppoRow = (IEdmBomCell)ppoRows[i];
                    Console.WriteLine(ppoRow.GetPathName());
                    i++;
                }

                i = 0;

                while (i < arrSize)
                {
                    ppoRow = (IEdmBomCell)ppoRows[i];

                    strMSG = "Чтение параметров компонента из спецификации\n" + ppoRow.GetPathName() + "\n";
                    _worker.ReportProgress(Convert.ToInt32(((decimal)i / (decimal)arrSize) * 100));

                    Debug.Print(ppoRow.GetPathName());

                    if (ppoRow.GetPathName() == @"C:\PDM\Проекты\18-Костянский пер. Тургенев\18.04.14.СтПанель2-3Кухня\Модель\18.04.14.СтПанель2-3Кухня\1814.01\1814.01.019.SLDPRT")
                        Debug.Print("");


                    int level = ppoRow.GetTreeLevel();

                    #region GetVar

                    ppoRow.GetVar(0, EdmBomColumnType.EdmBomCol_RefCount, out object oQty, out _, out _, out _);

                    int qty = Convert.ToInt32(oQty);

                    string FilePath = ppoRow.GetPathName();

                    //DrawBitmapPreview(FilePath, vault1);


                    string Reference = FilePath.Substring(FilePath.LastIndexOf(@"\") + 1);
                    Reference = Reference.Substring(0, Reference.Length - 7);

                    ppoRow.GetVar(48, EdmBomColumnType.EdmBomCol_Variable, out var description, out _, out _, out _);

                    ppoRow.GetVar(51, EdmBomColumnType.EdmBomCol_Variable, out var supplier_Reference, out _, out var cfgName, out _);
                    ppoRow.GetVar(52, EdmBomColumnType.EdmBomCol_Variable, out var sIsFastener, out _, out _, out _);
                    ppoRow.GetVar(53, EdmBomColumnType.EdmBomCol_Variable, out var Supplier, out _, out _, out _);
                    ppoRow.GetVar(54, EdmBomColumnType.EdmBomCol_Variable, out var SWOOD_TYPE, out _, out _, out _);
                    ppoRow.GetVar(55, EdmBomColumnType.EdmBomCol_Variable, out var Hyperlink, out _, out _, out _);
                    ppoRow.GetVar(103, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_PanelLength, out _, out _, out _);
                    ppoRow.GetVar(104, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_PanelWidth, out _, out _, out _);
                    ppoRow.GetVar(198, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_PanelThickness, out _, out _, out _);
                    ppoRow.GetVar(109, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_CoreStockMaterial, out _, out _, out _);
                    ppoRow.GetVar(110, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Ext_Core_Waste, out _, out _, out _);
                    ppoRow.GetVar(111, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Ext_Core_Panel, out _, out _, out _);
                    ppoRow.GetVar(112, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Ext_Core_Profile, out _, out _, out _);

                    ppoRow.GetVar(113, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0StockMaterial, out _, out _, out _);
                    ppoRow.GetVar(114, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1StockMaterial, out _, out _, out _);
                    ppoRow.GetVar(115, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2StockMaterial, out _, out _, out _);
                    ppoRow.GetVar(116, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3StockMaterial, out _, out _, out _);
                    ppoRow.GetVar(117, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4StockMaterial, out _, out _, out _);
                    ppoRow.GetVar(118, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5StockMaterial, out _, out _, out _);
                    ppoRow.GetVar(119, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6StockMaterial, out _, out _, out _);
                    ppoRow.GetVar(120, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7StockMaterial, out _, out _, out _);

                    ppoRow.GetVar(121, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0StockLength, out _, out _, out _);
                    ppoRow.GetVar(122, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1StockLength, out _, out _, out _);
                    ppoRow.GetVar(123, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2StockLength, out _, out _, out _);
                    ppoRow.GetVar(124, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3StockLength, out _, out _, out _);
                    ppoRow.GetVar(125, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4StockLength, out _, out _, out _);
                    ppoRow.GetVar(126, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5StockLength, out _, out _, out _);
                    ppoRow.GetVar(127, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6StockLength, out _, out _, out _);
                    ppoRow.GetVar(128, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7StockLength, out _, out _, out _);

                    ppoRow.GetVar(129, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0StockWidth, out _, out _, out _);
                    ppoRow.GetVar(130, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1StockWidth, out _, out _, out _);
                    ppoRow.GetVar(131, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2StockWidth, out _, out _, out _);
                    ppoRow.GetVar(132, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3StockWidth, out _, out _, out _);
                    ppoRow.GetVar(133, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4StockWidth, out _, out _, out _);
                    ppoRow.GetVar(134, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5StockWidth, out _, out _, out _);
                    ppoRow.GetVar(135, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6StockWidth, out _, out _, out _);
                    ppoRow.GetVar(136, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7StockWidth, out _, out _, out _);

                    ppoRow.GetVar(288, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0StockThickness, out _, out _, out _);
                    ppoRow.GetVar(289, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1StockThickness, out _, out _, out _);
                    ppoRow.GetVar(290, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2StockThickness, out _, out _, out _);
                    ppoRow.GetVar(291, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3StockThickness, out _, out _, out _);
                    ppoRow.GetVar(292, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4StockThickness, out _, out _, out _);
                    ppoRow.GetVar(293, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5StockThickness, out _, out _, out _);
                    ppoRow.GetVar(294, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6StockThickness, out _, out _, out _);
                    ppoRow.GetVar(295, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7StockThickness, out _, out _, out _);

                    ppoRow.GetVar(137, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0Ext_Layers_Waste, out _, out _, out _);
                    ppoRow.GetVar(138, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1Ext_Layers_Waste, out _, out _, out _);
                    ppoRow.GetVar(139, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2Ext_Layers_Waste, out _, out _, out _);
                    ppoRow.GetVar(140, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3Ext_Layers_Waste, out _, out _, out _);
                    ppoRow.GetVar(141, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4Ext_Layers_Waste, out _, out _, out _);
                    ppoRow.GetVar(142, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5Ext_Layers_Waste, out _, out _, out _);
                    ppoRow.GetVar(143, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6Ext_Layers_Waste, out _, out _, out _);
                    ppoRow.GetVar(144, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7Ext_Layers_Waste, out _, out _, out _);

                    ppoRow.GetVar(145, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0Ext_Layers_Panel, out _, out _, out _);
                    ppoRow.GetVar(146, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1Ext_Layers_Panel, out _, out _, out _);
                    ppoRow.GetVar(147, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2Ext_Layers_Panel, out _, out _, out _);
                    ppoRow.GetVar(148, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3Ext_Layers_Panel, out _, out _, out _);
                    ppoRow.GetVar(149, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4Ext_Layers_Panel, out _, out _, out _);
                    ppoRow.GetVar(150, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5Ext_Layers_Panel, out _, out _, out _);
                    ppoRow.GetVar(151, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6Ext_Layers_Panel, out _, out _, out _);
                    ppoRow.GetVar(152, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7Ext_Layers_Panel, out _, out _, out _);

                    ppoRow.GetVar(153, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0Ext_Layers_Profile, out _, out _, out _);
                    ppoRow.GetVar(154, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1Ext_Layers_Profile, out _, out _, out _);
                    ppoRow.GetVar(155, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2Ext_Layers_Profile, out _, out _, out _);
                    ppoRow.GetVar(156, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3Ext_Layers_Profile, out _, out _, out _);
                    ppoRow.GetVar(157, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4Ext_Layers_Profile, out _, out _, out _);
                    ppoRow.GetVar(158, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5Ext_Layers_Profile, out _, out _, out _);
                    ppoRow.GetVar(159, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6Ext_Layers_Profile, out _, out _, out _);
                    ppoRow.GetVar(160, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7Ext_Layers_Profile, out _, out _, out _);

                    ppoRow.GetVar(161, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_CoreStockMaterialReference, out _, out _, out _);
                    ppoRow.GetVar(162, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0StockMaterialReference, out _, out _, out _);
                    ppoRow.GetVar(163, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1StockMaterialReference, out _, out _, out _);
                    ppoRow.GetVar(164, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2StockMaterialReference, out _, out _, out _);
                    ppoRow.GetVar(165, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3StockMaterialReference, out _, out _, out _);
                    ppoRow.GetVar(166, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4StockMaterialReference, out _, out _, out _);
                    ppoRow.GetVar(167, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5StockMaterialReference, out _, out _, out _);
                    ppoRow.GetVar(168, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6StockMaterialReference, out _, out _, out _);
                    ppoRow.GetVar(169, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7StockMaterialReference, out _, out _, out _);


                    ppoRow.GetVar(274, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Ext_Core_Supplier_Reference, out _, out _, out _);
                    ppoRow.GetVar(275, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0Ext_Layers_Supplier_Reference, out _, out _, out _);
                    ppoRow.GetVar(276, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1Ext_Layers_Supplier_Reference, out _, out _, out _);
                    ppoRow.GetVar(277, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2Ext_Layers_Supplier_Reference, out _, out _, out _);
                    ppoRow.GetVar(278, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3Ext_Layers_Supplier_Reference, out _, out _, out _);
                    ppoRow.GetVar(279, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4Ext_Layers_Supplier_Reference, out _, out _, out _);
                    ppoRow.GetVar(280, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5Ext_Layers_Supplier_Reference, out _, out _, out _);
                    ppoRow.GetVar(281, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6Ext_Layers_Supplier_Reference, out _, out _, out _);
                    ppoRow.GetVar(282, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7Ext_Layers_Supplier_Reference, out _, out _, out _);


                    ppoRow.GetVar(170, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Ext_Core_Grain, out _, out _, out _);
                    ppoRow.GetVar(171, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer0Ext_Layers_Grain, out _, out _, out _);
                    ppoRow.GetVar(172, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer1Ext_Layers_Grain, out _, out _, out _);
                    ppoRow.GetVar(173, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer2Ext_Layers_Grain, out _, out _, out _);
                    ppoRow.GetVar(174, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer3Ext_Layers_Grain, out _, out _, out _);
                    ppoRow.GetVar(175, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer4Ext_Layers_Grain, out _, out _, out _);
                    ppoRow.GetVar(176, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer5Ext_Layers_Grain, out _, out _, out _);
                    ppoRow.GetVar(177, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer6Ext_Layers_Grain, out _, out _, out _);
                    ppoRow.GetVar(178, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Layer7Ext_Layers_Grain, out _, out _, out _);

                    ppoRow.GetVar(179, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_PanelLengthWithoutEdge, out _, out _, out _);
                    ppoRow.GetVar(180, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_PanelWidthWithoutEdge, out _, out _, out _);

                    ppoRow.GetVar(296, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_EdgeLeftMaterial, out _, out _, out _);
                    ppoRow.GetVar(297, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_EdgeFrontMaterial, out _, out _, out _);
                    ppoRow.GetVar(298, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_EdgeRightMaterial, out _, out _, out _);
                    ppoRow.GetVar(299, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_EdgeBackMaterial, out _, out _, out _);
                    ppoRow.GetVar(300, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_PanelAngleInFrontView, out _, out _, out _);
                    ppoRow.GetVar(301, EdmBomColumnType.EdmBomCol_Variable, out var SWOODCP_Ext_Core_BOARDL, out _, out _, out _);

                    string Layer0StockMaterial = string.Empty;
                    string Layer1StockMaterial = string.Empty;
                    string Layer2StockMaterial = string.Empty;
                    string Layer3StockMaterial = string.Empty;
                    string Layer4StockMaterial = string.Empty;
                    string Layer5StockMaterial = string.Empty;
                    string Layer6StockMaterial = string.Empty;
                    string Layer7StockMaterial = string.Empty;

                    string PanelAngleInFrontView = string.Empty;

                    double PanelLengthWithoutEdge = 0.00;
                    double Layer0StockLength = 0.00;
                    double Layer1StockLength = 0.00;
                    double Layer2StockLength = 0.00;
                    double Layer3StockLength = 0.00;
                    double Layer4StockLength = 0.00;
                    double Layer5StockLength = 0.00;
                    double Layer6StockLength = 0.00;
                    double Layer7StockLength = 0.00;

                    double PanelWidthWithoutEdge = 0.00;
                    double Layer0StockWidth = 0.00;
                    double Layer1StockWidth = 0.00;
                    double Layer2StockWidth = 0.00;
                    double Layer3StockWidth = 0.00;
                    double Layer4StockWidth = 0.00;
                    double Layer5StockWidth = 0.00;
                    double Layer6StockWidth = 0.00;
                    double Layer7StockWidth = 0.00;

                    double Layer0StockThickness = 0.00;
                    double Layer1StockThickness = 0.00;
                    double Layer2StockThickness = 0.00;
                    double Layer3StockThickness = 0.00;
                    double Layer4StockThickness = 0.00;
                    double Layer5StockThickness = 0.00;
                    double Layer6StockThickness = 0.00;
                    double Layer7StockThickness = 0.00;

                    int Layer0Ext_Layers_Waste = 0;
                    int Layer1Ext_Layers_Waste = 0;
                    int Layer2Ext_Layers_Waste = 0;
                    int Layer3Ext_Layers_Waste = 0;
                    int Layer4Ext_Layers_Waste = 0;
                    int Layer5Ext_Layers_Waste = 0;
                    int Layer6Ext_Layers_Waste = 0;
                    int Layer7Ext_Layers_Waste = 0;

                    string Layer0Ext_Layers_Panel = string.Empty;
                    string Layer1Ext_Layers_Panel = string.Empty;
                    string Layer2Ext_Layers_Panel = string.Empty;
                    string Layer3Ext_Layers_Panel = string.Empty;
                    string Layer4Ext_Layers_Panel = string.Empty;
                    string Layer5Ext_Layers_Panel = string.Empty;
                    string Layer6Ext_Layers_Panel = string.Empty;
                    string Layer7Ext_Layers_Panel = string.Empty;

                    string Layer0Ext_Layers_Profile = string.Empty;
                    string Layer1Ext_Layers_Profile = string.Empty;
                    string Layer2Ext_Layers_Profile = string.Empty;
                    string Layer3Ext_Layers_Profile = string.Empty;
                    string Layer4Ext_Layers_Profile = string.Empty;
                    string Layer5Ext_Layers_Profile = string.Empty;
                    string Layer6Ext_Layers_Profile = string.Empty;
                    string Layer7Ext_Layers_Profile = string.Empty;

                    string Core_Supplier_Reference = string.Empty;
                    string Layer0Ext_Layers_Supplier_Reference = string.Empty;
                    string Layer1Ext_Layers_Supplier_Reference = string.Empty;
                    string Layer2Ext_Layers_Supplier_Reference = string.Empty;
                    string Layer3Ext_Layers_Supplier_Reference = string.Empty;
                    string Layer4Ext_Layers_Supplier_Reference = string.Empty;
                    string Layer5Ext_Layers_Supplier_Reference = string.Empty;
                    string Layer6Ext_Layers_Supplier_Reference = string.Empty;
                    string Layer7Ext_Layers_Supplier_Reference = string.Empty;

                    string CoreStockMaterialReference = string.Empty;
                    string Layer0StockMaterialReference = string.Empty;
                    string Layer1StockMaterialReference = string.Empty;
                    string Layer2StockMaterialReference = string.Empty;
                    string Layer3StockMaterialReference = string.Empty;
                    string Layer4StockMaterialReference = string.Empty;
                    string Layer5StockMaterialReference = string.Empty;
                    string Layer6StockMaterialReference = string.Empty;
                    string Layer7StockMaterialReference = string.Empty;


                    string Ext_Core_Grain = "False";
                    string Layer0Ext_Layers_Grain = "False";
                    string Layer1Ext_Layers_Grain = "False";
                    string Layer2Ext_Layers_Grain = "False";
                    string Layer3Ext_Layers_Grain = "False";
                    string Layer4Ext_Layers_Grain = "False";
                    string Layer5Ext_Layers_Grain = "False";
                    string Layer6Ext_Layers_Grain = "False";
                    string Layer7Ext_Layers_Grain = "False";

                    string SWOODTYPE = string.Empty;
                    int Ext_Core_BOARDL = default;
                    string supplier = string.Empty;
                    string hyperlink = string.Empty;

                    int LayerQty = 0;

                    if (SWOODCP_Ext_Core_BOARDL != null)
                        int.TryParse(SWOODCP_Ext_Core_BOARDL.ToString(), out Ext_Core_BOARDL);

                    if (Supplier != null)
                        supplier = Supplier.ToString();

                    if (Hyperlink != null)
                        hyperlink = Hyperlink.ToString();

                    if (SWOOD_TYPE != null)
                        SWOODTYPE = SWOOD_TYPE.ToString();

                    if (SWOODCP_PanelAngleInFrontView != null)
                        PanelAngleInFrontView = SWOODCP_PanelAngleInFrontView.ToString();

                    if (SWOODCP_CoreStockMaterialReference != null)
                        CoreStockMaterialReference = SWOODCP_CoreStockMaterialReference.ToString();

                    if (SWOODCP_Layer0StockMaterialReference != null)
                        Layer0StockMaterialReference = SWOODCP_Layer0StockMaterialReference.ToString();

                    if (SWOODCP_Layer1StockMaterialReference != null)
                        Layer1StockMaterialReference = SWOODCP_Layer1StockMaterialReference.ToString();

                    if (SWOODCP_Layer2StockMaterialReference != null)
                        Layer2StockMaterialReference = SWOODCP_Layer2StockMaterialReference.ToString();

                    if (SWOODCP_Layer3StockMaterialReference != null)
                        Layer3StockMaterialReference = SWOODCP_Layer3StockMaterialReference.ToString();

                    if (SWOODCP_Layer4StockMaterialReference != null)
                        Layer4StockMaterialReference = SWOODCP_Layer4StockMaterialReference.ToString();

                    if (SWOODCP_Layer5StockMaterialReference != null)
                        Layer5StockMaterialReference = SWOODCP_Layer5StockMaterialReference.ToString();

                    if (SWOODCP_Layer6StockMaterialReference != null)
                        Layer6StockMaterialReference = SWOODCP_Layer6StockMaterialReference.ToString();

                    if (SWOODCP_Layer7StockMaterialReference != null)
                        Layer7StockMaterialReference = SWOODCP_Layer7StockMaterialReference.ToString();


                    if (SWOODCP_Ext_Core_Supplier_Reference != null)
                        Core_Supplier_Reference = SWOODCP_Ext_Core_Supplier_Reference.ToString();

                    if (SWOODCP_Layer0Ext_Layers_Supplier_Reference != null)
                        Layer0Ext_Layers_Supplier_Reference = SWOODCP_Layer0Ext_Layers_Supplier_Reference.ToString();

                    if (SWOODCP_Layer1Ext_Layers_Supplier_Reference != null)
                        Layer1Ext_Layers_Supplier_Reference = SWOODCP_Layer1Ext_Layers_Supplier_Reference.ToString();

                    if (SWOODCP_Layer2Ext_Layers_Supplier_Reference != null)
                        Layer2Ext_Layers_Supplier_Reference = SWOODCP_Layer2Ext_Layers_Supplier_Reference.ToString();

                    if (SWOODCP_Layer3Ext_Layers_Supplier_Reference != null)
                        Layer3Ext_Layers_Supplier_Reference = SWOODCP_Layer3Ext_Layers_Supplier_Reference.ToString();

                    if (SWOODCP_Layer4Ext_Layers_Supplier_Reference != null)
                        Layer4Ext_Layers_Supplier_Reference = SWOODCP_Layer4Ext_Layers_Supplier_Reference.ToString();

                    if (SWOODCP_Layer5Ext_Layers_Supplier_Reference != null)
                        Layer5Ext_Layers_Supplier_Reference = SWOODCP_Layer5Ext_Layers_Supplier_Reference.ToString();

                    if (SWOODCP_Layer6Ext_Layers_Supplier_Reference != null)
                        Layer6Ext_Layers_Supplier_Reference = SWOODCP_Layer6Ext_Layers_Supplier_Reference.ToString();

                    if (SWOODCP_Layer7Ext_Layers_Supplier_Reference != null)
                        Layer7Ext_Layers_Supplier_Reference = SWOODCP_Layer7Ext_Layers_Supplier_Reference.ToString();


                    if (SWOODCP_Ext_Core_Grain != null)
                        Ext_Core_Grain = SWOODCP_Ext_Core_Grain.ToString();

                    if (SWOODCP_Layer0Ext_Layers_Grain != null)
                        Layer0Ext_Layers_Grain = SWOODCP_Layer0Ext_Layers_Grain.ToString();

                    if (SWOODCP_Layer1Ext_Layers_Grain != null)
                        Layer1Ext_Layers_Grain = SWOODCP_Layer1Ext_Layers_Grain.ToString();

                    if (SWOODCP_Layer2Ext_Layers_Grain != null)
                        Layer2Ext_Layers_Grain = SWOODCP_Layer2Ext_Layers_Grain.ToString();

                    if (SWOODCP_Layer3Ext_Layers_Grain != null)
                        Layer3Ext_Layers_Grain = SWOODCP_Layer3Ext_Layers_Grain.ToString();

                    if (SWOODCP_Layer4Ext_Layers_Grain != null)
                        Layer4Ext_Layers_Grain = SWOODCP_Layer4Ext_Layers_Grain.ToString();

                    if (SWOODCP_Layer5Ext_Layers_Grain != null)
                        Layer5Ext_Layers_Grain = SWOODCP_Layer5Ext_Layers_Grain.ToString();

                    if (SWOODCP_Layer6Ext_Layers_Grain != null)
                        Layer6Ext_Layers_Grain = SWOODCP_Layer6Ext_Layers_Grain.ToString();

                    if (SWOODCP_Layer7Ext_Layers_Grain != null)
                        Layer7Ext_Layers_Grain = SWOODCP_Layer7Ext_Layers_Grain.ToString();




                    if (SWOODCP_Layer0StockMaterial != null)
                        Layer0StockMaterial = SWOODCP_Layer0StockMaterial.ToString();

                    if (SWOODCP_Layer1StockMaterial != null)
                        Layer1StockMaterial = SWOODCP_Layer1StockMaterial.ToString();

                    if (SWOODCP_Layer2StockMaterial != null)
                        Layer2StockMaterial = SWOODCP_Layer2StockMaterial.ToString();

                    if (SWOODCP_Layer3StockMaterial != null)
                        Layer3StockMaterial = SWOODCP_Layer3StockMaterial.ToString();

                    if (SWOODCP_Layer4StockMaterial != null)
                        Layer4StockMaterial = SWOODCP_Layer4StockMaterial.ToString();

                    if (SWOODCP_Layer5StockMaterial != null)
                        Layer5StockMaterial = SWOODCP_Layer5StockMaterial.ToString();

                    if (SWOODCP_Layer6StockMaterial != null)
                        Layer6StockMaterial = SWOODCP_Layer6StockMaterial.ToString();

                    if (SWOODCP_Layer7StockMaterial != null)
                        Layer7StockMaterial = SWOODCP_Layer7StockMaterial.ToString();


                    if (Layer0StockMaterial != null)
                        LayerQty = 1;

                    if (Layer1StockMaterial != null)
                        LayerQty = 2;

                    if (Layer2StockMaterial != null)
                        LayerQty = 3;

                    if (Layer3StockMaterial != null)
                        LayerQty = 4;

                    if (Layer4StockMaterial != null)
                        LayerQty = 5;

                    if (Layer5StockMaterial != null)
                        LayerQty = 6;

                    if (Layer6StockMaterial != null)
                        LayerQty = 7;

                    if (Layer7StockMaterial != null)
                        LayerQty = 8;


                    if (SWOODCP_PanelLengthWithoutEdge != null)
                        double.TryParse(SWOODCP_PanelLengthWithoutEdge.ToString().Replace(".", ","), out PanelLengthWithoutEdge);


                    if (SWOODCP_Layer0StockLength != null)
                        double.TryParse(SWOODCP_Layer0StockLength.ToString().Replace(".", ","), out Layer0StockLength);

                    if (SWOODCP_Layer1StockLength != null)
                        double.TryParse(SWOODCP_Layer1StockLength.ToString().Replace(".", ","), out Layer1StockLength);

                    if (SWOODCP_Layer2StockLength != null)
                        double.TryParse(SWOODCP_Layer2StockLength.ToString().Replace(".", ","), out Layer2StockLength);

                    if (SWOODCP_Layer3StockLength != null)
                        double.TryParse(SWOODCP_Layer3StockLength.ToString().Replace(".", ","), out Layer3StockLength);

                    if (SWOODCP_Layer4StockLength != null)
                        double.TryParse(SWOODCP_Layer4StockLength.ToString().Replace(".", ","), out Layer4StockLength);

                    if (SWOODCP_Layer5StockLength != null)
                        double.TryParse(SWOODCP_Layer5StockLength.ToString().Replace(".", ","), out Layer5StockLength);

                    if (SWOODCP_Layer6StockLength != null)
                        double.TryParse(SWOODCP_Layer6StockLength.ToString().Replace(".", ","), out Layer6StockLength);

                    if (SWOODCP_Layer7StockLength != null)
                        double.TryParse(SWOODCP_Layer7StockLength.ToString().Replace(".", ","), out Layer7StockLength);



                    if (SWOODCP_PanelWidthWithoutEdge != null)
                        double.TryParse(SWOODCP_PanelWidthWithoutEdge.ToString().Replace(".", ","), out PanelWidthWithoutEdge);



                    if (SWOODCP_Layer0StockWidth != null)
                        double.TryParse(SWOODCP_Layer0StockWidth.ToString().Replace(".", ","), out Layer0StockWidth);

                    if (SWOODCP_Layer1StockWidth != null)
                        double.TryParse(SWOODCP_Layer1StockWidth.ToString().Replace(".", ","), out Layer1StockWidth);

                    if (SWOODCP_Layer2StockWidth != null)
                        double.TryParse(SWOODCP_Layer2StockWidth.ToString().Replace(".", ","), out Layer2StockWidth);

                    if (SWOODCP_Layer3StockWidth != null)
                        double.TryParse(SWOODCP_Layer3StockWidth.ToString().Replace(".", ","), out Layer3StockWidth);

                    if (SWOODCP_Layer4StockWidth != null)
                        double.TryParse(SWOODCP_Layer4StockWidth.ToString().Replace(".", ","), out Layer4StockWidth);

                    if (SWOODCP_Layer5StockWidth != null)
                        double.TryParse(SWOODCP_Layer5StockWidth.ToString().Replace(".", ","), out Layer5StockWidth);

                    if (SWOODCP_Layer6StockWidth != null)
                        double.TryParse(SWOODCP_Layer6StockWidth.ToString().Replace(".", ","), out Layer6StockWidth);

                    if (SWOODCP_Layer7StockWidth != null)
                        double.TryParse(SWOODCP_Layer7StockWidth.ToString().Replace(".", ","), out Layer7StockWidth);



                    if (SWOODCP_Layer0StockThickness != null)
                        double.TryParse(SWOODCP_Layer0StockThickness.ToString().Replace(".", ","), out Layer0StockThickness);

                    if (SWOODCP_Layer1StockThickness != null)
                        double.TryParse(SWOODCP_Layer1StockThickness.ToString().Replace(".", ","), out Layer1StockThickness);

                    if (SWOODCP_Layer2StockThickness != null)
                        double.TryParse(SWOODCP_Layer2StockThickness.ToString().Replace(".", ","), out Layer2StockThickness);

                    if (SWOODCP_Layer3StockThickness != null)
                        double.TryParse(SWOODCP_Layer3StockThickness.ToString().Replace(".", ","), out Layer3StockThickness);

                    if (SWOODCP_Layer4StockThickness != null)
                        double.TryParse(SWOODCP_Layer4StockThickness.ToString().Replace(".", ","), out Layer4StockThickness);

                    if (SWOODCP_Layer5StockThickness != null)
                        double.TryParse(SWOODCP_Layer5StockThickness.ToString().Replace(".", ","), out Layer5StockThickness);

                    if (SWOODCP_Layer6StockThickness != null)
                        double.TryParse(SWOODCP_Layer6StockThickness.ToString().Replace(".", ","), out Layer6StockThickness);

                    if (SWOODCP_Layer7StockThickness != null)
                        double.TryParse(SWOODCP_Layer7StockThickness.ToString().Replace(".", ","), out Layer7StockThickness);



                    if (SWOODCP_Layer0Ext_Layers_Waste != null)
                        int.TryParse(SWOODCP_Layer0Ext_Layers_Waste.ToString(), out Layer0Ext_Layers_Waste);

                    if (SWOODCP_Layer1Ext_Layers_Waste != null)
                        int.TryParse(SWOODCP_Layer1Ext_Layers_Waste.ToString(), out Layer1Ext_Layers_Waste);

                    if (SWOODCP_Layer2Ext_Layers_Waste != null)
                        int.TryParse(SWOODCP_Layer2Ext_Layers_Waste.ToString(), out Layer2Ext_Layers_Waste);

                    if (SWOODCP_Layer3Ext_Layers_Waste != null)
                        int.TryParse(SWOODCP_Layer3Ext_Layers_Waste.ToString(), out Layer3Ext_Layers_Waste);

                    if (SWOODCP_Layer4Ext_Layers_Waste != null)
                        int.TryParse(SWOODCP_Layer4Ext_Layers_Waste.ToString(), out Layer4Ext_Layers_Waste);

                    if (SWOODCP_Layer5Ext_Layers_Waste != null)
                        int.TryParse(SWOODCP_Layer5Ext_Layers_Waste.ToString(), out Layer5Ext_Layers_Waste);

                    if (SWOODCP_Layer6Ext_Layers_Waste != null)
                        int.TryParse(SWOODCP_Layer6Ext_Layers_Waste.ToString(), out Layer6Ext_Layers_Waste);

                    if (SWOODCP_Layer7Ext_Layers_Waste != null)
                        int.TryParse(SWOODCP_Layer7Ext_Layers_Waste.ToString(), out Layer7Ext_Layers_Waste);


                    if (SWOODCP_Layer0Ext_Layers_Panel != null)
                        Layer0Ext_Layers_Panel = SWOODCP_Layer0Ext_Layers_Panel.ToString();

                    if (SWOODCP_Layer1Ext_Layers_Panel != null)
                        Layer1Ext_Layers_Panel = SWOODCP_Layer1Ext_Layers_Panel.ToString();

                    if (SWOODCP_Layer2Ext_Layers_Panel != null)
                        Layer2Ext_Layers_Panel = SWOODCP_Layer2Ext_Layers_Panel.ToString();

                    if (SWOODCP_Layer3Ext_Layers_Panel != null)
                        Layer3Ext_Layers_Panel = SWOODCP_Layer3Ext_Layers_Panel.ToString();

                    if (SWOODCP_Layer4Ext_Layers_Panel != null)
                        Layer4Ext_Layers_Panel = SWOODCP_Layer4Ext_Layers_Panel.ToString();

                    if (SWOODCP_Layer5Ext_Layers_Panel != null)
                        Layer5Ext_Layers_Panel = SWOODCP_Layer5Ext_Layers_Panel.ToString();

                    if (SWOODCP_Layer6Ext_Layers_Panel != null)
                        Layer6Ext_Layers_Panel = SWOODCP_Layer6Ext_Layers_Panel.ToString();

                    if (SWOODCP_Layer7Ext_Layers_Panel != null)
                        Layer7Ext_Layers_Panel = SWOODCP_Layer7Ext_Layers_Panel.ToString();



                    if (SWOODCP_Layer0Ext_Layers_Profile != null)
                        Layer0Ext_Layers_Profile = SWOODCP_Layer0Ext_Layers_Profile.ToString();

                    if (SWOODCP_Layer1Ext_Layers_Profile != null)
                        Layer1Ext_Layers_Profile = SWOODCP_Layer1Ext_Layers_Profile.ToString();

                    if (SWOODCP_Layer2Ext_Layers_Profile != null)
                        Layer2Ext_Layers_Profile = SWOODCP_Layer2Ext_Layers_Profile.ToString();

                    if (SWOODCP_Layer3Ext_Layers_Profile != null)
                        Layer3Ext_Layers_Profile = SWOODCP_Layer3Ext_Layers_Profile.ToString();

                    if (SWOODCP_Layer4Ext_Layers_Profile != null)
                        Layer4Ext_Layers_Profile = SWOODCP_Layer4Ext_Layers_Profile.ToString();

                    if (SWOODCP_Layer5Ext_Layers_Profile != null)
                        Layer5Ext_Layers_Profile = SWOODCP_Layer5Ext_Layers_Profile.ToString();

                    if (SWOODCP_Layer6Ext_Layers_Profile != null)
                        Layer6Ext_Layers_Profile = SWOODCP_Layer6Ext_Layers_Profile.ToString();

                    if (SWOODCP_Layer7Ext_Layers_Profile != null)
                        Layer7Ext_Layers_Profile = SWOODCP_Layer7Ext_Layers_Profile.ToString();

                    #endregion

                    bool billet = false;

                    if (SWOODCP_Layer0StockMaterial.ToString() != "")
                        billet = true;

                    string MaterialType = string.Empty;
                    string Ext_Core_Panel = string.Empty;
                    string Ext_Core_Profile = string.Empty;
                    string CoreStockMaterial = string.Empty;
                    string IsFastener = string.Empty;

                    double PanelLength = 0.00;
                    double PanelWidth = 0.00;
                    double PanelThickness = 0.00;
                    int Waste = 0;

                    string EdgeLeftMaterial = string.Empty;
                    string EdgeRightMaterial = string.Empty;
                    string EdgeFrontMaterial = string.Empty;
                    string EdgeBackMaterial = string.Empty;

                    double Square = 0.00;

                    if (sIsFastener != null)
                        IsFastener = sIsFastener.ToString();

                    if (SWOODCP_EdgeBackMaterial != null)
                        EdgeBackMaterial = SWOODCP_EdgeBackMaterial.ToString();

                    if (SWOODCP_EdgeFrontMaterial != null)
                        EdgeFrontMaterial = SWOODCP_EdgeFrontMaterial.ToString();

                    if (SWOODCP_EdgeLeftMaterial != null)
                        EdgeLeftMaterial = SWOODCP_EdgeLeftMaterial.ToString();

                    if (SWOODCP_EdgeRightMaterial != null)
                        EdgeRightMaterial = SWOODCP_EdgeRightMaterial.ToString();

                    if (SWOODCP_Ext_Core_Panel != null)
                        Ext_Core_Panel = SWOODCP_Ext_Core_Panel.ToString();

                    if (SWOODCP_Ext_Core_Profile != null)
                        Ext_Core_Profile = SWOODCP_Ext_Core_Profile.ToString();

                    if (Ext_Core_Panel == "True")
                        MaterialType = "Листовой";

                    if (Ext_Core_Profile == "True")
                        MaterialType = "Погонаж";

                    string Description = string.Empty;
                    string SupplierRefference = string.Empty;

                    if (description != null)
                        Description = description.ToString();

                    if (IsFastener == "1" || FilePath.Contains(@"\Hardwares\") || SWOODTYPE.ToLower() == "hardware")
                    {
                        MaterialType = "Фурнитура";

                        if (supplier_Reference != null && supplier_Reference.ToString() != "")
                            SupplierRefference = supplier_Reference.ToString();
                        else
                            SupplierRefference = ppoRow.GetPathName();
                    }



                    if (SWOODCP_PanelLength != null)
                        double.TryParse(SWOODCP_PanelLength.ToString().Replace(".", ","), out PanelLength);

                    if (SWOODCP_PanelWidth != null)
                        double.TryParse(SWOODCP_PanelWidth.ToString().Replace(".", ","), out PanelWidth);

                    if (SWOODCP_PanelThickness != null)
                        double.TryParse(SWOODCP_PanelThickness.ToString().Replace(".", ","), out PanelThickness);

                    if (SWOODCP_Ext_Core_Waste != null)
                        int.TryParse(SWOODCP_Ext_Core_Waste.ToString().Replace(".", ","), out Waste);


                    if (MaterialType == "Листовой")
                    {
                        if (SWOODCP_PanelLength != null && SWOODCP_PanelWidth != null)
                        {
                            Square = (PanelLength * PanelWidth) / 1000000;

                        }
                    }
                    else if (MaterialType == "Погонаж")
                    {
                        if (SWOODCP_PanelLength != null)
                        {
                            Square = (PanelLength) / 1000;
                        }
                    }

                    Square += (Square * Waste) / 100;

                    if (SWOODCP_CoreStockMaterial != null)
                        CoreStockMaterial = SWOODCP_CoreStockMaterial.ToString();
                    else
                        CoreStockMaterial = null;


                    switch (level)
                    {
                        case 1:
                            bom.SubNodes.Add(new BOM()
                            {
                                dSWOODCP_Ext_Core_BOARDL = Ext_Core_BOARDL,
                                fSupplierRefference = SupplierRefference,
                                dSWOODCP_PanelAngleInFrontView = PanelAngleInFrontView,
                                fDescription = Description,
                                dMaterialType = MaterialType,
                                dConfig = cfgName,
                                dBillet = billet,
                                dlevel = level,
                                dNameComponent = ppoRow.GetPathName(),
                                dCoreStockMaterial = CoreStockMaterial,
                                dSquare = Square,
                                dQty = qty,
                                dSWOODCP_PanelLength = PanelLength,
                                dSWOODCP_PanelWidth = PanelWidth,
                                dSWOODCP_PanelThickness = PanelThickness,
                                dSWOODCP_Layer0StockMaterial = Layer0StockMaterial,
                                dSWOODCP_Layer1StockMaterial = Layer1StockMaterial,
                                dSWOODCP_Layer2StockMaterial = Layer2StockMaterial,
                                dSWOODCP_Layer3StockMaterial = Layer3StockMaterial,
                                dSWOODCP_Layer4StockMaterial = Layer4StockMaterial,
                                dSWOODCP_Layer5StockMaterial = Layer5StockMaterial,
                                dSWOODCP_Layer6StockMaterial = Layer6StockMaterial,
                                dSWOODCP_Layer7StockMaterial = Layer7StockMaterial,
                                dSWOODCP_Layer0StockLength = Layer0StockLength,
                                dSWOODCP_Layer1StockLength = Layer1StockLength,
                                dSWOODCP_Layer2StockLength = Layer2StockLength,
                                dSWOODCP_Layer3StockLength = Layer3StockLength,
                                dSWOODCP_Layer4StockLength = Layer4StockLength,
                                dSWOODCP_Layer5StockLength = Layer5StockLength,
                                dSWOODCP_Layer6StockLength = Layer6StockLength,
                                dSWOODCP_Layer7StockLength = Layer7StockLength,
                                dSWOODCP_Layer0StockWidth = Layer0StockWidth,
                                dSWOODCP_Layer1StockWidth = Layer1StockWidth,
                                dSWOODCP_Layer2StockWidth = Layer2StockWidth,
                                dSWOODCP_Layer3StockWidth = Layer3StockWidth,
                                dSWOODCP_Layer4StockWidth = Layer4StockWidth,
                                dSWOODCP_Layer5StockWidth = Layer5StockWidth,
                                dSWOODCP_Layer6StockWidth = Layer6StockWidth,
                                dSWOODCP_Layer7StockWidth = Layer7StockWidth,
                                dSWOODCP_Layer0StockThickness = Layer0StockThickness,
                                dSWOODCP_Layer1StockThickness = Layer1StockThickness,
                                dSWOODCP_Layer2StockThickness = Layer2StockThickness,
                                dSWOODCP_Layer3StockThickness = Layer3StockThickness,
                                dSWOODCP_Layer4StockThickness = Layer4StockThickness,
                                dSWOODCP_Layer5StockThickness = Layer5StockThickness,
                                dSWOODCP_Layer6StockThickness = Layer6StockThickness,
                                dSWOODCP_Layer7StockThickness = Layer7StockThickness,
                                dSWOODCP_Layer0Ext_Layers_Waste = Layer0Ext_Layers_Waste,
                                dSWOODCP_Layer1Ext_Layers_Waste = Layer1Ext_Layers_Waste,
                                dSWOODCP_Layer2Ext_Layers_Waste = Layer2Ext_Layers_Waste,
                                dSWOODCP_Layer3Ext_Layers_Waste = Layer3Ext_Layers_Waste,
                                dSWOODCP_Layer4Ext_Layers_Waste = Layer4Ext_Layers_Waste,
                                dSWOODCP_Layer5Ext_Layers_Waste = Layer5Ext_Layers_Waste,
                                dSWOODCP_Layer6Ext_Layers_Waste = Layer6Ext_Layers_Waste,
                                dSWOODCP_Layer7Ext_Layers_Waste = Layer7Ext_Layers_Waste,
                                dSWOODCP_Layer0Ext_Layers_Panel = Layer0Ext_Layers_Panel,
                                dSWOODCP_Layer1Ext_Layers_Panel = Layer1Ext_Layers_Panel,
                                dSWOODCP_Layer2Ext_Layers_Panel = Layer2Ext_Layers_Panel,
                                dSWOODCP_Layer3Ext_Layers_Panel = Layer3Ext_Layers_Panel,
                                dSWOODCP_Layer4Ext_Layers_Panel = Layer4Ext_Layers_Panel,
                                dSWOODCP_Layer5Ext_Layers_Panel = Layer5Ext_Layers_Panel,
                                dSWOODCP_Layer6Ext_Layers_Panel = Layer6Ext_Layers_Panel,
                                dSWOODCP_Layer7Ext_Layers_Panel = Layer7Ext_Layers_Panel,
                                dSWOODCP_Layer0Ext_Layers_Profile = Layer0Ext_Layers_Profile,
                                dSWOODCP_Layer1Ext_Layers_Profile = Layer1Ext_Layers_Profile,
                                dSWOODCP_Layer2Ext_Layers_Profile = Layer2Ext_Layers_Profile,
                                dSWOODCP_Layer3Ext_Layers_Profile = Layer3Ext_Layers_Profile,
                                dSWOODCP_Layer4Ext_Layers_Profile = Layer4Ext_Layers_Profile,
                                dSWOODCP_Layer5Ext_Layers_Profile = Layer5Ext_Layers_Profile,
                                dSWOODCP_Layer6Ext_Layers_Profile = Layer6Ext_Layers_Profile,
                                dSWOODCP_Layer7Ext_Layers_Profile = Layer7Ext_Layers_Profile,
                                dLayerQty = LayerQty,
                                SWOOD_TYPE = SWOODTYPE,
                                Supplier = supplier,
                                Hyperlink = hyperlink,
                                dSWOODCP_CoreStockMaterialReference = CoreStockMaterialReference,
                                dSWOODCP_Layer0StockMaterialReference = Layer0StockMaterialReference,
                                dSWOODCP_Layer1StockMaterialReference = Layer1StockMaterialReference,
                                dSWOODCP_Layer2StockMaterialReference = Layer2StockMaterialReference,
                                dSWOODCP_Layer3StockMaterialReference = Layer3StockMaterialReference,
                                dSWOODCP_Layer4StockMaterialReference = Layer4StockMaterialReference,
                                dSWOODCP_Layer5StockMaterialReference = Layer5StockMaterialReference,
                                dSWOODCP_Layer6StockMaterialReference = Layer6StockMaterialReference,
                                dSWOODCP_Layer7StockMaterialReference = Layer7StockMaterialReference,
                                dSWOODCP_Ext_Core_Supplier_Reference = Core_Supplier_Reference,
                                dSWOODCP_Layer0Ext_Layers_Supplier_Reference = Layer0Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer1Ext_Layers_Supplier_Reference = Layer1Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer2Ext_Layers_Supplier_Reference = Layer2Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer3Ext_Layers_Supplier_Reference = Layer3Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer4Ext_Layers_Supplier_Reference = Layer4Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer5Ext_Layers_Supplier_Reference = Layer5Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer6Ext_Layers_Supplier_Reference = Layer6Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer7Ext_Layers_Supplier_Reference = Layer7Ext_Layers_Supplier_Reference,
                                dSWOODCP_Ext_Core_Grain = Ext_Core_Grain,
                                dSWOODCP_Layer0Ext_Layers_Grain = Layer0Ext_Layers_Grain,
                                dSWOODCP_Layer1Ext_Layers_Grain = Layer1Ext_Layers_Grain,
                                dSWOODCP_Layer2Ext_Layers_Grain = Layer2Ext_Layers_Grain,
                                dSWOODCP_Layer3Ext_Layers_Grain = Layer3Ext_Layers_Grain,
                                dSWOODCP_Layer4Ext_Layers_Grain = Layer4Ext_Layers_Grain,
                                dSWOODCP_Layer5Ext_Layers_Grain = Layer5Ext_Layers_Grain,
                                dSWOODCP_Layer6Ext_Layers_Grain = Layer6Ext_Layers_Grain,
                                dSWOODCP_Layer7Ext_Layers_Grain = Layer7Ext_Layers_Grain,
                                fRefference = Reference,
                                cSWOODCP_PanelLengthWithoutEdge = PanelLengthWithoutEdge,
                                cSWOODCP_PanelWidthWithoutEdge = PanelWidthWithoutEdge,
                                dSWOODCP_EdgeBackMaterial = EdgeBackMaterial,
                                dSWOODCP_EdgeFrontMaterial = EdgeFrontMaterial,
                                dSWOODCP_EdgeLeftMaterial = EdgeLeftMaterial,
                                dSWOODCP_EdgeRightMaterial = EdgeRightMaterial

                            });
                            break;
                        case 2:
                            LevelCounter_1 = bom.SubNodes.Count - 1;
                            bom.SubNodes[LevelCounter_1].SubNodes.Add(new BOM()
                            {
                                dSWOODCP_Ext_Core_BOARDL = Ext_Core_BOARDL,
                                fSupplierRefference = SupplierRefference,
                                dSWOODCP_PanelAngleInFrontView = PanelAngleInFrontView,
                                fDescription = Description,
                                dMaterialType = MaterialType,
                                dConfig = cfgName,
                                dBillet = billet,
                                dlevel = level,
                                dNameComponent = ppoRow.GetPathName(),
                                dCoreStockMaterial = CoreStockMaterial,
                                dSquare = Square,
                                dQty = qty,
                                dSWOODCP_PanelLength = PanelLength,
                                dSWOODCP_PanelWidth = PanelWidth,
                                dSWOODCP_PanelThickness = PanelThickness,
                                dSWOODCP_Layer0StockMaterial = Layer0StockMaterial,
                                dSWOODCP_Layer1StockMaterial = Layer1StockMaterial,
                                dSWOODCP_Layer2StockMaterial = Layer2StockMaterial,
                                dSWOODCP_Layer3StockMaterial = Layer3StockMaterial,
                                dSWOODCP_Layer4StockMaterial = Layer4StockMaterial,
                                dSWOODCP_Layer5StockMaterial = Layer5StockMaterial,
                                dSWOODCP_Layer6StockMaterial = Layer6StockMaterial,
                                dSWOODCP_Layer7StockMaterial = Layer7StockMaterial,
                                dSWOODCP_Layer0StockLength = Layer0StockLength,
                                dSWOODCP_Layer1StockLength = Layer1StockLength,
                                dSWOODCP_Layer2StockLength = Layer2StockLength,
                                dSWOODCP_Layer3StockLength = Layer3StockLength,
                                dSWOODCP_Layer4StockLength = Layer4StockLength,
                                dSWOODCP_Layer5StockLength = Layer5StockLength,
                                dSWOODCP_Layer6StockLength = Layer6StockLength,
                                dSWOODCP_Layer7StockLength = Layer7StockLength,
                                dSWOODCP_Layer0StockWidth = Layer0StockWidth,
                                dSWOODCP_Layer1StockWidth = Layer1StockWidth,
                                dSWOODCP_Layer2StockWidth = Layer2StockWidth,
                                dSWOODCP_Layer3StockWidth = Layer3StockWidth,
                                dSWOODCP_Layer4StockWidth = Layer4StockWidth,
                                dSWOODCP_Layer5StockWidth = Layer5StockWidth,
                                dSWOODCP_Layer6StockWidth = Layer6StockWidth,
                                dSWOODCP_Layer7StockWidth = Layer7StockWidth,
                                dSWOODCP_Layer0StockThickness = Layer0StockThickness,
                                dSWOODCP_Layer1StockThickness = Layer1StockThickness,
                                dSWOODCP_Layer2StockThickness = Layer2StockThickness,
                                dSWOODCP_Layer3StockThickness = Layer3StockThickness,
                                dSWOODCP_Layer4StockThickness = Layer4StockThickness,
                                dSWOODCP_Layer5StockThickness = Layer5StockThickness,
                                dSWOODCP_Layer6StockThickness = Layer6StockThickness,
                                dSWOODCP_Layer7StockThickness = Layer7StockThickness,
                                dSWOODCP_Layer0Ext_Layers_Waste = Layer0Ext_Layers_Waste,
                                dSWOODCP_Layer1Ext_Layers_Waste = Layer1Ext_Layers_Waste,
                                dSWOODCP_Layer2Ext_Layers_Waste = Layer2Ext_Layers_Waste,
                                dSWOODCP_Layer3Ext_Layers_Waste = Layer3Ext_Layers_Waste,
                                dSWOODCP_Layer4Ext_Layers_Waste = Layer4Ext_Layers_Waste,
                                dSWOODCP_Layer5Ext_Layers_Waste = Layer5Ext_Layers_Waste,
                                dSWOODCP_Layer6Ext_Layers_Waste = Layer6Ext_Layers_Waste,
                                dSWOODCP_Layer7Ext_Layers_Waste = Layer7Ext_Layers_Waste,
                                dSWOODCP_Layer0Ext_Layers_Panel = Layer0Ext_Layers_Panel,
                                dSWOODCP_Layer1Ext_Layers_Panel = Layer1Ext_Layers_Panel,
                                dSWOODCP_Layer2Ext_Layers_Panel = Layer2Ext_Layers_Panel,
                                dSWOODCP_Layer3Ext_Layers_Panel = Layer3Ext_Layers_Panel,
                                dSWOODCP_Layer4Ext_Layers_Panel = Layer4Ext_Layers_Panel,
                                dSWOODCP_Layer5Ext_Layers_Panel = Layer5Ext_Layers_Panel,
                                dSWOODCP_Layer6Ext_Layers_Panel = Layer6Ext_Layers_Panel,
                                dSWOODCP_Layer7Ext_Layers_Panel = Layer7Ext_Layers_Panel,
                                dSWOODCP_Layer0Ext_Layers_Profile = Layer0Ext_Layers_Profile,
                                dSWOODCP_Layer1Ext_Layers_Profile = Layer1Ext_Layers_Profile,
                                dSWOODCP_Layer2Ext_Layers_Profile = Layer2Ext_Layers_Profile,
                                dSWOODCP_Layer3Ext_Layers_Profile = Layer3Ext_Layers_Profile,
                                dSWOODCP_Layer4Ext_Layers_Profile = Layer4Ext_Layers_Profile,
                                dSWOODCP_Layer5Ext_Layers_Profile = Layer5Ext_Layers_Profile,
                                dSWOODCP_Layer6Ext_Layers_Profile = Layer6Ext_Layers_Profile,
                                dSWOODCP_Layer7Ext_Layers_Profile = Layer7Ext_Layers_Profile,
                                dLayerQty = LayerQty,
                                SWOOD_TYPE = SWOODTYPE,
                                Supplier = supplier,
                                Hyperlink = hyperlink,
                                dSWOODCP_CoreStockMaterialReference = CoreStockMaterialReference,
                                dSWOODCP_Layer0StockMaterialReference = Layer0StockMaterialReference,
                                dSWOODCP_Layer1StockMaterialReference = Layer1StockMaterialReference,
                                dSWOODCP_Layer2StockMaterialReference = Layer2StockMaterialReference,
                                dSWOODCP_Layer3StockMaterialReference = Layer3StockMaterialReference,
                                dSWOODCP_Layer4StockMaterialReference = Layer4StockMaterialReference,
                                dSWOODCP_Layer5StockMaterialReference = Layer5StockMaterialReference,
                                dSWOODCP_Layer6StockMaterialReference = Layer6StockMaterialReference,
                                dSWOODCP_Layer7StockMaterialReference = Layer7StockMaterialReference,
                                dSWOODCP_Ext_Core_Supplier_Reference = Core_Supplier_Reference,
                                dSWOODCP_Layer0Ext_Layers_Supplier_Reference = Layer0Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer1Ext_Layers_Supplier_Reference = Layer1Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer2Ext_Layers_Supplier_Reference = Layer2Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer3Ext_Layers_Supplier_Reference = Layer3Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer4Ext_Layers_Supplier_Reference = Layer4Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer5Ext_Layers_Supplier_Reference = Layer5Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer6Ext_Layers_Supplier_Reference = Layer6Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer7Ext_Layers_Supplier_Reference = Layer7Ext_Layers_Supplier_Reference,
                                dSWOODCP_Ext_Core_Grain = Ext_Core_Grain,
                                dSWOODCP_Layer0Ext_Layers_Grain = Layer0Ext_Layers_Grain,
                                dSWOODCP_Layer1Ext_Layers_Grain = Layer1Ext_Layers_Grain,
                                dSWOODCP_Layer2Ext_Layers_Grain = Layer2Ext_Layers_Grain,
                                dSWOODCP_Layer3Ext_Layers_Grain = Layer3Ext_Layers_Grain,
                                dSWOODCP_Layer4Ext_Layers_Grain = Layer4Ext_Layers_Grain,
                                dSWOODCP_Layer5Ext_Layers_Grain = Layer5Ext_Layers_Grain,
                                dSWOODCP_Layer6Ext_Layers_Grain = Layer6Ext_Layers_Grain,
                                dSWOODCP_Layer7Ext_Layers_Grain = Layer7Ext_Layers_Grain,
                                fRefference = Reference,
                                cSWOODCP_PanelLengthWithoutEdge = PanelLengthWithoutEdge,
                                cSWOODCP_PanelWidthWithoutEdge = PanelWidthWithoutEdge,
                                dSWOODCP_EdgeBackMaterial = EdgeBackMaterial,
                                dSWOODCP_EdgeFrontMaterial = EdgeFrontMaterial,
                                dSWOODCP_EdgeLeftMaterial = EdgeLeftMaterial,
                                dSWOODCP_EdgeRightMaterial = EdgeRightMaterial
                            });
                            break;
                        case 3:
                            LevelCounter_2 = bom.SubNodes[LevelCounter_1].SubNodes.Count - 1;
                            bom.SubNodes[LevelCounter_1].SubNodes[LevelCounter_2].SubNodes.Add(new BOM()
                            {
                                dSWOODCP_Ext_Core_BOARDL = Ext_Core_BOARDL,
                                fSupplierRefference = SupplierRefference,
                                dSWOODCP_PanelAngleInFrontView = PanelAngleInFrontView,
                                fDescription = Description,
                                dMaterialType = MaterialType,
                                dConfig = cfgName,
                                dBillet = billet,
                                dlevel = level,
                                dNameComponent = ppoRow.GetPathName(),
                                dCoreStockMaterial = CoreStockMaterial,
                                dSquare = Square,
                                dQty = qty,
                                dSWOODCP_PanelLength = PanelLength,
                                dSWOODCP_PanelWidth = PanelWidth,
                                dSWOODCP_PanelThickness = PanelThickness,
                                dSWOODCP_Layer0StockMaterial = Layer0StockMaterial,
                                dSWOODCP_Layer1StockMaterial = Layer1StockMaterial,
                                dSWOODCP_Layer2StockMaterial = Layer2StockMaterial,
                                dSWOODCP_Layer3StockMaterial = Layer3StockMaterial,
                                dSWOODCP_Layer4StockMaterial = Layer4StockMaterial,
                                dSWOODCP_Layer5StockMaterial = Layer5StockMaterial,
                                dSWOODCP_Layer6StockMaterial = Layer6StockMaterial,
                                dSWOODCP_Layer7StockMaterial = Layer7StockMaterial,
                                dSWOODCP_Layer0StockLength = Layer0StockLength,
                                dSWOODCP_Layer1StockLength = Layer1StockLength,
                                dSWOODCP_Layer2StockLength = Layer2StockLength,
                                dSWOODCP_Layer3StockLength = Layer3StockLength,
                                dSWOODCP_Layer4StockLength = Layer4StockLength,
                                dSWOODCP_Layer5StockLength = Layer5StockLength,
                                dSWOODCP_Layer6StockLength = Layer6StockLength,
                                dSWOODCP_Layer7StockLength = Layer7StockLength,
                                dSWOODCP_Layer0StockWidth = Layer0StockWidth,
                                dSWOODCP_Layer1StockWidth = Layer1StockWidth,
                                dSWOODCP_Layer2StockWidth = Layer2StockWidth,
                                dSWOODCP_Layer3StockWidth = Layer3StockWidth,
                                dSWOODCP_Layer4StockWidth = Layer4StockWidth,
                                dSWOODCP_Layer5StockWidth = Layer5StockWidth,
                                dSWOODCP_Layer6StockWidth = Layer6StockWidth,
                                dSWOODCP_Layer7StockWidth = Layer7StockWidth,
                                dSWOODCP_Layer0StockThickness = Layer0StockThickness,
                                dSWOODCP_Layer1StockThickness = Layer1StockThickness,
                                dSWOODCP_Layer2StockThickness = Layer2StockThickness,
                                dSWOODCP_Layer3StockThickness = Layer3StockThickness,
                                dSWOODCP_Layer4StockThickness = Layer4StockThickness,
                                dSWOODCP_Layer5StockThickness = Layer5StockThickness,
                                dSWOODCP_Layer6StockThickness = Layer6StockThickness,
                                dSWOODCP_Layer7StockThickness = Layer7StockThickness,
                                dSWOODCP_Layer0Ext_Layers_Waste = Layer0Ext_Layers_Waste,
                                dSWOODCP_Layer1Ext_Layers_Waste = Layer1Ext_Layers_Waste,
                                dSWOODCP_Layer2Ext_Layers_Waste = Layer2Ext_Layers_Waste,
                                dSWOODCP_Layer3Ext_Layers_Waste = Layer3Ext_Layers_Waste,
                                dSWOODCP_Layer4Ext_Layers_Waste = Layer4Ext_Layers_Waste,
                                dSWOODCP_Layer5Ext_Layers_Waste = Layer5Ext_Layers_Waste,
                                dSWOODCP_Layer6Ext_Layers_Waste = Layer6Ext_Layers_Waste,
                                dSWOODCP_Layer7Ext_Layers_Waste = Layer7Ext_Layers_Waste,
                                dSWOODCP_Layer0Ext_Layers_Panel = Layer0Ext_Layers_Panel,
                                dSWOODCP_Layer1Ext_Layers_Panel = Layer1Ext_Layers_Panel,
                                dSWOODCP_Layer2Ext_Layers_Panel = Layer2Ext_Layers_Panel,
                                dSWOODCP_Layer3Ext_Layers_Panel = Layer3Ext_Layers_Panel,
                                dSWOODCP_Layer4Ext_Layers_Panel = Layer4Ext_Layers_Panel,
                                dSWOODCP_Layer5Ext_Layers_Panel = Layer5Ext_Layers_Panel,
                                dSWOODCP_Layer6Ext_Layers_Panel = Layer6Ext_Layers_Panel,
                                dSWOODCP_Layer7Ext_Layers_Panel = Layer7Ext_Layers_Panel,
                                dSWOODCP_Layer0Ext_Layers_Profile = Layer0Ext_Layers_Profile,
                                dSWOODCP_Layer1Ext_Layers_Profile = Layer1Ext_Layers_Profile,
                                dSWOODCP_Layer2Ext_Layers_Profile = Layer2Ext_Layers_Profile,
                                dSWOODCP_Layer3Ext_Layers_Profile = Layer3Ext_Layers_Profile,
                                dSWOODCP_Layer4Ext_Layers_Profile = Layer4Ext_Layers_Profile,
                                dSWOODCP_Layer5Ext_Layers_Profile = Layer5Ext_Layers_Profile,
                                dSWOODCP_Layer6Ext_Layers_Profile = Layer6Ext_Layers_Profile,
                                dSWOODCP_Layer7Ext_Layers_Profile = Layer7Ext_Layers_Profile,
                                dLayerQty = LayerQty,
                                SWOOD_TYPE = SWOODTYPE,
                                Supplier = supplier,
                                Hyperlink = hyperlink,
                                dSWOODCP_CoreStockMaterialReference = CoreStockMaterialReference,
                                dSWOODCP_Layer0StockMaterialReference = Layer0StockMaterialReference,
                                dSWOODCP_Layer1StockMaterialReference = Layer1StockMaterialReference,
                                dSWOODCP_Layer2StockMaterialReference = Layer2StockMaterialReference,
                                dSWOODCP_Layer3StockMaterialReference = Layer3StockMaterialReference,
                                dSWOODCP_Layer4StockMaterialReference = Layer4StockMaterialReference,
                                dSWOODCP_Layer5StockMaterialReference = Layer5StockMaterialReference,
                                dSWOODCP_Layer6StockMaterialReference = Layer6StockMaterialReference,
                                dSWOODCP_Layer7StockMaterialReference = Layer7StockMaterialReference,
                                dSWOODCP_Ext_Core_Supplier_Reference = Core_Supplier_Reference,
                                dSWOODCP_Layer0Ext_Layers_Supplier_Reference = Layer0Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer1Ext_Layers_Supplier_Reference = Layer1Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer2Ext_Layers_Supplier_Reference = Layer2Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer3Ext_Layers_Supplier_Reference = Layer3Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer4Ext_Layers_Supplier_Reference = Layer4Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer5Ext_Layers_Supplier_Reference = Layer5Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer6Ext_Layers_Supplier_Reference = Layer6Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer7Ext_Layers_Supplier_Reference = Layer7Ext_Layers_Supplier_Reference,
                                dSWOODCP_Ext_Core_Grain = Ext_Core_Grain,
                                dSWOODCP_Layer0Ext_Layers_Grain = Layer0Ext_Layers_Grain,
                                dSWOODCP_Layer1Ext_Layers_Grain = Layer1Ext_Layers_Grain,
                                dSWOODCP_Layer2Ext_Layers_Grain = Layer2Ext_Layers_Grain,
                                dSWOODCP_Layer3Ext_Layers_Grain = Layer3Ext_Layers_Grain,
                                dSWOODCP_Layer4Ext_Layers_Grain = Layer4Ext_Layers_Grain,
                                dSWOODCP_Layer5Ext_Layers_Grain = Layer5Ext_Layers_Grain,
                                dSWOODCP_Layer6Ext_Layers_Grain = Layer6Ext_Layers_Grain,
                                dSWOODCP_Layer7Ext_Layers_Grain = Layer7Ext_Layers_Grain,
                                fRefference = Reference,
                                cSWOODCP_PanelLengthWithoutEdge = PanelLengthWithoutEdge,
                                cSWOODCP_PanelWidthWithoutEdge = PanelWidthWithoutEdge,
                                dSWOODCP_EdgeBackMaterial = EdgeBackMaterial,
                                dSWOODCP_EdgeFrontMaterial = EdgeFrontMaterial,
                                dSWOODCP_EdgeLeftMaterial = EdgeLeftMaterial,
                                dSWOODCP_EdgeRightMaterial = EdgeRightMaterial
                            });
                            break;
                        case 4:
                            LevelCounter_3 = bom.SubNodes[LevelCounter_1].SubNodes[LevelCounter_2].SubNodes.Count - 1;
                            bom.SubNodes[LevelCounter_1].SubNodes[LevelCounter_2].SubNodes[LevelCounter_3].SubNodes.Add(new BOM()
                            {
                                dSWOODCP_Ext_Core_BOARDL = Ext_Core_BOARDL,
                                fSupplierRefference = SupplierRefference,
                                dSWOODCP_PanelAngleInFrontView = PanelAngleInFrontView,
                                fDescription = Description,
                                dMaterialType = MaterialType,
                                dConfig = cfgName,
                                dBillet = billet,
                                dlevel = level,
                                dNameComponent = ppoRow.GetPathName(),
                                dCoreStockMaterial = CoreStockMaterial,
                                dSquare = Square,
                                dQty = qty,
                                dSWOODCP_PanelLength = PanelLength,
                                dSWOODCP_PanelWidth = PanelWidth,
                                dSWOODCP_PanelThickness = PanelThickness,
                                dSWOODCP_Layer0StockMaterial = Layer0StockMaterial,
                                dSWOODCP_Layer1StockMaterial = Layer1StockMaterial,
                                dSWOODCP_Layer2StockMaterial = Layer2StockMaterial,
                                dSWOODCP_Layer3StockMaterial = Layer3StockMaterial,
                                dSWOODCP_Layer4StockMaterial = Layer4StockMaterial,
                                dSWOODCP_Layer5StockMaterial = Layer5StockMaterial,
                                dSWOODCP_Layer6StockMaterial = Layer6StockMaterial,
                                dSWOODCP_Layer7StockMaterial = Layer7StockMaterial,
                                dSWOODCP_Layer0StockLength = Layer0StockLength,
                                dSWOODCP_Layer1StockLength = Layer1StockLength,
                                dSWOODCP_Layer2StockLength = Layer2StockLength,
                                dSWOODCP_Layer3StockLength = Layer3StockLength,
                                dSWOODCP_Layer4StockLength = Layer4StockLength,
                                dSWOODCP_Layer5StockLength = Layer5StockLength,
                                dSWOODCP_Layer6StockLength = Layer6StockLength,
                                dSWOODCP_Layer7StockLength = Layer7StockLength,
                                dSWOODCP_Layer0StockWidth = Layer0StockWidth,
                                dSWOODCP_Layer1StockWidth = Layer1StockWidth,
                                dSWOODCP_Layer2StockWidth = Layer2StockWidth,
                                dSWOODCP_Layer3StockWidth = Layer3StockWidth,
                                dSWOODCP_Layer4StockWidth = Layer4StockWidth,
                                dSWOODCP_Layer5StockWidth = Layer5StockWidth,
                                dSWOODCP_Layer6StockWidth = Layer6StockWidth,
                                dSWOODCP_Layer7StockWidth = Layer7StockWidth,
                                dSWOODCP_Layer0StockThickness = Layer0StockThickness,
                                dSWOODCP_Layer1StockThickness = Layer1StockThickness,
                                dSWOODCP_Layer2StockThickness = Layer2StockThickness,
                                dSWOODCP_Layer3StockThickness = Layer3StockThickness,
                                dSWOODCP_Layer4StockThickness = Layer4StockThickness,
                                dSWOODCP_Layer5StockThickness = Layer5StockThickness,
                                dSWOODCP_Layer6StockThickness = Layer6StockThickness,
                                dSWOODCP_Layer7StockThickness = Layer7StockThickness,
                                dSWOODCP_Layer0Ext_Layers_Waste = Layer0Ext_Layers_Waste,
                                dSWOODCP_Layer1Ext_Layers_Waste = Layer1Ext_Layers_Waste,
                                dSWOODCP_Layer2Ext_Layers_Waste = Layer2Ext_Layers_Waste,
                                dSWOODCP_Layer3Ext_Layers_Waste = Layer3Ext_Layers_Waste,
                                dSWOODCP_Layer4Ext_Layers_Waste = Layer4Ext_Layers_Waste,
                                dSWOODCP_Layer5Ext_Layers_Waste = Layer5Ext_Layers_Waste,
                                dSWOODCP_Layer6Ext_Layers_Waste = Layer6Ext_Layers_Waste,
                                dSWOODCP_Layer7Ext_Layers_Waste = Layer7Ext_Layers_Waste,
                                dSWOODCP_Layer0Ext_Layers_Panel = Layer0Ext_Layers_Panel,
                                dSWOODCP_Layer1Ext_Layers_Panel = Layer1Ext_Layers_Panel,
                                dSWOODCP_Layer2Ext_Layers_Panel = Layer2Ext_Layers_Panel,
                                dSWOODCP_Layer3Ext_Layers_Panel = Layer3Ext_Layers_Panel,
                                dSWOODCP_Layer4Ext_Layers_Panel = Layer4Ext_Layers_Panel,
                                dSWOODCP_Layer5Ext_Layers_Panel = Layer5Ext_Layers_Panel,
                                dSWOODCP_Layer6Ext_Layers_Panel = Layer6Ext_Layers_Panel,
                                dSWOODCP_Layer7Ext_Layers_Panel = Layer7Ext_Layers_Panel,
                                dSWOODCP_Layer0Ext_Layers_Profile = Layer0Ext_Layers_Profile,
                                dSWOODCP_Layer1Ext_Layers_Profile = Layer1Ext_Layers_Profile,
                                dSWOODCP_Layer2Ext_Layers_Profile = Layer2Ext_Layers_Profile,
                                dSWOODCP_Layer3Ext_Layers_Profile = Layer3Ext_Layers_Profile,
                                dSWOODCP_Layer4Ext_Layers_Profile = Layer4Ext_Layers_Profile,
                                dSWOODCP_Layer5Ext_Layers_Profile = Layer5Ext_Layers_Profile,
                                dSWOODCP_Layer6Ext_Layers_Profile = Layer6Ext_Layers_Profile,
                                dSWOODCP_Layer7Ext_Layers_Profile = Layer7Ext_Layers_Profile,
                                dLayerQty = LayerQty,
                                SWOOD_TYPE = SWOODTYPE,
                                Supplier = supplier,
                                Hyperlink = hyperlink,
                                dSWOODCP_CoreStockMaterialReference = CoreStockMaterialReference,
                                dSWOODCP_Layer0StockMaterialReference = Layer0StockMaterialReference,
                                dSWOODCP_Layer1StockMaterialReference = Layer1StockMaterialReference,
                                dSWOODCP_Layer2StockMaterialReference = Layer2StockMaterialReference,
                                dSWOODCP_Layer3StockMaterialReference = Layer3StockMaterialReference,
                                dSWOODCP_Layer4StockMaterialReference = Layer4StockMaterialReference,
                                dSWOODCP_Layer5StockMaterialReference = Layer5StockMaterialReference,
                                dSWOODCP_Layer6StockMaterialReference = Layer6StockMaterialReference,
                                dSWOODCP_Layer7StockMaterialReference = Layer7StockMaterialReference,
                                dSWOODCP_Ext_Core_Supplier_Reference = Core_Supplier_Reference,
                                dSWOODCP_Layer0Ext_Layers_Supplier_Reference = Layer0Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer1Ext_Layers_Supplier_Reference = Layer1Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer2Ext_Layers_Supplier_Reference = Layer2Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer3Ext_Layers_Supplier_Reference = Layer3Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer4Ext_Layers_Supplier_Reference = Layer4Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer5Ext_Layers_Supplier_Reference = Layer5Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer6Ext_Layers_Supplier_Reference = Layer6Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer7Ext_Layers_Supplier_Reference = Layer7Ext_Layers_Supplier_Reference,
                                dSWOODCP_Ext_Core_Grain = Ext_Core_Grain,
                                dSWOODCP_Layer0Ext_Layers_Grain = Layer0Ext_Layers_Grain,
                                dSWOODCP_Layer1Ext_Layers_Grain = Layer1Ext_Layers_Grain,
                                dSWOODCP_Layer2Ext_Layers_Grain = Layer2Ext_Layers_Grain,
                                dSWOODCP_Layer3Ext_Layers_Grain = Layer3Ext_Layers_Grain,
                                dSWOODCP_Layer4Ext_Layers_Grain = Layer4Ext_Layers_Grain,
                                dSWOODCP_Layer5Ext_Layers_Grain = Layer5Ext_Layers_Grain,
                                dSWOODCP_Layer6Ext_Layers_Grain = Layer6Ext_Layers_Grain,
                                dSWOODCP_Layer7Ext_Layers_Grain = Layer7Ext_Layers_Grain,
                                fRefference = Reference,
                                cSWOODCP_PanelLengthWithoutEdge = PanelLengthWithoutEdge,
                                cSWOODCP_PanelWidthWithoutEdge = PanelWidthWithoutEdge,
                                dSWOODCP_EdgeBackMaterial = EdgeBackMaterial,
                                dSWOODCP_EdgeFrontMaterial = EdgeFrontMaterial,
                                dSWOODCP_EdgeLeftMaterial = EdgeLeftMaterial,
                                dSWOODCP_EdgeRightMaterial = EdgeRightMaterial
                            });
                            break;
                        case 5:
                            LevelCounter_4 = bom.SubNodes[LevelCounter_1].SubNodes[LevelCounter_2].SubNodes[LevelCounter_3].SubNodes.Count - 1;
                            bom.SubNodes[LevelCounter_1].SubNodes[LevelCounter_2].SubNodes[LevelCounter_3].SubNodes[LevelCounter_4].SubNodes.Add(new BOM()
                            {
                                dSWOODCP_Ext_Core_BOARDL = Ext_Core_BOARDL,
                                fSupplierRefference = SupplierRefference,
                                dSWOODCP_PanelAngleInFrontView = PanelAngleInFrontView,
                                fDescription = Description,
                                dMaterialType = MaterialType,
                                dConfig = cfgName,
                                dBillet = billet,
                                dlevel = level,
                                dNameComponent = ppoRow.GetPathName(),
                                dCoreStockMaterial = CoreStockMaterial,
                                dSquare = Square,
                                dQty = qty,
                                dSWOODCP_PanelLength = PanelLength,
                                dSWOODCP_PanelWidth = PanelWidth,
                                dSWOODCP_PanelThickness = PanelThickness,
                                dSWOODCP_Layer0StockMaterial = Layer0StockMaterial,
                                dSWOODCP_Layer1StockMaterial = Layer1StockMaterial,
                                dSWOODCP_Layer2StockMaterial = Layer2StockMaterial,
                                dSWOODCP_Layer3StockMaterial = Layer3StockMaterial,
                                dSWOODCP_Layer4StockMaterial = Layer4StockMaterial,
                                dSWOODCP_Layer5StockMaterial = Layer5StockMaterial,
                                dSWOODCP_Layer6StockMaterial = Layer6StockMaterial,
                                dSWOODCP_Layer7StockMaterial = Layer7StockMaterial,
                                dSWOODCP_Layer0StockLength = Layer0StockLength,
                                dSWOODCP_Layer1StockLength = Layer1StockLength,
                                dSWOODCP_Layer2StockLength = Layer2StockLength,
                                dSWOODCP_Layer3StockLength = Layer3StockLength,
                                dSWOODCP_Layer4StockLength = Layer4StockLength,
                                dSWOODCP_Layer5StockLength = Layer5StockLength,
                                dSWOODCP_Layer6StockLength = Layer6StockLength,
                                dSWOODCP_Layer7StockLength = Layer7StockLength,
                                dSWOODCP_Layer0StockWidth = Layer0StockWidth,
                                dSWOODCP_Layer1StockWidth = Layer1StockWidth,
                                dSWOODCP_Layer2StockWidth = Layer2StockWidth,
                                dSWOODCP_Layer3StockWidth = Layer3StockWidth,
                                dSWOODCP_Layer4StockWidth = Layer4StockWidth,
                                dSWOODCP_Layer5StockWidth = Layer5StockWidth,
                                dSWOODCP_Layer6StockWidth = Layer6StockWidth,
                                dSWOODCP_Layer7StockWidth = Layer7StockWidth,
                                dSWOODCP_Layer0StockThickness = Layer0StockThickness,
                                dSWOODCP_Layer1StockThickness = Layer1StockThickness,
                                dSWOODCP_Layer2StockThickness = Layer2StockThickness,
                                dSWOODCP_Layer3StockThickness = Layer3StockThickness,
                                dSWOODCP_Layer4StockThickness = Layer4StockThickness,
                                dSWOODCP_Layer5StockThickness = Layer5StockThickness,
                                dSWOODCP_Layer6StockThickness = Layer6StockThickness,
                                dSWOODCP_Layer7StockThickness = Layer7StockThickness,
                                dSWOODCP_Layer0Ext_Layers_Waste = Layer0Ext_Layers_Waste,
                                dSWOODCP_Layer1Ext_Layers_Waste = Layer1Ext_Layers_Waste,
                                dSWOODCP_Layer2Ext_Layers_Waste = Layer2Ext_Layers_Waste,
                                dSWOODCP_Layer3Ext_Layers_Waste = Layer3Ext_Layers_Waste,
                                dSWOODCP_Layer4Ext_Layers_Waste = Layer4Ext_Layers_Waste,
                                dSWOODCP_Layer5Ext_Layers_Waste = Layer5Ext_Layers_Waste,
                                dSWOODCP_Layer6Ext_Layers_Waste = Layer6Ext_Layers_Waste,
                                dSWOODCP_Layer7Ext_Layers_Waste = Layer7Ext_Layers_Waste,
                                dSWOODCP_Layer0Ext_Layers_Panel = Layer0Ext_Layers_Panel,
                                dSWOODCP_Layer1Ext_Layers_Panel = Layer1Ext_Layers_Panel,
                                dSWOODCP_Layer2Ext_Layers_Panel = Layer2Ext_Layers_Panel,
                                dSWOODCP_Layer3Ext_Layers_Panel = Layer3Ext_Layers_Panel,
                                dSWOODCP_Layer4Ext_Layers_Panel = Layer4Ext_Layers_Panel,
                                dSWOODCP_Layer5Ext_Layers_Panel = Layer5Ext_Layers_Panel,
                                dSWOODCP_Layer6Ext_Layers_Panel = Layer6Ext_Layers_Panel,
                                dSWOODCP_Layer7Ext_Layers_Panel = Layer7Ext_Layers_Panel,
                                dSWOODCP_Layer0Ext_Layers_Profile = Layer0Ext_Layers_Profile,
                                dSWOODCP_Layer1Ext_Layers_Profile = Layer1Ext_Layers_Profile,
                                dSWOODCP_Layer2Ext_Layers_Profile = Layer2Ext_Layers_Profile,
                                dSWOODCP_Layer3Ext_Layers_Profile = Layer3Ext_Layers_Profile,
                                dSWOODCP_Layer4Ext_Layers_Profile = Layer4Ext_Layers_Profile,
                                dSWOODCP_Layer5Ext_Layers_Profile = Layer5Ext_Layers_Profile,
                                dSWOODCP_Layer6Ext_Layers_Profile = Layer6Ext_Layers_Profile,
                                dSWOODCP_Layer7Ext_Layers_Profile = Layer7Ext_Layers_Profile,
                                dLayerQty = LayerQty,
                                SWOOD_TYPE = SWOODTYPE,
                                Supplier = supplier,
                                Hyperlink = hyperlink,
                                dSWOODCP_CoreStockMaterialReference = CoreStockMaterialReference,
                                dSWOODCP_Layer0StockMaterialReference = Layer0StockMaterialReference,
                                dSWOODCP_Layer1StockMaterialReference = Layer1StockMaterialReference,
                                dSWOODCP_Layer2StockMaterialReference = Layer2StockMaterialReference,
                                dSWOODCP_Layer3StockMaterialReference = Layer3StockMaterialReference,
                                dSWOODCP_Layer4StockMaterialReference = Layer4StockMaterialReference,
                                dSWOODCP_Layer5StockMaterialReference = Layer5StockMaterialReference,
                                dSWOODCP_Layer6StockMaterialReference = Layer6StockMaterialReference,
                                dSWOODCP_Layer7StockMaterialReference = Layer7StockMaterialReference,
                                dSWOODCP_Ext_Core_Supplier_Reference = Core_Supplier_Reference,
                                dSWOODCP_Layer0Ext_Layers_Supplier_Reference = Layer0Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer1Ext_Layers_Supplier_Reference = Layer1Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer2Ext_Layers_Supplier_Reference = Layer2Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer3Ext_Layers_Supplier_Reference = Layer3Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer4Ext_Layers_Supplier_Reference = Layer4Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer5Ext_Layers_Supplier_Reference = Layer5Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer6Ext_Layers_Supplier_Reference = Layer6Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer7Ext_Layers_Supplier_Reference = Layer7Ext_Layers_Supplier_Reference,
                                dSWOODCP_Ext_Core_Grain = Ext_Core_Grain,
                                dSWOODCP_Layer0Ext_Layers_Grain = Layer0Ext_Layers_Grain,
                                dSWOODCP_Layer1Ext_Layers_Grain = Layer1Ext_Layers_Grain,
                                dSWOODCP_Layer2Ext_Layers_Grain = Layer2Ext_Layers_Grain,
                                dSWOODCP_Layer3Ext_Layers_Grain = Layer3Ext_Layers_Grain,
                                dSWOODCP_Layer4Ext_Layers_Grain = Layer4Ext_Layers_Grain,
                                dSWOODCP_Layer5Ext_Layers_Grain = Layer5Ext_Layers_Grain,
                                dSWOODCP_Layer6Ext_Layers_Grain = Layer6Ext_Layers_Grain,
                                dSWOODCP_Layer7Ext_Layers_Grain = Layer7Ext_Layers_Grain,
                                fRefference = Reference,
                                cSWOODCP_PanelLengthWithoutEdge = PanelLengthWithoutEdge,
                                cSWOODCP_PanelWidthWithoutEdge = PanelWidthWithoutEdge,
                                dSWOODCP_EdgeBackMaterial = EdgeBackMaterial,
                                dSWOODCP_EdgeFrontMaterial = EdgeFrontMaterial,
                                dSWOODCP_EdgeLeftMaterial = EdgeLeftMaterial,
                                dSWOODCP_EdgeRightMaterial = EdgeRightMaterial
                            });
                            break;
                        case 6:
                            LevelCounter_5 = bom.SubNodes[LevelCounter_1].SubNodes[LevelCounter_2].SubNodes[LevelCounter_3].SubNodes[LevelCounter_4].SubNodes.Count - 1;
                            bom.SubNodes[LevelCounter_1].SubNodes[LevelCounter_2].SubNodes[LevelCounter_3].SubNodes[LevelCounter_4].SubNodes[LevelCounter_5].SubNodes.Add(new BOM()
                            {
                                dSWOODCP_Ext_Core_BOARDL = Ext_Core_BOARDL,
                                fSupplierRefference = SupplierRefference,
                                dSWOODCP_PanelAngleInFrontView = PanelAngleInFrontView,
                                fDescription = Description,
                                dMaterialType = MaterialType,
                                dConfig = cfgName,
                                dBillet = billet,
                                dlevel = level,
                                dNameComponent = ppoRow.GetPathName(),
                                dCoreStockMaterial = CoreStockMaterial,
                                dSquare = Square,
                                dQty = qty,
                                dSWOODCP_PanelLength = PanelLength,
                                dSWOODCP_PanelWidth = PanelWidth,
                                dSWOODCP_PanelThickness = PanelThickness,
                                dSWOODCP_Layer0StockMaterial = Layer0StockMaterial,
                                dSWOODCP_Layer1StockMaterial = Layer1StockMaterial,
                                dSWOODCP_Layer2StockMaterial = Layer2StockMaterial,
                                dSWOODCP_Layer3StockMaterial = Layer3StockMaterial,
                                dSWOODCP_Layer4StockMaterial = Layer4StockMaterial,
                                dSWOODCP_Layer5StockMaterial = Layer5StockMaterial,
                                dSWOODCP_Layer6StockMaterial = Layer6StockMaterial,
                                dSWOODCP_Layer7StockMaterial = Layer7StockMaterial,
                                dSWOODCP_Layer0StockLength = Layer0StockLength,
                                dSWOODCP_Layer1StockLength = Layer1StockLength,
                                dSWOODCP_Layer2StockLength = Layer2StockLength,
                                dSWOODCP_Layer3StockLength = Layer3StockLength,
                                dSWOODCP_Layer4StockLength = Layer4StockLength,
                                dSWOODCP_Layer5StockLength = Layer5StockLength,
                                dSWOODCP_Layer6StockLength = Layer6StockLength,
                                dSWOODCP_Layer7StockLength = Layer7StockLength,
                                dSWOODCP_Layer0StockWidth = Layer0StockWidth,
                                dSWOODCP_Layer1StockWidth = Layer1StockWidth,
                                dSWOODCP_Layer2StockWidth = Layer2StockWidth,
                                dSWOODCP_Layer3StockWidth = Layer3StockWidth,
                                dSWOODCP_Layer4StockWidth = Layer4StockWidth,
                                dSWOODCP_Layer5StockWidth = Layer5StockWidth,
                                dSWOODCP_Layer6StockWidth = Layer6StockWidth,
                                dSWOODCP_Layer7StockWidth = Layer7StockWidth,
                                dSWOODCP_Layer0StockThickness = Layer0StockThickness,
                                dSWOODCP_Layer1StockThickness = Layer1StockThickness,
                                dSWOODCP_Layer2StockThickness = Layer2StockThickness,
                                dSWOODCP_Layer3StockThickness = Layer3StockThickness,
                                dSWOODCP_Layer4StockThickness = Layer4StockThickness,
                                dSWOODCP_Layer5StockThickness = Layer5StockThickness,
                                dSWOODCP_Layer6StockThickness = Layer6StockThickness,
                                dSWOODCP_Layer7StockThickness = Layer7StockThickness,
                                dSWOODCP_Layer0Ext_Layers_Waste = Layer0Ext_Layers_Waste,
                                dSWOODCP_Layer1Ext_Layers_Waste = Layer1Ext_Layers_Waste,
                                dSWOODCP_Layer2Ext_Layers_Waste = Layer2Ext_Layers_Waste,
                                dSWOODCP_Layer3Ext_Layers_Waste = Layer3Ext_Layers_Waste,
                                dSWOODCP_Layer4Ext_Layers_Waste = Layer4Ext_Layers_Waste,
                                dSWOODCP_Layer5Ext_Layers_Waste = Layer5Ext_Layers_Waste,
                                dSWOODCP_Layer6Ext_Layers_Waste = Layer6Ext_Layers_Waste,
                                dSWOODCP_Layer7Ext_Layers_Waste = Layer7Ext_Layers_Waste,
                                dSWOODCP_Layer0Ext_Layers_Panel = Layer0Ext_Layers_Panel,
                                dSWOODCP_Layer1Ext_Layers_Panel = Layer1Ext_Layers_Panel,
                                dSWOODCP_Layer2Ext_Layers_Panel = Layer2Ext_Layers_Panel,
                                dSWOODCP_Layer3Ext_Layers_Panel = Layer3Ext_Layers_Panel,
                                dSWOODCP_Layer4Ext_Layers_Panel = Layer4Ext_Layers_Panel,
                                dSWOODCP_Layer5Ext_Layers_Panel = Layer5Ext_Layers_Panel,
                                dSWOODCP_Layer6Ext_Layers_Panel = Layer6Ext_Layers_Panel,
                                dSWOODCP_Layer7Ext_Layers_Panel = Layer7Ext_Layers_Panel,
                                dSWOODCP_Layer0Ext_Layers_Profile = Layer0Ext_Layers_Profile,
                                dSWOODCP_Layer1Ext_Layers_Profile = Layer1Ext_Layers_Profile,
                                dSWOODCP_Layer2Ext_Layers_Profile = Layer2Ext_Layers_Profile,
                                dSWOODCP_Layer3Ext_Layers_Profile = Layer3Ext_Layers_Profile,
                                dSWOODCP_Layer4Ext_Layers_Profile = Layer4Ext_Layers_Profile,
                                dSWOODCP_Layer5Ext_Layers_Profile = Layer5Ext_Layers_Profile,
                                dSWOODCP_Layer6Ext_Layers_Profile = Layer6Ext_Layers_Profile,
                                dSWOODCP_Layer7Ext_Layers_Profile = Layer7Ext_Layers_Profile,
                                dLayerQty = LayerQty,
                                SWOOD_TYPE = SWOODTYPE,
                                Supplier = supplier,
                                Hyperlink = hyperlink,
                                dSWOODCP_CoreStockMaterialReference = CoreStockMaterialReference,
                                dSWOODCP_Layer0StockMaterialReference = Layer0StockMaterialReference,
                                dSWOODCP_Layer1StockMaterialReference = Layer1StockMaterialReference,
                                dSWOODCP_Layer2StockMaterialReference = Layer2StockMaterialReference,
                                dSWOODCP_Layer3StockMaterialReference = Layer3StockMaterialReference,
                                dSWOODCP_Layer4StockMaterialReference = Layer4StockMaterialReference,
                                dSWOODCP_Layer5StockMaterialReference = Layer5StockMaterialReference,
                                dSWOODCP_Layer6StockMaterialReference = Layer6StockMaterialReference,
                                dSWOODCP_Layer7StockMaterialReference = Layer7StockMaterialReference,
                                dSWOODCP_Ext_Core_Supplier_Reference = Core_Supplier_Reference,
                                dSWOODCP_Layer0Ext_Layers_Supplier_Reference = Layer0Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer1Ext_Layers_Supplier_Reference = Layer1Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer2Ext_Layers_Supplier_Reference = Layer2Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer3Ext_Layers_Supplier_Reference = Layer3Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer4Ext_Layers_Supplier_Reference = Layer4Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer5Ext_Layers_Supplier_Reference = Layer5Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer6Ext_Layers_Supplier_Reference = Layer6Ext_Layers_Supplier_Reference,
                                dSWOODCP_Layer7Ext_Layers_Supplier_Reference = Layer7Ext_Layers_Supplier_Reference,
                                dSWOODCP_Ext_Core_Grain = Ext_Core_Grain,
                                dSWOODCP_Layer0Ext_Layers_Grain = Layer0Ext_Layers_Grain,
                                dSWOODCP_Layer1Ext_Layers_Grain = Layer1Ext_Layers_Grain,
                                dSWOODCP_Layer2Ext_Layers_Grain = Layer2Ext_Layers_Grain,
                                dSWOODCP_Layer3Ext_Layers_Grain = Layer3Ext_Layers_Grain,
                                dSWOODCP_Layer4Ext_Layers_Grain = Layer4Ext_Layers_Grain,
                                dSWOODCP_Layer5Ext_Layers_Grain = Layer5Ext_Layers_Grain,
                                dSWOODCP_Layer6Ext_Layers_Grain = Layer6Ext_Layers_Grain,
                                dSWOODCP_Layer7Ext_Layers_Grain = Layer7Ext_Layers_Grain,
                                fRefference = Reference,
                                cSWOODCP_PanelLengthWithoutEdge = PanelLengthWithoutEdge,
                                cSWOODCP_PanelWidthWithoutEdge = PanelWidthWithoutEdge,
                                dSWOODCP_EdgeBackMaterial = EdgeBackMaterial,
                                dSWOODCP_EdgeFrontMaterial = EdgeFrontMaterial,
                                dSWOODCP_EdgeLeftMaterial = EdgeLeftMaterial,
                                dSWOODCP_EdgeRightMaterial = EdgeRightMaterial
                            });
                            break;
                    }

                    i++;
                }


                var DataTable = new List<BOM>
                {
                    bom
                };

                e.Result = DataTable;

                MatCalculation(bom.SubNodes, 0, arrSize);

                List<string> Profiles = new List<string>() { };

                int k = 0;
                while (k < bomM.SubNodesMaterials.Count)
                {
                    if (bomM.SubNodesMaterials[k].bMaterialType == "Погонаж")
                        Profiles.Add(bomM.SubNodesMaterials[k].dMaterialName);

                    k++;
                }


                //start excel
                ApplicationClass excapp = new ApplicationClass
                {
                    //if you want to make excel visible           
                    Visible = false
                };

                //create a blank workbook
                var workbook = excapp.Workbooks.Add(XlWBATemplate.xlWBATWorksheet);

                //Not done yet. You have to work on a specific sheet - note the cast
                //You may not have any sheets at all. Then you have to add one with NsExcel.Worksheet.Add()
                var sheet = (Worksheet)workbook.Sheets[1]; //indexing starts from 1
                sheet.Name = "Заявка";

                //do something usefull: you select now an individual cell
                Range range = sheet.get_Range("A1", "D1");
                range.Merge(true);
                range.Value2 = "ЛИСТОВОЙ МАТЕРИАЛ"; //Value2 is not a typo
                range.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;

                range = sheet.get_Range("A2", "A2");
                range.Value2 = "Артикул"; //Value2 is not a typo
                range = sheet.get_Range("B2", "B2");
                range.Value2 = "Наименование"; //Value2 is not a typo
                range = sheet.get_Range("C2", "C2");
                range.Value2 = "Кол-во"; //Value2 is not a typo
                range = sheet.get_Range("D2", "D2");
                range.Value2 = "Ед.изм"; //Value2 is not a typo

                range = sheet.get_Range("A2", "D2");
                range.Font.Bold = true;


                //now the list
                string cellName;
                int counter = 3;

                string TypeOfMaterial = string.Empty;

                List<string> ItemToCSV = new List<string>();

                // Write sample data to CSV file
                using (CsvFileWriter writer = new CsvFileWriter(ParentFile + ".csv"))
                {
                    foreach (var item in bomM.SubNodesMaterials)
                    {
                        if (item.bMaterialType == "Листовой")

                        {
                            string matArt = item.mSupplierRefference;

                            cellName = "A" + counter.ToString();
                            range = sheet.get_Range(cellName, cellName);
                            range.Value2 = matArt;


                            string matName = item.dMaterialName;
                            double Qty = Math.Round(item.bMaterialQty, 2);


                            cellName = "B" + counter.ToString();
                            range = sheet.get_Range(cellName, cellName);
                            range.Value2 = matName;


                            cellName = "C" + counter.ToString();
                            range = sheet.get_Range(cellName, cellName);
                            range.Value2 = Qty.ToString().Replace(",", ".");


                            cellName = "D" + counter.ToString();
                            range = sheet.get_Range(cellName, cellName);
                            range.Value2 = "м.кв.";

                            ItemToCSV.Add(matName + ";" + matArt + ";" + Qty);

                            ++counter;
                        }
                    }
                }

                range = sheet.get_Range("A2", "D" + (counter - 1).ToString());
                range.Borders.Color = System.Drawing.Color.Black.ToArgb();



                ++counter;

                //range = sheet.get_Range("A" + counter.ToString(), "D" + counter.ToString());
                //range.Merge(true);
                //range.Value2 = "ПОГОНАЖ";
                //range.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                //range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;

                //++counter;

                //range = sheet.get_Range("A" + counter.ToString(), "A" + counter.ToString());
                //range.Value2 = "Артикул";
                //range = sheet.get_Range("B" + counter.ToString(), "B" + counter.ToString());
                //range.Value2 = "Наименование";
                //range = sheet.get_Range("C" + counter.ToString(), "C" + counter.ToString());
                //range.Value2 = "Кол-во";
                //range = sheet.get_Range("D" + counter.ToString(), "D" + counter.ToString());
                //range.Value2 = "Ед.изм";

                //range = sheet.get_Range("A" + counter.ToString(), "D" + counter.ToString());
                //range.Font.Bold = true;

                //int CounterMouldings = counter - 1;

                //++counter;

                //using (CsvFileWriter writer = new CsvFileWriter(ParentFile + ".csv"))
                //{

                //    foreach (var item in bomM.SubNodesMaterials)
                //    {
                //        if (item.bMaterialType == "Погонаж")
                //        {
                //            string matName = item.dMaterialName;
                //            double Qty = Math.Round(item.bMaterialQty, 2);


                //            string matArt = item.mSupplierRefference;

                //            cellName = "A" + counter.ToString();
                //            range = sheet.get_Range(cellName, cellName);
                //            range.Value2 = matArt;

                //            cellName = "B" + counter.ToString();
                //            range = sheet.get_Range(cellName, cellName);
                //            range.Value2 = matName;


                //            cellName = "C" + counter.ToString();
                //            range = sheet.get_Range(cellName, cellName);
                //            range.Value2 = Qty.ToString().Replace(",", ".");


                //            cellName = "D" + counter.ToString();
                //            range = sheet.get_Range(cellName, cellName);
                //            range.Value2 = "м.пог.";

                //            ItemToCSV.Add(matName + ";" + matArt + ";" + Qty);

                //            range = sheet.get_Range("A" + counter.ToString(), "D" + counter.ToString());
                //            range.Font.Italic = true;


                //            ++counter;
                //        }
                //    }

                //}

                //range = sheet.get_Range("A" + CounterMouldings.ToString(), "D" + (counter - 1).ToString());
                //range.Borders.Color = System.Drawing.Color.Black.ToArgb();


                //++counter;

                range = sheet.get_Range("A" + counter.ToString(), "F" + counter.ToString());
                range.Merge(true);
                range.Value2 = "ФУРНИТУРА";

                range.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;

                int CounterMount = counter;

                ++counter;

                range = sheet.get_Range("A" + counter.ToString(), "A" + counter.ToString());
                range.Value2 = "Артикул";
                range = sheet.get_Range("B" + counter.ToString(), "B" + counter.ToString());
                range.Value2 = "Наименование";
                range = sheet.get_Range("C" + counter.ToString(), "C" + counter.ToString());
                range.Value2 = "Кол-во";
                range = sheet.get_Range("D" + counter.ToString(), "D" + counter.ToString());
                range.Value2 = "Ед.изм";
                range = sheet.get_Range("E" + counter.ToString(), "E" + counter.ToString());
                range.Value2 = "Производитель";
                range = sheet.get_Range("F" + counter.ToString(), "F" + counter.ToString());
                range.Value2 = "Ссылка";

                range = sheet.get_Range("A" + counter.ToString(), "F" + counter.ToString());
                range.Font.Bold = true;

                ++counter;

                foreach (var item in bomM.SubNodesMaterials)
                {
                    if (item.bMaterialType == "Фурнитура")
                    {
                        string mat = item.dMaterialName;
                        string SupllierRefference = item.mSupplierRefference;
                        string Supllier = item.Supplier;
                        double Qty = Math.Round(item.bMaterialQty, 2);

                        cellName = "A" + counter.ToString();
                        range = sheet.get_Range(cellName, cellName);
                        range.NumberFormat = "@";
                        range.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignRight;
                        range.Value2 = SupllierRefference;


                        cellName = "B" + counter.ToString();
                        range = sheet.get_Range(cellName, cellName);
                        range.Value2 = mat;

                        cellName = "C" + counter.ToString();
                        range = sheet.get_Range(cellName, cellName);
                        range.Value2 = Qty.ToString().Replace(",", ".");


                        cellName = "D" + counter.ToString();
                        range = sheet.get_Range(cellName, cellName);
                        range.Value2 = "шт.";

                        cellName = "E" + counter.ToString();
                        range = sheet.get_Range(cellName, cellName);
                        range.Value2 = Supllier;

                        cellName = "F" + counter.ToString();
                        range = sheet.get_Range(cellName, cellName);
                        range.Hyperlinks.Add(range, item.Hyperlink, Type.Missing, "", "");

                        ItemToCSV.Add(mat + ";" + SupllierRefference + ";" + Qty);


                        ++counter;
                    }
                }

                range = sheet.get_Range("A" + CounterMount.ToString(), "F" + (counter - 1).ToString());
                range.Borders.Color = System.Drawing.Color.Black.ToArgb();


                range = sheet.get_Range("A" + counter.ToString(), "D" + counter.ToString());
                range.Merge(true);
                range.Value2 = "ПОГОНАЖ";
                range.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                range.Borders.Color = System.Drawing.Color.Black.ToArgb();

                ++counter;

                int startPogonagh = counter;

                ItemBom = 0;
                PartsCalculation(bom.SubNodes, 0, arrSize);
                var Part = new List<bomParts>();

                Part.Add(Parts);


                foreach (string Pogonagh in Profiles)
                {
                    int BoardL = 0;
                    string ProfileRefference = string.Empty;

                    List<int> parts = new List<int>() { };
                    for (var p = 0; p < Part[0].SubNodesParts.Count; p++)
                    {
                        if (Part[0].SubNodesParts[p].dMaterialType == "Погонаж")
                            if (Pogonagh == Part[0].SubNodesParts[p].dCoreStockMaterial)
                            {
                                for (var q = 0; q < Part[0].SubNodesParts[p].dQty; q++)
                                {
                                    parts.Add((int)Math.Round(Part[0].SubNodesParts[p].dSWOODCP_PanelLength));
                                }

                                if (BoardL == 0)
                                    BoardL = Part[0].SubNodesParts[p].dSWOODCP_Ext_Core_BOARDL;

                                if (string.IsNullOrEmpty(ProfileRefference))
                                    ProfileRefference = Part[0].SubNodesParts[p].fSupplierRefference;

                            }
                    }

                    cellName = "A" + counter.ToString();
                    range = sheet.get_Range(cellName, cellName);
                    range.Value2 = ProfileRefference;


                    cellName = "B" + counter.ToString();
                    range = sheet.get_Range(cellName, cellName);
                    range.Value2 = Pogonagh;

                    cellName = "D" + counter.ToString();
                    range = sheet.get_Range(cellName, cellName);
                    range.Value2 = "шт.";

                    if (BoardL > 0)
                    {
                        List<List<string>> result = OptimizeCutting(BoardL, parts);

                        cellName = "C" + counter.ToString();
                        range = sheet.get_Range(cellName, cellName);
                        range.Value2 = result.Count;

                        ++counter;

                        Console.WriteLine("Оптимальный раскрой:");
                        for (int v = 0; v < result.Count; v++)
                        {

                            cellName = "B" + counter.ToString();
                            range = sheet.get_Range(cellName, cellName);
                            range.Value2 = string.Join(", ", result[v]);
                            range.Font.Italic = true;
                            range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignRight;

                            ++counter;
                            Console.WriteLine($"Погонаж {v + 1}: {string.Join(", ", result[v])}");
                        }
                    }
                    else
                    {
                        cellName = "C" + counter.ToString();
                        range = sheet.get_Range(cellName, cellName);
                        range.Value2 = "не определена длина хлыста";

                        ++counter;
                    }

                }

                range = sheet.get_Range("A" + startPogonagh.ToString(), "D" + (counter - 1).ToString());
                range.Borders.Color = System.Drawing.Color.Black.ToArgb();


                QtyLevel1 = 0;
                QtyLevel2 = 0;
                QtyLevel3 = 0;
                QtyLevel4 = 0;
                QtyLevel5 = 0;


                ItemBom = 0;
                CuttingCalculation(bom.SubNodes, 0, arrSize);

                var CUT = new List<bomCutting>();
                //Cutting.SubNodesCutting.OrderBy(x => x.cMaterialRefference);

                CUT.Add(Cutting);
                CUT[0].SubNodesCutting.Sort((u1, u2) => u1.cMaterialRefference.CompareTo(u2.cMaterialRefference));

                range = sheet.get_Range("A1", "F" + counter.ToString());
                range.Columns.AutoFit();

                var xlSheets = workbook.Sheets as Sheets;
                var sheetCut = (Worksheet)xlSheets.Add(Type.Missing, xlSheets[1], Type.Missing, Type.Missing);


                sheetCut.Name = "Раскрой";
                sheetCut.Activate();


                range = sheetCut.get_Range("A1", "A1");
                range.Value2 = "Обозначение";
                range = sheetCut.get_Range("B1", "B1");
                range.Value2 = "Наименование";
                range = sheetCut.get_Range("C1", "C1");
                range.Value2 = "Кол-во";
                range = sheetCut.get_Range("D1", "D1");
                range.Value2 = "Длина";
                range = sheetCut.get_Range("E1", "E1");
                range.Value2 = "Ширина";
                range = sheetCut.get_Range("F1", "F1");
                range.Value2 = "Материал";
                range = sheetCut.get_Range("G1", "G1");
                range.Value2 = "Разворот";


                range = sheetCut.get_Range("A1", "G1");
                range.Font.Bold = true;

                counter = 2;

                for (var n = 0; n < CUT[0].SubNodesCutting.Count; n++)
                {
                    cellName = "A" + counter.ToString();
                    range = sheetCut.get_Range(cellName, cellName);
                    range.Value2 = CUT[0].SubNodesCutting[n].cRefference;

                    cellName = "B" + counter.ToString();
                    range = sheetCut.get_Range(cellName, cellName);
                    range.Value2 = CUT[0].SubNodesCutting[n].cDescription;

                    cellName = "C" + counter.ToString();
                    range = sheetCut.get_Range(cellName, cellName);
                    range.Value2 = CUT[0].SubNodesCutting[n].cQty;

                    cellName = "D" + counter.ToString();
                    range = sheetCut.get_Range(cellName, cellName);
                    range.Value2 = CUT[0].SubNodesCutting[n].cSWOODCP_PanelLengthWithoutEdge;

                    cellName = "E" + counter.ToString();
                    range = sheetCut.get_Range(cellName, cellName);
                    range.Value2 = CUT[0].SubNodesCutting[n].cSWOODCP_PanelWidthWithoutEdge;

                    cellName = "F" + counter.ToString();
                    range = sheetCut.get_Range(cellName, cellName);
                    range.Value2 = CUT[0].SubNodesCutting[n].cMaterialRefference;

                    cellName = "G" + counter.ToString();
                    range = sheetCut.get_Range(cellName, cellName);
                    range.Value2 = CUT[0].SubNodesCutting[n].cGrain;

                    ++counter;

                }

                range = sheetCut.get_Range("A1", "G" + (counter - 1).ToString());
                range.Columns.AutoFit();

                range.Borders.Color = System.Drawing.Color.Black.ToArgb();


                var sheetParts = (Worksheet)xlSheets.Add(Type.Missing, xlSheets[2], Type.Missing, Type.Missing);

                sheetParts.Name = "Детали";
                sheetParts.Activate();

                range = sheetParts.get_Range("A1", "C1");
                range.Borders.Color = System.Drawing.Color.Black.ToArgb();

                //ItemBom = 0;
                //PartsCalculation(bom.SubNodes, 0, arrSize);
                //var Part = new List<bomParts>();             

                //Part.Add(Parts);

                int counterParts = 1;




                string ReportPath = @"C:\Temp\Заявка-Деталировка " + ParentFile + ".xlsx";
                
                if (File.Exists(ReportPath))
                {
                    System.Diagnostics.Process[] process = System.Diagnostics.Process.GetProcessesByName("Excel");
                    foreach (System.Diagnostics.Process p in process)
                    {
                        if (!string.IsNullOrEmpty(p.ProcessName))
                        {
                            try
                            {
                                p.Kill();
                            }
                            catch { }
                        }
                    }

                    File.Delete(ReportPath);
                }
                    

                workbook.SaveAs(ReportPath);


                for (var p = 0; p < Part[0].SubNodesParts.Count; p++)
                {
                    if (Part[0].SubNodesParts[p].dMaterialType != "Погонаж")
                    {

                        sheetParts.Activate();

                        int startCounter = counterParts + 1;

                        range = sheetParts.get_Range("A" + counterParts.ToString(), "G" + counterParts.ToString());
                        range.Merge(true);
                        range.Value2 = Part[0].SubNodesParts[p].fRefference;

                        range.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Orange);
                        range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;

                        counterParts++;

                        range = sheetParts.get_Range("B" + counterParts.ToString());
                        range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_EdgeBackMaterial + " [" + Part[0].SubNodesParts[p].dSWOODCP_PanelLength + "]";


                        range = sheetParts.get_Range("E" + counterParts.ToString());
                        range.Value2 = "ДЛИНА";

                        range = sheetParts.get_Range("F" + counterParts.ToString());
                        range.Value2 = "ШИРИНА";

                        range = sheetParts.get_Range("G" + counterParts.ToString());
                        range.Value2 = "ТОЛЩИНА";

                        counterParts++;

                        range = sheetParts.get_Range("D" + counterParts.ToString());
                        range.Value2 = "Габариты:";

                        range = sheetParts.get_Range("E" + counterParts.ToString());
                        range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_PanelLength;

                        range = sheetParts.get_Range("F" + counterParts.ToString());
                        range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_PanelWidth;

                        range = sheetParts.get_Range("G" + counterParts.ToString());
                        range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_PanelThickness;

                        counterParts++;

                        range = sheetParts.get_Range("D" + counterParts.ToString());
                        range.Value2 = "Материал: " + Part[0].SubNodesParts[p].dCoreStockMaterial;

                        counterParts++;

                        range = sheetParts.get_Range("D" + counterParts.ToString());
                        range.Value2 = "Наименование: " + Part[0].SubNodesParts[p].fDescription;

                        range = sheetParts.get_Range("E" + counterParts.ToString(), "G" + counterParts.ToString());
                        range.Merge(true);
                        range.Value2 = "Количество: " + Part[0].SubNodesParts[p].dQty;

                        if (Part[0].SubNodesParts[p].dBillet)
                        {
                            counterParts++;
                            range = sheetParts.get_Range("D" + counterParts.ToString(), "G" + counterParts.ToString());
                            range.Merge(true);
                            range.Value2 = "Слои материала";
                            range.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                            range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;

                            string Layer0 = Part[0].SubNodesParts[p].dSWOODCP_Layer0StockMaterial;
                            string Layer1 = Part[0].SubNodesParts[p].dSWOODCP_Layer1StockMaterial;
                            string Layer2 = Part[0].SubNodesParts[p].dSWOODCP_Layer2StockMaterial;
                            string Layer3 = Part[0].SubNodesParts[p].dSWOODCP_Layer3StockMaterial;
                            string Layer4 = Part[0].SubNodesParts[p].dSWOODCP_Layer4StockMaterial;
                            string Layer5 = Part[0].SubNodesParts[p].dSWOODCP_Layer5StockMaterial;
                            string Layer6 = Part[0].SubNodesParts[p].dSWOODCP_Layer6StockMaterial;


                            if (Layer0 != null || string.IsNullOrEmpty(Layer0))
                            {
                                counterParts++;

                                range = sheetParts.get_Range("D" + counterParts.ToString());
                                range.Value2 = "Материал: " + Part[0].SubNodesParts[p].dSWOODCP_Layer0StockMaterial;

                                range = sheetParts.get_Range("E" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer0StockLength;

                                range = sheetParts.get_Range("F" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer0StockWidth;

                                range = sheetParts.get_Range("G" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer0StockThickness;
                            }

                            if (!string.IsNullOrEmpty(Layer1))
                            {
                                counterParts++;

                                range = sheetParts.get_Range("D" + counterParts.ToString());
                                range.Value2 = "Материал: " + Part[0].SubNodesParts[p].dSWOODCP_Layer1StockMaterial;

                                range = sheetParts.get_Range("E" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer1StockLength;

                                range = sheetParts.get_Range("F" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer1StockWidth;

                                range = sheetParts.get_Range("G" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer1StockThickness;

                            }

                            if (!string.IsNullOrEmpty(Layer2))
                            {
                                counterParts++;

                                range = sheetParts.get_Range("D" + counterParts.ToString());
                                range.Value2 = "Материал: " + Part[0].SubNodesParts[p].dSWOODCP_Layer2StockMaterial;

                                range = sheetParts.get_Range("E" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer2StockLength;

                                range = sheetParts.get_Range("F" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer2StockWidth;

                                range = sheetParts.get_Range("G" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer2StockThickness;
                            }

                            if (!string.IsNullOrEmpty(Layer3))
                            {
                                counterParts++;

                                range = sheetParts.get_Range("D" + counterParts.ToString());
                                range.Value2 = "Материал: " + Part[0].SubNodesParts[p].dSWOODCP_Layer3StockMaterial;

                                range = sheetParts.get_Range("E" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer3StockLength;

                                range = sheetParts.get_Range("F" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer3StockWidth;

                                range = sheetParts.get_Range("G" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer3StockThickness;
                            }


                            if (!string.IsNullOrEmpty(Layer4))
                            {
                                counterParts++;

                                range = sheetParts.get_Range("D" + counterParts.ToString());
                                range.Value2 = "Материал: " + Part[0].SubNodesParts[p].dSWOODCP_Layer4StockMaterial;

                                range = sheetParts.get_Range("E" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer4StockLength;

                                range = sheetParts.get_Range("F" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer4StockWidth;

                                range = sheetParts.get_Range("G" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer4StockThickness;
                            }

                            if (!string.IsNullOrEmpty(Layer5))
                            {
                                counterParts++;

                                range = sheetParts.get_Range("D" + counterParts.ToString());
                                range.Value2 = "Материал: " + Part[0].SubNodesParts[p].dSWOODCP_Layer5StockMaterial;

                                range = sheetParts.get_Range("E" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer5StockLength;

                                range = sheetParts.get_Range("F" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer5StockWidth;

                                range = sheetParts.get_Range("G" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer5StockThickness;
                            }

                            if (!string.IsNullOrEmpty(Layer6))
                            {
                                counterParts++;

                                range = sheetParts.get_Range("D" + counterParts.ToString());
                                range.Value2 = "Материал: " + Part[0].SubNodesParts[p].dSWOODCP_Layer6StockMaterial;

                                range = sheetParts.get_Range("E" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer6StockLength;

                                range = sheetParts.get_Range("F" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer6StockWidth;

                                range = sheetParts.get_Range("G" + counterParts.ToString());
                                range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_Layer6StockThickness;
                            }


                        }

                        var columnInRange = range.Columns;


                        range = sheetParts.get_Range("A" + startCounter.ToString(), "A" + counterParts.ToString());
                        columnInRange = range.Columns;
                        columnInRange.Merge();
                        columnInRange.Value2 = Part[0].SubNodesParts[p].dSWOODCP_EdgeLeftMaterial + " [" + Part[0].SubNodesParts[p].dSWOODCP_PanelWidth + "]";
                        columnInRange.Cells.Orientation = 90;
                        columnInRange.Cells.VerticalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                        columnInRange.Interior.Color = ColorTranslator.ToOle(Color.White);


                        range = sheetParts.get_Range("C" + startCounter.ToString(), "C" + counterParts.ToString());
                        columnInRange = range.Columns;
                        columnInRange.Merge();
                        columnInRange.Value2 = Part[0].SubNodesParts[p].dSWOODCP_EdgeRightMaterial + " [" + Part[0].SubNodesParts[p].dSWOODCP_PanelWidth + "]";
                        columnInRange.Cells.Orientation = 90;
                        columnInRange.Cells.VerticalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                        columnInRange.Interior.Color = ColorTranslator.ToOle(Color.White);

                        range = sheetParts.get_Range("B" + (startCounter + 1).ToString(), "B" + (counterParts - 1).ToString());
                        columnInRange = range.Columns;
                        columnInRange.Merge();
                        columnInRange.ColumnWidth = 60;
                        columnInRange.Interior.Color = ColorTranslator.ToOle(Color.White);

                        range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                        range.RowHeight = 25;

                        if (Part[0].SubNodesParts[p].fRefference == "1806.002")
                            Debug.Print("1806.002");

                        string dxfPath = @"C:\PDM\EFICAD\SWOODDesign\Images\" + Part[0].SubNodesParts[p].fRefference + " (Спереди).dxf";  // Path to DXF file
                        string pngPath = @"C:\Temp\" + Part[0].SubNodesParts[p].fRefference + ".png"; // Output PNG file


                        double.TryParse(Part[0].SubNodesParts[p].dSWOODCP_PanelLength.ToString(), out double widthImage);
                        double.TryParse(Part[0].SubNodesParts[p].dSWOODCP_PanelWidth.ToString(), out double heightImage);


                        if (Part[0].SubNodesParts[p].dSWOODCP_PanelAngleInFrontView.ToString() == "90.00")
                            ConvertDxfToPng(dxfPath, pngPath, Convert.ToInt32(heightImage) + 1, Convert.ToInt32(widthImage) + 2, true, vault1);
                        else
                            ConvertDxfToPng(dxfPath, pngPath, Convert.ToInt32(widthImage) + 1, Convert.ToInt32(heightImage) + 2, false, vault1);


                        if (!File.Exists(pngPath))
                        {
                            pngPath = @"C:\PDM\EFICAD\DAT\Запросы\404.jpg";

                            //IEdmFolder5 folder;
                            //IEdmFile5 file = vault1.GetFileFromPath(pngPath, out folder);

                            //if (file != null)
                            //{
                            //    var currentVersion = file.CurrentVersion;
                            //    var localVersion = file.GetLocalVersionNo(folder.ID);

                            //    if (currentVersion != localVersion)
                            //    {
                            //        IEdmEnumeratorVersion5 verEnum = default(IEdmEnumeratorVersion5);
                            //        verEnum = (IEdmEnumeratorVersion5)file;

                            //        IEdmVersion5 ver = default(IEdmVersion5);
                            //        ver = verEnum.GetVersion(currentVersion);

                            //        ver.GetFileCopy(0, folder.ID);

                            //    }
                            //}
                        }


                        Single left = (Single)(1.5);
                        Single top = (Single)(1.5);

                        Single widthPict = (Single)(1.5);
                        Single heightPict = (Single)(1.5);

                        top = System.Convert.ToSingle(range.Top.ToString());
                        left = System.Convert.ToSingle(range.Left.ToString());

                        widthPict = System.Convert.ToSingle(Part[0].SubNodesParts[p].dSWOODCP_PanelLength.ToString());
                        heightPict = System.Convert.ToSingle(Part[0].SubNodesParts[p].dSWOODCP_PanelWidth.ToString());

                        Microsoft.Office.Interop.Excel.Shape picture = default;

                        picture = sheetParts.Shapes.AddPicture(pngPath, MsoTriState.msoFalse, MsoTriState.msoTrue, left + 1, top + 1, -1, -1); // -1 for original size

                        workbook.Save();

                        // Optionally, resize the image to fit the cell
                        picture.LockAspectRatio = MsoTriState.msoTrue;

                        Single width = (Single)(1.5);
                        Single height = (Single)(1.5);
                        width = System.Convert.ToSingle(range.Width.ToString());
                        height = System.Convert.ToSingle(range.Height.ToString());


                        float scaleFactorWidth = width / picture.Width;
                        float scaleFactorHeight = height / picture.Height;

                        if (scaleFactorWidth < scaleFactorHeight)
                        {
                            picture.ScaleWidth(scaleFactorWidth, MsoTriState.msoFalse);
                            picture.Top = picture.Top + (height - picture.Height) / 2;
                        }

                        else
                        {
                            picture.ScaleHeight(scaleFactorHeight, MsoTriState.msoFalse);
                            picture.Left = picture.Left + (width - picture.Width) / 2;
                        }

                        range = sheetParts.get_Range("B" + counterParts.ToString());
                        range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_EdgeFrontMaterial + " [" + Part[0].SubNodesParts[p].dSWOODCP_PanelLength + "]";

                        counterParts++;
                    }
                    else
                    {
                        //sheet.Activate();
                        //var r = sheet.Cells.Find(Part[0].SubNodesParts[p].dCoreStockMaterial, Type.Missing, XlFindLookIn.xlValues, XlLookAt.xlPart, XlSearchOrder.xlByRows, XlSearchDirection.xlNext, false, Type.Missing, Type.Missing);

                        //int ro = r.Row+1;
                        //Range line = (Range)sheet.Rows[ro];
                        //line.Insert();

                        //range = sheet.get_Range("B" + (ro).ToString());
                        //range.Value2 = Part[0].SubNodesParts[p].fDescription + " - " + Part[0].SubNodesParts[p].dQty + "шт.";

                        //range = sheet.get_Range("C" + (ro).ToString());
                        //range.Value2 = Part[0].SubNodesParts[p].dSWOODCP_PanelLength;

                        //range = sheet.get_Range("D" + (ro).ToString());
                        //range.Value2 = "мм";

                        //range = sheet.get_Range("A" + (ro).ToString(), "D" + (ro).ToString());
                        //range.Columns.AutoFit();
                        //range.Font.Italic = false;
                        //range.Font.Size = 9;
                        //range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignRight;
                        //range.Borders.Color = System.Drawing.Color.Black.ToArgb();

                    }
                }


                range = sheetParts.get_Range("D1", "G" + (counterParts - 1).ToString());
                range.Columns.AutoFit();

                range = sheetParts.get_Range("E1", "G" + (counterParts - 1).ToString());
                range.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;


                range = sheetParts.get_Range("A1", "A" + (counterParts - 1).ToString());
                var columnInRange2 = range.Columns;
                columnInRange2.ColumnWidth = 3;

                range = sheetParts.get_Range("C1", "C" + (counterParts - 1).ToString());
                columnInRange2 = range.Columns;
                columnInRange2.ColumnWidth = 3;

                range = sheetParts.get_Range("B1", "B" + (counterParts - 1).ToString());
                columnInRange2 = range.Columns;
                columnInRange2.Cells.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;

                string csvFilePath = string.Empty;
                // Write sample data to CSV file
                using (CsvFileWriter writer = new CsvFileWriter(ParentFile + ".csv"))
                {
                    int c = 0;
                    csvFilePath = ((System.IO.FileStream)writer.BaseStream).Name;
                    foreach (string str in ItemToCSV)
                    {
                        CsvRow row = new CsvRow();
                        row.Add(String.Format(str, c));
                        writer.WriteRow(row);
                        c++;
                    }
                }

                sheet.Activate();
                range = sheet.get_Range("A1", "D200");
                range.Columns.AutoFit();



                string path = @"C:\Temp";
                if (!Directory.Exists(path))
                {
                    Directory.CreateDirectory(path);
                }

                File.Delete(@"C:\Temp\" + ParentFile + ".csv");
                File.Move(csvFilePath, @"C:\Temp\" + ParentFile + ".csv");

                workbook.Save();
                excapp.Visible = true;

                e.Result = "Формирование отчета завершено успешно";
            }

            catch (COMException ex)
            {
                e.Result = "Формирование отчета завершено с ошибкой! " + ex.Message;

            }
            catch (Exception ex)
            {
                e.Result = "Формирование отчета завершено с ошибкой! " + ex.Message;

            }
        }

        int QtyLevel1 = 0;
        int QtyLevel2 = 0;
        int QtyLevel3 = 0;
        int QtyLevel4 = 0;
        int QtyLevel5 = 0;

        int ItemBom = 0;

        private void MatCalculation(List<BOM> CalcBom, int level, int arraySize)
        {
            try
            {

                ItemBom++;

                int n;
                string Material = string.Empty;
                string MaterialType = string.Empty;
                string SupplierRefference = string.Empty;
                string supplier = string.Empty;
                string hyperlink = string.Empty;

                double Square = 0.0;

                bool billet = false;

                for (n = 0; n < CalcBom.Count; n++)
                {
                    Material = CalcBom[n].dCoreStockMaterial;
                    SupplierRefference = CalcBom[n].fSupplierRefference;
                    supplier = CalcBom[n].Supplier;
                    hyperlink = CalcBom[n].Hyperlink;


                    if (CalcBom[n].dNameComponent.Contains("OR"))
                        Console.WriteLine(CalcBom[n].dNameComponent);


                    if (CalcBom[n].dNameComponent.Contains(@"\Hardwares\") || CalcBom[n].SWOOD_TYPE.ToLower() == "hardware")
                        Material = CalcBom[n].fDescription;



                    MaterialType = CalcBom[n].dMaterialType;


                    strMSG = "Подсчет материала \n" + CalcBom[n].dNameComponent + "\n";
                    _worker.ReportProgress(Convert.ToInt32(((decimal)ItemBom / (decimal)arraySize) * 100));


                    billet = CalcBom[n].dBillet;
                    int TotalQty = 0;

                    switch (level + 1)
                    {
                        case 1:
                            QtyLevel2 = 0;
                            QtyLevel3 = 0;
                            QtyLevel4 = 0;
                            QtyLevel5 = 0;
                            QtyLevel1 = CalcBom[n].dQty;
                            TotalQty = QtyLevel1;
                            break;
                        case 2:
                            QtyLevel3 = 0;
                            QtyLevel4 = 0;
                            QtyLevel5 = 0;
                            QtyLevel2 = CalcBom[n].dQty * QtyLevel1;
                            TotalQty = QtyLevel2;
                            break;
                        case 3:
                            QtyLevel4 = 0;
                            QtyLevel5 = 0;
                            QtyLevel3 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2;
                            TotalQty = QtyLevel3;
                            break;
                        case 4:
                            QtyLevel5 = 0;
                            QtyLevel4 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2 * QtyLevel3;
                            TotalQty = QtyLevel4;
                            break;
                        case 5:
                            QtyLevel5 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2 * QtyLevel3 * QtyLevel4;
                            TotalQty = QtyLevel5;
                            break;

                    }

                    if (Material != null)
                    {
                        if (!billet)
                        {
                            Square = CalcBom[n].dSquare * TotalQty;


                            if (CalcBom[n].dNameComponent.Contains(@"\Hardwares\") || CalcBom[n].SWOOD_TYPE.ToLower() == "hardware")
                                Square = TotalQty;
                            else
                                SupplierRefference = CalcBom[n].dSWOODCP_Ext_Core_Supplier_Reference;


                            if (bomM.SubNodesMaterials.Count == 0)
                            {
                                bomM.SubNodesMaterials.Add(new bomMaterials() { Supplier = supplier, Hyperlink = hyperlink, mSupplierRefference = SupplierRefference, dMaterialName = Material, bMaterialQty = Square, bMaterialType = MaterialType });
                            }
                            else
                            {
                                int k = 0;
                                bool isInBom = false;

                                while (k < bomM.SubNodesMaterials.Count)
                                {
                                    string mat = bomM.SubNodesMaterials[k].dMaterialName;

                                    if (mat == Material)
                                    {
                                        bomM.SubNodesMaterials[k].bMaterialQty = bomM.SubNodesMaterials[k].bMaterialQty + Square;
                                        isInBom = true;
                                        break;
                                    }
                                    k++;
                                }

                                if (!isInBom)
                                {
                                    bomM.SubNodesMaterials.Add(new bomMaterials() { Supplier = supplier, Hyperlink = hyperlink, mSupplierRefference = SupplierRefference, dMaterialName = Material, bMaterialQty = Square, bMaterialType = MaterialType });
                                }
                            }
                        }
                        else
                        {
                            int l = 0;

                            while (l < CalcBom[n].dLayerQty)
                            {
                                int Waste = 0;
                                double PanelLength = 0.0;
                                double PanelWidth = 0.0;
                                string profile = string.Empty;
                                string plate = string.Empty;

                                switch (l)
                                {
                                    case 0:
                                        PanelLength = CalcBom[n].dSWOODCP_Layer0StockLength;
                                        PanelWidth = CalcBom[n].dSWOODCP_Layer0StockWidth;
                                        Material = CalcBom[n].dSWOODCP_Layer0StockMaterial;
                                        Waste = CalcBom[n].dSWOODCP_Layer0Ext_Layers_Waste;
                                        plate = CalcBom[n].dSWOODCP_Layer0Ext_Layers_Panel;
                                        profile = CalcBom[n].dSWOODCP_Layer0Ext_Layers_Profile;
                                        SupplierRefference = CalcBom[n].dSWOODCP_Layer0Ext_Layers_Supplier_Reference;
                                        break;
                                    case 1:
                                        PanelLength = CalcBom[n].dSWOODCP_Layer1StockLength;
                                        PanelWidth = CalcBom[n].dSWOODCP_Layer1StockWidth;
                                        Material = CalcBom[n].dSWOODCP_Layer1StockMaterial;
                                        Waste = CalcBom[n].dSWOODCP_Layer1Ext_Layers_Waste;
                                        MaterialType = CalcBom[n].dMaterialType;
                                        plate = CalcBom[n].dSWOODCP_Layer1Ext_Layers_Panel;
                                        profile = CalcBom[n].dSWOODCP_Layer1Ext_Layers_Profile;
                                        SupplierRefference = CalcBom[n].dSWOODCP_Layer1Ext_Layers_Supplier_Reference;
                                        break;
                                    case 2:
                                        PanelLength = CalcBom[n].dSWOODCP_Layer2StockLength;
                                        PanelWidth = CalcBom[n].dSWOODCP_Layer2StockWidth;
                                        Material = CalcBom[n].dSWOODCP_Layer2StockMaterial;
                                        Waste = CalcBom[n].dSWOODCP_Layer2Ext_Layers_Waste;
                                        plate = CalcBom[n].dSWOODCP_Layer2Ext_Layers_Panel;
                                        profile = CalcBom[n].dSWOODCP_Layer2Ext_Layers_Profile;
                                        SupplierRefference = CalcBom[n].dSWOODCP_Layer2Ext_Layers_Supplier_Reference;
                                        break;
                                    case 3:
                                        PanelLength = CalcBom[n].dSWOODCP_Layer3StockLength;
                                        PanelWidth = CalcBom[n].dSWOODCP_Layer3StockWidth;
                                        Material = CalcBom[n].dSWOODCP_Layer3StockMaterial;
                                        Waste = CalcBom[n].dSWOODCP_Layer3Ext_Layers_Waste;
                                        plate = CalcBom[n].dSWOODCP_Layer3Ext_Layers_Panel;
                                        profile = CalcBom[n].dSWOODCP_Layer3Ext_Layers_Profile;
                                        SupplierRefference = CalcBom[n].dSWOODCP_Layer3Ext_Layers_Supplier_Reference;
                                        break;
                                    case 4:
                                        PanelLength = CalcBom[n].dSWOODCP_Layer4StockLength;
                                        PanelWidth = CalcBom[n].dSWOODCP_Layer4StockWidth;
                                        Material = CalcBom[n].dSWOODCP_Layer4StockMaterial;
                                        Waste = CalcBom[n].dSWOODCP_Layer4Ext_Layers_Waste;
                                        plate = CalcBom[n].dSWOODCP_Layer4Ext_Layers_Panel;
                                        profile = CalcBom[n].dSWOODCP_Layer4Ext_Layers_Profile;
                                        SupplierRefference = CalcBom[n].dSWOODCP_Layer4Ext_Layers_Supplier_Reference;
                                        break;
                                    case 5:
                                        PanelLength = CalcBom[n].dSWOODCP_Layer5StockLength;
                                        PanelWidth = CalcBom[n].dSWOODCP_Layer5StockWidth;
                                        Material = CalcBom[n].dSWOODCP_Layer5StockMaterial;
                                        Waste = CalcBom[n].dSWOODCP_Layer5Ext_Layers_Waste;
                                        plate = CalcBom[n].dSWOODCP_Layer5Ext_Layers_Panel;
                                        profile = CalcBom[n].dSWOODCP_Layer5Ext_Layers_Profile;
                                        SupplierRefference = CalcBom[n].dSWOODCP_Layer5Ext_Layers_Supplier_Reference;
                                        break;
                                    case 6:
                                        PanelLength = CalcBom[n].dSWOODCP_Layer6StockLength;
                                        PanelWidth = CalcBom[n].dSWOODCP_Layer6StockWidth;
                                        Material = CalcBom[n].dSWOODCP_Layer6StockMaterial;
                                        Waste = CalcBom[n].dSWOODCP_Layer6Ext_Layers_Waste;
                                        plate = CalcBom[n].dSWOODCP_Layer6Ext_Layers_Panel;
                                        profile = CalcBom[n].dSWOODCP_Layer6Ext_Layers_Profile;
                                        SupplierRefference = CalcBom[n].dSWOODCP_Layer6Ext_Layers_Supplier_Reference;
                                        break;
                                    case 7:
                                        PanelLength = CalcBom[n].dSWOODCP_Layer7StockLength;
                                        PanelWidth = CalcBom[n].dSWOODCP_Layer7StockWidth;
                                        Material = CalcBom[n].dSWOODCP_Layer7StockMaterial;
                                        Waste = CalcBom[n].dSWOODCP_Layer7Ext_Layers_Waste;
                                        plate = CalcBom[n].dSWOODCP_Layer7Ext_Layers_Panel;
                                        profile = CalcBom[n].dSWOODCP_Layer7Ext_Layers_Profile;
                                        SupplierRefference = CalcBom[n].dSWOODCP_Layer7Ext_Layers_Supplier_Reference;
                                        break;
                                }

                                Square = (PanelLength * PanelWidth) / 1000000;
                                Square += (Square * Waste) / 100;
                                Square *= TotalQty;


                                if (plate == "True")
                                    MaterialType = "Листовой";

                                if (profile == "True")
                                    MaterialType = "Погонаж";

                                if (bomM.SubNodesMaterials.Count == 0)
                                {
                                    bomM.SubNodesMaterials.Add(new bomMaterials() { Supplier = supplier, Hyperlink = hyperlink, mSupplierRefference = SupplierRefference, dMaterialName = Material, bMaterialQty = Square, bMaterialType = MaterialType });
                                }
                                else
                                {
                                    int k = 0;
                                    bool isInBom = false;


                                    while (k < bomM.SubNodesMaterials.Count)
                                    {
                                        string mat = bomM.SubNodesMaterials[k].dMaterialName;

                                        if (mat == Material)
                                        {
                                            bomM.SubNodesMaterials[k].bMaterialQty = bomM.SubNodesMaterials[k].bMaterialQty + Square;

                                            isInBom = true;
                                            break;
                                        }
                                        k++;
                                    }

                                    if (!isInBom)
                                    {
                                        bomM.SubNodesMaterials.Add(new bomMaterials() { Supplier = supplier, Hyperlink = hyperlink, mSupplierRefference = SupplierRefference, dMaterialName = Material, bMaterialQty = Square, bMaterialType = MaterialType });
                                    }
                                }

                                l++;
                            }

                        }
                    }


                    MatCalculation(CalcBom[n].SubNodes, (int)CalcBom[n].dlevel, arraySize);
                }


            }

            catch (COMException ex)
            {
                MessageBox.Show("MatCalculation HRESULT = 0x" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("MatCalculation " + ex.Message);
            }

        }
        private void CuttingCalculation(List<BOM> CalcBom, int level, int arraySize)
        {
            try
            {

                ItemBom++;

                int n;
                string MaterialRefference = string.Empty;

                string Grain = "0";

                int TotalQty = 0;
                bool billet = false;

                for (n = 0; n < CalcBom.Count; n++)
                {
                    MaterialRefference = CalcBom[n].dCoreStockMaterial;
                    billet = CalcBom[n].dBillet;

                    Debug.Print(CalcBom[n].dNameComponent + " " + CalcBom[n].dCoreStockMaterial);



                    if (CalcBom[n].dNameComponent.Contains("Полка_Frame_01.99.98.Тест_1_1_Полка"))
                        Console.WriteLine(CalcBom[n].dNameComponent);


                    strMSG = "Формирование раскроя \n" + CalcBom[n].dNameComponent + "\n";
                    _worker.ReportProgress(Convert.ToInt32(((decimal)ItemBom / (decimal)arraySize) * 100));

                    string Refference = CalcBom[n].fRefference;
                    string Description = CalcBom[n].fDescription;

                    switch (level + 1)
                    {
                        case 1:
                            QtyLevel2 = 0;
                            QtyLevel3 = 0;
                            QtyLevel4 = 0;
                            QtyLevel5 = 0;
                            QtyLevel1 = CalcBom[n].dQty;
                            TotalQty = QtyLevel1;
                            break;
                        case 2:
                            QtyLevel3 = 0;
                            QtyLevel4 = 0;
                            QtyLevel5 = 0;
                            QtyLevel2 = CalcBom[n].dQty * QtyLevel1;
                            TotalQty = QtyLevel2;
                            break;
                        case 3:
                            QtyLevel4 = 0;
                            QtyLevel5 = 0;
                            QtyLevel3 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2;
                            TotalQty = QtyLevel3;
                            break;
                        case 4:
                            QtyLevel5 = 0;
                            QtyLevel4 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2 * QtyLevel3;
                            TotalQty = QtyLevel4;
                            break;
                        case 5:
                            QtyLevel5 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2 * QtyLevel3 * QtyLevel4;
                            TotalQty = QtyLevel5;
                            break;
                    }

                    if (!billet)
                    {
                        if (MaterialRefference != null && MaterialRefference != "")
                        {
                            if (CalcBom[n].dSWOODCP_Ext_Core_Grain != null)
                            {
                                if (CalcBom[n].dSWOODCP_Ext_Core_Grain == "True")
                                    Grain = "1";
                                else
                                    Grain = "0";
                            }


                            if (Cutting.SubNodesCutting.Count == 0)
                            {
                                Cutting.SubNodesCutting.Add(new bomCutting()
                                {
                                    cRefference = Refference,
                                    cDescription = Description,
                                    cQty = TotalQty,
                                    cSWOODCP_PanelLengthWithoutEdge = CalcBom[n].cSWOODCP_PanelLengthWithoutEdge,
                                    cSWOODCP_PanelWidthWithoutEdge = CalcBom[n].cSWOODCP_PanelWidthWithoutEdge,
                                    cGrain = Grain,
                                    cMaterialRefference = MaterialRefference
                                });
                            }
                            else
                            {
                                int k = 0;
                                bool isInBom = false;

                                while (k < Cutting.SubNodesCutting.Count)
                                {
                                    string mat = Cutting.SubNodesCutting[k].cRefference;

                                    if (Refference == mat)
                                    {
                                        Cutting.SubNodesCutting[k].cQty = Cutting.SubNodesCutting[k].cQty + TotalQty;
                                        isInBom = true;
                                        break;
                                    }
                                    k++;
                                }

                                if (!isInBom)
                                {
                                    Cutting.SubNodesCutting.Add(new bomCutting()
                                    {
                                        cRefference = Refference,
                                        cDescription = Description,
                                        cSWOODCP_PanelLengthWithoutEdge = CalcBom[n].cSWOODCP_PanelLengthWithoutEdge,
                                        cSWOODCP_PanelWidthWithoutEdge = CalcBom[n].cSWOODCP_PanelWidthWithoutEdge,
                                        cGrain = Grain,
                                        cMaterialRefference = MaterialRefference,
                                        cQty = TotalQty,
                                    });
                                }
                            }
                        }
                    }
                    else
                    {
                        int l = 0;

                        while (l < CalcBom[n].dLayerQty)
                        {
                            double PanelLength = 0.0;
                            double PanelWidth = 0.0;
                            switch (l)
                            {
                                case 0:
                                    Refference = CalcBom[n].fRefference;
                                    PanelLength = CalcBom[n].dSWOODCP_Layer0StockLength;
                                    PanelWidth = CalcBom[n].dSWOODCP_Layer0StockWidth;
                                    Grain = CalcBom[n].dSWOODCP_Layer0Ext_Layers_Grain;
                                    MaterialRefference = CalcBom[n].dSWOODCP_Layer0StockMaterial;
                                    break;
                                case 1:
                                    Refference = CalcBom[n].fRefference;
                                    PanelLength = CalcBom[n].dSWOODCP_Layer1StockLength;
                                    PanelWidth = CalcBom[n].dSWOODCP_Layer1StockWidth;
                                    Grain = CalcBom[n].dSWOODCP_Layer1Ext_Layers_Grain;
                                    MaterialRefference = CalcBom[n].dSWOODCP_Layer1StockMaterial;
                                    break;
                                case 2:
                                    Refference = CalcBom[n].fRefference;
                                    PanelLength = CalcBom[n].dSWOODCP_Layer2StockLength;
                                    PanelWidth = CalcBom[n].dSWOODCP_Layer2StockWidth;
                                    Grain = CalcBom[n].dSWOODCP_Layer2Ext_Layers_Grain;
                                    MaterialRefference = CalcBom[n].dSWOODCP_Layer2StockMaterial;
                                    break;
                                case 3:
                                    Refference = CalcBom[n].fRefference;
                                    PanelLength = CalcBom[n].dSWOODCP_Layer3StockLength;
                                    PanelWidth = CalcBom[n].dSWOODCP_Layer3StockWidth;
                                    Grain = CalcBom[n].dSWOODCP_Layer3Ext_Layers_Grain;
                                    MaterialRefference = CalcBom[n].dSWOODCP_Layer3StockMaterial;
                                    break;
                                case 4:
                                    Refference = CalcBom[n].fRefference;
                                    PanelLength = CalcBom[n].dSWOODCP_Layer4StockLength;
                                    PanelWidth = CalcBom[n].dSWOODCP_Layer4StockWidth;
                                    Grain = CalcBom[n].dSWOODCP_Layer4Ext_Layers_Grain;
                                    MaterialRefference = CalcBom[n].dSWOODCP_Layer4StockMaterial;
                                    break;
                                case 5:
                                    Refference = CalcBom[n].fRefference;
                                    PanelLength = CalcBom[n].dSWOODCP_Layer5StockLength;
                                    PanelWidth = CalcBom[n].dSWOODCP_Layer5StockWidth;
                                    Grain = CalcBom[n].dSWOODCP_Layer5Ext_Layers_Grain;
                                    MaterialRefference = CalcBom[n].dSWOODCP_Layer5StockMaterial;
                                    break;
                                case 6:
                                    Refference = CalcBom[n].fRefference;
                                    PanelLength = CalcBom[n].dSWOODCP_Layer6StockLength;
                                    PanelWidth = CalcBom[n].dSWOODCP_Layer6StockWidth;
                                    Grain = CalcBom[n].dSWOODCP_Layer6Ext_Layers_Grain;
                                    MaterialRefference = CalcBom[n].dSWOODCP_Layer6StockMaterial;
                                    break;
                                case 7:
                                    Refference = CalcBom[n].fRefference;
                                    PanelLength = CalcBom[n].dSWOODCP_Layer7StockLength;
                                    PanelWidth = CalcBom[n].dSWOODCP_Layer7StockWidth;
                                    Grain = CalcBom[n].dSWOODCP_Layer7Ext_Layers_Grain;
                                    MaterialRefference = CalcBom[n].dSWOODCP_Layer7StockMaterial;
                                    break;
                            }

                            if (Grain != null)
                            {
                                if (Grain == "True")
                                    Grain = "1";
                                else
                                    Grain = "0";
                            }



                            if (MaterialRefference != "")
                            {
                                if (Cutting.SubNodesCutting.Count == 0)
                                {
                                    Cutting.SubNodesCutting.Add(new bomCutting()
                                    {
                                        cRefference = Refference,
                                        cDescription = "Заготовка " + Description,
                                        cQty = TotalQty,
                                        cSWOODCP_PanelLengthWithoutEdge = PanelLength,
                                        cSWOODCP_PanelWidthWithoutEdge = PanelWidth,
                                        cGrain = Grain,
                                        cMaterialRefference = MaterialRefference
                                    });
                                }
                                else
                                {
                                    int k = 0;
                                    bool isInBom = false;


                                    while (k < Cutting.SubNodesCutting.Count)
                                    {
                                        string mat = Cutting.SubNodesCutting[k].cRefference;

                                        string ItemInList = Cutting.SubNodesCutting[k].cRefference + " " + Cutting.SubNodesCutting[k].cDescription + " " + Cutting.SubNodesCutting[k].cMaterialRefference;
                                        string NewItem = Refference + " Заготовка " + Description + " " + MaterialRefference;

                                        if (ItemInList == NewItem)
                                        {
                                            Cutting.SubNodesCutting[k].cQty = Cutting.SubNodesCutting[k].cQty + TotalQty;

                                            isInBom = true;
                                            break;
                                        }
                                        k++;
                                    }

                                    if (!isInBom)
                                    {
                                        Cutting.SubNodesCutting.Add(new bomCutting()
                                        {
                                            cRefference = Refference,
                                            cDescription = "Заготовка " + Description,
                                            cQty = TotalQty,
                                            cSWOODCP_PanelLengthWithoutEdge = PanelLength,
                                            cSWOODCP_PanelWidthWithoutEdge = PanelWidth,
                                            cGrain = Grain,
                                            cMaterialRefference = MaterialRefference

                                        });
                                    }
                                }
                            }

                            l++;
                        }

                    }

                    CuttingCalculation(CalcBom[n].SubNodes, (int)CalcBom[n].dlevel, arraySize);
                }


            }

            catch (COMException ex)
            {
                MessageBox.Show("MatCalculation HRESULT = 0x" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("MatCalculation " + ex.Message);
            }

        }
        private void PartsCalculation(List<BOM> CalcBom, int level, int arraySize)
        {
            try
            {

                ItemBom++;

                int n;
                string MaterialRefference = string.Empty;

                int TotalQty = 0;
                bool billet = false;

                for (n = 0; n < CalcBom.Count; n++)
                {
                    MaterialRefference = CalcBom[n].dCoreStockMaterial;
                    billet = CalcBom[n].dBillet;

                    Debug.Print(CalcBom[n].dNameComponent + " " + CalcBom[n].dCoreStockMaterial);

                    if (CalcBom[n].dNameComponent.Contains("Полка_Frame_01.99.98.Тест_1_1_Полка"))
                        Console.WriteLine(CalcBom[n].dNameComponent);


                    strMSG = "Формирование cписка деталей \n" + CalcBom[n].dNameComponent + "\n";
                    _worker.ReportProgress(Convert.ToInt32(((decimal)ItemBom / (decimal)arraySize) * 100));

                    string Refference = CalcBom[n].fRefference;
                    string Description = CalcBom[n].fDescription;

                    switch (level + 1)
                    {
                        case 1:
                            QtyLevel2 = 0;
                            QtyLevel4 = 0;
                            QtyLevel3 = 0;
                            QtyLevel5 = 0;
                            QtyLevel1 = CalcBom[n].dQty;
                            TotalQty = QtyLevel1;
                            break;
                        case 2:
                            QtyLevel3 = 0;
                            QtyLevel4 = 0;
                            QtyLevel5 = 0;
                            QtyLevel2 = CalcBom[n].dQty * QtyLevel1;
                            TotalQty = QtyLevel2;
                            break;
                        case 3:
                            QtyLevel4 = 0;
                            QtyLevel5 = 0;
                            QtyLevel3 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2;
                            TotalQty = QtyLevel3;
                            break;
                        case 4:
                            QtyLevel5 = 0;
                            QtyLevel4 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2 * QtyLevel3;
                            TotalQty = QtyLevel4;
                            break;
                        case 5:
                            QtyLevel5 = CalcBom[n].dQty * QtyLevel1 * QtyLevel2 * QtyLevel3 * QtyLevel4;
                            TotalQty = QtyLevel5;
                            break;
                    }


                    if (MaterialRefference != null && MaterialRefference != "")
                    {

                        if (Parts.SubNodesParts.Count == 0)
                        {
                            Parts.SubNodesParts.Add(new bomParts()
                            {
                                fSupplierRefference = CalcBom[n].dSWOODCP_Ext_Core_Supplier_Reference,
                                dSWOODCP_Ext_Core_BOARDL = CalcBom[n].dSWOODCP_Ext_Core_BOARDL,
                                dMaterialType = CalcBom[n].dMaterialType,
                                dSWOODCP_PanelAngleInFrontView = CalcBom[n].dSWOODCP_PanelAngleInFrontView,
                                fRefference = Refference,
                                fDescription = Description,
                                dQty = TotalQty,
                                dSWOODCP_PanelLength = CalcBom[n].dSWOODCP_PanelLength,
                                dSWOODCP_PanelWidth = CalcBom[n].dSWOODCP_PanelWidth,
                                dSWOODCP_PanelThickness = CalcBom[n].dSWOODCP_PanelThickness,
                                dCoreStockMaterial = MaterialRefference,
                                dBillet = billet,
                                dSWOODCP_Layer0StockLength = CalcBom[n].dSWOODCP_Layer0StockLength,
                                dSWOODCP_Layer1StockLength = CalcBom[n].dSWOODCP_Layer1StockLength,
                                dSWOODCP_Layer2StockLength = CalcBom[n].dSWOODCP_Layer2StockLength,
                                dSWOODCP_Layer3StockLength = CalcBom[n].dSWOODCP_Layer3StockLength,
                                dSWOODCP_Layer4StockLength = CalcBom[n].dSWOODCP_Layer4StockLength,
                                dSWOODCP_Layer5StockLength = CalcBom[n].dSWOODCP_Layer5StockLength,
                                dSWOODCP_Layer6StockLength = CalcBom[n].dSWOODCP_Layer6StockLength,
                                dSWOODCP_Layer0StockWidth = CalcBom[n].dSWOODCP_Layer0StockWidth,
                                dSWOODCP_Layer1StockWidth = CalcBom[n].dSWOODCP_Layer1StockWidth,
                                dSWOODCP_Layer2StockWidth = CalcBom[n].dSWOODCP_Layer2StockWidth,
                                dSWOODCP_Layer3StockWidth = CalcBom[n].dSWOODCP_Layer3StockWidth,
                                dSWOODCP_Layer4StockWidth = CalcBom[n].dSWOODCP_Layer4StockWidth,
                                dSWOODCP_Layer5StockWidth = CalcBom[n].dSWOODCP_Layer5StockWidth,
                                dSWOODCP_Layer6StockWidth = CalcBom[n].dSWOODCP_Layer6StockWidth,
                                dSWOODCP_Layer0StockThickness = CalcBom[n].dSWOODCP_Layer0StockThickness,
                                dSWOODCP_Layer1StockThickness = CalcBom[n].dSWOODCP_Layer1StockThickness,
                                dSWOODCP_Layer2StockThickness = CalcBom[n].dSWOODCP_Layer2StockThickness,
                                dSWOODCP_Layer3StockThickness = CalcBom[n].dSWOODCP_Layer3StockThickness,
                                dSWOODCP_Layer4StockThickness = CalcBom[n].dSWOODCP_Layer4StockThickness,
                                dSWOODCP_Layer5StockThickness = CalcBom[n].dSWOODCP_Layer5StockThickness,
                                dSWOODCP_Layer6StockThickness = CalcBom[n].dSWOODCP_Layer6StockThickness,
                                dSWOODCP_Layer0StockMaterial = CalcBom[n].dSWOODCP_Layer0StockMaterial,
                                dSWOODCP_Layer1StockMaterial = CalcBom[n].dSWOODCP_Layer1StockMaterial,
                                dSWOODCP_Layer2StockMaterial = CalcBom[n].dSWOODCP_Layer2StockMaterial,
                                dSWOODCP_Layer3StockMaterial = CalcBom[n].dSWOODCP_Layer3StockMaterial,
                                dSWOODCP_Layer4StockMaterial = CalcBom[n].dSWOODCP_Layer4StockMaterial,
                                dSWOODCP_Layer5StockMaterial = CalcBom[n].dSWOODCP_Layer5StockMaterial,
                                dSWOODCP_Layer6StockMaterial = CalcBom[n].dSWOODCP_Layer6StockMaterial,
                                dSWOODCP_EdgeBackMaterial = CalcBom[n].dSWOODCP_EdgeBackMaterial,
                                dSWOODCP_EdgeFrontMaterial = CalcBom[n].dSWOODCP_EdgeFrontMaterial,
                                dSWOODCP_EdgeLeftMaterial = CalcBom[n].dSWOODCP_EdgeLeftMaterial,
                                dSWOODCP_EdgeRightMaterial = CalcBom[n].dSWOODCP_EdgeRightMaterial
                            });

                        }
                        else
                        {
                            int k = 0;
                            bool isInBom = false;

                            while (k < Parts.SubNodesParts.Count)
                            {
                                string mat = Parts.SubNodesParts[k].fRefference;

                                if (Refference == mat)
                                {
                                    Parts.SubNodesParts[k].dQty = Parts.SubNodesParts[k].dQty + TotalQty;
                                    isInBom = true;
                                    break;
                                }
                                k++;
                            }

                            if (!isInBom)
                            {
                                Parts.SubNodesParts.Add(new bomParts()
                                {
                                    fSupplierRefference = CalcBom[n].dSWOODCP_Ext_Core_Supplier_Reference,
                                    dSWOODCP_Ext_Core_BOARDL = CalcBom[n].dSWOODCP_Ext_Core_BOARDL,
                                    dMaterialType = CalcBom[n].dMaterialType,
                                    dSWOODCP_PanelAngleInFrontView = CalcBom[n].dSWOODCP_PanelAngleInFrontView,
                                    fRefference = Refference,
                                    fDescription = Description,
                                    dSWOODCP_PanelLength = CalcBom[n].dSWOODCP_PanelLength,
                                    dSWOODCP_PanelWidth = CalcBom[n].dSWOODCP_PanelWidth,
                                    dSWOODCP_PanelThickness = CalcBom[n].dSWOODCP_PanelThickness,
                                    dCoreStockMaterial = MaterialRefference,
                                    dQty = TotalQty,
                                    dBillet = billet,
                                    dSWOODCP_Layer0StockLength = CalcBom[n].dSWOODCP_Layer0StockLength,
                                    dSWOODCP_Layer1StockLength = CalcBom[n].dSWOODCP_Layer1StockLength,
                                    dSWOODCP_Layer2StockLength = CalcBom[n].dSWOODCP_Layer2StockLength,
                                    dSWOODCP_Layer3StockLength = CalcBom[n].dSWOODCP_Layer3StockLength,
                                    dSWOODCP_Layer4StockLength = CalcBom[n].dSWOODCP_Layer4StockLength,
                                    dSWOODCP_Layer5StockLength = CalcBom[n].dSWOODCP_Layer5StockLength,
                                    dSWOODCP_Layer6StockLength = CalcBom[n].dSWOODCP_Layer6StockLength,
                                    dSWOODCP_Layer0StockWidth = CalcBom[n].dSWOODCP_Layer0StockWidth,
                                    dSWOODCP_Layer1StockWidth = CalcBom[n].dSWOODCP_Layer1StockWidth,
                                    dSWOODCP_Layer2StockWidth = CalcBom[n].dSWOODCP_Layer2StockWidth,
                                    dSWOODCP_Layer3StockWidth = CalcBom[n].dSWOODCP_Layer3StockWidth,
                                    dSWOODCP_Layer4StockWidth = CalcBom[n].dSWOODCP_Layer4StockWidth,
                                    dSWOODCP_Layer5StockWidth = CalcBom[n].dSWOODCP_Layer5StockWidth,
                                    dSWOODCP_Layer6StockWidth = CalcBom[n].dSWOODCP_Layer6StockWidth,
                                    dSWOODCP_Layer0StockThickness = CalcBom[n].dSWOODCP_Layer0StockThickness,
                                    dSWOODCP_Layer1StockThickness = CalcBom[n].dSWOODCP_Layer1StockThickness,
                                    dSWOODCP_Layer2StockThickness = CalcBom[n].dSWOODCP_Layer2StockThickness,
                                    dSWOODCP_Layer3StockThickness = CalcBom[n].dSWOODCP_Layer3StockThickness,
                                    dSWOODCP_Layer4StockThickness = CalcBom[n].dSWOODCP_Layer4StockThickness,
                                    dSWOODCP_Layer5StockThickness = CalcBom[n].dSWOODCP_Layer5StockThickness,
                                    dSWOODCP_Layer6StockThickness = CalcBom[n].dSWOODCP_Layer6StockThickness,
                                    dSWOODCP_Layer0StockMaterial = CalcBom[n].dSWOODCP_Layer0StockMaterial,
                                    dSWOODCP_Layer1StockMaterial = CalcBom[n].dSWOODCP_Layer1StockMaterial,
                                    dSWOODCP_Layer2StockMaterial = CalcBom[n].dSWOODCP_Layer2StockMaterial,
                                    dSWOODCP_Layer3StockMaterial = CalcBom[n].dSWOODCP_Layer3StockMaterial,
                                    dSWOODCP_Layer4StockMaterial = CalcBom[n].dSWOODCP_Layer4StockMaterial,
                                    dSWOODCP_Layer5StockMaterial = CalcBom[n].dSWOODCP_Layer5StockMaterial,
                                    dSWOODCP_Layer6StockMaterial = CalcBom[n].dSWOODCP_Layer6StockMaterial,
                                    dSWOODCP_EdgeBackMaterial = CalcBom[n].dSWOODCP_EdgeBackMaterial,
                                    dSWOODCP_EdgeFrontMaterial = CalcBom[n].dSWOODCP_EdgeFrontMaterial,
                                    dSWOODCP_EdgeLeftMaterial = CalcBom[n].dSWOODCP_EdgeLeftMaterial,
                                    dSWOODCP_EdgeRightMaterial = CalcBom[n].dSWOODCP_EdgeRightMaterial
                                });
                            }
                        }
                    }



                    PartsCalculation(CalcBom[n].SubNodes, (int)CalcBom[n].dlevel, arraySize);
                }


            }

            catch (COMException ex)
            {
                MessageBox.Show("MatCalculation HRESULT = 0x" + ex.ErrorCode.ToString("X") + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("MatCalculation " + ex.Message);
            }

        }
    }
}
