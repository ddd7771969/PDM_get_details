using EPDM.Interop.epdm;
using System.Collections.Generic;
using System.ComponentModel;


namespace SenderMail
{
    public class BOM
    {

        public BOM()
        {
            this.SubNodes = new List<BOM>();
        }

        public string fDescription { get; set; }
        public string fSupplierRefference { get; set; }
        public string fRefference { get; set; }
        public string dMaterialType { get; set; }     
        public string dCoreStockMaterial { get; set; }
        public int dSWOODCP_Ext_Core_BOARDL { get; set; }
        public double dSquare { get; set; }
        public int dQty { get; set; }
        public string dNameComponent { get; set; }    
        public bool dBillet {  get; set; }//склейка
        public int dlevel { get; set; }
        public string dConfig { get; set; }

        public int dLayerQty { get; set; }
        public string  SWOOD_TYPE { get; set; }
        public string Supplier { get; set; }
        public string Hyperlink { get; set; }
        public string dSWOODCP_PanelAngleInFrontView { get; set; }
        public string dSWOODCP_Layer0StockMaterial { get; set; }
        public string dSWOODCP_Layer1StockMaterial { get; set; }
        public string dSWOODCP_Layer2StockMaterial { get; set; }
        public string dSWOODCP_Layer3StockMaterial { get; set; }
        public string dSWOODCP_Layer4StockMaterial { get; set; }
        public string dSWOODCP_Layer5StockMaterial { get; set; }
        public string dSWOODCP_Layer6StockMaterial { get; set; }
        public string dSWOODCP_Layer7StockMaterial { get; set; }


        public double dSWOODCP_PanelLength { get; set; }
   
        public double dSWOODCP_Layer0StockLength { get; set; }
        public double dSWOODCP_Layer1StockLength { get; set; }
        public double dSWOODCP_Layer2StockLength { get; set; }
        public double dSWOODCP_Layer3StockLength { get; set; }
        public double dSWOODCP_Layer4StockLength { get; set; }
        public double dSWOODCP_Layer5StockLength { get; set; }
        public double dSWOODCP_Layer6StockLength { get; set; }
        public double dSWOODCP_Layer7StockLength { get; set; }

        public double dSWOODCP_PanelWidth { get; set; }
        public double dSWOODCP_Layer0StockWidth { get; set; }
        public double dSWOODCP_Layer1StockWidth { get; set; }
        public double dSWOODCP_Layer2StockWidth { get; set; }
        public double dSWOODCP_Layer3StockWidth { get; set; }
        public double dSWOODCP_Layer4StockWidth { get; set; }
        public double dSWOODCP_Layer5StockWidth { get; set; }
        public double dSWOODCP_Layer6StockWidth { get; set; }
        public double dSWOODCP_Layer7StockWidth { get; set; }

        public double dSWOODCP_PanelThickness { get; set; }

        public double dSWOODCP_Layer0StockThickness { get; set; }
        public double dSWOODCP_Layer1StockThickness { get; set; }
        public double dSWOODCP_Layer2StockThickness { get; set; }
        public double dSWOODCP_Layer3StockThickness { get; set; }
        public double dSWOODCP_Layer4StockThickness { get; set; }
        public double dSWOODCP_Layer5StockThickness { get; set; }
        public double dSWOODCP_Layer6StockThickness { get; set; }
        public double dSWOODCP_Layer7StockThickness { get; set; }


        public int dSWOODCP_Layer0Ext_Layers_Waste { get; set; }
        public int dSWOODCP_Layer1Ext_Layers_Waste { get; set; }
        public int dSWOODCP_Layer2Ext_Layers_Waste { get; set; }
        public int dSWOODCP_Layer3Ext_Layers_Waste { get; set; }
        public int dSWOODCP_Layer4Ext_Layers_Waste { get; set; }
        public int dSWOODCP_Layer5Ext_Layers_Waste { get; set; }
        public int dSWOODCP_Layer6Ext_Layers_Waste { get; set; }
        public int dSWOODCP_Layer7Ext_Layers_Waste { get; set; }

        public string dSWOODCP_Layer0Ext_Layers_Panel { get; set; }
        public string dSWOODCP_Layer1Ext_Layers_Panel { get; set; }
        public string dSWOODCP_Layer2Ext_Layers_Panel { get; set; }
        public string dSWOODCP_Layer3Ext_Layers_Panel { get; set; }
        public string dSWOODCP_Layer4Ext_Layers_Panel { get; set; }
        public string dSWOODCP_Layer5Ext_Layers_Panel { get; set; }
        public string dSWOODCP_Layer6Ext_Layers_Panel { get; set; }
        public string dSWOODCP_Layer7Ext_Layers_Panel { get; set; }
        public string dSWOODCP_Layer0Ext_Layers_Profile { get; set; }
        public string dSWOODCP_Layer1Ext_Layers_Profile { get; set; }
        public string dSWOODCP_Layer2Ext_Layers_Profile { get; set; }
        public string dSWOODCP_Layer3Ext_Layers_Profile { get; set; }
        public string dSWOODCP_Layer4Ext_Layers_Profile { get; set; }
        public string dSWOODCP_Layer5Ext_Layers_Profile { get; set; }
        public string dSWOODCP_Layer6Ext_Layers_Profile { get; set; }
        public string dSWOODCP_Layer7Ext_Layers_Profile { get; set; }

        public string dSWOODCP_CoreStockMaterialReference { get; set; }
        public string dSWOODCP_Layer0StockMaterialReference { get; set; }
        public string dSWOODCP_Layer1StockMaterialReference { get; set; }
        public string dSWOODCP_Layer2StockMaterialReference { get; set; }
        public string dSWOODCP_Layer3StockMaterialReference { get; set; }
        public string dSWOODCP_Layer4StockMaterialReference { get; set; }
        public string dSWOODCP_Layer5StockMaterialReference { get; set; }
        public string dSWOODCP_Layer6StockMaterialReference { get; set; }
        public string dSWOODCP_Layer7StockMaterialReference { get; set; }


        public string dSWOODCP_Ext_Core_Supplier_Reference { get; set; }
        public string dSWOODCP_Layer0Ext_Layers_Supplier_Reference { get; set; }
        public string dSWOODCP_Layer1Ext_Layers_Supplier_Reference { get; set; }
        public string dSWOODCP_Layer2Ext_Layers_Supplier_Reference { get; set; }
        public string dSWOODCP_Layer3Ext_Layers_Supplier_Reference { get; set; }
        public string dSWOODCP_Layer4Ext_Layers_Supplier_Reference { get; set; }
        public string dSWOODCP_Layer5Ext_Layers_Supplier_Reference { get; set; }
        public string dSWOODCP_Layer6Ext_Layers_Supplier_Reference { get; set; }
        public string dSWOODCP_Layer7Ext_Layers_Supplier_Reference { get; set; }


        public string dSWOODCP_Ext_Core_Grain { get; set; }
        public string dSWOODCP_Layer0Ext_Layers_Grain { get; set; }
        public string dSWOODCP_Layer1Ext_Layers_Grain { get; set; }
        public string dSWOODCP_Layer2Ext_Layers_Grain { get; set; }
        public string dSWOODCP_Layer3Ext_Layers_Grain { get; set; }
        public string dSWOODCP_Layer4Ext_Layers_Grain { get; set; }
        public string dSWOODCP_Layer5Ext_Layers_Grain { get; set; }
        public string dSWOODCP_Layer6Ext_Layers_Grain { get; set; }
        public string dSWOODCP_Layer7Ext_Layers_Grain { get; set; }


        public double cSWOODCP_PanelLengthWithoutEdge { get; set; }
        public double cSWOODCP_PanelWidthWithoutEdge { get; set; }


        public string dSWOODCP_EdgeBackMaterial { get; set; }
        public string dSWOODCP_EdgeFrontMaterial { get; set; }
        public string dSWOODCP_EdgeLeftMaterial { get; set; }
        public string dSWOODCP_EdgeRightMaterial { get; set; }



        public List<BOM> SubNodes { get; set; }

    }
    public class ObservableModel : INotifyPropertyChanged
    {
        #region INotifyPropertyChanged
        public event PropertyChangedEventHandler PropertyChanged;
        protected void OnPropertyChanged(string propertyName)
        {
            OnPropertyChanged(this, new PropertyChangedEventArgs(propertyName));
        }
        protected void OnPropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            this.PropertyChanged?.Invoke(sender, e);
        }
        #endregion
    }

}
