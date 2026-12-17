using System.Collections.Generic;

namespace SenderMail
{
    public class bomCutting
    {

        public bomCutting() 
        {
            SubNodesCutting = new List<bomCutting>();
        }

        public string cRefference { get; set; }
        public string cDescription{ get; set; }
        public int cQty { get; set; }
        public string cMaterialRefference { get; set; }
        public string cGrain { get; set; }                      
        public double cSWOODCP_PanelLengthWithoutEdge {  get; set; }
        public double cSWOODCP_PanelWidthWithoutEdge {  get; set; }
        public int cSWOODCP_Ext_Core_BOARDL { get; set; }


        public List<bomCutting> SubNodesCutting { get; set; }
    }
}
