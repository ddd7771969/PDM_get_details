using System.Collections.Generic;

namespace SenderMail
{
    public class bomMaterials
    {

        public bomMaterials() 
        {
            this.SubNodesMaterials = new List<bomMaterials>();
        }


        public string bMaterialType { get; set; }
        public double bMaterialQty { get; set; }
        public string dMaterialName { get; set; }
        public string mSupplierRefference { get; set; }
        public string Hyperlink {  get; set; }
        public string Supplier {  get; set; }

        public List<bomMaterials> SubNodesMaterials { get; set; }
    }
}
