using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Learning
{
    [Transaction(TransactionMode.Manual)]
    public class MasterCommand : IExternalCommand
    {
        public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
        {
            var uidoc = commandData.Application.ActiveUIDocument;
            var doc = uidoc.Document;

            //create a floor plan with name Floor Plan-01

            var activeview = doc.ActiveView;

            var viewFamilyTypeid = activeview.GetTypeId();

            var lvlid = activeview.GenLevel.Id;

            TaskDialog.Show("Message", viewFamilyTypeid.ToString());

            using (Transaction trans = new Transaction(doc,"Create floor Plan"))
            {
                trans.Start();
                ViewPlan.Create(doc, viewFamilyTypeid, lvlid).Name = "Saeed Plan";
                trans.Commit();
            }
            return Result.Succeeded;
        }
    }
}
