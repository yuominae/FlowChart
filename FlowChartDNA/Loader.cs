using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ExcelDna.Integration;
using FlowChartBuilder;
using Excel = Microsoft.Office.Interop.Excel;

namespace FlowChartDNA
{
    public class Loader
    {
        [ExcelCommand(MenuName = "FlowChartDNA", MenuText = "Flow chart builder")]
        public static void LoadFlowChartBuilder()
        {
            FlowChartBuildInterface flowChartBuildInterface = new FlowChartBuildInterface((Excel.Application)ExcelDnaUtil.Application);
            flowChartBuildInterface.Show();
        }
    }
}