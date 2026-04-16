using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using FlowChartDNA;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FlowChartBuilder
{
    /// <summary>
    /// Interaction logic for FlowChartBuilder.xaml
    /// </summary>
    public partial class FlowChartBuildInterface : Window
    {
        private Excel.Application excel { get; set; }
    public partial class FlowChartBuildInterface : Window
    {
        // Shape positioning constants
        private const int DefaultShapeX = 100;
        private const int DefaultShapeY = 100;
        private const int DefaultShapeWidth = 50;
        private const int DefaultShapeHeight = 50;

        private Excel.Application excel { get; set; }

        private Excel.Worksheet targetWorksheet { get; set; }

        private FlowChart flowChart { get; set; }

        public FlowChartBuildInterface(Excel.Application ExcelHandle)
        {
            InitializeComponent();

            this.excel = ExcelHandle;
                    public FlowChartBuildInterface(Excel.Application ExcelHandle)
                    {
                        if (ExcelHandle == null)
                            throw new ArgumentNullException(nameof(ExcelHandle), "Excel application instance cannot be null");

                        InitializeComponent();

                        this.excel = ExcelHandle;
            this.targetWorksheet = this.excel.ActiveSheet;
            this.flowChart = new FlowChart(this.targetWorksheet);

            this.excel.SheetBeforeRightClick += new Excel.AppEvents_SheetBeforeRightClickEventHandler(excel_SheetBeforeRightClick);
        }

        private void excel_SheetBeforeRightClick(object Sh, Excel.Range Target, ref bool Cancel)
        {
            // TODO: Implement context menu functionality for right-click operations
            Cancel = true;
        }

        private void btnAddStatementElement_Click(object sender, RoutedEventArgs e)
        {
            CreateChartElement(this.targetWorksheet.Shapes.AddShape(MsoAutoShapeType.msoShapeFlowchartProcess, DefaultShapeX, DefaultShapeY, DefaultShapeWidth, DefaultShapeHeight));
        }

        private void btnAddPredefinedProcessElement_Click(object sender, RoutedEventArgs e)
        {
            CreateChartElement(this.targetWorksheet.Shapes.AddShape(MsoAutoShapeType.msoShapeFlowchartPredefinedProcess, DefaultShapeX, DefaultShapeY, DefaultShapeWidth, DefaultShapeHeight));
        }

        private void CreateChartElement(Excel.Shape NewShape)
        {
            this.flowChart.AddElement(NewShape);
            this.UpdateElementList();
        }

        private void btnAddTerminatorElement_Click(object sender, RoutedEventArgs e)
        {
            Button button = (Button)sender;
            MsoAutoShapeType shapeType = MsoAutoShapeType.msoShapeRectangle;

            if (sender == this.btnAddTerminatorElement)
                shapeType = MsoAutoShapeType.msoShapeFlowchartTerminator;

            if (sender == this.btnAddDecisionElement)
                shapeType = MsoAutoShapeType.msoShapeFlowchartDecision;

            CreateChartElement(this.targetWorksheet.Shapes.AddShape(shapeType, DefaultShapeX, DefaultShapeY, DefaultShapeWidth, DefaultShapeHeight));
        }

        /// <summary>
        /// Update the list of elements which have been placed on the sheet
        /// </summary>
        private void UpdateElementList()
        {
            this.lsbElements.Items.Clear();

            foreach (FlowChartElement thisElement in this.flowChart.Elements)
                this.lsbElements.Items.Add(thisElement.Name);
        }
    }
}