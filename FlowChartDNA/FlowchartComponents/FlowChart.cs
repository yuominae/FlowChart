using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FlowChartDNA
{
    public class FlowChart
    {
        public string MacroCode;
        public Excel.Worksheet WorkSheet;
        public List<FlowChartElement> Elements;

        private string status;

        public string Status
        {
            get
            {
                return status;
            }
            set
            {
                status = value;
                OnStatusChange(this, value);
            }
        }

        public delegate void StatusNotificationChangeDelegate(object sender, string Status);
        public event StatusNotificationChangeDelegate StatusChange;

        protected void OnStatusChange(object sender, string Status)
        {
            if (StatusChange != null)
                StatusChange(this, Status);
        }

        /// <summary>
        /// Returns the number of Elements in the flowChart
        /// </summary>
        public int Count
        {
            get { return Elements.Count; }
        }

        /// <summary>
        /// Initialises a new FlowChart object
        /// </summary>
        public FlowChart(Excel.Worksheet SheetToParse)
        {
            WorkSheet = SheetToParse;

            Elements = new List<FlowChartElement>();
        }

        /// <summary>
        /// Gets the FlowChartElement with the specified name
        /// </summary>
        /// <param name="ElementName">The name of the FlowChartElement to find</param>
        /// <returns>The FlowChartElement if it exists or null</returns>
        public FlowChartElement GetChartElement(string ElementName)
        {
            foreach (FlowChartElement thisElement in Elements)
                if (thisElement.Name == ElementName)
                    return thisElement;
            return null;
        }

        /// <summary>
        /// Gets the FlowChartElement with the specified name
        /// </summary>
        /// <param name="Element">The shape from the FlowChartElement to find</param>
        /// <returns>The FlowChartElement if it exists or null</returns>
        [Obsolete("This method is incomplete")]
        public FlowChartElement GetChartElement(Excel.Shape Element)
        {
            throw new NotImplementedException("This method is incomplete and should not be used");
        }

        /// <summary>
        /// Gets the FlowChartElement with the specified name or instantiates a new FlowChartElement from the shape and adds it to the chart
        /// </summary>
        /// <param name="Element">The shape from the FlowChartElement to find</param>
        /// <param name="Instantiate">Whether or not to instantiate a new FlowChartElement if the FlowChartElement does not exist yet</param>
        /// <returns>The new or existing FlowChartElement</returns>
        private FlowChartElement GetChartElement(Excel.Shape Element, bool Instantiate)
        {
            FlowChartElement chartElement = GetChartElement(FlowChartHelpers.FindParentShape(Element).Name);

            if (chartElement != null)
                return chartElement;
            else
                if (Instantiate)
                {
                    chartElement = new FlowChartElement(Element);
                    Elements.Add(chartElement);
                    return chartElement;
                }
            return null;
        }

        /// <summary>
        /// Adds the specified element to list of elements in the flowChart
        /// </summary>
        /// <param name="NewShape">The shape from which to instantiate a new element and which to add to the flow chart</param>
        /// <returns>True if the a new element was successfully instantiated, else false.</returns>
        public bool AddElement(Excel.Shape NewShape)
        {
            int count;
        public bool AddElement(Excel.Shape NewShape)
        {
            if (NewShape == null)
                throw new ArgumentNullException(nameof(NewShape), "Shape cannot be null");

            int count;

            //Count the number of elements of this type which have already been registered and name the shape accordingly
            count = this.Elements.Count(e => e.Type == NewShape.AutoShapeType);
            switch (NewShape.AutoShapeType)
            {
                case MsoAutoShapeType.msoShapeFlowchartTerminator:
                    NewShape.Name = "StartOrEnd_" + count;
                    break;
            }

            this.Elements.Add(new FlowChartElement(NewShape));

            if (this.Elements.Count(e => e.Name == NewShape.Name) > 0)
                return true;
            return false;
        }

        /// <summary>
        /// Parse the sheet specified and attempts to build the flowchart
        /// </summary>
        /// <param name="SheetToParse">The sheet to parse</param>
        /// <returns>true if a flowchart could be initiated from the shapes found in the sheet, otherwise false</returns>
        public void Build()
        {
            ExcelConnectorList<ExcelConnector> connectors = new ExcelConnectorList<ExcelConnector>();

            Status = "Starting";

            foreach (Excel.Shape thisShape in WorkSheet.Shapes)
                if (thisShape.Connector == MsoTriState.msoTrue)
                    connectors.Add(new ExcelConnector(thisShape));

            Status = "Found lots of connectors";

            if (connectors.Count > 0)
            {
                connectors.DetermineConnectivities();
                Elements.Clear();
                MakeChartElements(connectors);
            }

            Status = "Finished making the FlowChart";
        }

        /// <summary>
        /// Instantiates the chart elements from the connectors found in the sheet
        /// </summary>
        /// <param name="Connectors">The list of ExcelConnectors found in the sheet</param>
        private void MakeChartElements(ExcelConnectorList<ExcelConnector> Connectors)
        {
            ExcelConnectorList<ExcelConnector> connectorGroup;

            while (Connectors.Count > 0)
            {
                connectorGroup = Connectors.GatherConnectorChain(Connectors[0]);
                MakeChartConnector(connectorGroup);

                //Decrement connection counts and remove connectors which are not needed anymore
                foreach (ExcelConnector thisConnector in connectorGroup)
                {
                    thisConnector.IncrementConnectionCount(-1, ConnectorEnd.Both);
                    if (thisConnector.ConnectorsIn > 0)
                        break;
                    Connectors.RemoveIfUnconnected(thisConnector);
                }
                connectorGroup.Clear();
            }
        }

        /// <summary>
        /// Initialises a new FlowChartConnector from the specified ExcelConnectorList
        /// </summary>
        /// <param name="ConnectorList">The connector list from which to make a new FlowChartConnector</param>
        private void MakeChartConnector(ExcelConnectorList<ExcelConnector> ConnectorList)
        {
            FlowChartElement startElement = GetChartElement(ConnectorList[0].StartShape, true);
            FlowChartElement endElement = GetChartElement(ConnectorList.Last<ExcelConnector>().EndShape, true);
            FlowChartConnector newConnector = new FlowChartConnector(ConnectorList, ref startElement, ref endElement);
        }
    }
}