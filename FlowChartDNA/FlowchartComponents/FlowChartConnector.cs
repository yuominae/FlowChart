using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;

namespace FlowChartDNA
{
    public class FlowChartConnector
    {
        public FlowChartElement StartFlowChartElement = null;
        public FlowChartElement EndFlowChartElement = null;

        public Color LineColorActive = Color.Black;
        public Color LineColorInactive = Color.LightGray;

        public Color TextColorActive = Color.Black;
        public Color TextColorInactive = Color.LightGray;

        public ExcelConnectorList<ExcelConnector> connectors = new ExcelConnectorList<ExcelConnector>();

        private bool initialising = true;
        private ElementActivity active = ElementActivity.No;

        /// <summary>
        /// The number of connectors composing the current connector
        /// </summary>
        public int Count
        {
            get { return connectors.Count; }
        }

        /// <summary>
        /// Gets or sets the active state of the FlowChartConnector
        /// </summary>
        public ElementActivity Active
        {
            get { return active; }
            set
            {
                active = value;
                if (!initialising)
                    Format();
            }
        }

        /// <summary>
        /// Instantiates a new FlowChartConnector from the ExcelConnectorList specified
        /// </summary>
        /// <param name="NewConnectorList">The ExcelConnectorList from which to instantiate the connector</param>
        public FlowChartConnector(ExcelConnectorList<ExcelConnector> NewConnectorList, ref FlowChartElement StartElement, ref FlowChartElement EndElement)
        {
            NewConnectorList.CopyTo(connectors);
        public FlowChartConnector(ExcelConnectorList<ExcelConnector> NewConnectorList, ref FlowChartElement StartElement, ref FlowChartElement EndElement)
        {
            if (NewConnectorList == null)
                throw new ArgumentNullException(nameof(NewConnectorList), "Connector list cannot be null");
            if (StartElement == null)
                throw new ArgumentNullException(nameof(StartElement), "Start element cannot be null");
            if (EndElement == null)
                throw new ArgumentNullException(nameof(EndElement), "End element cannot be null");

            NewConnectorList.CopyTo(connectors);

            StartFlowChartElement = StartElement;
            EndFlowChartElement = EndElement;

            StartFlowChartElement.AddConnector(this, ConnectorDirection.Outgoing);
            EndFlowChartElement.AddConnector(this, ConnectorDirection.Incoming);
            Format();

            initialising = false;
        }

        /// <summary>
        /// Adds a new connector to the list of connectors
        /// </summary>
        /// <param name="NewConnector">The new ExcelConnector to add</param>
        public void Add(ExcelConnector NewConnector)
        {
            //Check if connector is already in list or add to list
            foreach (ExcelConnector thisConnector in connectors)
                if (thisConnector.Name == NewConnector.Name)
                    return;
            connectors.Add(NewConnector);
        }

        /// <summary>
        /// Gets the first ExcelConnector of the current FlowChartConnector
        /// </summary>
        /// <returns></returns>
        public ExcelConnector FirstConnector()
        {
            foreach (ExcelConnector thisConnector in connectors)
                if (thisConnector.StartShape.Name == StartFlowChartElement.Name)
                    return thisConnector;
            return null;
        }

        /// <summary>
        /// Gets the last ExcelConnector of the current FlowChartConnector
        /// </summary>
        /// <returns></returns>
        public ExcelConnector LastConnector()
        {
            foreach (ExcelConnector thisConnector in connectors)
                if (thisConnector.EndShape.Name == EndFlowChartElement.Name)
                    return thisConnector;
            return null;
        }

        /// <summary>
        /// Returns the next ExcelConnector in the chain forming the FlowChartConnector
        /// </summary>
        /// <param name="thisConnector">The ExcelConnector for which the get the next ExcelConnector</param>
        /// <param name="Direction">The direction in which to get the next ExcelConnector</param>
        /// <returns>The next ExcelConnector</returns>
        public ExcelConnector GetNextConnector(ExcelConnector thisConnector, FlowDirection Direction)
        {
            return connectors.GetNextConnector(thisConnector, Direction);
        }

        /// <summary>
        /// Formats the current FlowChartConnector according to its activity and validity status
        /// </summary>
        public void Format()
        {
            switch (Active)
            {
                case ElementActivity.Yes:
                    ColorMe(LineColorActive, TextColorActive);
                    break;
                case ElementActivity.No:
                    ColorMe(LineColorInactive, TextColorInactive);
                    break;
            }
        }

        /// <summary>
        /// Formats the current FlowChartConnector according to the parameters passed
        /// </summary>
        /// <param name="LineColor">The line color of the connector</param>
        /// <param name="TextColor">The font color for the connector</param>
        public void ColorMe(Color LineColor, Color TextColor)
        {
            foreach (ExcelConnector thisConnector in connectors)
            {
                //if (LineColor != null)
                //    thisConnector.Connector.Line.ForeColor.RGB = Shared.ToRGB(LineColor);
                ////This part is very slow, so need to do something about this
                //if (TextColor != null)
                //{
                //    try
                //    {
                //        if (Shared.ShapeParentGroup(thisConnector.StartShape).Name != StartFlowChartElement.Name)
                //            thisConnector.StartShape.TextFrame.Characters().Font.Color = TextColor;
                //        if (Shared.ShapeParentGroup(thisConnector.EndShape).Name != EndFlowChartElement.Name)
                //            thisConnector.EndShape.TextFrame.Characters().Font.Color = TextColor;
                //    }
                //    catch
                //    {
                //    }
                //}
            }
        }

        /// <summary>
        /// Switches the arrows on the ExcelConnectors composing the FLowChartConnector on or off
        /// </summary>
        /// <param name="OnOff">true to switch the arrows on, false to switch them off</param>
        public void ShowDirections(bool OnOff)
        {
            foreach (ExcelConnector thisConnector in connectors)
            {
                //if (OnOff)
                //    thisConnector.ShowArrows(ConnectorEnd.End, OnOff);
                //else
                //    if (Shared.ShapeParentGroup(thisConnector.EndShape).Name != EndFlowChartElement.Name)
                //        thisConnector.ShowArrows(ConnectorEnd.End, OnOff);
            }
        }
    }
}