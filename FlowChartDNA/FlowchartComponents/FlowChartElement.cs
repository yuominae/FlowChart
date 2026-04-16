using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FlowChartDNA
{
    public class FlowChartElement
    {
        public List<FlowChartConnector> ConnectorsIn { get; set; }

        public List<FlowChartConnector> ConnectorsOut { get; set; }

        public List<FlowChartElement> ElementsPreceding { get; set; }

        public List<FlowChartElement> ElementsFollowing { get; set; }

        public Color BackgroundColorActive = Color.White;
        public Color BackgroundColorInactive = Color.White;
        public Color BackgroundColorValid = Color.Green;
        public Color BackgroundColorInvalid = Color.Red;

        public Color BorderColorActive = Color.Black;
        public Color BorderColorInactive = Color.LightGray;

        public Color TextColorActive = Color.Black;
        public Color TextColorInactive = Color.LightGray;

        /// <summary>
        /// Backing shape for the element
        /// </summary>
        public Excel.Shape shape { get; private set; }

        /// <summary>
        /// The name of the shape associated with the FlowChartElement
        /// </summary>
        public string Name
        {
            get
            {
                return shape.Name;
            }
            set
            {
                shape.Name = value;
            }
        }

        public MsoAutoShapeType Type
        {
            get
            {
                return this.shape.AutoShapeType;
            }
        }

        /// <summary>
        /// Gets or sets the validity status of this element
        /// </summary>
        public ElementValidity Valid { get; set; }

        /// <summary>
        /// Instantiates a new FLowChartElement from the ExcelShape
        /// </summary>
        /// <param name="NewShape">The new shape from which to instantiate the element</param>
        public FlowChartElement(Excel.Shape NewShape)
        {
            //Set as backing shape and rename
            this.shape = NewShape;
                    public FlowChartElement(Excel.Shape NewShape)
                    {
                        if (NewShape == null)
                            throw new ArgumentNullException(nameof(NewShape), "Shape cannot be null");

                        //Set as backing shape and rename
                        this.shape = NewShape;
            this.shape.Name = shape.Name.Replace(" ", "_");

            //Initialise lists
            this.ConnectorsIn = new List<FlowChartConnector>();
            this.ConnectorsOut = new List<FlowChartConnector>();
            this.ElementsPreceding = new List<FlowChartElement>();
            this.ElementsFollowing = new List<FlowChartElement>();
        }

        /// <summary>
        /// Add a new FlowChartConnector to the list of connectors of the element
        /// </summary>
        /// <param name="NewConnector">The new FlowChartConnector to add</param>
        /// <param name="Direction">The direction of the connector relative to the element</param>
        public void AddConnector(FlowChartConnector NewConnector, ConnectorDirection Direction)
        {
            switch (Direction)
            {
                case ConnectorDirection.Incoming:
                    ConnectorsIn.Add(NewConnector);
                    ElementsPreceding.Add(NewConnector.StartFlowChartElement);
                    break;
                case ConnectorDirection.Outgoing:
                    ConnectorsOut.Add(NewConnector);
                    ElementsFollowing.Add(NewConnector.EndFlowChartElement);
                    break;
            }
        }

        /// <summary>
        /// Deactivates the elements which come after this one in the flow chart
        /// </summary>
        /// <param name="Cascade">Whether to recursively deactive elements which are lower down than the current element</param>
        public void DeactivateDependents(bool Cascade)
        {
            foreach (FlowChartConnector thisConnector in ConnectorsOut)
            {
                //thisConnector.Active = ElementActivity.No;
                //thisConnector.EndFlowChartElement.active = ElementActivity.No;
                if (Cascade)
                    thisConnector.EndFlowChartElement.DeactivateDependents(Cascade);
            }
        }

        /// <summary>
        /// Assigns the specified macro to the shape contained in the FlowChartElement
        /// </summary>
        /// <param name="MacroName">The name of the macro as string</param>
        public void AssignMacro(string MacroName)
        {
            shape.OnAction = MacroName;
        }

        /// <summary>
        /// Formats that shape according to its activity status
        /// </summary>
        public void Format()
        {
            //switch (Active)
            //{
            //    case ElementActivity.Yes:
            //        switch (Valid)
            //        {
            //            case ElementValidity.Yes:
            //                ColorMe(BackgroundColorValid, BorderColorActive, TextColorActive);
            //                break;
            //            case ElementValidity.No:
            //                ColorMe(BackgroundColorInvalid, BorderColorActive, TextColorActive);
            //                break;
            //            case ElementValidity.NotSet:
            //                ColorMe(BackgroundColorActive, BorderColorActive, TextColorActive);
            //                break;
            //        }
            //        break;
            //    case ElementActivity.No:
            //        ColorMe(BackgroundColorInactive, BorderColorInactive, TextColorInactive);
            //        break;
            //}
        }

        /// <summary>
        /// Colors the specified group of dependent FlowChartElements
        /// </summary>
        /// <param name="Order">The position of the dependent elements in the hierarcy of the flowchart with respect to the current element</param>
        public void FormatDependents(ElementOrder Order)
        {
            switch (Order)
            {
                case ElementOrder.Preceding:
                    foreach (FlowChartElement thisElement in ElementsPreceding)
                        thisElement.Format();
                    break;
                case ElementOrder.Following:
                    foreach (FlowChartElement thisElement in ElementsFollowing)
                        thisElement.Format();
                    break;
            }
        }

        /// <summary>
        /// Colors the various parts of thsi shape in the colors specified
        /// </summary>
        /// <param name="FillColor">The color for the fill (null if unchanged)</param>
        /// <param name="BorderColor">The color for the boder (null if unchanged)</param>
        /// <param name="FontColor">The color for the font (null if unchanged)</param>
        public void ColorMe(Color FillColor, Color BorderColor, Color FontColor)
        {
            if (FillColor != null)
                //shape.Fill.ForeColor.RGB = Shared.ToRGB(FillColor);

                if (BorderColor != null)
                    //shape.Line.ForeColor.RGB = Shared.ToRGB(BorderColor);

                    if (FontColor != null)
                    {
                        //Try - catch stucture needed as error thrown if the shape does not contain text
                        try
                        {
                            //shape.TextFrame.Characters().Font.Color = Shared.ToRGB(FontColor);
                        }
                        catch
                        {
                        }
                    }
        }

        /// <summary>
        /// Colors the specified group of dependent FlowChartElements
        /// </summary>
        /// <param name="Order">The position of the dependent elements in the hierarcy of the flowchart with respect to the current element</param>
        /// <param name="FillColor">The color for the fill (null if unchanged)</param>
        /// <param name="BorderColor">The color for the boder (null if unchanged)</param>
        /// <param name="FontColor">The color for the font (null if unchanged)</param>
        public void ColorDependents(ElementOrder Order, Color FillColor, Color BorderColor, Color FontColor)
        {
            switch (Order)
            {
                case ElementOrder.Preceding:
                    foreach (FlowChartElement thisElement in ElementsPreceding)
                        thisElement.ColorMe(FillColor, BorderColor, FontColor);
                    break;
                case ElementOrder.Following:
                    foreach (FlowChartElement thisElement in ElementsFollowing)
                        thisElement.ColorMe(FillColor, BorderColor, FontColor);
                    break;
            }
        }

        /// <summary>
        /// Formats the specified connector group according to its activity and validity status
        /// </summary>
        /// <param name="ConnectorDirection">The direction of the connectors to format</param>
        public void FormatConnectors(ConnectorDirection ConnectorDirection)
        {
            switch (ConnectorDirection)
            {
                case ConnectorDirection.Incoming:
                    foreach (FlowChartConnector thisConnector in ConnectorsIn)
                        thisConnector.Format();
                    break;
                case ConnectorDirection.Outgoing:
                    foreach (FlowChartConnector thisConnector in ConnectorsOut)
                        thisConnector.Format();
                    break;
            }
        }

        /// <summary>
        /// Formats the specified connector group
        /// </summary>
        /// <param name="ConnectorDirection">The direction of the group of connectors to format</param>
        /// <param name="LineColor">The color to format the line in</param>
        /// <param name="FontColor">The color to format the font in</param>
        public void FormatConnectors(ConnectorDirection ConnectorDirection, Color LineColor, Color FontColor)
        {
            switch (ConnectorDirection)
            {
                case ConnectorDirection.Incoming:
                    foreach (FlowChartConnector thisConnector in ConnectorsIn)
                        thisConnector.ColorMe(LineColor, FontColor);
                    break;
                case ConnectorDirection.Outgoing:
                    foreach (FlowChartConnector thisConnector in ConnectorsOut)
                        thisConnector.ColorMe(LineColor, FontColor);
                    break;
            }
        }

        /// <summary>
        /// Shows the connector directions for the group of directors specified for the element specified
        /// </summary>
        /// <param name="Direction">The direction of the group of connectors for which to turn on directions</param>
        /// <param name="OnOff">True to turn connections on, flase to turn them off</param>
        public void ShowConnectorDirections(ConnectorDirection Direction, bool OnOff)
        {
            switch (Direction)
            {
                case ConnectorDirection.Incoming:
                    foreach (FlowChartConnector thisConnector in ConnectorsIn)
                        thisConnector.ShowDirections(OnOff);
                    break;
                case ConnectorDirection.Outgoing:
                    foreach (FlowChartConnector thisConnector in ConnectorsOut)
                        thisConnector.ShowDirections(OnOff);
                    break;
            }
        }
    }
}