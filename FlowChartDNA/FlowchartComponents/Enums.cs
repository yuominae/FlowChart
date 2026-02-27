using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace FlowChartDNA
{
    #region Enums

    /// <summary>
    /// Specifies the end of a connector, either its beginning (Start) or end (End)
    /// </summary>
    public enum ConnectorEnd
    {
        Begin,
        End,
        Both
    }

    /// <summary>
    /// Specifies the direction to travel along a connector: Upstream goes towards the beginning, Downstream towards the end of the connector
    /// </summary>
    public enum FlowDirection
    {
        Upstream,
        DownStream
    }

    /// <summary>
    /// FlowChartConnector direction relative to a FlowChartElement.
    /// </summary>
    public enum ConnectorDirection
    {
        Incoming,
        Outgoing
    }

    /// <summary>
    /// Described the activity state of a flow chart element
    /// </summary>
    public enum ElementActivity
    {
        Yes,
        No
    }

    /// <summary>
    /// Describes teh validity state of a flow chart element
    /// </summary>
    public enum ElementValidity
    {
        Yes,
        No,
        NotSet
    }

    /// <summary>
    /// The position of FlowChartElements with regards to the current element
    /// </summary>
    public enum ElementOrder
    {
        Preceding,
        Following
    }

    #endregion Enums

    public static class FlowChartHelpers
    {
        public static Excel.Shape FindParentShape(Excel.Shape Shape)
        {
            while (Shape.ParentGroup != null)
                Shape = Shape.ParentGroup;

            return Shape;
        }
    }
}