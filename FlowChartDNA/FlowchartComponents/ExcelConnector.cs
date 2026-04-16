using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace FlowChartDNA
{
    /// <summary>
    /// Basic ExcelConnector object, conatins a connector and stores the connection count
    /// </summary>
    public class ExcelConnector
    {
        public Excel.Shape Connector;

        private int incoming = 0;
        private int outgoing = 0;

        /// <summary>
        /// The name of the Excel connector
        /// <summary>
        /// Basic ExcelConnector object, contains a connector and stores the connection count
        /// </summary>
            get { return Connector.Name; }
        }

        /// <summary>
        /// Number of connectors connecting INTO the current connector
        /// </summary>
        public int ConnectorsIn
        {
            get { return incoming; }
        }

        /// <summary>
        /// Number of connectors connecting AFTER the current connector
        /// </summary>
        public int ConnectorsOut
        {
            get { return outgoing; }
        }

        /// <summary>
        /// The site at which the connector is connected to the start shape
        /// </summary>
        public int StartSite
        {
            get { return Connector.ConnectorFormat.BeginConnectionSite; }
        }

        /// <summary>
        /// The site at which the connector connects on the end shape
        /// </summary>
        public int EndSite
        {
            get { return Connector.ConnectorFormat.EndConnectionSite; }
        }

        /// <summary>
        /// The shape the connector starts from
        /// </summary>
        public Excel.Shape StartShape
        {
            get { return Connector.ConnectorFormat.BeginConnectedShape; }
        }

        /// <summary>
        /// The shape the connector ends at
        /// </summary>
        public Excel.Shape EndShape
        {
            get { return Connector.ConnectorFormat.EndConnectedShape; }
        }

        /// <summary>
        /// Implements a new ExcelConnector
        /// </summary>
        /// <param name="NewConnector">The connector object from which to implement a new ExcelConnector</param>
        public ExcelConnector(Excel.Shape NewConnector)
        {
            Connector = NewConnector;
        }

        /// <summary>
        /// Increments the number of connections by the amount specified
        /// </summary>
        /// <param name="Increment">The amount to increment the connections by (+ve or -ve)</param>
        /// <param name="End">The end of the connector for which to increment the connection count</param>
        public void IncrementConnectionCount(int Increment, ConnectorEnd End)
        {
            switch (End)
            {
                case ConnectorEnd.Begin:
                    incoming = Math.Max(0, incoming + Increment);
                    break;
                case ConnectorEnd.End:
                    outgoing = Math.Max(0, outgoing + Increment);
                    break;
                case ConnectorEnd.Both:
                    incoming = Math.Max(0, incoming + Increment);
                    outgoing = Math.Max(0, outgoing + Increment);
                    break;
            }
        }

        /// <summary>
        /// Switch arrows on or off at the specified end of the connector
        /// </summary>
        /// <param name="End">The end of the connector at which to switch the arrows on or off</param>
        /// <param name="OnOff"></param>
        /// <param name="OnOff">Whether to show or hide the arrowheads</param>
        [Obsolete("This method is not currently implemented")]
        public void ShowArrows(ConnectorEnd End, bool OnOff)
        {
            // TODO: Implement arrowhead styling once Office interop support is confirmed
        }
    }
}