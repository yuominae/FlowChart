using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace FlowChartDNA
{
    public class ExcelConnectorList<T> : List<T> where T : ExcelConnector
    {
        /// <summary>
        /// Empty constructor
        /// </summary>
        public ExcelConnectorList()
        {
        }

        /// <summary>
        /// Copies the list to a new list
        /// </summary>
        /// <param name="List"></param>
        public void CopyTo(List<T> List)
        {
            foreach (T thisExcelConnector in this)
                List.Add(thisExcelConnector);
        }

        /// <summary>
        /// Calculates the interconnectivities between the ExcelConnectors stored in the list
        /// </summary>
        public void DetermineConnectivities()
        {
            ExcelConnectorList<T> tempList = new ExcelConnectorList<T>();

            this.CopyTo(tempList);
            while (tempList.Count > 0)
            {
                foreach (T thisConnector in this)
                    if (tempList[0].Name != thisConnector.Name)
                    {
                        if (tempList[0].StartShape.Name == thisConnector.EndShape.Name && tempList[0].StartSite == thisConnector.EndSite)
                            thisConnector.IncrementConnectionCount(+1, ConnectorEnd.End);
                        if (tempList[0].EndShape.Name == thisConnector.StartShape.Name && tempList[0].EndSite == thisConnector.StartSite)
                            thisConnector.IncrementConnectionCount(+1, ConnectorEnd.Begin);
                    }
                tempList.RemoveAt(0);
            }
        }

        /// <summary>
        /// Checks if the specified connector is still connected to other connectors and removes it if it isn't
        /// </summary>
        /// <param name="Connector">The connector to check</param>
        public void RemoveIfUnconnected(ExcelConnector Connector)
        {
            if (Connector.ConnectorsIn == 0 && Connector.ConnectorsOut == 0)
                this.Remove((T)Connector);
        }

        /// <summary>
        /// Gathers all the connectors in the chain containing the specified ExcelConnector
        /// </summary>
        /// <param name="Connector">The ExcelConnector from which to identify the chain</param>
        /// <returns>The connectors in the chain as an ExcelConnectorList</returns>
        public ExcelConnectorList<T> GatherConnectorChain(ExcelConnector Connector)
        {
            ExcelConnectorList<T> connectorGroup = new ExcelConnectorList<T>();
            ExcelConnector? nextConnector;

            connectorGroup.Add((T)Connector);
            //Gather preceding connectors
            while ((nextConnector = GetNextConnector(Connector, FlowDirection.Upstream)) != null)
            {
                Connector = nextConnector;
                connectorGroup.Insert(0, (T)Connector);
            }

            //Gather following connectors
            Connector = connectorGroup.Last<T>();
            while ((nextConnector = GetNextConnector(Connector, FlowDirection.DownStream)) != null)
            {
                Connector = nextConnector;
                connectorGroup.Add((T)Connector);
            }

            return connectorGroup;
        }

        /// <summary>
        /// Gets the next connector after the connector specified in the direction specified
        /// </summary>
        /// <param name="currentConnector">The connector for which to get the next connector</param>
        /// <param name="Direction">The direction in which to look for the next connector</param>
        /// <returns>The next connector as ExcelConnector</returns>
        public ExcelConnector? GetNextConnector(ExcelConnector currentConnector, FlowDirection Direction)
        {
            foreach (T thisConnector in this)
                switch (Direction)
                {
                    case FlowDirection.Upstream:
                        if (currentConnector.StartShape.Name == thisConnector.EndShape.Name && currentConnector.StartSite == thisConnector.EndSite)
                            return thisConnector;
                        break;
                    case FlowDirection.DownStream:
                        if (currentConnector.EndShape.Name == thisConnector.StartShape.Name && currentConnector.EndSite == thisConnector.StartSite)
                            return thisConnector;
                        break;
                }

            return null;
        }
    }
}