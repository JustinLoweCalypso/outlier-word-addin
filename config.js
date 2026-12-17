// Social Schedule Word add-in - settings. Nothing in here is secret (IDs only, no passwords or keys).
window.OUTLIER_CFG = {
  version: "1.2.2",
  // Entra app registration "Outlier Word Add-in" > Overview > Application (client) ID
  clientId: "e4d408bd-ad34-4156-a6f8-a6815bfba587",
  tenantId: "37b27ba9-89a4-44da-8127-c8a6a4fda716",
  // Outlier Comms SharePoint site (Graph site id)
  siteId: "calypsosolutions.sharepoint.com,88fb81af-9d67-449f-932b-0063c88f60a5,5a5ffc6a-ae32-4dee-b778-8cb26cbd6aab",
  listName: "Word Pending Notes",
  scopes: ["https://graph.microsoft.com/Sites.Selected", "https://graph.microsoft.com/User.Read"],
  pollSeconds: 60,
  // only docs whose name contains this get the panel opening by itself
  scheduleNamePattern: /social schedule/i
};
