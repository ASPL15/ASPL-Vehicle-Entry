// EDIT THE VALUES BELOW, then upload this folder to GitHub Pages (steps are in SETUP.md).
//
// CLIENT_ID       : "Application (client) ID" of the app registration in Microsoft Entra (SETUP.md, part 2).
// TENANT_ID       : "Directory (tenant) ID" of the ASPL Microsoft 365 tenant.
// SHAREPOINT_HOST : your SharePoint address without https://, for example  aspl.sharepoint.com
// SITE_PATH       : the site that holds the data, for example  /sites/GateEntry
// LIBRARY         : document library name. Leave empty to use the site's default library ("Documents").
// ROOT_FOLDER     : folder inside the library. Created automatically on the first save.
// WORKBOOK_NAME   : Excel log inside ROOT_FOLDER. Created automatically on the first save.
// TIME_ZONE       : used for the date folders and the "Received (local)" column.
// REQUIRED_SLOTS  : items that must be added before saving. Choose from: front, back, top, left, right, challan, video.
window.APP_CONFIG = {
  CLIENT_ID: 'f57c0b68-4be0-4046-bc2c-058767b329fa',
  TENANT_ID: 'b5481221-ba05-4350-b6cb-619c8d17704b',
  SHAREPOINT_HOST: 'aagamstainless.sharepoint.com',
  SITE_PATH: '/sites/GateEntry',
  LIBRARY: '',
  ROOT_FOLDER: 'Gate Entry',
  WORKBOOK_NAME: 'ASPL_Vehicle_Entries.xlsx',
  TIME_ZONE: 'Asia/Kolkata',
  REQUIRED_SLOTS: ['front', 'back', 'top', 'left', 'right'],
  MAX_IMAGE_MB: 15,
  MAX_VIDEO_MB: 300
};
