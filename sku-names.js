// Microsoft 365 / Entra ID SKU friendly-name lookup.
// Graph's /subscribedSkus endpoint only returns skuId (GUID) and skuPartNumber
// (e.g. "SPE_E3") — it never returns the human name shown in the admin center.
// Microsoft publishes the GUID -> name mapping at:
//   https://learn.microsoft.com/en-us/entra/identity/users/licensing-service-plan-reference
// This table covers the SKUs that show up in the overwhelming majority of
// real tenants. Anything not listed falls back to a cleaned-up skuPartNumber
// (see prettyPartNumber() in app.js), so nothing ever renders as a bare GUID.
//
// To get full coverage for an unusual SKU, look up its skuId at the URL above
// and add a row here.

const SKU_NAMES = {
  // --- Microsoft 365 suites ---
  "06ebc4ee-1bb5-47dd-8120-11324bc54e06": "Microsoft 365 E5",
  "c7df2760-2c81-4ef7-b578-5b5392b571df": "Microsoft 365 E5 (no Teams)",
  "06ebc4ee-1bb5-47dd-8120-11324bc54e06_2": "Microsoft 365 E5",
  "cbdc14ab-d96c-4c30-b9f4-6ada7cdc1d46": "Microsoft 365 E5 Compliance",
  "44ac31e7-2999-4304-ad94-c948886741d4": "Microsoft 365 E5 Security",
  "184efa21-98c3-4e5d-95ab-d07053a96e67": "Microsoft 365 E5 Information Protection & Governance",
  "26124093-3d78-432b-b5dc-48bf992543d5": "Microsoft 365 E3",
  "05e9a617-0261-4cee-bb44-138d3ef5d965": "Microsoft 365 E3",
  "4b9405b0-7788-4568-add1-99614e613b69": "Exchange Online (Plan 1)",
  "19ec0d23-8335-4cbd-94ac-6050e30712fa": "Exchange Online (Plan 2)",
  "f30db892-07e9-47e9-837c-80727f46fd3d": "Microsoft Power Automate Free",
  "18181a46-0d4e-45cd-891e-60aabd171b4e": "Office 365 E1",
  "6634e0ce-1a9f-428c-a498-f84ec7b8aa2e": "Microsoft 365 F3",
  "66b55226-6b4f-492c-910c-a3b7a3c9ef3d": "Microsoft 365 F1",
  "111046dd-295b-4d6d-9724-d52ac90bd1f9": "Microsoft Defender for IoT",
  "6fd2c87f-b296-42f0-b197-1e91e994b900": "Office 365 E3",
  "1392051d-0cb9-4b7a-88d5-621fee5e8711": "Office 365 E4",
  "c7df2760-2c81-4ef7-b578-5b5392b571dg": "Office 365 E5",
  "b05e124f-c7cc-45a0-a6aa-8cf78c946968": "Enterprise Mobility + Security E3",
  "ee02fd1b-340e-4a4b-b355-4a514e4c8943": "Enterprise Mobility + Security E5",
  "4b585984-651b-448a-9e53-3b10f069cf7f": "Office 365 F3",
  "3b555118-da6a-4418-894f-7df1e2096870": "Office 365 E1",
  "c2273bd0-dff7-4215-9ef5-2c7bcfb06425": "Office 365 E5",

  // --- Microsoft Entra ID ---
  "078d2b04-f1bd-4111-bbd4-b4b1b354cef4": "Microsoft Entra ID P1",
  "84a661c4-e949-4bd2-a560-ed7766fcaf2b": "Microsoft Entra ID P2",
  "2b9c8e7c-319c-43a2-a2a0-48c5c6161de7": "Microsoft Entra ID Basic",
  "59c8e4be-bd0a-4f9e-9ddd-4cd0c2bba49b": "Microsoft Entra ID Governance",

  // --- Power Platform ---
  "f30db892-07e9-47e9-837c-80727f46fd3e": "Power Automate Free",
  "3f9f06f5-3c31-472c-985f-62d9c10ec167": "Power BI Pro",
  "f8a1db68-be16-40ed-86d5-cb42ce701560": "Power BI Premium",
  "a403ebcc-fae0-4ca2-8c8c-7a907fd6c235": "Power BI Premium Per User",
  "45bc2c81-6072-436a-9b0b-3b12eefbc402": "Power BI Pro",
  "0a3ce42d-d51e-4c3a-9b9d-a93f9b9e4d0e": "Power Apps Premium",
  "8e500ea2-c241-4f7f-8c5c-cd96fc320689": "Power Apps per app",
  "87bbbc60-4754-4998-8c88-2d6a13d70d2e": "Power Automate per user",

  // --- Teams / Communications ---
  "0c266dff-15dd-4b49-8397-2bb16070ed52": "Microsoft 365 Audio Conferencing",
  "440eaaa8-b3e0-484b-a8be-62870b9ba70a": "Microsoft Teams Phone Standard",
  "504aef5a-7a19-4e26-8b0e-239150c63f51": "Microsoft Teams Phone Resource Account",
  "47794cd0-f0e5-45c5-9033-2eb6b5fc84e0": "Communications Credits",
  "5e8d4f5d-1107-4b73-aab6-3045a5f0bdc9": "Microsoft Teams Rooms Basic",
  "6070a4c8-34c6-4937-8dfb-39bbc6397a60": "Microsoft Teams Rooms Pro",
  "e43b5b99-8dfb-405f-9987-dc307f34587d": "Microsoft Teams Essentials",
  "fde42873-30b6-436b-b361-21af5a6b84ae": "Microsoft Teams Essentials (AAD identity)",

  // --- Security / Compliance add-ons ---
  "111046dd-295b-4d6d-9724-d52ac90bd1f8": "Microsoft Defender for Endpoint P2",
  "292cc034-7b91-42ec-8f9b-04b1c4b6f64c": "Microsoft Defender for Office 365 (Plan 1)",
  "f20fedf3-f3c3-43c3-8267-2bfdd51c0939": "Microsoft Defender for Office 365 (Plan 2)",
  "3f9f06f5-3c31-472c-985f-62d9c10ec168": "Microsoft Defender for Cloud Apps",
  "8a256a2b-b617-496d-b51b-e76466e88db0": "Microsoft Azure Multi-Factor Authentication",
  "8e0c0a52-6a6c-4d40-8370-dd62790dcd1f": "Microsoft Defender for Identity",
  "e433b75f-93e7-46a8-95c0-d4d4d70a78a4": "Microsoft Information Protection & Governance",

  // --- Project / Visio ---
  "53818b1b-4a27-454b-8896-0dba576410e6": "Project Plan 3",
  "09015f9f-377f-4538-bbb5-f75ceb09365b": "Project Plan 5",
  "f82a60b8-1ee3-4cfd-be64-fef91ff727b4": "Project Online Premium",
  "f754f7e0-1bf3-4cfd-92b1-fb02f3a52f8e": "Visio Plan 1",
  "c5928f49-12ba-48f7-ada3-0d743a3601d5": "Visio Plan 2",

  // --- Windows / Universal ---
  "21b439ba-a0ca-424f-a6cc-52f954a5b111": "Windows 10/11 Enterprise E3",
  "8efbe2f6-106e-442f-97b0-3b1e7e72e8e8": "Windows 10/11 Enterprise E5",

  // --- Trial / free ---
  "1f2f344a-700d-42c9-9427-5cea1d5d7ba6": "Microsoft Stream",
  "338148b6-1b11-4102-afb9-f92b6cdc0f8d": "Microsoft Defender for Business",
};

// ALLOW-LIST: only these SKUs are shown in the dashboard. Everything else
// returned by /subscribedSkus (free SKUs, trials, legacy add-ons, unused
// Dynamics/Power Platform components, etc.) is hidden completely.
//
// Edit this list to match the licenses you actually manage day to day.
// Match against skuPartNumber exactly as Graph returns it (case-sensitive) —
// you can find the right value in the small grey text under each SKU's name
// the first time it shows up in the seat-occupancy grid (e.g. "SPE_E3").
const VISIBLE_SKU_PART_NUMBERS = new Set([
  "SPE_E3",           // Microsoft 365 E3
  "MDATP_XPLAT",      // Microsoft Defender for Endpoint (cross-platform)
  "ATP_ENTERPRISE",   // Microsoft Defender for Office 365 (Plan 1)
]);

function isVisibleSku(skuPartNumber) {
  return VISIBLE_SKU_PART_NUMBERS.has(skuPartNumber);
}

// Common skuPartNumber -> friendly name fallback for SKUs whose GUID may not
// be in the table above but whose string ID is well known. Used as a second
// lookup pass before falling back to a cleaned-up raw string.
const PART_NUMBER_NAMES = {
  "SPE_E5": "Microsoft 365 E5",
  "SPE_E3": "Microsoft 365 E3",
  "SPE_F1": "Microsoft 365 F3",
  "ENTERPRISEPACK": "Office 365 E3",
  "ENTERPRISEPREMIUM": "Office 365 E5",
  "ENTERPRISEWITHSCAL": "Office 365 E4",
  "STANDARDPACK": "Office 365 E1",
  "DESKLESSPACK": "Office 365 F3",
  "EXCHANGESTANDARD": "Exchange Online (Plan 1)",
  "EXCHANGEENTERPRISE": "Exchange Online (Plan 2)",
  "FLOW_FREE": "Microsoft Power Automate Free",
  "POWER_BI_PRO": "Power BI Pro",
  "POWER_BI_STANDARD": "Power BI (free)",
  "PROJECTPROFESSIONAL": "Project Plan 3",
  "PROJECTPREMIUM": "Project Plan 5",
  "VISIOCLIENT": "Visio Plan 2",
  "EMS": "Enterprise Mobility + Security E3",
  "EMSPREMIUM": "Enterprise Mobility + Security E5",
  "AAD_PREMIUM": "Microsoft Entra ID P1",
  "AAD_PREMIUM_P2": "Microsoft Entra ID P2",
  "AAD_BASIC": "Microsoft Entra ID Basic",
  "MCOMEETADV": "Microsoft 365 Audio Conferencing",
  "MCOEV": "Microsoft Teams Phone Standard",
  "TEAMS_EXPLORATORY": "Microsoft Teams Exploratory",
  "MS_TEAMS_IW": "Microsoft Teams Essentials",
  "DEFENDER_ENDPOINT_P1": "Microsoft Defender for Endpoint P1",
  "WIN_DEF_ATP": "Microsoft Defender for Endpoint P2",
  "ATP_ENTERPRISE": "Microsoft Defender for Office 365 (Plan 1)",
  "THREAT_INTELLIGENCE": "Microsoft Defender for Office 365 (Plan 2)",
  "RIGHTSMANAGEMENT": "Azure Information Protection Plan 1",
  "MFA_PREMIUM": "Microsoft Azure Multi-Factor Authentication",
  "WIN10_PRO_ENT_SUB": "Windows 10/11 Enterprise E3",
  "M365_F1_COMM": "Microsoft 365 F1",
  "WINDOWS_STORE": "Windows Store for Business",
  "STREAM": "Microsoft Stream",
  "MDATP_XPLAT": "Microsoft Defender for Endpoint (cross-platform)",
  "SPZA_IW": "App Connect IW",
  "DYN365_ENTERPRISE_SALES_ENTERPRISE_VIRAL_TRIAL": "Dynamics 365 Sales Premium Viral Trial",
  "DYN365_BUSCENTRAL_MOLECULE_TRIAL": "Dynamics 365 Business Central Trial",
  "PROJECT_MADEIRA_PREVIEW_IW_SKU": "Dynamics 365 Business Central (preview)",
  "RIGHTSMANAGEMENT_ADHOC": "Azure Information Protection (ad hoc)",
  "CDS_DB_CAPACITY": "Dataverse Database Capacity",
  "POWERAPPS_VIRAL": "Power Apps (viral trial)",
  "CCIBOTS_PRIVPREV_VIRAL": "Power Virtual Agents (viral trial)",
  "MICROSOFT_FABRIC_FREE": "Microsoft Fabric (Free)",
  "FABRIC_FREE": "Microsoft Fabric (Free)",
  "POWER_BI_STANDARD": "Power BI (Free)",
};
