const baseVariables = {
	DEV: 'SAP_DEV_BASE_URL',
	QA: 'SAP_QA_BASE_URL',
	PROD: 'SAP_PROD_BASE_URL',
}

const environment = process.env.SAP_ENV?.trim().toUpperCase()
const baseVariable = environment ? baseVariables[environment] : 'SAP_BASE_URL'
if (environment && !Object.hasOwn(baseVariables, environment)) {
	throw new Error('SAP_ENV must be DEV, QA or PROD.')
}

function readBaseUrl() {
	const value = process.env[baseVariable]?.trim()
	if (!value) throw new Error(`Missing SAP endpoint configuration: ${baseVariable}.`)

	let baseUrl
	try {
		baseUrl = new URL(value)
	} catch {
		throw new Error(`${baseVariable} must be a valid HTTP(S) SAP origin.`)
	}
	if (!['http:', 'https:'].includes(baseUrl.protocol) || baseUrl.username || baseUrl.password
		|| baseUrl.pathname !== '/' || baseUrl.search || baseUrl.hash) {
		throw new Error(`${baseVariable} must be an HTTP(S) SAP origin without credentials or a path.`)
	}
	return baseUrl
}

const selectedBaseUrl = environment ? readBaseUrl() : undefined

function resolveEndpoint(path) {
	return new URL(path, selectedBaseUrl ?? readBaseUrl()).toString()
}

function trimTrailingSlash(value) {
	return value.endsWith('/') ? value.slice(0, -1) : value
}

const ATTACHMENT_SERVICE_URL = process.env.SAP_ATTACHMENT_SERVICE_URL ||
	resolveEndpoint('/sap/opu/odata/sap/API_CV_ATTACHMENT_SRV/')
const ATTACHMENT_CONTENT_URL = new URL('AttachmentContentSet', trimTrailingSlash(ATTACHMENT_SERVICE_URL) + '/')
const COST_CENTER_URL =
	process.env.SAP_COST_CENTER_URL ||
	resolveEndpoint('/sap/opu/odata4/sap/api_cost_center/srvd_a2x/sap/costcenter/0001/A_CostCenter_2')
const COMPANY_DATA_URL =
	process.env.SAP_COMPANY_DATA_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_COMPANY_DATA_CDS/YY1_Company_Data')
const PROFIT_CENTER_URL =
	process.env.SAP_PROFIT_CENTER_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_PROFITCENTERANDBU_CDS/YY1_PROFITCENTERANDBU')
const PROFIT_CENTER_MASTER_URL =
	process.env.SAP_PROFIT_CENTER_MASTER_URL ||
	resolveEndpoint('/sap/opu/odata4/sap/api_profitcenter/srvd_a2x/sap/profitcenter/0001/ProfitCenter')
const PROFIT_CENTER_COMPANY_ASSIGNMENT_URL =
	process.env.SAP_PROFIT_CENTER_COMPANY_ASSIGNMENT_URL ||
	new URL('PrftCtrCoCodeAssignment', PROFIT_CENTER_MASTER_URL).toString()
const SERVICE_ORGANIZATION_COST_CENTER_URL =
	process.env.SAP_SERVICE_ORGANIZATION_COST_CENTER_URL ||
	resolveEndpoint('/sap/opu/odata4/sap/api_serviceorganization/srvd_a2x/sap/projectserviceorganization/0001/CostCenter')
const SERVICE_ORGANIZATION_TEXT_URL =
	process.env.SAP_SERVICE_ORGANIZATION_TEXT_URL ||
	resolveEndpoint('/sap/opu/odata4/sap/api_serviceorganization/srvd_a2x/sap/projectserviceorganization/0001/Text')
const SERVICE_ORGANIZATION_URL =
	process.env.SAP_SERVICE_ORGANIZATION_URL ||
	resolveEndpoint('/sap/opu/odata4/sap/api_serviceorganization/srvd_a2x/sap/projectserviceorganization/0001/ServiceOrganization')
const SERVICE_COST_RATE_URL =
	process.env.SAP_SERVICE_COST_RATE_URL ||
	resolveEndpoint('/sap/opu/odata4/sap/api_cost_rate/srvd_a2x/sap/costrate/0001/ServiceCostRate')
const CURRENCY_URL =
	process.env.SAP_CURRENCY_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_CURRENCY_API_CDS/YY1_Currency_API')
const EXCHANGE_RATE_URL =
	process.env.SAP_EXCHANGE_RATE_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_EXCHANGERATEAPI_CDS/YY1_EXCHANGERATEAPI')
const CUSTOMER_URL =
	process.env.SAP_CUSTOMER_URL ||
	resolveEndpoint('/sap/opu/odata4/sap/api_business_partner/srvd_a2x/sap/businesspartner/0001/A_Customer')
const CUSTOMER_DATA_URL =
	process.env.SAP_CUSTOMER_DATA_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_CUSTOMER_DATA_CDS/YY1_CUSTOMER_DATA')
const CUSTOMER_PAYMENT_TERMS_URL =
	process.env.SAP_CUSTOMER_PAYMENT_TERMS_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_CUSTOMERDATA_API2_CDS/YY1_CustomerDATA_API2')
const PAYMENT_TERMS_CATALOG_URL =
	process.env.SAP_PAYMENT_TERMS_CATALOG_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_CUSTOMERPAYMENTTERMS_CDS/YY1_CustomerPaymentTerms')
const BUSINESS_PARTNER_URL =
	process.env.SAP_BUSINESS_PARTNER_URL ||
	resolveEndpoint('/sap/opu/odata4/sap/api_business_partner/srvd_a2x/sap/businesspartner/0001/A_BusinessPartner')
const PROJECT_SET_URL =
	process.env.SAP_PROJECT_SET_URL ||
	resolveEndpoint('/sap/opu/odata/CPD/SC_PROJ_ENGMT_CREATE_UPD_SRV/ProjectSet')
const PROJECT_NATURE_SET_URL = process.env.SAP_PROJECT_NATURE_SET_URL || (() => {
	const url = new URL(PROJECT_SET_URL)
	const segments = url.pathname.split('/').filter(Boolean)
	segments.pop()
	url.pathname = `/${segments.join('/')}/YY1_ProjectNatureSet`
	url.search = ''
	url.hash = ''
	return url.toString()
})()
const PROJECT_ROLE_SET_URL =
	process.env.SAP_PROJECT_ROLE_SET_URL ||
	resolveEndpoint('/sap/opu/odata/CPD/SC_PROJ_ENGMT_CREATE_UPD_SRV/ProjectRoleSet')
const WORK_PACKAGE_SET_URL =
	process.env.SAP_WORK_PACKAGE_SET_URL ||
	resolveEndpoint('/sap/opu/odata/CPD/SC_PROJ_ENGMT_CREATE_UPD_SRV/WorkPackageSet')
const WORK_PACKAGE_FUNCTION_SET_URL =
	process.env.SAP_WORK_PACKAGE_FUNCTION_SET_URL ||
	(WORK_PACKAGE_SET_URL ? new URL('WorkPackageFunctionSet', WORK_PACKAGE_SET_URL).toString() : '')
const WORK_ITEM_SET_URL =
	process.env.SAP_WORK_ITEM_SET_URL ||
	resolveEndpoint('/sap/opu/odata/CPD/SC_PROJ_ENGMT_CREATE_UPD_SRV/WorkItemSet')
const WORK_PACKAGE_ROLE_TYPES_URL =
	process.env.SAP_WORK_PACKAGE_ROLE_TYPES_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_CUSTPROJROLETYPES_CDS/YY1_CUSTPROJROLETYPES')
const STAFFING_DATA_SET_URL =
	process.env.SAP_STAFFING_DATA_SET_URL ||
	resolveEndpoint('/sap/opu/odata/CPD/SC_EXTERNAL_SERVICES_SRV/StaffingDataSet')
const DEMAND_SET_URL =
	process.env.SAP_DEMAND_SET_URL ||
	resolveEndpoint('/sap/opu/odata/CPD/SC_PROJ_ENGMT_CREATE_UPD_SRV/DemandSet')
const CUSTOMER_PROJECT_SALES_ORDER_URL =
	process.env.SAP_CUSTOMER_PROJECT_SALES_ORDER_URL ||
	resolveEndpoint('/sap/opu/odata/CPD/SC_PROJ_ENGMT_CREATE_UPD_SRV/A_CustProjSlsOrd')
const CUSTOMER_PROJECT_SALES_ORDER_ITEM_URL = CUSTOMER_PROJECT_SALES_ORDER_URL.replace(/A_CustProjSlsOrd\/?$/, 'A_CustProjSlsOrdItem')
const CUSTOMER_PROJECT_BILLING_PLAN_ITEM_URL = CUSTOMER_PROJECT_SALES_ORDER_URL.replace(/A_CustProjSlsOrd\/?$/, 'A_CustProjSlsOrdItmBillgPlnItm')
const BILLING_INSTRUCTIONS_ENTITY = 'A_CustProjSlsOrdItemText'
const WORK_PACKAGE_SERVICES_URL =
	process.env.SAP_WORK_PACKAGE_SERVICES_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_WORKPACKAGESERVICES_CDS/YY1_WORKPACKAGESERVICES')
const PROJECT_DEMAND_ROLES_URL =
	process.env.SAP_PROJECT_DEMAND_ROLES_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_PROJECTDEMANDROLESAPI_CDS/YY1_ProjectDemandRolesAPI')
const PRICING_CONDITION_VALIDITY_URL = process.env.SAP_PRICING_CONDITION_VALIDITY_URL ||
	resolveEndpoint('/sap/opu/odata/sap/API_SLSPRICINGCONDITIONRECORD_SRV/A_SlsPrcgCndnRecdValidity')
const PRICING_CONDITION_RECORD_URL = process.env.SAP_PRICING_CONDITION_RECORD_URL ||
	resolveEndpoint('/sap/opu/odata/sap/API_SLSPRICINGCONDITIONRECORD_SRV/A_SlsPrcgConditionRecord')
const SAP_CSRF_URL = process.env.SAP_CSRF_URL
const WORKFORCE_SERVICE_URL =
	process.env.SAP_WORKFORCE_SERVICE_URL ||
	resolveEndpoint('/sap/opu/odata/sap/YY1_WORKFORCE_API_CDS')
const normalizedWorkforceUrl = trimTrailingSlash(WORKFORCE_SERVICE_URL)
const WORKFORCE_ENTITY_URL = process.env.SAP_WORKFORCE_API_URL ||
	(normalizedWorkforceUrl.endsWith('/YY1_Workforce_API')
		? normalizedWorkforceUrl
		: `${normalizedWorkforceUrl}/YY1_Workforce_API`)

export {
	ATTACHMENT_SERVICE_URL,
	ATTACHMENT_CONTENT_URL,
	COST_CENTER_URL,
	COMPANY_DATA_URL,
	PROFIT_CENTER_URL,
	PROFIT_CENTER_MASTER_URL,
	PROFIT_CENTER_COMPANY_ASSIGNMENT_URL,
	SERVICE_ORGANIZATION_COST_CENTER_URL,
	SERVICE_ORGANIZATION_TEXT_URL,
	SERVICE_ORGANIZATION_URL,
	SERVICE_COST_RATE_URL,
	CURRENCY_URL,
	EXCHANGE_RATE_URL,
	CUSTOMER_URL,
	CUSTOMER_DATA_URL,
	CUSTOMER_PAYMENT_TERMS_URL,
	PAYMENT_TERMS_CATALOG_URL,
	BUSINESS_PARTNER_URL,
	PROJECT_SET_URL,
	PROJECT_NATURE_SET_URL,
	PROJECT_ROLE_SET_URL,
	WORK_PACKAGE_SET_URL,
	WORK_PACKAGE_FUNCTION_SET_URL,
	WORK_ITEM_SET_URL,
	WORK_PACKAGE_ROLE_TYPES_URL,
	STAFFING_DATA_SET_URL,
	DEMAND_SET_URL,
	CUSTOMER_PROJECT_SALES_ORDER_URL,
	CUSTOMER_PROJECT_SALES_ORDER_ITEM_URL,
	CUSTOMER_PROJECT_BILLING_PLAN_ITEM_URL,
	BILLING_INSTRUCTIONS_ENTITY,
	WORK_PACKAGE_SERVICES_URL,
	PROJECT_DEMAND_ROLES_URL,
	PRICING_CONDITION_VALIDITY_URL,
	PRICING_CONDITION_RECORD_URL,
	SAP_CSRF_URL,
	WORKFORCE_SERVICE_URL,
	WORKFORCE_ENTITY_URL,
}
