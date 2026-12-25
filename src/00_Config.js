/**
 * 00_Config.gs
 * Single source of truth 'for version, schema, and permission definitions.
 * Bump only the last 3 digits on minor revisions/deployments (e.g. v1.0.0.0.001).
 */

const APP_META = Object.freeze({
  name: 'Jurnal Keuangan',
  version: 'v1.0.0.2.011',
  schemaVersion: '1.0.0',
  locale: 'en_US',
  timeZone: 'Asia/Jakarta',
  defaultCurrency: 'IDR'
});

const PROP_KEYS = Object.freeze({
  SPREADSHEET_ID: 'JK_V1_SPREADSHEET_ID',
  ADMIN_EMAIL: 'JK_V1_ADMIN_EMAIL',
  APP_VERSION: 'JK_V1_APP_VERSION',
  INSTANCE_ID: 'JK_V1_INSTANCE_ID',
  SESSION_SECRET: 'JK_V1_SESSION_SECRET'
});

const TABS = Object.freeze({
  TRANSACTIONS: 'Transactions',
  ACCOUNTS: 'Accounts',
  CATEGORIES: 'Categories',
  BUDGETS: 'Budgets',
  SETTINGS: 'Settings',
  USERS: 'Users',
  ACCESS_REQUESTS: 'Access_Requests',
  AUDIT_LOG: 'Audit_Log',
  SUMMARY_MONTHLY: 'Summary_Monthly',
  SUMMARY_ANNUAL: 'Summary_Annual',
  DEBT_LEDGER: 'Debt_Ledger',
  DEBT_OPENING: 'Debt_Opening',
});

const HEADERS = Object.freeze({
  [TABS.TRANSACTIONS]: [
    'tx_id', 'date', 'month', 'type', 'category_id',
    'from_account_id', 'to_account_id', 'party_name', 'amount',
    'note', 'status', 'created_by', 'updated_by', 'updated_at'
  ],
  [TABS.ACCOUNTS]: [
    'account_id', 'name', 'group', 'opening_balance',
    'bg_color', 'fg_color', 'is_active', 'sort_order'
  ],
  [TABS.CATEGORIES]: [
    'category_id', 'type', 'name', 'bg_color',
    'fg_color', 'is_active', 'sort_order'
  ],
  [TABS.BUDGETS]: [
    'budget_key', 'year', 'month', 'category_id',
    'amount', 'updated_by', 'updated_at'
  ],
  [TABS.SETTINGS]: [
    'key', 'value', 'description', 'updated_at'
  ],
  [TABS.USERS]: [
    'user_id', 'email', 'display_name', 'role', 'status',
    'permissions_json', 'allowed_accounts_json',
    'otp_hash', 'otp_expires_at',
    'invited_by', 'invited_at', 'verified_at', 'updated_at'
  ],
  [TABS.ACCESS_REQUESTS]: [
    'request_id', 'user_id', 'email', 'requested_perms_json',
    'reason', 'status', 'reviewed_by', 'reviewed_at', 'review_note', 'created_at'
  ],
  [TABS.AUDIT_LOG]: [
    'op_id', 'timestamp', 'actor_email', 'action',
    'entity_type', 'entity_id', 'before_json', 'after_json'
  ],
  [TABS.DEBT_OPENING]: ['party_name', 'kind', 'opening_balance', 'note', 'updated_at']
});

/**
 * Editable & requestable permission checkboxes for non-admin users.
 */
const PERMISSIONS = Object.freeze([
  'tx_view',
  'tx_create',
  'tx_edit',
  'tx_delete',
  'tx_own_only',
  'report_view',
  'report_export',
  'budget_manage',
  'master_manage',
  'balance_adjust',
  'backup_manage'
]);

const ADMIN_ONLY_PERMISSIONS = Object.freeze([
  'book_lock',
  'users_manage'
]);

function getAllPermissionMap_(value) {
  const out = {};
  PERMISSIONS.forEach(p => { out[p] = Boolean(value); });
  return out;
}

function getVersionInfo_() {
  return {
    name: APP_META.name,
    version: APP_META.version,
    schemaVersion: APP_META.schemaVersion,
    timeZone: APP_META.timeZone
  };
}
