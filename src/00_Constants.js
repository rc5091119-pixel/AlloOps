/**
 * AlloOps — Constants, Sheet Schemas, Status Enums, and Default Configuration
 */

var SHEETS = {
  TASK_MASTER: 'Task_Master',
  TASK_CYCLES: 'Task_Cycles',
  EMPLOYEE_DASHBOARD: 'Employee_Dashboard',
  MANAGER_DASHBOARD: 'Manager_Dashboard',
  NOTIFICATION_LOG: 'Notification_Log',
  AUDIT_LOG: 'Audit_Log',
  CONFIGURATION: 'Configuration'
};

var HEADERS = {
  TASK_MASTER: [
    'Task_ID',
    'Task_Name',
    'Assigned_To',
    'Employee_Email',
    'Recurrence_Type',
    'Recurrence_Days',
    'Recurrence_Mode',
    'Proof_Type',
    'Ticket_Regex',
    'Deadline_Time',
    'Active',
    'Notes',
    'Created_At',
    'Updated_At',
    'Initial_Due_Date',
    'Action_Window_Days'
  ],
  TASK_CYCLES: [
    'Cycle_ID',
    'Task_ID',
    'Task_Name',
    'Assigned_To',
    'Employee_Email',
    'Period_Key',
    'Due_Date',
    'Due_Timestamp',
    'Status',
    'Proof_Type',
    'Verification_Code',
    'Ticket_ID',
    'Completion_Method',
    'Completed_At',
    'Completed_By',
    'Evidence_File_ID',
    'Evidence_URL',
    'Evidence_Review_Status',
    'Evidence_Reviewed_By',
    'Evidence_Reviewed_At',
    'Evidence_Review_Notes',
    'Manager_Alert_Sent',
    'Manager_Alert_Sent_At',
    'Manager_Ack_Status',
    'Manager_Ack_By',
    'Manager_Ack_At',
    'Manager_Comments',
    'Corrective_Action',
    'Leadership_Escalated',
    'Leadership_Escalated_At',
    'Escalation_Reason',
    'Is_Demo',
    'Created_At',
    'Updated_At',
    'Original_Proof_Type',
    'Overdue_Evidence_Required',
    'Available_From'
  ],
  NOTIFICATION_LOG: [
    'Log_ID',
    'Timestamp',
    'Event_Type',
    'Cycle_ID',
    'Recipient',
    'Subject',
    'Status',
    'Error_Message',
    'Attempt_Count',
    'Is_Demo'
  ],
  AUDIT_LOG: [
    'Audit_ID',
    'Timestamp',
    'Actor',
    'Action',
    'Target_Type',
    'Target_ID',
    'Details',
    'Is_Demo'
  ],
  CONFIGURATION: [
    'Config_Key',
    'Config_Value',
    'Description'
  ]
};

var CYCLE_STATUS = {
  PENDING: 'PENDING',
  OVERDUE: 'OVERDUE',
  COMPLETED: 'COMPLETED',
  EVIDENCE_SUBMITTED: 'EVIDENCE_SUBMITTED',
  EVIDENCE_VERIFIED: 'EVIDENCE_VERIFIED',
  EVIDENCE_REJECTED: 'EVIDENCE_REJECTED'
};

var PROOF_TYPE = {
  TICKET_ID: 'TICKET_ID',
  SELF_CONFIRMATION: 'SELF_CONFIRMATION',
  EVIDENCE_REQUIRED: 'EVIDENCE_REQUIRED',
  TICKET_ID_AND_EVIDENCE: 'TICKET_ID_AND_EVIDENCE'
};

var RECURRENCE_TYPE = {
  WORKING_DAILY: 'WORKING_DAILY',
  INTERVAL_DAYS: 'INTERVAL_DAYS'
};

var RECURRENCE_MODE = {
  FIXED_SCHEDULE: 'FIXED_SCHEDULE',
  COMPLETION_BASED: 'COMPLETION_BASED'
};

var ACK_STATUS = {
  NONE: 'NONE',
  ACKNOWLEDGED: 'ACKNOWLEDGED'
};

var EVIDENCE_REVIEW_STATUS = {
  NONE: 'NONE',
  PENDING_REVIEW: 'PENDING_REVIEW',
  APPROVED: 'APPROVED',
  REJECTED: 'REJECTED'
};

var NOTIFICATION_STATUS = {
  SENT: 'SENT',
  DRY_RUN: 'DRY_RUN',
  FAILED: 'FAILED',
  SKIPPED_DUPLICATE: 'SKIPPED_DUPLICATE'
};

var NOTIFICATION_EVENT = {
  EMPLOYEE_REMINDER: 'EMPLOYEE_REMINDER',
  MANAGER_ALERT: 'MANAGER_ALERT',
  LEADERSHIP_ESCALATION: 'LEADERSHIP_ESCALATION',
  EVIDENCE_REJECTED: 'EVIDENCE_REJECTED'
};

var COLORS = {
  HEADER_BG: '#1F3A5F',
  HEADER_FG: '#FFFFFF',
  SUBHEADER_BG: '#E8EEF5',
  PENDING_BG: '#FFF8E1',
  PENDING_FG: '#8A5A00',
  OVERDUE_BG: '#FDECEA',
  OVERDUE_FG: '#B3261E',
  COMPLETED_BG: '#E6F4EA',
  COMPLETED_FG: '#137333',
  EVIDENCE_SUBMITTED_BG: '#E8F0FE',
  EVIDENCE_SUBMITTED_FG: '#1967D2',
  EVIDENCE_REJECTED_BG: '#FCE8E6',
  EVIDENCE_REJECTED_FG: '#C5221F',
  ESCALATED_BG: '#F3E5F5',
  ESCALATED_FG: '#7B1FA2',
  MUTED_BG: '#F8F9FA',
  BORDER: '#DADCE0'
};

var DEFAULT_CONFIG = [
  ['TIMEZONE', 'Asia/Kolkata', 'System timezone (IANA format)'],
  ['WORKING_DAYS', 'MON,TUE,WED,THU,FRI', 'Comma-separated working days (MON,TUE,WED,THU,FRI,SAT,SUN)'],
  ['HOLIDAYS', '', 'Comma-separated holiday dates in YYYY-MM-DD format'],
  ['TASK_DEADLINE_TIME', '17:00', 'Default daily task deadline in HH:MM (24-hour IST)'],
  ['EMPLOYEE_REMINDER_TIME', '16:00', 'Optional employee reminder time in HH:MM (24-hour IST)'],
  ['MANAGER_ACK_SLA_MINUTES', '60', 'Minutes after manager alert before leadership escalation'],
  ['RESOLUTION_DEADLINE_TIME', '11:00', 'Resolution deadline time on next working day (HH:MM IST)'],
  ['MANAGER_EMAIL', 'manager@example.com', 'Manager email address for overdue task alerts'],
  ['LEADERSHIP_EMAILS', 'leadership@example.com', 'Comma-separated leadership emails for escalations'],
  ['DAILY_COMPLETION_METHOD', 'SELF_CONFIRMATION', 'Default daily task proof mode: SELF_CONFIRMATION or EVIDENCE_REQUIRED'],
  ['REQUIRE_EVIDENCE_ON_OVERDUE', 'TRUE', 'If TRUE, overdue SELF_CONFIRMATION and TICKET_ID tasks require screenshot evidence + verification code'],
  ['EVIDENCE_FOLDER_ID', '', 'Google Drive folder ID for uploaded screenshot evidence (auto-created if blank)'],
  ['DRY_RUN_MODE', 'TRUE', 'TRUE logs emails without sending via MailApp; set FALSE after configuring real test emails'],
  ['DEMO_MODE', 'FALSE', 'TRUE enables simulated dates and accelerated SLA windows for demonstration'],
  ['DEMO_SIMULATED_NOW', '', 'ISO timestamp (e.g. 2026-12-01T17:15:00+05:30) used when DEMO_MODE=TRUE'],
  ['DEMO_ACCEL_ACK_MINUTES', '2', 'Accelerated manager acknowledgement SLA in minutes during DEMO_MODE=TRUE'],
  ['DEFAULT_TICKET_REGEX', '^[A-Z0-9-]{4,32}$', 'Default regex for validating portal Ticket IDs'],
  ['MAX_EMAIL_RETRIES', '3', 'Maximum retry attempts for failed MailApp calls'],
  ['ALLOW_UNAUTHENTICATED_EDIT_FALLBACK', 'FALSE', 'Allow edits when Google session email is unavailable (keep FALSE in production; TRUE only for local/demo)'],
  ['SYSTEM_VERSION', '1.0.0', 'AlloOps schema and engine version']
];

var DEFAULT_TASKS = [
  [
    'TASK-001',
    'Daily Operations Update',
    'Employee A',
    'employee.a@example.com',
    'WORKING_DAILY',
    '1',
    'FIXED_SCHEDULE',
    'SELF_CONFIRMATION',
    '',
    '17:00',
    true,
    'Share daily operations update in WhatsApp group',
    '',
    '',
    '',
    '1'
  ],
  [
    'TASK-002',
    'Portal Task A',
    'Employee B',
    'employee.b@example.com',
    'INTERVAL_DAYS',
    '7',
    'FIXED_SCHEDULE',
    'TICKET_ID',
    '^[A-Z0-9-]{4,32}$',
    '17:00',
    true,
    'Complete weekly portal task and enter Ticket ID',
    '',
    '',
    '',
    '7'
  ],
  [
    'TASK-003',
    'Portal Task B',
    'Employee C',
    'employee.c@example.com',
    'INTERVAL_DAYS',
    '15',
    'FIXED_SCHEDULE',
    'TICKET_ID',
    '^[A-Z0-9-]{4,32}$',
    '17:00',
    true,
    'Complete bi-monthly portal task and enter Ticket ID',
    '',
    '',
    '',
    '15'
  ],
  [
    'TASK-004',
    'Portal Task C',
    'Employee D',
    'employee.d@example.com',
    'INTERVAL_DAYS',
    '30',
    'FIXED_SCHEDULE',
    'TICKET_ID',
    '^[A-Z0-9-]{4,32}$',
    '17:00',
    true,
    'Complete monthly portal task and enter Ticket ID',
    '',
    '',
    '',
    '30'
  ]
];

if (typeof module !== 'undefined') {
  module.exports = {
    SHEETS: SHEETS,
    HEADERS: HEADERS,
    CYCLE_STATUS: CYCLE_STATUS,
    PROOF_TYPE: PROOF_TYPE,
    RECURRENCE_TYPE: RECURRENCE_TYPE,
    RECURRENCE_MODE: RECURRENCE_MODE,
    ACK_STATUS: ACK_STATUS,
    EVIDENCE_REVIEW_STATUS: EVIDENCE_REVIEW_STATUS,
    NOTIFICATION_STATUS: NOTIFICATION_STATUS,
    NOTIFICATION_EVENT: NOTIFICATION_EVENT,
    COLORS: COLORS,
    DEFAULT_CONFIG: DEFAULT_CONFIG,
    DEFAULT_TASKS: DEFAULT_TASKS
  };
}
