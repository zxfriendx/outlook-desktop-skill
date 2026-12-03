"""Outlook object-model enumerations and MAPI property tags used by this package.

Values come from the Outlook type library (``{00062FFF-0000-0000-C000-000000000046}``);
they are hard-coded so nothing needs ``makepy``/early binding.
"""

PROG_ID = "Outlook.Application"
TYPELIB_GUID = "{00062FFF-0000-0000-C000-000000000046}"

# OlDefaultFolders
OL_FOLDER_DELETED = 3
OL_FOLDER_OUTBOX = 4
OL_FOLDER_SENT = 5
OL_FOLDER_INBOX = 6
OL_FOLDER_CALENDAR = 9
OL_FOLDER_CONTACTS = 10
OL_FOLDER_JOURNAL = 11
OL_FOLDER_NOTES = 12
OL_FOLDER_TASKS = 13
OL_FOLDER_DRAFTS = 16
OL_FOLDER_JUNK = 23

DEFAULT_FOLDERS = {
    "inbox": OL_FOLDER_INBOX,
    "sent": OL_FOLDER_SENT,
    "drafts": OL_FOLDER_DRAFTS,
    "deleted": OL_FOLDER_DELETED,
    "outbox": OL_FOLDER_OUTBOX,
    "junk": OL_FOLDER_JUNK,
    "calendar": OL_FOLDER_CALENDAR,
    "contacts": OL_FOLDER_CONTACTS,
    "tasks": OL_FOLDER_TASKS,
    "notes": OL_FOLDER_NOTES,
    "journal": OL_FOLDER_JOURNAL,
}

# OlItemType (Application.CreateItem)
OL_MAIL_ITEM = 0
OL_APPOINTMENT_ITEM = 1
OL_CONTACT_ITEM = 2
OL_TASK_ITEM = 3

# OlObjectClass (item.Class) - the reliable way to tell item kinds apart.
OL_APPOINTMENT = 26
OL_CONTACT = 40
OL_DISTRIBUTION_LIST = 69
OL_MAIL = 43
OL_MEETING_REQUEST = 53
OL_MEETING_CANCELLATION = 54
OL_MEETING_RESPONSE_NEGATIVE = 55
OL_MEETING_RESPONSE_POSITIVE = 56
OL_MEETING_RESPONSE_TENTATIVE = 57
OL_POST = 45
OL_REPORT = 46
OL_TASK = 48
OL_TASK_REQUEST = 49

CLASS_NAMES = {
    OL_MAIL: "mail", OL_APPOINTMENT: "appointment", OL_CONTACT: "contact",
    OL_DISTRIBUTION_LIST: "distlist", OL_TASK: "task", OL_POST: "post",
    OL_REPORT: "report", OL_MEETING_REQUEST: "meeting-request",
    OL_MEETING_CANCELLATION: "meeting-cancellation",
    OL_MEETING_RESPONSE_NEGATIVE: "meeting-response",
    OL_MEETING_RESPONSE_POSITIVE: "meeting-response",
    OL_MEETING_RESPONSE_TENTATIVE: "meeting-response",
    OL_TASK_REQUEST: "task-request",
}

# OlMailRecipientType
OL_TO, OL_CC, OL_BCC = 1, 2, 3
RECIPIENT_TYPES = {OL_TO: "to", OL_CC: "cc", OL_BCC: "bcc"}

# OlBodyFormat
OL_FORMAT_PLAIN, OL_FORMAT_HTML, OL_FORMAT_RICH = 1, 2, 3

# OlAttachmentType
OL_BY_VALUE, OL_BY_REFERENCE, OL_EMBEDDED_ITEM, OL_OLE = 1, 4, 5, 6

# OlInspectorClose
OL_SAVE, OL_DISCARD, OL_PROMPT_FOR_SAVE = 0, 1, 2

# OlImportance
IMPORTANCE = {0: "low", 1: "normal", 2: "high"}

# OlExchangeStoreType
STORE_TYPES = {0: "exchange-mailbox", 1: "exchange-delegate", 2: "exchange-public",
               3: "not-exchange", 4: "exchange-additional"}

# OlAddressEntryUserType values that are Exchange users / lists.
EXCHANGE_USER_TYPES = {0, 5}  # olExchangeUserAddressEntry, olExchangeRemoteUserAddressEntry
EXCHANGE_DL_TYPES = {1}       # olExchangeDistributionListAddressEntry

# OlMarkInterval (MailItem.MarkAsTask)
OL_MARK_TODAY, OL_MARK_TOMORROW, OL_MARK_THIS_WEEK, OL_MARK_NEXT_WEEK, OL_MARK_NO_DATE = 0, 1, 2, 3, 4
OL_MARK_COMPLETE = 5

# OlBusyStatus
BUSY_STATUS = {0: "free", 1: "tentative", 2: "busy", 3: "oof", 4: "working-elsewhere"}

# OlMeetingStatus / OlResponseStatus
OL_MEETING = 1
RESPONSE_STATUS = {0: "none", 1: "organizer", 2: "tentative", 3: "accepted",
                   4: "declined", 5: "not-responded"}

# MAPI property tags, for PropertyAccessor.GetProperty (PT_UNICODE = 001F, PT_SYSTIME = 0040).
_P = "http://schemas.microsoft.com/mapi/proptag/"
PR_INTERNET_MESSAGE_ID = _P + "0x1035001F"
PR_IN_REPLY_TO_ID = _P + "0x1042001F"
PR_INTERNET_REFERENCES = _P + "0x1039001F"
PR_TRANSPORT_MESSAGE_HEADERS = _P + "0x007D001F"
PR_SMTP_ADDRESS = _P + "0x39FE001F"
PR_MESSAGE_DELIVERY_TIME = _P + "0x0E060040"  # UTC
PR_ATTACH_CONTENT_ID = _P + "0x3712001F"
PR_ATTACHMENT_HIDDEN = _P + "0x7FFE000B"
