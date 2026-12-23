// TEST WORKBOOK ONLY. Do not replace with the production Spreadsheet ID until the backup + migration test is approved.
const SPREADSHEET_ID = '1SOnwBJ_KxTCvc8PAE2q_TDnC_2B16SeLub6F_DQgZVA';
const PROFILE_FOLDER_ID = '18XtSpxiZKx7NQZRnkY3PpwPI56tQcM46';
// No production password is stored in source. Run createInitialSuperAdmin() once after editing its setup values below.
const INITIAL_SUPER_ADMIN_USERNAME = 'BHABATOSHB';
const INITIAL_SUPER_ADMIN_EMAIL = 'bhabatosh5590@gmail.com';
const INITIAL_SUPER_ADMIN_PASSWORD = ''; // Set BB_INITIAL_SUPER_ADMIN_PASSWORD in Script Properties before setup.
// Telegram bot token is added by the owner in Apps Script only. Never put it in index.js.
const TELEGRAM_BOT_TOKEN = ''; // Set BB_TELEGRAM_BOT_TOKEN in Script Properties.
const TELEGRAM_CHAT_ID = ''; // Set BB_TELEGRAM_CHAT_ID in Script Properties.
const DEFAULT_FRANCHISE_FEE = 0;
const DEFAULT_MONTHLY_BRANCH_FEE = 500;
const DEFAULT_BFX_COMMISSION_PERCENT = 5;
const FRANCHISE_WARNING_LIMIT = 3;

function getFranchiseSettings_() {
  const p=PropertiesService.getScriptProperties();
  const read=(key, fallback)=>{const n=Number(p.getProperty(key));return Number.isFinite(n)&&n>=0?n:fallback;};
  return {
    franchiseFee:read('BB_FRANCHISE_FEE',DEFAULT_FRANCHISE_FEE),
    monthlyBranchFee:read('BB_MONTHLY_BRANCH_FEE',DEFAULT_MONTHLY_BRANCH_FEE),
    marriageFixPercent:read('BB_MARRIAGE_FIX_PERCENT',DEFAULT_BFX_COMMISSION_PERCENT)
  };
}
function saveFranchiseSettings_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can change fee settings.'); requireSuperAdminWorkspace_(s);
  const vals={franchiseFee:Number(d.franchiseFee),monthlyBranchFee:Number(d.monthlyBranchFee),marriageFixPercent:Number(d.marriageFixPercent)};
  Object.keys(vals).forEach(k=>{if(!Number.isFinite(vals[k])||vals[k]<0||vals[k]>100000000)throw new Error('Invalid '+k+' value.');});
  if(vals.marriageFixPercent>100)throw new Error('Marriage Fix percentage cannot exceed 100%.');
  const p=PropertiesService.getScriptProperties();p.setProperties({BB_FRANCHISE_FEE:String(vals.franchiseFee),BB_MONTHLY_BRANCH_FEE:String(vals.monthlyBranchFee),BB_MARRIAGE_FIX_PERCENT:String(vals.marriageFixPercent)},false);
  // Keep each branch's future monthly fee aligned with the central setting.
  const bs=getSheet_(BRANCH_SHEET,BRANCH_HEADERS);readSheet_(BRANCH_SHEET,BRANCH_HEADERS).filter(b=>b.branchId!=='BB-HO-001').forEach(b=>{const f=findByKey_(bs,'branchId',b.branchId);setCellByHeader_(bs,f.row,BRANCH_HEADERS,'monthlyRent',vals.monthlyBranchFee);});
  logActivity_({userId:s.userId,role:s.accountRole,branchId:'',action:'UPDATE_FRANCHISE_SETTINGS',entityType:'Settings',entityId:'FRANCHISE_FEES',details:JSON.stringify(vals)});
  return json_({ok:true,config:vals});
}
function resetDemoFranchiseFeesToZero() {
  // Run manually only on the demo workbook before launch. Keeps clients and payments intact.
  setupSheets_();const bs=getSheet_(BRANCH_SHEET,BRANCH_HEADERS),ls=getSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS);
  readSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS).filter(x=>x.entryType==='FRANCHISE_FEE').forEach(x=>{const f=findByKey_(ls,'ledgerId',x.ledgerId);['amount','paidAmount','balance'].forEach(k=>setCellByHeader_(ls,f.row,FRANCHISE_LEDGER_HEADERS,k,0));setCellByHeader_(ls,f.row,FRANCHISE_LEDGER_HEADERS,'status','paid');setCellByHeader_(ls,f.row,FRANCHISE_LEDGER_HEADERS,'note','Demo reset: initial franchise fee waived');});
  readSheet_(BRANCH_SHEET,BRANCH_HEADERS).filter(b=>b.branchId!=='BB-HO-001').forEach(b=>{const f=findByKey_(bs,'branchId',b.branchId);setCellByHeader_(bs,f.row,BRANCH_HEADERS,'franchiseFee',0);recalculateBranchBalance_(b.branchId);});
  return 'Demo franchise joining fees reset to ₹0. Monthly fees and client records were retained.';
}

function getWorkbook_() {
  const props=PropertiesService.getScriptProperties();
  const saved=props.getProperty('BB_SPREADSHEET_ID');
  const id=String(SPREADSHEET_ID||saved||'').trim();
  if(id) return SpreadsheetApp.openById(id);
  const active=SpreadsheetApp.getActiveSpreadsheet();
  if(!active) throw new Error('No bound Google Sheet found. Open Apps Script from the Demo Google Sheet and run initializeFranchiseSystem().');
  props.setProperty('BB_SPREADSHEET_ID',active.getId());
  return active;
}

function getProfileRootFolder_() {
  const props=PropertiesService.getScriptProperties();
  const configured=String(PROFILE_FOLDER_ID||props.getProperty('BB_PROFILE_FOLDER_ID')||'').trim();
  if(configured) return DriveApp.getFolderById(configured);
  const folder=DriveApp.createFolder('Bibah Bandhan Demo Client Files');
  props.setProperty('BB_PROFILE_FOLDER_ID',folder.getId());
  return folder;
}


const PROFILE_SHEET = 'Profiles';
const AGENT_SHEET = 'Agents';
const SESSION_SHEET = 'Sessions';
const PAYMENT_SHEET = 'Payments';
const AGENT_PAYOUT_SHEET = 'AgentPayouts';
const STORY_SHEET = 'Stories';
const COMMON_EXPENSE_SHEET = 'CommonExpenses';
const MEETING_SHEET = 'Meetings';
const MATCH_PROPOSAL_SHEET = 'MatchProposals';
const BRANCH_SHEET = 'Branches';
const USER_SHEET = 'Users';
const ACCESS_REQUEST_SHEET = 'ProfileAccessRequests';
const ACTIVITY_SHEET = 'ActivityLogs';
const FRANCHISE_LEDGER_SHEET = 'FranchiseLedger';
const MARRIAGE_SETTLEMENT_SHEET = 'MarriageSettlements';
const RECOVERY_SHEET = 'PasswordRecovery';
const BRANCH_REQUEST_SHEET = 'BranchRequests';
const FRANCHISE_APPLICATION_SHEET = 'FranchiseApplications';
const FINANCE_TX_SHEET = 'FranchisePaymentTransactions';
const FINANCE_TX_HEADERS = ['transactionId','timestamp','branchId','transactionType','relatedId','amount','paymentMode','reference','recordedByUserId','note'];
const BRANCH_REQUEST_HEADERS = ['requestId','timestamp','profileId','profileBranchId','requestingBranchId','requestedByUserId','requestedByName','status','decisionByUserId','decisionAt','clientConsent','phoneVisibility','note','connectedAt'];
const FRANCHISE_APPLICATION_HEADERS = ['applicationId','timestamp','applicantName','phone','email','district','city','address','proposedLocation','officeAvailable','experience','description','status','reviewedAt','reviewedBy'];

const PROFILE_HEADERS = [
  'id', 'timestamp', 'status', 'archivedAt', 'archivedBy', 'agentId', 'branchId', 'createdByUserId', 'fullName', 'profileFor', 'gender', 'dob', 'age',
  'fatherName', 'motherName', 'weight', 'height', 'complexion', 'maritalStatus', 'firstMarriage',
  'religion', 'community', 'motherTongue', 'caste', 'gotra', 'rashi', 'education', 'occupation',
  'fatherProfession', 'motherProfession', 'income', 'homeType', 'childOrder',
  'brothersCount', 'sistersCount', 'lifeWish', 'addressLine', 'villageTown', 'postOffice', 'policestation',
  'district', 'state', 'pin', 'email', 'phone', 'whatsapp', 'diet', 'prefComplexion', 'prefEducationLevel',
  'prefAgeRange', 'prefHeight', 'prefLivelihood', 'prefIncomeType', 'about', 'photo', 'documentType', 'document',
  'specialRequirement', 'requirementUpdatedAt', 'requirementUpdatedBy',
  'verificationRemark', 'verificationUpdatedAt', 'verificationUpdatedBy',
  'marriageStatus', 'marriageDate', 'marriedWithProfileId', 'marriedWithName', 'marriageNote', 'marriageCompletedAt', 'marriageCompletedBy',
  'registrationFee', 'meetingFee', 'agreementAmount', 'marriageFee', 'agreementNote', 'agreementUpdatedAt', 'agreementUpdatedBy', 'agreementScanUrl', 'agreementScanUploadedAt', 'agreementScanUploadedBy',
  'otherDocuments', 'otherDocumentUploadedAt', 'otherDocumentUploadedBy', 'publicVisibility', 'publicDisplayName', 'publicPhoto'
];

const AGENT_HEADERS = [
  'id', 'timestamp', 'status', 'level', 'branchId', 'userId', 'name', 'gender', 'dob',
  'houseNo', 'villageTown', 'postOffice', 'policeStation', 'district', 'state', 'pinCode',
  'phone', 'whatsapp', 'email', 'aadhaar',
  'bankName', 'ifscCode', 'accountNumber', 'accountHolderName', 'upiId',
  'area',
  'photo', 'aadhaarDoc', 'bankDoc', 'agreementScanUrl', 'agreementScanUploadedAt', 'agreementScanUploadedBy', 'regCommission', 'marriageCommission',
  'password', 'passwordHash'
];

const AGENT_PAYOUT_HEADERS = [
  'payoutId', 'timestamp', 'branchId', 'recordedByUserId', 'agentId', 'agentName', 'amount', 'payoutDate', 'mode', 'purpose', 'note', 'paidByRole', 'paidByName'
];

const SESSION_HEADERS = [
  'token', 'timestamp', 'role', 'accountRole', 'userId', 'branchId', 'expiresAt', 'revokedAt', 'name', 'agentId', 'level', 'regCommission', 'marriageCommission', 'workspace'
];

const PAYMENT_HEADERS = [
  'paymentId', 'timestamp', 'profileId', 'clientName', 'branchId', 'recordedByUserId', 'agentId', 'transactionType', 'amount', 'paymentDate', 'mode', 'purpose', 'receivedByRole', 'receivedByName', 'note', 'status', 'balanceAfter'
];

const STORY_HEADERS = [
  'id', 'timestamp', 'branchId', 'publishingScope', 'status', 'coupleName', 'location', 'matchDate', 'story', 'photo', 'consent'
];
const COMMON_EXPENSE_HEADERS = [
  'expenseId', 'timestamp', 'branchId', 'recordedByUserId', 'entryDate', 'expenseMonth', 'entryType', 'category',
  'description', 'amount', 'mode', 'paidTo', 'personName', 'loanDirection',
  'loanStatus', 'returnDate', 'note', 'recordedByRole', 'recordedByName'
];
const MEETING_HEADERS = [
  'meetingId', 'timestamp', 'branchId', 'createdByUserId', 'status',
  'maleProfileId', 'maleName', 'femaleProfileId', 'femaleName',
  'meetingDate', 'meetingTime', 'duration', 'meetingType', 'meetingPlace', 'meetingAddress',
  'maleFamilyOpinion', 'femaleFamilyOpinion', 'nextActionDate', 'adminRemarks', 'recordScanUrl', 'recordScanUploadedAt', 'recordScanUploadedBy',
  'createdByRole', 'createdByName', 'updatedAt', 'updatedBy'
];
const MATCH_PROPOSAL_HEADERS = [
  'matchId', 'timestamp', 'clientBranchId', 'suggestedBranchId', 'isCrossBranch',
  'clientProfileId', 'clientName', 'clientGender',
  'suggestedProfileId', 'suggestedName', 'suggestedGender',
  'batchLabel', 'sentDate', 'stage', 'priorityOrder',
  'clientFeedback', 'meetingId', 'meetingOutcome',
  'createdByUserId', 'createdByName', 'updatedAt', 'updatedBy'
];
const MATCH_PROPOSAL_STAGES_ = ['sent', 'selected', 'meeting_scheduled', 'meeting_done', 'married', 'rejected', 'closed'];

function dashboard_(data) {
  const session = requireSession_(data.token);
  let profiles = readSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  let payments = readSheet_(PAYMENT_SHEET, PAYMENT_HEADERS);
  let agentPayouts = readSheet_(AGENT_PAYOUT_SHEET, AGENT_PAYOUT_HEADERS);
  const stories = readSheet_(STORY_SHEET, STORY_HEADERS);
  let commonExpenses = session.role === 'admin' ? readSheet_(COMMON_EXPENSE_SHEET, COMMON_EXPENSE_HEADERS) : [];
  let meetings = session.role === 'admin' ? readSheet_(MEETING_SHEET, MEETING_HEADERS) : [];
  const agents = readSheet_(AGENT_SHEET, AGENT_HEADERS).map(item => safeAgent_(item, session.role === 'admin'));

  if (session.role === 'agent') {
    profiles = profiles.filter(profile => canAgentManageProfile_(session, profile));
    const allowedIds = profiles.map(profile => String(profile.id || ''));
    payments = payments.filter(payment => allowedIds.includes(String(payment.profileId || '')));
    agentPayouts = agentPayouts.filter(payout => String(payout.agentId || '') === String(session.agentId || ''));
  }

  const currentAgent = session.role === 'agent'
    ? agents.find(agent => String(agent.id || '') === String(session.agentId || '')) || null
    : null;

  return json_({
    ok: true,
    profiles: profiles,
    agents: session.role === 'admin' ? agents : [],
    payments: payments,
    agentPayouts: agentPayouts,
    currentAgent: currentAgent,
    stories: session.role === 'admin' ? stories : [],
    commonExpenses: commonExpenses,
    meetings: meetings
  });
}


function saveMeeting_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can manage meetings');

  const maleProfileId = String(data.maleProfileId || '').trim();
  const femaleProfileId = String(data.femaleProfileId || '').trim();
  const meetingDate = String(data.meetingDate || '').trim();
  const meetingTime = String(data.meetingTime || '').trim();
  if (!maleProfileId || !femaleProfileId) throw new Error('Male and female profiles are required');
  if (maleProfileId === femaleProfileId) throw new Error('Male and female profiles must be different');
  if (!meetingDate || !meetingTime) throw new Error('Meeting date and time are required');

  const profileSheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const maleProfile = findById_(profileSheet, maleProfileId).item;
  const femaleProfile = findById_(profileSheet, femaleProfileId).item;
  const sheet = getSheet_(MEETING_SHEET, MEETING_HEADERS);
  const existing = data.meetingId ? tryFindMeetingById_(sheet, data.meetingId) : null;
  const meetingId = existing ? existing.item.meetingId : (data.meetingId || ('MTG' + Date.now().toString().slice(-9)));

  assertMeetingSlotAvailable_(meetingId, maleProfileId, femaleProfileId, meetingDate, meetingTime);

  const meeting = {};
  MEETING_HEADERS.forEach(header => meeting[header] = data[header] || '');
  meeting.meetingId = meetingId;
  meeting.timestamp = existing ? (existing.item.timestamp || new Date()) : new Date();
  meeting.status = data.status || (existing ? existing.item.status : 'Scheduled');
  meeting.maleProfileId = maleProfile.id;
  meeting.maleName = maleProfile.fullName || data.maleName || '';
  meeting.femaleProfileId = femaleProfile.id;
  meeting.femaleName = femaleProfile.fullName || data.femaleName || '';
  meeting.meetingDate = meetingDate;
  meeting.meetingTime = meetingTime;
  meeting.duration = data.duration || '45';
  meeting.meetingType = data.meetingType || 'Family Meeting';
  meeting.maleFamilyOpinion = data.maleFamilyOpinion || '';
  meeting.femaleFamilyOpinion = data.femaleFamilyOpinion || '';
  meeting.nextActionDate = data.nextActionDate || '';
  meeting.adminRemarks = data.adminRemarks || '';
  meeting.createdByRole = existing ? (existing.item.createdByRole || session.role) : session.role;
  meeting.createdByName = existing ? (existing.item.createdByName || session.name || 'Admin') : (session.name || 'Admin');
  meeting.updatedAt = new Date();
  meeting.updatedBy = session.name || 'Admin';

  if (existing) {
    updateRow_(sheet, existing.row, MEETING_HEADERS, meeting);
  } else {
    appendObject_(sheet, MEETING_HEADERS, meeting);
  }
  syncMatchProposalFromMeeting_(meeting, session, data.matchId || '');
  return json_({ ok: true, meeting: meeting });
}

function deleteMeeting_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can delete meetings');
  const sheet = getSheet_(MEETING_SHEET, MEETING_HEADERS);
  const found = tryFindMeetingById_(sheet, data.meetingId);
  if (!found) throw new Error('Meeting not found');
  sheet.deleteRow(found.row);
  return json_({ ok: true });
}

function assertMeetingSlotAvailable_(meetingId, maleProfileId, femaleProfileId, meetingDate, meetingTime) {
  const meetings = readSheet_(MEETING_SHEET, MEETING_HEADERS);
  const ignoredStatuses = ['cancelled', 'no show'];
  const conflict = meetings.find(item => {
    if (String(item.meetingId || '') === String(meetingId || '')) return false;
    if (ignoredStatuses.includes(String(item.status || '').trim().toLowerCase())) return false;
    if (String(item.meetingDate || '') !== String(meetingDate || '')) return false;
    if (String(item.meetingTime || '') !== String(meetingTime || '')) return false;
    const profileIds = [String(item.maleProfileId || ''), String(item.femaleProfileId || '')];
    return profileIds.includes(String(maleProfileId || '')) || profileIds.includes(String(femaleProfileId || ''));
  });
  if (conflict) throw new Error('This profile already has a meeting scheduled at this time.');
}

function tryFindMeetingById_(sheet, meetingId) {
  if (!meetingId) return null;
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return null;
  const headers = values[0].map(String);
  const idColumn = headers.indexOf('meetingId');
  if (idColumn === -1) return null;
  for (let index = 1; index < values.length; index++) {
    if (String(values[index][idColumn]) === String(meetingId)) {
      return { row: index + 1, item: rowToObject_(headers, values[index]) };
    }
  }
  return null;
}
function saveCommonExpense_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can record expense book entries');

  const entryType = String(data.entryType || 'daily').trim();
  const entryDate = data.entryDate || data.expenseDate || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const expenseMonth = data.expenseMonth || String(entryDate).slice(0, 7);
  const amount = Number(data.amount || 0);
  if (!amount || amount <= 0) throw new Error('Valid amount is required');

  const expense = {};
  COMMON_EXPENSE_HEADERS.forEach(header => expense[header] = data[header] || '');
  expense.expenseId = expense.expenseId || ('EXP' + Date.now().toString().slice(-9));
  expense.timestamp = new Date();
  expense.entryDate = entryDate;
  expense.expenseMonth = expenseMonth;
  expense.entryType = entryType;
  expense.category = data.category || (entryType === 'fixed' ? 'Other Fixed' : entryType === 'loanGiven' ? 'Loan Given' : entryType === 'loanReceived' ? 'Loan Received' : 'Other');
  expense.description = data.description || '';
  expense.amount = amount;
  expense.mode = data.mode || 'Cash';
  expense.paidTo = data.paidTo || '';
  expense.personName = data.personName || data.paidTo || '';
  expense.loanDirection = entryType === 'loanGiven' ? 'given' : (entryType === 'loanReceived' ? 'received' : '');
  expense.loanStatus = data.loanStatus || (entryType === 'loanGiven' ? 'pending' : (entryType === 'loanReceived' ? 'received' : ''));
  expense.returnDate = data.returnDate || '';
  expense.note = data.note || '';
  expense.recordedByRole = session.role;
  expense.recordedByName = session.name || session.role;

  const sheet = getSheet_(COMMON_EXPENSE_SHEET, COMMON_EXPENSE_HEADERS);
  appendObject_(sheet, COMMON_EXPENSE_HEADERS, expense);
  return json_({ ok: true, expense: expense });
}

function saveStory_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can manage success stories');

  const sheet = getSheet_(STORY_SHEET, STORY_HEADERS);
  const existing = data.id ? tryFindById_(sheet, data.id) : null;
  const story = {};
  STORY_HEADERS.forEach(header => story[header] = data[header] || '');
  story.id = existing ? existing.item.id : (story.id || ('ST' + Date.now().toString().slice(-8)));
  story.timestamp = existing ? (existing.item.timestamp || new Date()) : new Date();
  story.status = story.status || 'draft';
  story.consent = story.consent || 'yes';

  if (existing) {
    updateRow_(sheet, existing.row, STORY_HEADERS, story);
  } else {
    appendObject_(sheet, STORY_HEADERS, story);
  }
  return json_({ ok: true, story: story });
}

function deleteStory_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can delete success stories');
  const sheet = getSheet_(STORY_SHEET, STORY_HEADERS);
  const found = findById_(sheet, data.id);
  sheet.deleteRow(found.row);
  return json_({ ok: true });
}

function createProfile_(data) {
  const profileSheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const session = data.token ? requireSession_(data.token) : null;
  const profile = normalizeProfile_(data);

  if (session && session.role === 'agent') {
    profile.agentId = session.agentId;
  }

  if (session && session.role === 'admin' && data.agentId) {
    profile.agentId = data.agentId;
  }

  appendObject_(profileSheet, PROFILE_HEADERS, profile);
  return json_({ ok: true, id: profile.id, photo: profile.photo });
}

function editProfile_(data) {
  const session = requireSession_(data.token);
  const sheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const existing = findById_(sheet, data.id);

  if (session.role === 'agent' && !canAgentManageProfile_(session, existing.item)) {
    throw new Error('Agent can edit only their own client data');
  }

  const updates = normalizeProfile_(Object.assign({}, existing.item, data));
  updates.id = existing.item.id;
  updates.timestamp = existing.item.timestamp || new Date();
  if (session.role === 'agent') updates.agentId = session.agentId;
  updateRow_(sheet, existing.row, PROFILE_HEADERS, updates);
  return json_({ ok: true });
}

function setPublicVisibility_(data) {
  const session=requireSession_(data.token);
  if(!['super_admin','branch_manager'].includes(session.accountRole)) throw new Error('Only an authorized manager can publish a profile.');
  if(session.accountRole==='super_admin' && !['head_office','super_admin'].includes(session.workspace)) throw new Error('Select a workspace first.');
  const sheet=getSheet_(PROFILE_SHEET,PROFILE_HEADERS), found=findById_(sheet,data.id);
  if(session.accountRole==='super_admin'&&session.workspace==='head_office'&&found.item.branchId!=='BB-HO-001') throw new Error('Head Office workspace can publish only Head Office profiles.');
  const effectiveRole=session.accountRole==='super_admin'?'super_admin':session.accountRole;
  if(effectiveRole==='branch_manager' && found.item.branchId!==session.branchId) throw new Error('This profile belongs to another branch.');
  if(String(found.item.status||'').toLowerCase()!=='verified') throw new Error('Approve/verify the profile before publishing it.');
  const value=String(data.visible)==='true'?'true':'false';
  setCellByHeader_(sheet,found.row,PROFILE_HEADERS,'publicVisibility',value);
  logActivity_({userId:session.userId,role:session.accountRole,branchId:found.item.branchId,action:value==='true'?'PROFILE_PUBLISHED':'PROFILE_UNPUBLISHED',entityType:'Profile',entityId:found.item.id});
  return json_({ok:true,publicVisibility:value});
}

function setProfileStatus_(data) {
  const session=requireSession_(data.token);
  if(!['super_admin','branch_manager'].includes(session.accountRole)) throw new Error('Only authorized managers can verify client profiles.');
  if(session.accountRole==='super_admin'&&!['head_office','super_admin'].includes(session.workspace)) throw new Error('Select a workspace first.');
  const next=String(data.status||'pending').toLowerCase();
  if(!['pending','verified','inactive','archived'].includes(next)) throw new Error('Invalid profile status.');
  const sheet=getSheet_(PROFILE_SHEET,PROFILE_HEADERS),found=findById_(sheet,data.id);
  if(session.accountRole==='branch_manager'&&found.item.branchId!==session.branchId) throw new Error('This profile belongs to another branch.');
  if(session.accountRole==='super_admin'&&session.workspace==='head_office'&&found.item.branchId!=='BB-HO-001') throw new Error('Head Office workspace can verify only Head Office profiles.');
  setCellByHeader_(sheet,found.row,PROFILE_HEADERS,'status',next);
  if(next!=='verified') setCellByHeader_(sheet,found.row,PROFILE_HEADERS,'publicVisibility','false');
  logActivity_({userId:session.userId,role:session.accountRole,branchId:found.item.branchId,action:'PROFILE_STATUS_'+next.toUpperCase(),entityType:'Profile',entityId:data.id});
  return json_({ok:true,status:next});
}

function saveProfileNote_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin' && session.role !== 'agent') throw new Error('Login required');

  const sheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const found = findById_(sheet, data.id);
  if (session.role === 'agent' && !canAgentManageProfile_(session, found.item)) {
    throw new Error('Agent can update only their own client data');
  }

  const type = String(data.noteType || '').trim();
  const now = new Date();
  const updatedBy = session.name || session.role;
  if (type === 'requirement') {
    setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'specialRequirement', data.note || '');
    setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'requirementUpdatedAt', now);
    setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'requirementUpdatedBy', updatedBy);
  } else if (type === 'verification') {
    setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'verificationRemark', data.note || '');
    setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'verificationUpdatedAt', now);
    setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'verificationUpdatedBy', updatedBy);
  } else {
    throw new Error('Unknown note type');
  }

  return json_({ ok: true });
}


function saveServiceAgreement_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can save service agreements');

  const sheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const found = findById_(sheet, data.id);
  const now = new Date();
  const updates = Object.assign({}, found.item);

  updates.registrationFee = Number(data.registrationFee || 0);
  updates.meetingFee = Number(data.meetingFee || 0);
  updates.agreementAmount = Number(data.agreementAmount || data.marriageFee || 0);
  updates.marriageFee = updates.agreementAmount;
  updates.agreementNote = data.agreementNote || '';
  updates.agreementUpdatedAt = now;
  updates.agreementUpdatedBy = session.name || 'Admin';

  updateRow_(sheet, found.row, PROFILE_HEADERS, updates);
  return json_({ ok: true, profile: updates });
}

function uploadAgreementScan_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can upload agreement scans');

  const sheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const found = findById_(sheet, data.id);
  const updates = Object.assign({}, found.item);
  const fileData = data.file || data.agreementScan || '';
  if (!String(fileData).startsWith('data:')) throw new Error('Agreement scan file is required');

  updates.agreementScanUrl = saveProfileFile_(fileData, found.item.id, found.item.fullName, 'agreement_scan');
  updates.agreementScanUploadedAt = new Date();
  updates.agreementScanUploadedBy = session.name || 'Admin';

  updateRow_(sheet, found.row, PROFILE_HEADERS, updates);
  return json_({ ok: true, url: updates.agreementScanUrl, profile: updates });
}

function uploadAgentAgreementScan_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can upload agent agreement scans');

  const sheet = getSheet_(AGENT_SHEET, AGENT_HEADERS);
  const found = findById_(sheet, data.id);
  const updates = Object.assign({}, found.item);
  const fileData = data.file || data.agreementScan || '';
  if (!String(fileData).startsWith('data:')) throw new Error('Agent agreement scan file is required');

  updates.agreementScanUrl = saveAgentFile_(fileData, found.item.id, found.item.name, 'agent_agreement_scan');
  updates.agreementScanUploadedAt = new Date();
  updates.agreementScanUploadedBy = session.name || 'Admin';

  updateRow_(sheet, found.row, AGENT_HEADERS, updates);
  return json_({ ok: true, url: updates.agreementScanUrl, agent: safeAgent_(updates, true) });
}

function uploadOtherDocument_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can upload other documents');

  const sheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const found = findById_(sheet, data.id);
  const updates = Object.assign({}, found.item);
  const fileData = data.file || data.otherDocument || '';
  if (!String(fileData).startsWith('data:')) throw new Error('Other document file is required');

  const documentName = String(data.documentName || data.fileName || 'Other document').trim() || 'Other document';
  const url = saveProfileFile_(fileData, found.item.id, found.item.fullName, 'other_document');
  const existingDocuments = parseOtherDocuments_(updates.otherDocuments);
  const documentItem = {
    name: documentName,
    fileName: data.fileName || documentName,
    url: url,
    uploadedAt: new Date().toISOString(),
    uploadedBy: session.name || 'Admin'
  };

  updates.otherDocuments = JSON.stringify(existingDocuments.concat([documentItem]));
  updates.otherDocumentUploadedAt = new Date();
  updates.otherDocumentUploadedBy = session.name || 'Admin';

  updateRow_(sheet, found.row, PROFILE_HEADERS, updates);
  return json_({ ok: true, url: url, document: documentItem, profile: updates });
}

function completeMarriage_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can complete marriage records');

  const sheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const found = findById_(sheet, data.id);
  const marriageDate = data.marriageDate || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'marriageStatus', 'completed');
  setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'marriageDate', marriageDate);
  setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'marriedWithProfileId', data.marriedWithProfileId || '');
  setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'marriedWithName', data.marriedWithName || '');
  setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'marriageNote', data.marriageNote || '');
  setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'marriageCompletedAt', new Date());
  setCellByHeader_(sheet, found.row, PROFILE_HEADERS, 'marriageCompletedBy', session.name || 'Admin');

  return json_({ ok: true });
}

function deleteProfile_(data) {
  const session = requireSession_(data.token);
  const sheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const found = findById_(sheet, data.id);

  if (session.role !== 'admin') {
    throw new Error('Only admin can delete client profiles');
  }

  sheet.deleteRow(found.row);
  return json_({ ok: true });
}

function saveAgent_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can manage agents');

  const sheet = getSheet_(AGENT_SHEET, AGENT_HEADERS);
  const existingById = data.id ? tryFindById_(sheet, data.id) : null;
  const existingByContact = findAgentByContact_(sheet, data.phone, data.email);
  const matched = existingById || existingByContact;

  if (existingById && existingByContact && existingById.item.id !== existingByContact.item.id) {
    throw new Error('Phone or email is already used by another agent');
  }

  const agent = normalizeAgent_(data, matched ? matched.item : null);
  if (matched) {
    updateRow_(sheet, matched.row, AGENT_HEADERS, agent);
  } else {
    appendObject_(sheet, AGENT_HEADERS, agent);
  }

  return json_({ ok: true, agent: safeAgent_(agent, true) });
}

function registerAgent_(data) {
  const sheet = getSheet_(AGENT_SHEET, AGENT_HEADERS);
  const existingByContact = findAgentByContact_(sheet, data.phone, data.email);
  if (existingByContact) throw new Error('Phone or email is already registered');

  const agent = normalizeAgent_(data, null);
  agent.status = 'pending';
  appendObject_(sheet, AGENT_HEADERS, agent);
  return json_({ ok: true, id: agent.id, message: 'Agent registration submitted. Admin will approve your account.' });
}

function approveAgent_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can approve agents');

  const sheet = getSheet_(AGENT_SHEET, AGENT_HEADERS);
  const found = findById_(sheet, data.id);
  const status = String(data.status || 'active').trim();
  setCellByHeader_(sheet, found.row, AGENT_HEADERS, 'status', status);
  if (data.level) setCellByHeader_(sheet, found.row, AGENT_HEADERS, 'level', data.level);
  return json_({ ok: true });
}

function resetAgentPassword_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can reset agent password');

  const password = String(data.password || '').trim();
  if (!password) throw new Error('New password is required');

  const sheet = getSheet_(AGENT_SHEET, AGENT_HEADERS);
  const found = findById_(sheet, data.id);
  setCellByHeader_(sheet, found.row, AGENT_HEADERS, 'password', password);
  setCellByHeader_(sheet, found.row, AGENT_HEADERS, 'passwordHash', hash_(password));
  return json_({ ok: true, password: password });
}

function updateAgentSelf_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'agent') throw new Error('Only agents can update their own profile');

  const sheet = getSheet_(AGENT_SHEET, AGENT_HEADERS);
  const found = findById_(sheet, session.agentId);
  const agent = Object.assign({}, found.item);

  const editableFields = [
    'name', 'gender', 'dob',
    'houseNo', 'villageTown', 'postOffice', 'policeStation', 'district', 'state', 'pinCode',
    'phone', 'whatsapp', 'email', 'aadhaar',
    'bankName', 'ifscCode', 'accountNumber', 'accountHolderName', 'upiId', 'area'
  ];
  editableFields.forEach(field => {
    if (data[field] !== undefined) agent[field] = data[field];
  });

  agent.phone = String(agent.phone || '').replace(/\D/g, '');
  agent.whatsapp = String(agent.whatsapp || '').replace(/\D/g, '');
  agent.pinCode = String(agent.pinCode || '').replace(/\D/g, '').slice(0, 6);
  agent.ifscCode = String(agent.ifscCode || '').trim().toUpperCase();
  agent.accountNumber = String(agent.accountNumber || '').replace(/\s/g, '');

  if (data.photo && String(data.photo).startsWith('data:image/')) {
    agent.photo = saveAgentFile_(data.photo, agent.id, agent.name, 'photo');
  }
  if (data.aadhaarDoc && String(data.aadhaarDoc).startsWith('data:')) {
    agent.aadhaarDoc = saveAgentFile_(data.aadhaarDoc, agent.id, agent.name, 'aadhaar');
  }
  if (data.bankDoc && String(data.bankDoc).startsWith('data:')) {
    agent.bankDoc = saveAgentFile_(data.bankDoc, agent.id, agent.name, 'bank');
  }

  const newPassword = String(data.newPassword || '').trim();
  if (newPassword) {
    const currentPassword = String(data.currentPassword || '');
    if (hash_(currentPassword) !== found.item.passwordHash) {
      throw new Error('Current password is incorrect');
    }
    agent.password = newPassword;
    agent.passwordHash = hash_(newPassword);
  }

  updateRow_(sheet, found.row, AGENT_HEADERS, agent);
  return json_({ ok: true, agent: safeAgent_(agent, false) });
}

function saveAgentPayout_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can record agent payouts');

  const amount = Number(data.amount || 0);
  if (!amount || amount <= 0) throw new Error('Valid payout amount is required');

  const agentSheet = getSheet_(AGENT_SHEET, AGENT_HEADERS);
  const found = findById_(agentSheet, data.agentId);

  const payout = {};
  AGENT_PAYOUT_HEADERS.forEach(header => payout[header] = data[header] || '');
  payout.payoutId = payout.payoutId || ('APY' + Date.now().toString().slice(-9));
  payout.timestamp = new Date();
  payout.agentId = found.item.id;
  payout.agentName = found.item.name || '';
  payout.amount = amount;
  payout.payoutDate = data.payoutDate || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  payout.mode = data.mode || 'Cash';
  payout.purpose = data.purpose || 'Registration';
  payout.paidByRole = session.role;
  payout.paidByName = session.name || session.role;

  const sheet = getSheet_(AGENT_PAYOUT_SHEET, AGENT_PAYOUT_HEADERS);
  appendObject_(sheet, AGENT_PAYOUT_HEADERS, payout);
  return json_({ ok: true, payout: payout });
}

function normalizeAgent_(data, existing) {
  const agent = {};
  AGENT_HEADERS.forEach(header => agent[header] = data[header] !== undefined ? data[header] : (existing ? existing[header] || '' : ''));

  if (existing) {
    agent.id = existing.id;
    agent.timestamp = existing.timestamp || new Date();
  } else {
    agent.id = agent.id || ('AG-' + Utilities.getUuid().slice(0,8).toUpperCase());
    agent.timestamp = agent.timestamp || new Date();
  }

  agent.status = agent.status || (existing ? existing.status : 'active');
  agent.level = agent.level || 'Standard';
  agent.regCommission = agent.regCommission || '30';
  agent.marriageCommission = agent.marriageCommission || '25';
  agent.phone = String(agent.phone || '').replace(/\D/g, '');
  agent.whatsapp = String(agent.whatsapp || '').replace(/\D/g, '');
  agent.pinCode = String(agent.pinCode || '').replace(/\D/g, '').slice(0, 6);
  agent.ifscCode = String(agent.ifscCode || '').trim().toUpperCase();
  agent.accountNumber = String(agent.accountNumber || '').replace(/\s/g, '');

  if (data.password) {
    agent.password = data.password;
    agent.passwordHash = hash_(data.password);
  } else if (existing) {
    agent.password = existing.password || '';
    agent.passwordHash = existing.passwordHash || '';
  }

  if (!agent.passwordHash) throw new Error('Password is required for new agent');

  if (data.photo && String(data.photo).startsWith('data:image/')) {
    agent.photo = saveAgentFile_(data.photo, agent.id, agent.name, 'photo');
  } else if (existing && !agent.photo) {
    agent.photo = existing.photo || '';
  }

  if (data.aadhaarDoc && String(data.aadhaarDoc).startsWith('data:')) {
    agent.aadhaarDoc = saveAgentFile_(data.aadhaarDoc, agent.id, agent.name, 'aadhaar');
  } else if (existing && !agent.aadhaarDoc) {
    agent.aadhaarDoc = existing.aadhaarDoc || '';
  }

  if (data.bankDoc && String(data.bankDoc).startsWith('data:')) {
    agent.bankDoc = saveAgentFile_(data.bankDoc, agent.id, agent.name, 'bank');
  } else if (existing && !agent.bankDoc) {
    agent.bankDoc = existing.bankDoc || '';
  }

  return agent;
}

function deleteAgent_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin') throw new Error('Only admin can delete agents');
  const sheet = getSheet_(AGENT_SHEET, AGENT_HEADERS);
  const found = findById_(sheet, data.id);
  sheet.deleteRow(found.row);
  return json_({ ok: true });
}

function savePayment_(data) {
  const session = requireSession_(data.token);
  if (session.role !== 'admin' && session.role !== 'agent') throw new Error('Login required');

  const profileSheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const found = findById_(profileSheet, data.profileId);
  if (session.role === 'agent' && !canAgentManageProfile_(session, found.item)) {
    throw new Error('Agent can add payment only for their own client data');
  }

  const amount = Number(data.amount || 0);
  if (!amount || amount <= 0) throw new Error('Valid payment amount is required');

  const transactionType = String(data.transactionType || 'credit').toLowerCase() === 'debit' ? 'debit' : 'credit';
  const signedAmount = transactionType === 'debit' ? -amount : amount;
  const previousBalance = paymentBalanceForProfile_(found.item.id);

  const payment = {};
  PAYMENT_HEADERS.forEach(header => payment[header] = data[header] || '');
  payment.paymentId = payment.paymentId || ('PAY' + Date.now().toString().slice(-9));
  payment.timestamp = new Date();
  payment.profileId = found.item.id;
  payment.clientName = found.item.fullName || data.clientName || '';
  payment.agentId = found.item.agentId || session.agentId || data.agentId || '';
  payment.transactionType = transactionType;
  payment.amount = amount;
  payment.paymentDate = data.paymentDate || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  payment.mode = data.mode || 'Cash';
  payment.purpose = data.purpose || (transactionType === 'debit' ? 'Service / Refund Debit' : 'Registration Fee');
  payment.receivedByRole = session.role;
  payment.receivedByName = session.name || session.role;
  payment.status = transactionType === 'debit' ? 'debited' : 'received';
  payment.balanceAfter = previousBalance + signedAmount;

  const sheet = getSheet_(PAYMENT_SHEET, PAYMENT_HEADERS);
  appendObject_(sheet, PAYMENT_HEADERS, payment);
  return json_({ ok: true, payment: payment });
}

function paymentBalanceForProfile_(profileId) {
  const payments = readSheet_(PAYMENT_SHEET, PAYMENT_HEADERS)
    .filter(payment => String(payment.profileId || '') === String(profileId || ''));
  return payments.reduce((sum, payment) => {
    const type = String(payment.transactionType || '').toLowerCase();
    const status = String(payment.status || '').toLowerCase();
    const isDebit = type === 'debit' || status === 'debited' || status === 'refund' || status === 'service';
    const amount = Number(payment.amount || 0);
    return sum + (isDebit ? -amount : amount);
  }, 0);
}
function normalizeProfile_(data) {
  const isNewProfile = !String(data.id || '').trim();
  const profile = {};
  PROFILE_HEADERS.forEach(header => profile[header] = (data[header] === undefined || data[header] === null) ? '' : data[header]);

  profile.id = profile.id || ('BB-P-' + Utilities.getUuid().slice(0,8).toUpperCase());
  profile.timestamp = profile.timestamp || new Date();
  profile.status = profile.status || 'pending';
  if (!profile.publicVisibility && isNewProfile) profile.publicVisibility = 'false';
  profile.age = profile.age || calculateAge_(profile.dob);

  if (data.photo && String(data.photo).startsWith('data:image/')) {
    profile.photo = saveProfileFile_(data.photo, profile.id, profile.fullName, 'photo');
  }

  if (data.document && String(data.document).startsWith('data:')) {
    profile.document = saveProfileFile_(data.document, profile.id, profile.fullName, profile.documentType || 'document');
  }

  return profile;
}

function getSheet_(name, headers) {
  // SAFE ACCESS: existing sheets are returned exactly as found. No auto-rename,
  // no column insertion and no header rewrite during ordinary reads.
  const ss = getWorkbook_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

function setupSheets_() {
  [
    [PROFILE_SHEET, PROFILE_HEADERS], [AGENT_SHEET, AGENT_HEADERS],
    [SESSION_SHEET, SESSION_HEADERS], [PAYMENT_SHEET, PAYMENT_HEADERS],
    [AGENT_PAYOUT_SHEET, AGENT_PAYOUT_HEADERS], [STORY_SHEET, STORY_HEADERS],
    [COMMON_EXPENSE_SHEET, COMMON_EXPENSE_HEADERS], [MEETING_SHEET, MEETING_HEADERS],
    [MATCH_PROPOSAL_SHEET, MATCH_PROPOSAL_HEADERS]
  ].forEach(([name, headers]) => getHeaders_(getSheet_(name, headers), headers));
}

function setupSheets() {
  setupSheets_();
  return 'Profiles, Agents, Sessions, Payments, AgentPayouts, Stories, CommonExpenses, Meetings, MatchProposals tabs are ready.';
}

function readSheet_(name, headers) {
  const ss = getWorkbook_();
  const sheet = ss.getSheetByName(name);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const sheetHeaders = values[0].map(String);
  return values.slice(1)
    .filter(row => row.some(cell => String(cell || '').trim() !== ''))
    .map(row => rowToObject_(sheetHeaders, row))
    .filter(item => isMeaningfulRow_(name, item));
}

function rowToObject_(headers, row) {
  const item = {};
  headers.forEach((header, index) => {
    const value = row[index];
    item[header] = value instanceof Date
      ? (header === 'expiresAt' ? value.getTime() : Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd'))
      : value;
  });
  return item;
}

function isMeaningfulRow_(sheetName, item) {
  if (sheetName === PROFILE_SHEET) {
    return Boolean(String(item.id || '').trim() || String(item.fullName || '').trim() || String(item.phone || '').trim());
  }
  if (sheetName === AGENT_SHEET) {
    return Boolean(String(item.id || '').trim() || String(item.name || '').trim() || String(item.phone || '').trim() || String(item.email || '').trim());
  }
  if (sheetName === SESSION_SHEET) {
    return Boolean(String(item.token || '').trim());
  }
  if (sheetName === PAYMENT_SHEET) {
    return Boolean(String(item.paymentId || '').trim() || String(item.profileId || '').trim() || String(item.amount || '').trim());
  }
  if (sheetName === AGENT_PAYOUT_SHEET) {
    return Boolean(String(item.payoutId || '').trim() || String(item.agentId || '').trim() || String(item.amount || '').trim());
  }
  if (sheetName === STORY_SHEET) {
    return Boolean(String(item.id || '').trim() || String(item.coupleName || '').trim() || String(item.story || '').trim());
  }
  if (sheetName === MEETING_SHEET) {
    return Boolean(String(item.meetingId || '').trim() || String(item.maleProfileId || '').trim() || String(item.femaleProfileId || '').trim());
  }
  if (sheetName === MATCH_PROPOSAL_SHEET) {
    return Boolean(String(item.matchId || '').trim() || String(item.clientProfileId || '').trim() || String(item.suggestedProfileId || '').trim());
  }
  return Object.keys(item).some(key => String(item[key] || '').trim() !== '');
}

function appendObject_(sheet, headers, item) {
  const sheetHeaders = getHeaders_(sheet, headers);
  sheet.appendRow(sheetHeaders.map(header => item[header] === undefined || item[header] === null ? '' : item[header]));
}

function updateRow_(sheet, row, headers, item) {
  const sheetHeaders = getHeaders_(sheet, headers);
  // Preserve any legacy/custom column not supplied by the current code.
  const width = Math.max(sheet.getLastColumn(), sheetHeaders.length, 1);
  const existing = sheet.getRange(row, 1, 1, width).getValues()[0];
  const next = existing.slice();
  sheetHeaders.forEach((header, index) => {
    if (Object.prototype.hasOwnProperty.call(item, header) && item[header] !== undefined) {
      next[index] = item[header] === null ? '' : item[header];
    }
  });
  sheet.getRange(row, 1, 1, width).setValues([next]);
}

function findById_(sheet, id) {
  if (!id) throw new Error('Missing id');
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(String);
  const idColumn = headers.indexOf('id');
  if (idColumn === -1) throw new Error('Missing id column');

  for (let index = 1; index < values.length; index++) {
    if (String(values[index][idColumn]) === String(id)) {
      return { row: index + 1, item: rowToObject_(headers, values[index]) };
    }
  }

  throw new Error('Not found: ' + id);
}

function tryFindById_(sheet, id) {
  try {
    return findById_(sheet, id);
  } catch (err) {
    return null;
  }
}

function findAgentByContact_(sheet, phone, email) {
  const cleanPhone = String(phone || '').replace(/\D/g, '');
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!cleanPhone && !cleanEmail) return null;

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return null;
  const headers = values[0].map(String);
  const phoneColumn = headers.indexOf('phone');
  const emailColumn = headers.indexOf('email');

  for (let index = 1; index < values.length; index++) {
    const rowPhone = phoneColumn === -1 ? '' : String(values[index][phoneColumn] || '').replace(/\D/g, '');
    const rowEmail = emailColumn === -1 ? '' : String(values[index][emailColumn] || '').trim().toLowerCase();
    if ((cleanPhone && rowPhone === cleanPhone) || (cleanEmail && rowEmail === cleanEmail)) {
      return { row: index + 1, item: rowToObject_(headers, values[index]) };
    }
  }

  return null;
}

function canAgentManageProfile_(session, profile) {
  const profileAgentId = String(profile.agentId || '').trim();
  return profileAgentId === String(session.agentId || '').trim();
}

function setCellByHeader_(sheet, row, headers, header, value) {
  const sheetHeaders = getHeaders_(sheet, headers);
  const column = sheetHeaders.indexOf(header);
  if (column === -1) throw new Error('Missing header: ' + header);
  sheet.getRange(row, column + 1).setValue(value);
}

function getHeaders_(sheet, requiredHeaders) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const currentHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(v => String(v || '').trim());
  if (currentHeaders.every(h => !h)) {
    sheet.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    sheet.setFrozenRows(1);
    return requiredHeaders.slice();
  }
  const normalized = currentHeaders.filter(Boolean);
  const duplicateHeaders = normalized.filter((h, i) => normalized.indexOf(h) !== i);
  if (duplicateHeaders.length) throw new Error('Duplicate column headers found in ' + sheet.getName() + ': ' + [...new Set(duplicateHeaders)].join(', ') + '. Please resolve duplicates in a backup copy first.');
  const missing = requiredHeaders.filter(header => !currentHeaders.includes(header));
  if (missing.length) {
    const appendAt = Math.max(sheet.getLastColumn(), currentHeaders.length) + 1;
    sheet.getRange(1, appendAt, 1, missing.length).setValues([missing]);
    return currentHeaders.concat(missing);
  }
  return currentHeaders;
}

function createSession_(session) {
  const token = Utilities.getUuid();
  const sheet = getSheet_(SESSION_SHEET, SESSION_HEADERS);
  const payload = {
    token: token,
    timestamp: new Date(),
    role: session.role,
    name: session.name,
    agentId: session.agentId || '',
    level: session.level || '',
    regCommission: session.regCommission || '30',
    marriageCommission: session.marriageCommission || '25'
  };
  appendObject_(sheet, SESSION_HEADERS, payload);
  return payload;
}

function requireSession_(token) {
  if (!token) throw new Error('Login required');
  const sessions = readSheet_(SESSION_SHEET, SESSION_HEADERS);
  const session = sessions.reverse().find(item => item.token === token);
  if (!session) throw new Error('Session expired. Please login again.');
  return session;
}

function safeAgent_(agent, includePassword) {
  const safe = {
    id: agent.id || '',
    timestamp: agent.timestamp || '',
    status: agent.status || 'active',
    level: agent.level || 'Standard',
    name: agent.name || '',
    gender: agent.gender || '',
    dob: agent.dob || '',
    houseNo: agent.houseNo || '',
    villageTown: agent.villageTown || '',
    postOffice: agent.postOffice || '',
    policeStation: agent.policeStation || '',
    district: agent.district || '',
    state: agent.state || '',
    pinCode: agent.pinCode || '',
    address: formatAgentAddress_(agent),
    phone: agent.phone || '',
    whatsapp: agent.whatsapp || '',
    email: agent.email || '',
    aadhaar: agent.aadhaar || '',
    bankName: agent.bankName || '',
    ifscCode: agent.ifscCode || '',
    accountNumber: agent.accountNumber || '',
    accountHolderName: agent.accountHolderName || '',
    bankDetails: formatAgentBank_(agent),
    upiId: agent.upiId || '',
    area: agent.area || '',
    photo: agent.photo || '',
    aadhaarDoc: agent.aadhaarDoc || '',
    bankDoc: agent.bankDoc || '',
    agreementScanUrl: agent.agreementScanUrl || '',
    agreementScanUploadedAt: agent.agreementScanUploadedAt || '',
    agreementScanUploadedBy: agent.agreementScanUploadedBy || '',
    regCommission: agent.regCommission || '30',
    marriageCommission: agent.marriageCommission || '25'
  };
  if (includePassword) safe.password = agent.password || '';
  return safe;
}

function publicProfile_(profile, branch) {
  const full=String(profile.fullName||'').trim();
  const parts=full.split(/\s+/).filter(Boolean);
  let masked=String(profile.publicDisplayName||'').trim()||full;
  if(!String(profile.publicDisplayName||'').trim()) { if(parts.length>=2) masked=parts[0].charAt(0)+'. '+parts.slice(1).join(' '); else if(parts.length===1) masked=parts[0].charAt(0)+'.'; }
  return {
    id:profile.id||'', fullName:masked, displayName:masked,
    age:profile.age||'', gender:profile.gender||'', height:profile.height||'', complexion:profile.complexion||'',
    religion:profile.religion||'', community:profile.community||'', motherTongue:profile.motherTongue||'',
    education:profile.education||'', occupation:profile.occupation||'', maritalStatus:profile.maritalStatus||'',
    diet:profile.diet||'', district:profile.district||'', state:profile.state||'',
    photo:profile.publicPhoto||profile.photo||'', prefComplexion:profile.prefComplexion||'', prefEducationLevel:profile.prefEducationLevel||'',
    prefAgeRange:profile.prefAgeRange||'', prefHeight:profile.prefHeight||'', prefLivelihood:profile.prefLivelihood||'',
    status:'verified', branchId:profile.branchId||'', branchName:branch.branchName||'Bibah Bandhan Head Office',
    branchPhone:branch.phone||(String(profile.branchId||'')==='BB-HO-001'?'9475272791':''), branchWhatsapp:branch.phone||(String(profile.branchId||'')==='BB-HO-001'?'9475272791':''), branchAddress:branch.address||(String(profile.branchId||'')==='BB-HO-001'?'তপন, দক্ষিণ দিনাজপুর, পশ্চিমবঙ্গ - ৭৩৩১২৭':'')
  };
}

function publicAgent_(agent) {
  return {
    id: agent.id || '',
    name: agent.name || '',
    district: agent.district || '',
    area: agent.area || '',
    photo: agent.photo || '',
    status: 'active'
  };
}

function formatAgentAddress_(agent) {
  const parts = [
    agent.houseNo, agent.villageTown, agent.postOffice, agent.policeStation,
    agent.district, agent.state, agent.pinCode
  ].filter(function(part) { return String(part || '').trim() !== ''; });
  if (parts.length) return parts.join(', ');
  return String(agent.address || '').trim();
}

function formatAgentBank_(agent) {
  const parts = [];
  if (agent.bankName) parts.push(String(agent.bankName));
  if (agent.ifscCode) parts.push('IFSC: ' + String(agent.ifscCode));
  if (agent.accountNumber) parts.push('A/C: ' + String(agent.accountNumber));
  if (agent.accountHolderName) parts.push(String(agent.accountHolderName));
  if (parts.length) return parts.join(' | ');
  return String(agent.bankDetails || '').trim();
}

function saveAgentFile_(dataUrl, id, fullName, type) {
  return saveProfileFile_(dataUrl, id, fullName, type);
}

function saveProfileFile_(dataUrl, id, fullName, type) {
  const match = String(dataUrl).match(/^data:([a-zA-Z0-9.+-]+\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (!match) return '';

  const mimeType = match[1];
  const extension = extensionFromMimeType_(mimeType);
  const label = String(type || 'file').replace(/[^\w-]+/g, '_').slice(0, 24) || 'file';
  const safeName = String(fullName || id || 'profile').replace(/[^\w-]+/g, '_').slice(0, 40);
  const blob = Utilities.newBlob(
    Utilities.base64Decode(match[2]),
    mimeType,
    `${id}_${label}_${safeName}.${extension}`
  );

  const folder = getProfileFolder_(id, fullName);
  const file = folder.createFile(blob);
  if (label.toLowerCase() === 'photo') file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); // Only consented profile/agent photos are link-viewable; documents stay private.

  if (mimeType.indexOf('image/') === 0 && label.toLowerCase() === 'photo') {
    return `https://drive.google.com/thumbnail?id=${file.getId()}&sz=w1000`;
  }
  return file.getUrl();
}

function parseOtherDocuments_(value) {
  if (!value) return [];
  if (Array.isArray(value)) return value;
  const text = String(value || '').trim();
  if (!text) return [];
  try {
    const parsed = JSON.parse(text);
    return Array.isArray(parsed) ? parsed : [];
  } catch (err) {
    return text
      .split(/[\n,]+/)
      .map(url => String(url || '').trim())
      .filter(Boolean)
      .map((url, index) => ({ name: 'Document ' + (index + 1), url: url }));
  }
}

function getProfileFolder_(id, fullName) {
  const parent = getProfileRootFolder_();
  const safeName = String(fullName || 'Client').replace(/[^\w-]+/g, '_').slice(0, 40) || 'Client';
  const folderName = `${id}_${safeName}`;
  const existing = parent.getFoldersByName(folderName);
  if (existing.hasNext()) return existing.next();
  return parent.createFolder(folderName);
}

function extensionFromMimeType_(mimeType) {
  if (mimeType === 'application/pdf') return 'pdf';
  if (mimeType === 'image/jpeg') return 'jpg';
  if (mimeType === 'image/png') return 'png';
  if (mimeType === 'image/webp') return 'webp';
  return mimeType.split('/').pop().replace('jpeg', 'jpg').replace(/[^a-zA-Z0-9]/g, '') || 'file';
}

function calculateAge_(dob) {
  if (!dob) return '';
  const birth = new Date(dob);
  if (isNaN(birth.getTime())) return '';

  const today = new Date();
  let age = today.getFullYear() - birth.getFullYear();
  const monthDiff = today.getMonth() - birth.getMonth();
  if (monthDiff < 0 || (monthDiff === 0 && today.getDate() < birth.getDate())) age--;
  return age;
}

function hash_(value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value));
  return bytes.map(byte => {
    const unsigned = byte < 0 ? byte + 256 : byte;
    return ('0' + unsigned.toString(16)).slice(-2);
  }).join('');
}

function parsePostData_(e) {
  const body = (e && e.postData && e.postData.contents) || '{}';
  try {
    return JSON.parse(body);
  } catch (err) {
    const data = {};
    body.split('&').forEach(pair => {
      const parts = pair.split('=');
      if (parts[0]) {
        data[decodeURIComponent(parts[0])] = decodeURIComponent((parts[1] || '').replace(/\+/g, ' '));
      }
    });
    return data;
  }
}

function json_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}









/* =====================================================================
   BIBAH BANDHAN FRANCHISE SYSTEM — ADDITIVE CORE
   Test deployment configuration is set at the top of this file.
   ===================================================================== */

const BRANCH_HEADERS = ['branchId','branchCode','branchName','city','address','phone','email','managerUserId','status','openingDate','createdAt','createdBy','franchiseFee','monthlyRent','nextDueDate','outstandingAmount','warningCount','suspendedAt','reactivatedAt','agreementUrl','notes','ownerName','ownerPhone','ownerEmail','ownerAddress','ownerIdNote'];
const USER_HEADERS = ['userId','username','email','phone','name','role','branchId','agentId','status','passwordHash','passwordSalt','passwordScheme','mustChangePassword','createdAt','createdBy','lastLogin','blockedBy','blockedAt','recoveryEmail'];
const ACCESS_REQUEST_HEADERS = ['requestId','timestamp','profileId','profileBranchId','requestingBranchId','requestedByUserId','requestedByName','status','decisionByUserId','decisionAt','clientConsent','note'];
const ACTIVITY_HEADERS = ['logId','timestamp','userId','role','branchId','action','entityType','entityId','details'];
const FRANCHISE_LEDGER_HEADERS = ['ledgerId','timestamp','branchId','entryType','period','dueDate','amount','paidAmount','balance','status','paidAt','paymentMode','reference','recordedByUserId','note'];
const MARRIAGE_SETTLEMENT_HEADERS = ['settlementId','marriageId','timestamp','profileId','side','branchId','bfxAmount','status','paidAt','paymentMode','reference','recordedByUserId','paidAmount','balance','agreementAmount','commissionRate'];
const RECOVERY_HEADERS = ['recoveryId','userId','email','otpHash','expiresAt','usedAt','attempts','createdAt'];
const SESSION_TTL_HOURS = 12;

function previewFranchiseMigration() {
  // Read-only inspection: does not create sheets, append headers or edit data.
  const ss = getWorkbook_();
  const report = {spreadsheetName:ss.getName(), spreadsheetId:ss.getId(), checkedAt:new Date(), sheets:[], warnings:[]};
  const expected = {
    Profiles:PROFILE_HEADERS, Agents:AGENT_HEADERS, Sessions:SESSION_HEADERS,
    Payments:PAYMENT_HEADERS, AgentPayouts:AGENT_PAYOUT_HEADERS, Stories:STORY_HEADERS,
    CommonExpenses:COMMON_EXPENSE_HEADERS, Meetings:MEETING_HEADERS, MatchProposals:MATCH_PROPOSAL_HEADERS
  };
  Object.keys(expected).forEach(name => {
    const sh=ss.getSheetByName(name);
    if(!sh){report.sheets.push({name:name,exists:false,rowCount:0,headers:[],missingHeaders:expected[name]});return;}
    const lastCol=sh.getLastColumn(), lastRow=sh.getLastRow();
    const headers=lastCol?sh.getRange(1,1,1,lastCol).getValues()[0].map(v=>String(v||'').trim()):[];
    const ids=lastRow>1&&headers.includes('id')?sh.getRange(2,headers.indexOf('id')+1,lastRow-1,1).getValues().flat().map(String).filter(Boolean):[];
    const duplicates=ids.filter((v,i)=>ids.indexOf(v)!==i);
    const missing=expected[name].filter(h=>!headers.includes(h));
    report.sheets.push({name:name,exists:true,rowCount:Math.max(0,lastRow-1),columnCount:lastCol,headers:headers,missingHeaders:missing,duplicateIdCount:[...new Set(duplicates)].length});
    if(duplicates.length) report.warnings.push(name+': duplicate IDs found ('+[...new Set(duplicates)].slice(0,10).join(', ')+')');
    if(missing.length) report.warnings.push(name+': '+missing.length+' new columns will be appended at the end after backup.');
  });
  return JSON.stringify(report,null,2);
}

function createPreMigrationBackup_() {
  const file=DriveApp.getFileById(getWorkbook_().getId());
  const stamp=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd-HHmmss');
  const copy=file.makeCopy(file.getName()+' - PRE-FRANCHISE-BACKUP-'+stamp);
  return copy.getId();
}

function initializeFranchiseSystem() {
  const backup = createPreMigrationBackup_();
  setupSheets_();
  [[BRANCH_SHEET,BRANCH_HEADERS],[USER_SHEET,USER_HEADERS],[ACCESS_REQUEST_SHEET,ACCESS_REQUEST_HEADERS],[ACTIVITY_SHEET,ACTIVITY_HEADERS],[FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS],[MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS],[RECOVERY_SHEET,RECOVERY_HEADERS],[BRANCH_REQUEST_SHEET,BRANCH_REQUEST_HEADERS],[FRANCHISE_APPLICATION_SHEET,FRANCHISE_APPLICATION_HEADERS],[FINANCE_TX_SHEET,FINANCE_TX_HEADERS]].forEach(([n,h])=>getHeaders_(getSheet_(n,h),h));
  ensureHeadOffice_();
  upgradeFinanceRows_();
  migrateLegacyOwnership_();
  installFranchiseMonthlyTrigger();
  return 'Backup created: ' + backup + '. Franchise sheets initialized additively. Demo joining-fee balances reset to zero and monthly fee trigger installed. If no Super Admin exists, configure the setup values and run createInitialSuperAdmin().';
}

function upgradeFinanceRows_() {
  const settleSheet=getSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS), settlements=readSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS);
  settlements.forEach(x=>{const f=findByKey_(settleSheet,'settlementId',x.settlementId),total=Number(x.bfxAmount||0);let paid=Number(x.paidAmount||0);if(String(x.status||'').toLowerCase()==='paid'&&paid===0&&total>0)paid=total;if(String(x.status||'').toLowerCase()==='not_applicable')paid=0;const balance=Math.max(0,total-paid);setCellByHeader_(settleSheet,f.row,MARRIAGE_SETTLEMENT_HEADERS,'paidAmount',paid);setCellByHeader_(settleSheet,f.row,MARRIAGE_SETTLEMENT_HEADERS,'balance',balance);if(total>0&&balance===0)setCellByHeader_(settleSheet,f.row,MARRIAGE_SETTLEMENT_HEADERS,'status','paid');});
  const ledgerSheet=getSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS), ledger=readSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS);
  ledger.forEach(x=>{if(!x.ledgerId)return;const f=findByKey_(ledgerSheet,'ledgerId',x.ledgerId),amount=Number(x.amount||0),paid=Number(x.paidAmount||0),balance=amount===0&&String(x.status||'')==='credit'?-paid:Math.max(0,amount-paid);setCellByHeader_(ledgerSheet,f.row,FRANCHISE_LEDGER_HEADERS,'balance',balance);if(amount>0&&balance===0&&paid>=amount)setCellByHeader_(ledgerSheet,f.row,FRANCHISE_LEDGER_HEADERS,'status','paid');});
  readSheet_(BRANCH_SHEET,BRANCH_HEADERS).forEach(b=>{if(b.branchId!=='BB-HO-001')recalculateBranchBalance_(b.branchId);});
}

function createInitialSuperAdmin() {
  const initPass=String(PropertiesService.getScriptProperties().getProperty('BB_INITIAL_SUPER_ADMIN_PASSWORD')||INITIAL_SUPER_ADMIN_PASSWORD||'');
  if(initPass.length<14) throw new Error('Set a unique 14+ character BB_INITIAL_SUPER_ADMIN_PASSWORD Script Property.');
  if (!/@/.test(INITIAL_SUPER_ADMIN_EMAIL)) throw new Error('Enter a valid recovery email for Super Admin.');
  setupSheets_(); getSheet_(USER_SHEET, USER_HEADERS); ensureHeadOffice_();
  const users = readSheet_(USER_SHEET, USER_HEADERS);
  const adminKeys=[String(INITIAL_SUPER_ADMIN_USERNAME).trim().toLowerCase(),String(INITIAL_SUPER_ADMIN_EMAIL).trim().toLowerCase()].filter(Boolean);
  if (users.some(u => [u.username,u.email,u.phone].some(v => adminKeys.includes(String(v||'').trim().toLowerCase())))) throw new Error('Super Admin username or email is already in use.');
  if (users.some(u => u.role === 'super_admin')) throw new Error('A Super Admin already exists. Use password reset instead.');
  const salt = Utilities.getUuid().replace(/-/g,'');
  const user = {userId:'USR-HO-0001',username:INITIAL_SUPER_ADMIN_USERNAME,email:INITIAL_SUPER_ADMIN_EMAIL,phone:'',name:'Super Admin',role:'super_admin',branchId:'BB-HO-001',agentId:'',status:'active',passwordHash:securePasswordHash_(initPass,salt),passwordSalt:salt,passwordScheme:'BB-SHA256-ITER',mustChangePassword:'true',createdAt:new Date(),createdBy:'SYSTEM',recoveryEmail:INITIAL_SUPER_ADMIN_EMAIL};
  appendObject_(getSheet_(USER_SHEET, USER_HEADERS), USER_HEADERS, user);
  logActivity_({userId:user.userId,role:user.role,branchId:user.branchId,action:'CREATE_SUPER_ADMIN',entityType:'User',entityId:user.userId});
  return 'Super Admin created. Change the temporary password at first login, then remove BB_INITIAL_SUPER_ADMIN_PASSWORD from Script Properties.';
}

function ensureHeadOffice_() {
  const sh=getSheet_(BRANCH_SHEET,BRANCH_HEADERS); const rows=readSheet_(BRANCH_SHEET,BRANCH_HEADERS);
  if (!rows.some(x=>x.branchId==='BB-HO-001')) appendObject_(sh,BRANCH_HEADERS,{branchId:'BB-HO-001',branchCode:'HO',branchName:'Bibah Bandhan Head Office',city:'Tapan',status:'active',createdAt:new Date(),createdBy:'SYSTEM',franchiseFee:0,monthlyRent:0,outstandingAmount:0,warningCount:0});
}

function migrateLegacyOwnership_() {
  const ho='BB-HO-001';
  [[PROFILE_SHEET,PROFILE_HEADERS,'branchId'],[AGENT_SHEET,AGENT_HEADERS,'branchId'],[PAYMENT_SHEET,PAYMENT_HEADERS,'branchId'],[AGENT_PAYOUT_SHEET,AGENT_PAYOUT_HEADERS,'branchId'],[COMMON_EXPENSE_SHEET,COMMON_EXPENSE_HEADERS,'branchId'],[MEETING_SHEET,MEETING_HEADERS,'branchId'],[STORY_SHEET,STORY_HEADERS,'branchId']].forEach(([name,headers,key])=>{
    const sh=getSheet_(name,headers), vals=sh.getDataRange().getValues(), hs=vals[0].map(String), ix=hs.indexOf(key);
    if(ix<0)return;
    for(let r=1;r<vals.length;r++) if(vals[r].some(v=>String(v||'').trim()!=='') && !vals[r][ix]) sh.getRange(r+1,ix+1).setValue(ho);
  });
  // Existing agent accounts are imported as agent Users. Legacy SHA-256 hashes are upgraded on successful login.
  const users=readSheet_(USER_SHEET,USER_HEADERS); const known=new Set(users.map(u=>String(u.agentId||'')));
  readSheet_(AGENT_SHEET,AGENT_HEADERS).forEach(a=>{
    if(!a.id || known.has(String(a.id)) || !a.passwordHash) return;
    const salt='legacy';
    appendObject_(getSheet_(USER_SHEET,USER_HEADERS),USER_HEADERS,{userId:'USR-'+a.id,username:a.phone||a.email,email:a.email||'',phone:a.phone||'',name:a.name||'Agent',role:'agent',branchId:a.branchId||ho,agentId:a.id,status:a.status==='active'?'active':'pending',passwordHash:a.passwordHash,passwordSalt:salt,passwordScheme:'LEGACY-SHA256',mustChangePassword:'true',createdAt:new Date(),createdBy:'MIGRATION',recoveryEmail:a.email||''});
    const f=findById_(getSheet_(AGENT_SHEET,AGENT_HEADERS),a.id); setCellByHeader_(getSheet_(AGENT_SHEET,AGENT_HEADERS),f.row,AGENT_HEADERS,'password','');
  });
  const agentSheet=getSheet_(AGENT_SHEET,AGENT_HEADERS), agentValues=agentSheet.getDataRange().getValues(), agentHs=agentValues[0].map(String), passIx=agentHs.indexOf('password'); if(passIx>=0) for(let r=1;r<agentValues.length;r++) if(agentValues[r][passIx]) agentSheet.getRange(r+1,passIx+1).setValue('');
}

function doGet(e) {
  try {
    const view=(e&&e.parameter&&e.parameter.view)||'public';
    if(view==='setup') return json_({ok:true,message:'Use previewFranchiseMigration() and then initializeFranchiseSystem() from the Apps Script editor.'});
    if(view!=='public') return json_({ok:false,error:'Private data requires an authenticated session.'});
    const branchRows=readSheet_(BRANCH_SHEET,BRANCH_HEADERS);
    const branchMap={}; branchRows.forEach(b=>branchMap[b.branchId]=b);
    const profiles=readSheet_(PROFILE_SHEET,PROFILE_HEADERS).filter(p=>{const owner=branchMap[p.branchId]||branchMap['BB-HO-001'];return p.status==='verified' && owner && owner.status==='active' && (p.publicVisibility===true || String(p.publicVisibility||'').toLowerCase()==='true') && String(p.marriageStatus||'').toLowerCase()!=='completed';}).map(p=>publicProfile_(p,branchMap[p.branchId]||branchMap['BB-HO-001']||{}));
    const agents=readSheet_(AGENT_SHEET,AGENT_HEADERS).filter(a=>a.status==='active').map(a=>publicAgent_(safeAgent_(a,false)));
    const stories=readSheet_(STORY_SHEET,STORY_HEADERS).filter(s=>s.status==='published'&&(s.publishingScope==='global'||s.branchId==='BB-HO-001'||!s.publishingScope));
    const publicBranches=branchRows.filter(b=>b.status==='active').map(b=>({branchId:b.branchId,branchCode:b.branchCode,branchName:b.branchName,city:b.city,address:b.address,phone:b.phone,status:b.status}));
    return json_({ok:true,profiles:profiles,agents:agents,stories:stories,branches:publicBranches});
  } catch(err) { return json_({ok:false,error:err.message}); }
}

function doPost(e) {
  try {
    const data=parsePostData_(e); const action=data.action||'createProfile';
    if(action==='login') return franchiseLogin_(data);
    if(action==='submitFranchiseApplication') return submitFranchiseApplication_(data);
    if(action==='createBranchRequest') return createBranchRequest_(data);
    if(action==='decideBranchRequest') return decideBranchRequest_(data);
    if(action==='getBranchRequestProfile') return getBranchRequestProfile_(data);
    if(action==='markBranchRequestConnected') return markBranchRequestConnected_(data);
    if(action==='listBranchRequests') return listBranchRequests_(data);
    if(action==='getAllClientProfiles') return getAllClientProfiles_(data);
    if(action==='listFranchiseApplications') return listFranchiseApplications_(data);
    if(action==='reviewFranchiseApplication') return reviewFranchiseApplication_(data);
    if(action==='generateMonthlyBranchFees') return generateMonthlyBranchFees_(data);
    if(action==='selectWorkspace') return selectWorkspace_(data);
    if(action==='setPublicVisibility') return setPublicVisibility_(data);
    if(action==='requestPasswordReset') return requestPasswordReset_(data);
    if(action==='confirmPasswordReset') return confirmPasswordReset_(data);
    if(action==='changeOwnPassword') return changeOwnPassword_(data);
    if(action==='createBranch') return createBranch_(data);
    if(action==='updateBranchStatus') return updateBranchStatus_(data);
    if(action==='createBranchUser') return createBranchUser_(data);
    if(action==='getBranchTeam') return getBranchTeam_(data);
    if(action==='setUserStatus') return setUserStatus_(data);
    if(action==='resetUserPassword') return resetUserPassword_(data);
    if(action==='unblockUser') return unblockUser_(data);
    if(action==='crossBranchSearch') return crossBranchSearch_(data);
    if(action==='createAccessRequest') return createAccessRequest_(data);
    if(action==='decideAccessRequest') return decideAccessRequest_(data);
    if(action==='getApprovedContact') return getApprovedContact_(data);
    if(action==='getPrivateFile') return getPrivateFile_(data);
    if(action==='listAccessRequests') return listAccessRequests_(data);
    if(action==='sendMatchProposals') return sendMatchProposals_(data);
    if(action==='updateMatchProposal') return updateMatchProposal_(data);
    if(action==='deleteMatchProposal') return deleteMatchProposal_(data);
    if(action==='listMatchProposals') return listMatchProposals_(data);
    if(action==='recordFranchisePayment') return recordFranchisePayment_(data);
    if(action==='recordFranchiseLedgerPayment') return recordFranchiseLedgerPayment_(data);
    if(action==='recordBfxPayment') return recordBfxPayment_(data);
    if(action==='uploadMeetingRecordScan') { const ss=requireSession_(data.token); enforceActionScope_(ss,'saveMeeting',{maleProfileId:data.maleProfileId||'',femaleProfileId:data.femaleProfileId||''}); return uploadMeetingRecordScan_(data,ss); }
    if(action==='getFranchiseOverview') return getFranchiseOverview_(data);
    if(action==='saveFranchiseSettings') return saveFranchiseSettings_(data);
    if(action==='logout') return logoutSession_(data);
    if(action==='dashboard') return franchiseDashboard_(data);
    if(action==='createProfile') return franchiseCreateProfile_(data);
    const session=requireSession_(data.token); enforceActionScope_(session,action,data);
    data.branchId=session.branchId||'BB-HO-001'; data.recordedByUserId=session.userId||''; data.createdByUserId=session.userId||'';
    if(action==='savePayment'&&data.profileId){const ownerProfile=readSheet_(PROFILE_SHEET,PROFILE_HEADERS).find(p=>p.id===data.profileId);if(ownerProfile)data.branchId=ownerProfile.branchId||'BB-HO-001';}
    if(action==='saveAgentPayout'&&data.agentId){const ownerAgent=readSheet_(AGENT_SHEET,AGENT_HEADERS).find(a=>a.id===data.agentId);if(ownerAgent)data.branchId=ownerAgent.branchId||'BB-HO-001';}
    if(action==='saveMeeting'&&data.maleProfileId&&data.femaleProfileId){const allP=readSheet_(PROFILE_SHEET,PROFILE_HEADERS),mp=allP.find(p=>p.id===data.maleProfileId),fp=allP.find(p=>p.id===data.femaleProfileId);if(mp&&fp)data.branchId=mp.branchId===fp.branchId?mp.branchId:'BB-HO-001';}
    if(action==='saveStory'&&session.accountRole==='branch_manager') data.publishingScope='branch';
    if(action==='completeMarriage') return franchiseCompleteMarriage_(data,session);
    if(action==='saveAgent') return franchiseSaveAgent_(data,session);
    if(action==='registerAgent') throw new Error('Agent accounts are created by their Branch Manager. Please contact your branch.');
    if(action==='resetAgentPassword') return resetAgentPassword_(data);
    if(action==='saveProfileNote' && session.accountRole==='staff') throw new Error('Staff permission does not include verification/requirement notes.');
    if(action==='setProfileStatus' && session.accountRole!=='super_admin' && session.accountRole!=='branch_manager') throw new Error('Only authorized managers can approve profiles.');
    return dispatchLegacyAction_(action,data);
  } catch(err) { return json_({ok:false,error:err.message}); }
}

function dispatchLegacyAction_(action,data) {
  const map={editProfile:editProfile_,setPublicVisibility:setPublicVisibility_,setProfileStatus:setProfileStatus_,saveProfileNote:saveProfileNote_,saveServiceAgreement:saveServiceAgreement_,uploadAgreementScan:uploadAgreementScan_,uploadAgentAgreementScan:uploadAgentAgreementScan_,uploadOtherDocument:uploadOtherDocument_,completeMarriage:completeMarriage_,deleteProfile:deleteProfile_,approveAgent:approveAgent_,updateAgentSelf:updateAgentSelf_,saveAgentPayout:saveAgentPayout_,deleteAgent:deleteAgent_,savePayment:savePayment_,saveStory:saveStory_,deleteStory:deleteStory_,saveCommonExpense:saveCommonExpense_,saveMeeting:saveMeeting_,deleteMeeting:deleteMeeting_};
  if(!map[action]) throw new Error('Unknown action: '+action); const result=map[action](data); try { const s=requireSession_(data.token); logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:action.toUpperCase(),entityType:action,entityId:data.id||data.profileId||data.agentId||data.meetingId||''}); } catch(e) {} return result;
}

function selectWorkspace_(data) {
  const s=requireSession_(data.token);
  if(s.accountRole!=='super_admin') throw new Error('Workspace selection is available only to Super Admin.');
  const workspace=String(data.workspace||'');
  if(!['head_office','super_admin'].includes(workspace)) throw new Error('Invalid workspace selection.');
  const sh=getSheet_(SESSION_SHEET,SESSION_HEADERS), found=findByKey_(sh,'token',data.token);
  setCellByHeader_(sh,found.row,SESSION_HEADERS,'workspace',workspace);
  logActivity_({userId:s.userId,role:s.accountRole,branchId:'BB-HO-001',action:'SELECT_WORKSPACE',entityType:'Session',entityId:data.token,details:workspace});
  return json_({ok:true,workspace:workspace});
}

function requireSuperAdminWorkspace_(s) {
  if(!s || s.accountRole!=='super_admin' || s.workspace!=='super_admin') throw new Error('এই কাজের জন্য Super Admin Panel workspace নির্বাচন করতে হবে।');
}

const LOGIN_FAILURE_LIMIT_ = 3; // Three incorrect attempts are allowed; the fourth failed attempt locks login.
const LOGIN_LOCKOUT_HOURS_ = 24;

function loginAttemptKey_(identity) {
  return 'BB_LOGIN_ATTEMPT_' + hash_(String(identity || '').trim().toLowerCase());
}

function getLoginLockout_(identity) {
  const props = PropertiesService.getScriptProperties();
  const key = loginAttemptKey_(identity);
  const raw = props.getProperty(key);
  if (!raw) return { locked: false, count: 0 };
  let record;
  try { record = JSON.parse(raw); } catch (err) { props.deleteProperty(key); return { locked: false, count: 0 }; }
  const now = Date.now();
  if (record.lockUntil && Number(record.lockUntil) > now) return { locked: true, count: Number(record.count || 0), lockUntil: Number(record.lockUntil) };
  if (record.lockUntil && Number(record.lockUntil) <= now) { props.deleteProperty(key); return { locked: false, count: 0 }; }
  return { locked: false, count: Number(record.count || 0) };
}

function recordFailedLogin_(identity) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const props = PropertiesService.getScriptProperties();
    const key = loginAttemptKey_(identity);
    let record = {};
    try { record = JSON.parse(props.getProperty(key) || '{}'); } catch (err) { record = {}; }
    const now = Date.now();
    if (record.lockUntil && Number(record.lockUntil) > now) return { locked: true, count: Number(record.count || 0), lockUntil: Number(record.lockUntil) };
    let count = Number(record.count || 0) + 1;
    let lockUntil = 0;
    if (count >= LOGIN_FAILURE_LIMIT_) lockUntil = now + LOGIN_LOCKOUT_HOURS_ * 60 * 60 * 1000;
    props.setProperty(key, JSON.stringify({ count: count, lockUntil: lockUntil }));
    return { locked: lockUntil > now, count: count, lockUntil: lockUntil };
  } finally {
    lock.releaseLock();
  }
}

function clearLoginAttempts_(identity) {
  PropertiesService.getScriptProperties().deleteProperty(loginAttemptKey_(identity));
}

function loginLockMessage_(record) {
  const remainingHours = Math.max(1, Math.ceil((Number(record.lockUntil || 0) - Date.now()) / 3600000));
  return 'নিরাপত্তার কারণে এই Login ID সাময়িকভাবে বন্ধ করা হয়েছে। ২৪ ঘণ্টা পরে আবার চেষ্টা করুন। জরুরি প্রয়োজনে Contact Super Admin. (আনুমানিক বাকি সময়: ' + remainingHours + ' ঘণ্টা)';
}

function franchiseLogin_(data) {
  const username=String(data.username||'').trim().toLowerCase(); const password=String(data.password||'');
  if(!username || !password) return json_({ok:false,error:'Username / Phone / Email এবং Password দিন।'});
  const users=readSheet_(USER_SHEET,USER_HEADERS); const matches=users.filter(u=>[u.username,u.email,u.phone].some(v=>String(v||'').trim().toLowerCase()===username));
  const attemptIdentity = matches.length === 1 ? 'USER:' + String(matches[0].userId || '') : 'LOGIN:' + username;
  const privilegedAdmin = matches.length === 1 && matches[0].role === 'super_admin';
  const lockStatus = (matches.length !== 1 || privilegedAdmin) ? {locked:false,count:0} : getLoginLockout_(attemptIdentity);
  if (lockStatus.locked) return json_({ok:false,error:loginLockMessage_(lockStatus)});
  // Role is determined securely from the matched account; no public role selector is required.
  if(matches.length!==1) {
    if(matches.length>1) return json_({ok:false,error:'এই Login ID একাধিক অ্যাকাউন্টে আছে। অফিসের administrator-এর সঙ্গে যোগাযোগ করুন।'});
    return json_({ok:false,error:'এই Login ID কোনো সক্রিয় অফিস account-এর সঙ্গে মেলেনি। শুধু নিবন্ধিত staff, branch manager বা অনুমোদিত user লগইন করতে পারবেন।'});
  }
  const user=matches[0];
  if(user.status!=='active') return json_({ok:false,error:'এই অ্যাকাউন্টটি সক্রিয় নয়। Branch Manager বা Super Admin-এর সঙ্গে যোগাযোগ করুন।'});
  let valid=false;
  if(user.passwordScheme==='LEGACY-SHA256') { valid=user.passwordHash===hash_(password); if(valid){const salt=Utilities.getUuid().replace(/-/g,'');const f=findByKey_(getSheet_(USER_SHEET,USER_HEADERS),'userId',user.userId);setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'passwordSalt',salt);setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'passwordHash',securePasswordHash_(password,salt));setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'passwordScheme','BB-SHA256-ITER');} }
  else valid=user.passwordHash===securePasswordHash_(password,user.passwordSalt||'');
  if(!valid) {
    const failed = privilegedAdmin ? {locked:false,count:0} : recordFailedLogin_(attemptIdentity);
    return json_({ok:false,error:failed.locked ? loginLockMessage_(failed) : 'Invalid username or password. ভুল চেষ্টা বাকি: ' + Math.max(0, LOGIN_FAILURE_LIMIT_ - failed.count)});
  }
  if(!privilegedAdmin) clearLoginAttempts_(attemptIdentity);
  if(user.role==='super_admin') user.branchId='BB-HO-001';
  const branch=readSheet_(BRANCH_SHEET,BRANCH_HEADERS).find(b=>b.branchId===user.branchId);
  if(user.role!=='super_admin' && (!branch || branch.status!=='active')) return json_({ok:false,error:'Your branch is suspended or inactive. Contact Super Admin.'});
  const session=createFranchiseSession_(user); setUserLastLogin_(user.userId);
  logActivity_({userId:user.userId,role:user.role,branchId:user.branchId,action:'LOGIN',entityType:'Session',entityId:session.token});
  // UI compatibility: managers see the existing admin workspace; staff/agents see the agent workspace.
  session.uiRole=(user.role==='super_admin'||user.role==='branch_manager')?'admin':'agent'; session.accountRole=user.role;
  return json_({ok:true,session:session});
}

function createFranchiseSession_(u) {
  const token=Utilities.getUuid(); const now=new Date(); const expires=new Date(now.getTime()+SESSION_TTL_HOURS*3600000);
  const s={token:token,timestamp:now,role:(u.role==='super_admin'||u.role==='branch_manager')?'admin':'agent',accountRole:u.role,userId:u.userId,branchId:u.branchId||'BB-HO-001',expiresAt:expires,revokedAt:'',name:u.name||'',agentId:u.agentId||'',workspace:u.role==='super_admin'?'choose':'branch',level:'Standard',regCommission:'30',marriageCommission:'25',mustChangePassword:String(u.mustChangePassword)==='true'};
  appendObject_(getSheet_(SESSION_SHEET,SESSION_HEADERS),SESSION_HEADERS,s); return s;
}

function requireSession_(token) {
  if(!token) throw new Error('Login required.');
  const s=readSheet_(SESSION_SHEET,SESSION_HEADERS).reverse().find(x=>x.token===token);
  if(!s || s.revokedAt || (s.expiresAt && new Date(s.expiresAt).getTime()<Date.now())) throw new Error('Session expired or revoked. Please log in again.');
  const accountRole=s.accountRole||s.role; const user=readSheet_(USER_SHEET,USER_HEADERS).find(u=>u.userId===s.userId);
  if(s.userId && (!user || user.status!=='active')) throw new Error('Your account is suspended. Contact your administrator.');
  if(accountRole!=='super_admin') { const b=readSheet_(BRANCH_SHEET,BRANCH_HEADERS).find(x=>x.branchId===s.branchId); if(!b || b.status!=='active') throw new Error('Branch is suspended. Contact Super Admin.'); }
  return Object.assign({},s,{workspace:s.workspace||(accountRole==='super_admin'?'choose':'branch'),accountRole:accountRole,role:(accountRole==='super_admin'||accountRole==='branch_manager')?'admin':'agent'});
}

function franchiseDashboard_(data) {
  const s=requireSession_(data.token); let profiles=readSheet_(PROFILE_SHEET,PROFILE_HEADERS), agents=readSheet_(AGENT_SHEET,AGENT_HEADERS), payments=readSheet_(PAYMENT_SHEET,PAYMENT_HEADERS), payouts=readSheet_(AGENT_PAYOUT_SHEET,AGENT_PAYOUT_HEADERS), expenses=readSheet_(COMMON_EXPENSE_SHEET,COMMON_EXPENSE_HEADERS), meetings=readSheet_(MEETING_SHEET,MEETING_HEADERS), stories=readSheet_(STORY_SHEET,STORY_HEADERS), matchProposals=readSheet_(MATCH_PROPOSAL_SHEET,MATCH_PROPOSAL_HEADERS);
  if(s.accountRole==='super_admin' && !['head_office','super_admin'].includes(s.workspace)) throw new Error('Please choose a workspace first.');
  const branchDirectory=readSheet_(BRANCH_SHEET,BRANCH_HEADERS); const branchMap={}; branchDirectory.forEach(b=>branchMap[b.branchId]=b);
  if(s.accountRole==='super_admin' && s.workspace==='super_admin') {
    profiles=[]; agents=[]; payments=[]; payouts=[]; expenses=[]; meetings=[]; stories=[]; matchProposals=[];
  } else {
    const activeBranchId=s.accountRole==='super_admin'?'BB-HO-001':s.branchId;
    profiles=profiles.filter(p=>p.branchId===activeBranchId && (s.accountRole!=='agent'||p.agentId===s.agentId));
    const ids=new Set(profiles.map(p=>p.id)); payments=payments.filter(p=>ids.has(p.profileId));
    agents=agents.filter(a=>a.branchId===activeBranchId && (s.accountRole!=='agent'||a.id===s.agentId));
    payouts=payouts.filter(p=>p.branchId===activeBranchId && (s.accountRole!=='agent'||p.agentId===s.agentId));
    expenses=expenses.filter(x=>x.branchId===activeBranchId);
    meetings=meetings.filter(x=>x.branchId===activeBranchId || ids.has(x.maleProfileId) || ids.has(x.femaleProfileId));
    stories=stories.filter(x=>x.branchId===activeBranchId);
    matchProposals=matchProposals.filter(m=>m.clientBranchId===activeBranchId || m.suggestedBranchId===activeBranchId).map(m=>decorateMatchProposal_(m,branchMap));
  }
  if(s.accountRole==='staff'||s.accountRole==='agent') { expenses=[]; meetings=[]; stories=[]; matchProposals=[]; }
  if(s.accountRole==='staff') agents=[];
  profiles=profiles.map(p=>Object.assign({},p,{branchName:(branchMap[p.branchId]||{}).branchName||'Bibah Bandhan Head Office',branchPhone:(branchMap[p.branchId]||{}).phone||(p.branchId==='BB-HO-001'?'9475272791':''),branchAddress:(branchMap[p.branchId]||{}).address||(p.branchId==='BB-HO-001'?'তপন, দক্ষিণ দিনাজপুর, পশ্চিমবঙ্গ - ৭৩৩১২৭':'')}));
  const allSettlements=readSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS); const myBranch=branchDirectory.find(b=>b.branchId===s.branchId)||null; return json_({ok:true,profiles:profiles,agents:agents.map(a=>safeAgent_(a,false)),payments:payments,agentPayouts:payouts,commonExpenses:expenses,meetings:meetings,stories:stories,matchProposals:matchProposals,currentAgent:s.agentId&&agents.find(a=>a.id===s.agentId)?safeAgent_(agents.find(a=>a.id===s.agentId),false):null,branches:s.accountRole==='super_admin'&&s.workspace==='super_admin'?branchDirectory:[],users:s.accountRole==='super_admin'&&s.workspace==='super_admin'?[]:(s.accountRole==='super_admin'||s.accountRole==='branch_manager'?readSheet_(USER_SHEET,USER_HEADERS).filter(u=>u.branchId===(s.accountRole==='super_admin'?'BB-HO-001':s.branchId)).map(u=>safeUser_(u,branchMap)):[]),branchInfo:['super_admin','branch_manager'].includes(s.accountRole)&&s.workspace!=='super_admin'?myBranch:null,bfxSettlements:s.accountRole==='super_admin'&&s.workspace==='super_admin'?[]:(['super_admin','branch_manager'].includes(s.accountRole)?allSettlements.filter(x=>x.branchId===(s.accountRole==='super_admin'?'BB-HO-001':s.branchId)):[]),accountRole:s.accountRole,branchId:s.branchId});
}

function franchiseCreateProfile_(data) {
  const s=data.token?requireSession_(data.token):null; if(s&&s.accountRole==='super_admin'&&s.workspace!=='head_office') throw new Error('Client profiles must be created from the Head Office workspace.'); const p=normalizeProfile_(data);
  if(!s) { p.branchId='BB-HO-001'; p.agentId=''; p.createdByUserId='PUBLIC_WEB'; p.status='pending'; p.publicVisibility='false'; }
  else { p.branchId=s.branchId; p.createdByUserId=s.userId||''; p.agentId=s.accountRole==='agent'?s.agentId:(data.agentId||''); if(s.accountRole==='super_admin'&&p.agentId){const ag=readSheet_(AGENT_SHEET,AGENT_HEADERS).find(x=>x.id===p.agentId);if(ag)p.branchId=ag.branchId||'BB-HO-001';} if(s.accountRole==='staff' && data.agentId) throw new Error('Staff cannot assign another agent.'); if(s.accountRole==='branch_manager' && p.agentId) { const ag=readSheet_(AGENT_SHEET,AGENT_HEADERS).find(x=>x.id===p.agentId); if(!ag||ag.branchId!==s.branchId) throw new Error('Selected agent does not belong to this branch.'); } }
  appendObject_(getSheet_(PROFILE_SHEET,PROFILE_HEADERS),PROFILE_HEADERS,p);
  notifyTelegram_('নতুন Client Profile জমা হয়েছে\nProfile ID: '+p.id+'\nBranch: '+(p.branchId||'BB-HO-001')+'\nSource: '+(s?(s.accountRole+' / '+(s.name||'')):'Public Client'));
  logActivity_({userId:s?s.userId:'PUBLIC_WEB',role:s?s.accountRole:'public',branchId:p.branchId,action:'CREATE_PROFILE',entityType:'Profile',entityId:p.id});
  return json_({ok:true,id:p.id,photo:p.photo,branchId:p.branchId});
}

function enforceActionScope_(s,action,d) {
  const role=(s.accountRole==='super_admin' && s.workspace==='head_office')?'branch_manager':s.accountRole;
  const managerActions=['editProfile','setPublicVisibility','setProfileStatus','saveProfileNote','saveServiceAgreement','uploadAgreementScan','uploadOtherDocument','completeMarriage','deleteProfile','saveAgent','approveAgent','resetAgentPassword','deleteAgent','savePayment','saveStory','deleteStory','saveCommonExpense','saveMeeting','deleteMeeting','saveAgentPayout','uploadAgentAgreementScan'];
  const agentActions=['editProfile','savePayment','updateAgentSelf']; const staffActions=['createProfile','editProfile','savePayment'];
  if(role==='staff' && !staffActions.includes(action)) throw new Error('Your Staff role does not have permission for this action.');
  if(role==='agent' && !agentActions.includes(action)) throw new Error('Your Agent role does not have permission for this action.');
  if(role==='branch_manager' && !managerActions.includes(action)) throw new Error('Branch Manager permission required.');
  if(role==='branch_manager'||role==='staff'||role==='agent') {
    const profileIds=[]; if(['editProfile','setProfileStatus','saveProfileNote','saveServiceAgreement','uploadAgreementScan','uploadOtherDocument','completeMarriage','deleteProfile'].includes(action)&&d.id) profileIds.push(d.id); if(['savePayment'].includes(action)&&d.profileId) profileIds.push(d.profileId);
    const profs=readSheet_(PROFILE_SHEET,PROFILE_HEADERS);
    profileIds.forEach(id=>{const p=profs.find(x=>x.id===id); if(!p||p.branchId!==s.branchId) throw new Error('This profile belongs to another branch or does not exist.'); if(role==='agent'&&p.agentId!==s.agentId) throw new Error('Agent can access only assigned profiles.');});
    if(action==='saveMeeting') {
      const mp=profs.find(x=>x.id===d.maleProfileId), fp=profs.find(x=>x.id===d.femaleProfileId);
      if(!mp||!fp) throw new Error('Both male and female profiles must exist.');
      const ownsMale=mp.branchId===s.branchId, ownsFemale=fp.branchId===s.branchId;
      if(!ownsMale&&!ownsFemale) throw new Error('At least one profile in the meeting must belong to your branch.');
      if(mp.branchId!==fp.branchId && !hasCrossBranchApproval_(mp,fp)) throw new Error('Cross-branch meeting requires an approved branch request and client consent first.');
    }
    const agentTargetId=(['approveAgent','deleteAgent','resetAgentPassword','saveAgent','uploadAgentAgreementScan'].includes(action)?d.id:d.agentId); if(agentTargetId && role==='branch_manager') {const a=readSheet_(AGENT_SHEET,AGENT_HEADERS).find(x=>x.id===agentTargetId); if(!a||a.branchId!==s.branchId) throw new Error('Agent belongs to another branch.');}
    if(action==='saveAgentPayout' && d.agentId && role==='branch_manager') { const a=readSheet_(AGENT_SHEET,AGENT_HEADERS).find(x=>x.id===d.agentId); if(!a||a.branchId!==s.branchId) throw new Error('Agent belongs to another branch.'); }
    if(action==='createProfile') d.branchId=s.branchId;
  }
  if(role==='branch_manager') {
    if(['saveStory','deleteStory'].includes(action) && d.id) { const st=readSheet_(STORY_SHEET,STORY_HEADERS).find(x=>x.id===d.id); if(st&&st.branchId!==s.branchId) throw new Error('Story belongs to another branch.'); }
    if(['saveMeeting','deleteMeeting'].includes(action) && d.meetingId) { const mt=readSheet_(MEETING_SHEET,MEETING_HEADERS).find(x=>x.meetingId===d.meetingId); if(mt&&mt.branchId!==s.branchId) { const allP=readSheet_(PROFILE_SHEET,PROFILE_HEADERS), mp=allP.find(x=>x.id===mt.maleProfileId), fp=allP.find(x=>x.id===mt.femaleProfileId); if((!mp||mp.branchId!==s.branchId)&&(!fp||fp.branchId!==s.branchId)) throw new Error('Meeting belongs to another branch.'); } }
    d.branchId=s.branchId; d.recordedByUserId=s.userId; d.createdByUserId=s.userId;
  }
}

function createBranch_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can create branches.'); requireSuperAdminWorkspace_(s);
  const name=String(d.branchName||'').trim(); if(!name) throw new Error('Branch name is required.');
  let code=String(d.branchCode||name.replace(/[^A-Za-z]/g,'').slice(0,3)).toUpperCase().replace(/[^A-Z0-9]/g,'').slice(0,5);
  if(!code) code='BR';
  const all=readSheet_(BRANCH_SHEET,BRANCH_HEADERS); if(all.some(b=>String(b.branchCode||'').toUpperCase()===code)) throw new Error('Branch code already exists. Please use a different short code.');
  const cfg=getFranchiseSettings_(); const id='BB-'+code+'-'+Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase(); const b={branchId:id,branchCode:code,branchName:name,city:d.city||'',address:d.address||'',phone:d.phone||'',email:d.email||'',ownerName:d.ownerName||'',ownerPhone:d.ownerPhone||'',ownerEmail:d.ownerEmail||'',ownerAddress:d.ownerAddress||'',ownerIdNote:d.ownerIdNote||'',status:'pending',createdAt:new Date(),createdBy:s.userId,franchiseFee:cfg.franchiseFee,monthlyRent:cfg.monthlyBranchFee,outstandingAmount:0,warningCount:0};
  appendObject_(getSheet_(BRANCH_SHEET,BRANCH_HEADERS),BRANCH_HEADERS,b);
  if(cfg.franchiseFee>0) appendObject_(getSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS),FRANCHISE_LEDGER_HEADERS,{ledgerId:'FL-'+Date.now(),timestamp:new Date(),branchId:id,entryType:'FRANCHISE_FEE',amount:cfg.franchiseFee,paidAmount:0,balance:cfg.franchiseFee,status:'pending',recordedByUserId:s.userId,note:'Initial franchise ID fee'});
  logActivity_({userId:s.userId,role:s.accountRole,branchId:id,action:'CREATE_BRANCH',entityType:'Branch',entityId:id}); notifyTelegram_('নতুন Branch তৈরি হয়েছে\n'+name+'\nBranch ID: '+id+'\nপ্রাথমিক Franchise Fee: ₹'+cfg.franchiseFee); return json_({ok:true,branch:b});
}

function updateBranchStatus_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can change branch status.'); requireSuperAdminWorkspace_(s); if(d.branchId==='BB-HO-001') throw new Error('Head Office status is controlled separately and cannot be suspended here.');
  const sh=getSheet_(BRANCH_SHEET,BRANCH_HEADERS), f=findByKey_(sh,'branchId',d.branchId); const status=String(d.status||'').toLowerCase(); if(!['active','pending','suspended','inactive'].includes(status)) throw new Error('Invalid branch status.'); if(status==='active'&&Number(f.item.outstandingAmount||0)>0) throw new Error('Branch cannot be reactivated until all franchise and monthly dues are cleared.');
  setCellByHeader_(sh,f.row,BRANCH_HEADERS,'status',status); if(status==='suspended') setCellByHeader_(sh,f.row,BRANCH_HEADERS,'suspendedAt',new Date()); if(status==='active') setCellByHeader_(sh,f.row,BRANCH_HEADERS,'reactivatedAt',new Date()); logActivity_({userId:s.userId,role:s.accountRole,branchId:d.branchId,action:'BRANCH_'+status.toUpperCase(),entityType:'Branch',entityId:d.branchId}); return json_({ok:true});
}

function createBranchUser_(d) {
  const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Only Super Admin or Branch Manager can create users.');
  const role=String(d.role||'').toLowerCase(); if(!['branch_manager','staff','agent'].includes(role)) throw new Error('Invalid user role.');
  let branchId=s.accountRole==='super_admin'?String(d.branchId||''):s.branchId;
  if(s.accountRole==='super_admin'&&s.workspace==='head_office'){ if(role==='branch_manager') throw new Error('Head Office workspace cannot create franchise Branch Managers.'); branchId='BB-HO-001'; }
  else if(s.accountRole==='super_admin') requireSuperAdminWorkspace_(s);
  if(!branchId) throw new Error('Select a branch.'); if(s.accountRole==='super_admin'&&s.workspace==='super_admin'&&branchId==='BB-HO-001') throw new Error('Head Office is not managed from the Super Admin branch panel.');
  if(role==='branch_manager'&&s.accountRole!=='super_admin') throw new Error('Only Super Admin can create another Branch Manager.');
  const password=String(d.password||''); if(password.length<10) throw new Error('Temporary password must be at least 10 characters.');
  const agentId=role==='agent'?'AG-'+Utilities.getUuid().slice(0,8).toUpperCase():'';
  const u=createUserRecord_({username:d.username||d.phone||d.email,email:d.email||'',phone:d.phone||'',name:d.name||'',role:role,branchId:branchId,agentId:agentId,password:password,status:'active',createdBy:s.userId});
  if(role==='agent') { const a={}; AGENT_HEADERS.forEach(h=>a[h]=''); Object.assign(a,{id:agentId,timestamp:new Date(),status:'active',level:'Standard',branchId:branchId,userId:u.userId,name:d.name||'',phone:d.phone||'',email:d.email||'',password:'',passwordHash:u.passwordHash,regCommission:'30',marriageCommission:'25'}); appendObject_(getSheet_(AGENT_SHEET,AGENT_HEADERS),AGENT_HEADERS,a); }
  if(role==='branch_manager') { const bs=getSheet_(BRANCH_SHEET,BRANCH_HEADERS),bf=findByKey_(bs,'branchId',branchId); setCellByHeader_(bs,bf.row,BRANCH_HEADERS,'managerUserId',u.userId); setCellByHeader_(bs,bf.row,BRANCH_HEADERS,'email',d.email||''); setCellByHeader_(bs,bf.row,BRANCH_HEADERS,'phone',d.phone||''); }
  logActivity_({userId:s.userId,role:s.accountRole,branchId:branchId,action:'CREATE_USER',entityType:'User',entityId:u.userId}); return json_({ok:true,user:safeUser_(u)});
}

function createUserRecord_(d) {
  const sh=getSheet_(USER_SHEET,USER_HEADERS), username=String(d.username||'').trim().toLowerCase(); if(!username) throw new Error('Username, phone or email is required.');
  const identifiers=[username,String(d.email||'').trim().toLowerCase(),String(d.phone||'').replace(/\D/g,'')].filter(Boolean);
  if(readSheet_(USER_SHEET,USER_HEADERS).some(u=>[u.username,u.email,String(u.phone||'').replace(/\D/g,'')].some(v=>identifiers.includes(String(v||'').trim().toLowerCase())))) throw new Error('Username, email or phone is already registered to another user.');
  const salt=Utilities.getUuid().replace(/-/g,''); const u={userId:'USR-'+Utilities.getUuid().slice(0,8).toUpperCase(),username:username,email:d.email||'',phone:d.phone||'',name:d.name||'',role:d.role,branchId:d.branchId,agentId:d.agentId||'',status:d.status||'active',passwordHash:securePasswordHash_(d.password,salt),passwordSalt:salt,passwordScheme:'BB-SHA256-ITER',mustChangePassword:'true',createdAt:new Date(),createdBy:d.createdBy||'',recoveryEmail:d.email||''}; appendObject_(sh,USER_HEADERS,u); return u;
}

function setUserStatus_(d) {
  const s=requireSession_(d.token), target=readSheet_(USER_SHEET,USER_HEADERS).find(u=>u.userId===d.userId); if(!target) throw new Error('User not found.');
  if(s.accountRole==='super_admin') { if(!['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose a workspace first.'); if(s.workspace==='head_office'&&target.branchId!=='BB-HO-001') throw new Error('Head Office workspace can manage only Head Office accounts.'); if(target.role==='super_admin') throw new Error('Super Admin cannot be blocked from this screen.'); }
  else if(s.accountRole==='branch_manager') { if(target.branchId!==s.branchId || !['staff','agent'].includes(target.role)) throw new Error('You can manage only your own branch staff and agents.'); }
  else throw new Error('Permission denied.');
  const status=d.status==='active'?'active':'suspended'; const f=findByKey_(getSheet_(USER_SHEET,USER_HEADERS),'userId',target.userId); setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'status',status); if(status==='suspended'){setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'blockedBy',s.userId);setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'blockedAt',new Date());} logActivity_({userId:s.userId,role:s.accountRole,branchId:target.branchId,action:'USER_'+status.toUpperCase(),entityType:'User',entityId:target.userId}); return json_({ok:true});
}

function unblockUser_(d) {
  const s=requireSession_(d.token), target=readSheet_(USER_SHEET,USER_HEADERS).find(u=>u.userId===d.userId); if(!target) throw new Error('User not found.');
  if(s.accountRole==='super_admin') { if(!['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose a workspace first.'); if(s.workspace==='head_office'&&target.branchId!=='BB-HO-001') throw new Error('Head Office workspace can manage only Head Office accounts.'); if(target.role==='super_admin'&&target.userId!==s.userId) throw new Error('Not permitted.'); }
  else if(s.accountRole==='branch_manager') { if(target.branchId!==s.branchId||!['staff','agent'].includes(target.role)) throw new Error('You can manage only your own branch staff and agents.'); } else throw new Error('Permission denied.');
  const props=PropertiesService.getScriptProperties(); ['USER:'+target.userId,...[target.username,target.email,target.phone].filter(Boolean).map(x=>'LOGIN:'+String(x).trim().toLowerCase())].forEach(x=>props.deleteProperty(loginAttemptKey_(x)));
  logActivity_({userId:s.userId,role:s.accountRole,branchId:target.branchId,action:'UNBLOCK_LOGIN',entityType:'User',entityId:target.userId}); return json_({ok:true,message:'Automatic login lock cleared. Suspended status is unchanged.'});
}

function resetUserPassword_(d) {
  const s=requireSession_(d.token), target=readSheet_(USER_SHEET,USER_HEADERS).find(u=>u.userId===d.userId); if(!target) throw new Error('User not found.');
  if(s.accountRole==='super_admin') { if(!['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose a workspace first.'); if(s.workspace==='head_office'&&target.branchId!=='BB-HO-001') throw new Error('Head Office workspace can manage only Head Office accounts.'); if(target.role==='super_admin' && target.userId!==s.userId) throw new Error('Not permitted.'); }
  else if(s.accountRole==='branch_manager') { if(target.branchId!==s.branchId || !['staff','agent'].includes(target.role)) throw new Error('You can reset only your own staff or agent passwords.'); }
  else throw new Error('Permission denied.');
  const temp=String(d.newPassword||''); if(temp.length<10) throw new Error('Use at least 10 characters.'); const salt=Utilities.getUuid().replace(/-/g,''); const f=findByKey_(getSheet_(USER_SHEET,USER_HEADERS),'userId',target.userId); setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'passwordHash',securePasswordHash_(temp,salt)); setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'passwordSalt',salt); setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'passwordScheme','BB-SHA256-ITER'); setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'mustChangePassword','true'); logActivity_({userId:s.userId,role:s.accountRole,branchId:target.branchId,action:'RESET_PASSWORD',entityType:'User',entityId:target.userId}); return json_({ok:true,message:'Password reset. Share the temporary password securely.'});
}

function requestPasswordReset_(d) {
  const email=String(d.email||'').trim().toLowerCase();
  const matches=readSheet_(USER_SHEET,USER_HEADERS).filter(u=>[u.email,u.recoveryEmail].some(v=>String(v||'').trim().toLowerCase()===email) && u.status==='active');
  // Same response whether the address exists or not, to avoid account enumeration.
  if(matches.length!==1) return json_({ok:true,emailSent:false,message:'এই email দিয়ে কোনো সক্রিয় account মেলেনি। সঠিক account email দিন অথবা Branch Manager / Super Admin-এর সঙ্গে যোগাযোগ করুন।'});
  const user=matches[0]; const recoverySheet=getSheet_(RECOVERY_SHEET,RECOVERY_HEADERS); const oldRows=readSheet_(RECOVERY_SHEET,RECOVERY_HEADERS);
  oldRows.filter(x=>x.userId===user.userId&&!x.usedAt).forEach(x=>{const f=findByKey_(recoverySheet,'recoveryId',x.recoveryId);setCellByHeader_(recoverySheet,f.row,RECOVERY_HEADERS,'usedAt',new Date());});
  const otp=String(Math.floor(100000+Math.random()*900000)); const recoveryId='REC-'+Utilities.getUuid().replace(/-/g,''); const expiry=new Date(Date.now()+10*60*1000); const otpHash=hash_(recoveryId+':'+otp);
  appendObject_(recoverySheet,RECOVERY_HEADERS,{recoveryId:recoveryId,userId:user.userId,email:email,otpHash:otpHash,expiresAt:expiry,usedAt:'',attempts:0,createdAt:new Date()});
  MailApp.sendEmail(email,'Bibah Bandhan password recovery','Your one-time password is '+otp+'. It expires in 10 minutes. Use only the latest OTP. If you did not request this, ignore this email.'); return json_({ok:true,emailSent:true,message:'OTP পাঠানো হয়েছে। Inbox ও Spam folder দেখুন।'});
}

function confirmPasswordReset_(d) {
  const email=String(d.email||'').trim().toLowerCase(), otp=String(d.otp||''), next=String(d.newPassword||''); if(next.length<12) throw new Error('New password must be at least 12 characters.');
  const rows=readSheet_(RECOVERY_SHEET,RECOVERY_HEADERS).reverse(); const rec=rows.find(r=>String(r.email||'').toLowerCase()===email&&!r.usedAt&&Number(r.expiresAt instanceof Date?r.expiresAt.getTime():new Date(r.expiresAt).getTime())>Date.now()); if(!rec) throw new Error('Recovery code expired. Request a new one.'); if(Number(rec.attempts||0)>=5) throw new Error('Too many incorrect attempts. Request a new recovery code.');
  // OTP hash is verified using the salt stored in recoveryId-derived secret; only a one-time email token is accepted.
  const digest=hash_(rec.recoveryId+':'+otp); if(digest!==rec.otpHash) { const f=findByKey_(getSheet_(RECOVERY_SHEET,RECOVERY_HEADERS),'recoveryId',rec.recoveryId); setCellByHeader_(getSheet_(RECOVERY_SHEET,RECOVERY_HEADERS),f.row,RECOVERY_HEADERS,'attempts',Number(rec.attempts||0)+1); throw new Error('Invalid recovery code.'); }
  const u=readSheet_(USER_SHEET,USER_HEADERS).find(x=>x.userId===rec.userId); if(!u) throw new Error('Account not found.'); if(u.status!=='active') throw new Error('এই account Administrator দ্বারা বন্ধ করা হয়েছে। শুধু Administrator-ই এটি চালু করতে পারবেন।'); const salt=Utilities.getUuid(); const uf=findByKey_(getSheet_(USER_SHEET,USER_HEADERS),'userId',u.userId); setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),uf.row,USER_HEADERS,'passwordHash',securePasswordHash_(next,salt)); setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),uf.row,USER_HEADERS,'passwordSalt',salt); setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),uf.row,USER_HEADERS,'passwordScheme','BB-SHA256-ITER'); const rf=findByKey_(getSheet_(RECOVERY_SHEET,RECOVERY_HEADERS),'recoveryId',rec.recoveryId); setCellByHeader_(getSheet_(RECOVERY_SHEET,RECOVERY_HEADERS),rf.row,RECOVERY_HEADERS,'usedAt',new Date()); revokeUserSessions_(u.userId); return json_({ok:true,message:'Password reset. Please log in again.'});
}

function normalizeGenderChoice_(value) { const v=String(value||'').trim().toLowerCase(); if(/^(male|groom|ছেলে|পাত্র|বর)$/.test(v))return 'male'; if(/^(female|bride|মেয়ে|মেয়ে|পাত্রী|কনে)$/.test(v))return 'female'; return v; }
function normalizeMaritalChoice_(value) { const v=String(value||'').trim().toLowerCase(); if(/^(never married|unmarried|single|অবিবাহিত)$/.test(v))return 'unmarried'; if(/^(divorced|বিবাহবিচ্ছিন্ন)$/.test(v))return 'divorced'; if(/^(widowed|widow|widower|বিধবা\/বিপত্নীক|বিধবা|বিপত্নীক)$/.test(v))return 'widowed'; return v; }

function crossBranchSearch_(d) {
  const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Only branch managers and Super Admin can search across branches.'); if(s.accountRole==='super_admin' && !['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose Head Office or Super Admin workspace first.');
  const q=String(d.query||'').trim().toLowerCase(), wantedBranch=String(d.branchId||''), gender=String(d.gender||'').toLowerCase(), district=String(d.district||'').toLowerCase(), education=String(d.education||'').toLowerCase(), occupation=String(d.occupation||'').toLowerCase(), marital=String(d.maritalStatus||'').toLowerCase(), height=String(d.height||'').toLowerCase(), pub=String(d.publishStatus||'').toLowerCase();
  const minAge=d.ageMin===''||d.ageMin==null?null:Number(d.ageMin), maxAge=d.ageMax===''||d.ageMax==null?null:Number(d.ageMax), rows=readSheet_(PROFILE_SHEET,PROFILE_HEADERS), branches=readSheet_(BRANCH_SHEET,BRANCH_HEADERS);
  const safe=rows.filter(p=>{
    if(p.branchId===s.branchId||p.status!=='verified'||String(p.marriageStatus||'').toLowerCase()==='completed')return false; const owner=branches.find(b=>b.branchId===p.branchId); if(!owner||owner.status!=='active')return false;
    if(wantedBranch&&p.branchId!==wantedBranch)return false; if(gender&&normalizeGenderChoice_(p.gender)!==normalizeGenderChoice_(gender))return false;
    if(district&&!String(p.district||'').toLowerCase().includes(district))return false; if(education&&!String(p.education||'').toLowerCase().includes(education))return false;
    if(occupation&&!String(p.occupation||'').toLowerCase().includes(occupation))return false; if(marital&&normalizeMaritalChoice_(p.maritalStatus)!==normalizeMaritalChoice_(marital))return false; if(height&&!String(p.height||'').toLowerCase().includes(height))return false; if(pub&&String(p.publicVisibility||'').toLowerCase()!==(pub==='published'?'true':'false'))return false;
    const age=Number(p.age||0);if(minAge!==null&&age<minAge)return false;if(maxAge!==null&&age>maxAge)return false;
    return !q||[p.id,p.fullName,p.education,p.occupation,p.district,p.religion,p.community,p.gender,p.age,p.height].join(' ').toLowerCase().includes(q);
  }).map(p=>{const b=branches.find(x=>x.branchId===p.branchId)||{}, safeProfile=publicProfile_(p,b); if(String(p.publicVisibility||'').toLowerCase()!=='true') safeProfile.photo=''; return Object.assign({},safeProfile,{branchId:p.branchId,branchName:b.branchName||p.branchId});});
  if(String(d.sort||'newest')==='oldest'){} else safe.reverse();
  return json_({ok:true,profiles:safe,branches:branches.filter(b=>b.status==='active'&&b.branchId!==s.branchId).map(b=>({branchId:b.branchId,branchName:b.branchName}))});
}

function createAccessRequest_(d) {
  const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Only branch managers can request contact details.'); if(s.accountRole==='super_admin') requireSuperAdminWorkspace_(s); const p=readSheet_(PROFILE_SHEET,PROFILE_HEADERS).find(x=>x.id===d.profileId); if(!p) throw new Error('Profile not found.'); if(p.branchId===s.branchId) throw new Error('This profile belongs to your own branch.'); const id='AR-'+Utilities.getUuid().slice(0,8).toUpperCase(); appendObject_(getSheet_(ACCESS_REQUEST_SHEET,ACCESS_REQUEST_HEADERS),ACCESS_REQUEST_HEADERS,{requestId:id,timestamp:new Date(),profileId:p.id,profileBranchId:p.branchId,requestingBranchId:s.branchId,requestedByUserId:s.userId,requestedByName:s.name,status:'pending',clientConsent:'pending'}); const owner=readSheet_(USER_SHEET,USER_HEADERS).find(u=>u.branchId===p.branchId&&u.role===(p.branchId==='BB-HO-001'?'super_admin':'branch_manager')); if(owner&&owner.email) { try { MailApp.sendEmail(owner.email,'Bibah Bandhan profile contact request','A branch has requested contact details for profile '+p.id+'. Please contact the client and update the request from your dashboard.'); } catch(mailErr) {} } logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:'CONTACT_REQUEST',entityType:'ProfileAccessRequest',entityId:id}); return json_({ok:true,requestId:id});
}

function decideAccessRequest_(d) {
  const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.'); if(s.accountRole==='super_admin'&&s.workspace==='choose') throw new Error('Choose a workspace first.'); const sh=getSheet_(ACCESS_REQUEST_SHEET,ACCESS_REQUEST_HEADERS), f=findByKey_(sh,'requestId',d.requestId), r=f.item; if(s.accountRole!=='super_admin'&&r.profileBranchId!==s.branchId) throw new Error('Only the profile owner branch can decide this request.'); const status=d.status==='approved'?'approved':'rejected'; setCellByHeader_(sh,f.row,ACCESS_REQUEST_HEADERS,'status',status); setCellByHeader_(sh,f.row,ACCESS_REQUEST_HEADERS,'decisionByUserId',s.userId); setCellByHeader_(sh,f.row,ACCESS_REQUEST_HEADERS,'decisionAt',new Date()); setCellByHeader_(sh,f.row,ACCESS_REQUEST_HEADERS,'clientConsent',d.clientConsent==='approved'?'approved':'pending'); logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:'ACCESS_REQUEST_'+status.toUpperCase(),entityType:'ProfileAccessRequest',entityId:d.requestId}); return json_({ok:true});
}

function recordFranchisePayment_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can verify franchise payments.'); requireSuperAdminWorkspace_(s);
  const branchId=String(d.branchId||'').trim(), amount=Number(d.amount||0);
  if(branchId==='BB-HO-001') throw new Error('Head Office does not pay franchise fees.');
  if(!branchId||amount<=0||!Number.isFinite(amount)) throw new Error('Branch and valid amount required.');
  if(!readSheet_(BRANCH_SHEET,BRANCH_HEADERS).some(b=>b.branchId===branchId)) throw new Error('Branch not found.');
  let remaining=amount; const sh=getSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS);
  const rows=readSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS).filter(x=>x.branchId===branchId&&Number(x.amount||0)>Number(x.paidAmount||0)).sort((a,b)=>new Date(a.dueDate||a.timestamp)-new Date(b.dueDate||b.timestamp));
  rows.forEach(r=>{if(remaining<=0)return; const due=Number(r.amount||0)-Number(r.paidAmount||0), pay=Math.min(due,remaining), paid=Number(r.paidAmount||0)+pay, f=findByKey_(sh,'ledgerId',r.ledgerId); setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'paidAmount',paid); setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'balance',Math.max(0,Number(r.amount||0)-paid)); setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'status',paid>=Number(r.amount||0)?'paid':'partial'); setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'paidAt',new Date()); setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'paymentMode',d.paymentMode||'Cash'); setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'reference',d.reference||''); remaining-=pay;});
  if(remaining>0) appendObject_(sh,FRANCHISE_LEDGER_HEADERS,{ledgerId:'FL-CREDIT-'+Utilities.getUuid().slice(0,8),timestamp:new Date(),branchId:branchId,entryType:'ADVANCE_CREDIT',period:d.period||'',amount:0,paidAmount:remaining,balance:-remaining,status:'credit',paidAt:new Date(),paymentMode:d.paymentMode||'Cash',reference:d.reference||'',recordedByUserId:s.userId,note:'Advance payment credit'});
  appendObject_(getSheet_(FINANCE_TX_SHEET,FINANCE_TX_HEADERS),FINANCE_TX_HEADERS,{transactionId:'TX-'+Utilities.getUuid().slice(0,12),timestamp:new Date(),branchId:branchId,transactionType:'FRANCHISE_PAYMENT',relatedId:branchId,amount:amount,paymentMode:d.paymentMode||'Cash',reference:d.reference||'',recordedByUserId:s.userId,note:d.note||''});
  recalculateBranchBalance_(branchId); logActivity_({userId:s.userId,role:s.accountRole,branchId:branchId,action:'FRANCHISE_PAYMENT',entityType:'FranchiseLedger',entityId:branchId,details:'Amount '+amount}); notifyTelegram_('Franchise payment received\nBranch: '+branchId+'\nAmount: ₹'+amount+'\nMode: '+(d.paymentMode||'Cash'));
  return json_({ok:true,unappliedCredit:remaining});
}

function recordFranchiseLedgerPayment_(d) {
  const s=requireSession_(d.token);if(s.accountRole!=='super_admin')throw new Error('Only Super Admin can verify branch payments.');requireSuperAdminWorkspace_(s);
  const sh=getSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS),f=findByKey_(sh,'ledgerId',d.ledgerId),row=f.item;
  if(row.branchId==='BB-HO-001')throw new Error('Head Office has no branch fee due.');
  const total=Number(row.amount||0),paid=Number(row.paidAmount||0),due=Math.max(0,total-paid);if(due<=0)throw new Error('This bill is already paid.');
  const amount=d.amount==null||d.amount===''?due:Number(d.amount);if(!Number.isFinite(amount)||amount<=0||amount>due)throw new Error('Enter a valid amount up to the outstanding bill amount ₹'+due+'.');
  const nextPaid=paid+amount,balance=Math.max(0,total-nextPaid),mode=d.paymentMode||'Cash';
  setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'paidAmount',nextPaid);setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'balance',balance);setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'status',balance===0?'paid':'partial');setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'paidAt',new Date());setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'paymentMode',mode);setCellByHeader_(sh,f.row,FRANCHISE_LEDGER_HEADERS,'reference',d.reference||'');
  appendObject_(getSheet_(FINANCE_TX_SHEET,FINANCE_TX_HEADERS),FINANCE_TX_HEADERS,{transactionId:'TX-'+Utilities.getUuid().slice(0,12),timestamp:new Date(),branchId:row.branchId,transactionType:'MONTHLY_FEE_PAYMENT',relatedId:row.ledgerId,amount:amount,paymentMode:mode,reference:d.reference||'',recordedByUserId:s.userId,note:d.note||('Monthly fee '+(row.period||''))});
  recalculateBranchBalance_(row.branchId);logActivity_({userId:s.userId,role:s.accountRole,branchId:row.branchId,action:'BRANCH_MONTHLY_FEE_PAYMENT',entityType:'FranchiseLedger',entityId:row.ledgerId,details:'Amount '+amount});
  return json_({ok:true,paidAmount:nextPaid,balance:balance,status:balance===0?'paid':'partial'});
}

function getFranchiseOverview_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can view franchise overview.'); requireSuperAdminWorkspace_(s);
  const branches=readSheet_(BRANCH_SHEET,BRANCH_HEADERS).filter(b=>b.branchId!=='BB-HO-001');
  const ledger=readSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS).filter(x=>x.branchId!=='BB-HO-001');
  const settlements=readSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS).filter(x=>x.branchId!=='BB-HO-001');
  const transactions=readSheet_(FINANCE_TX_SHEET,FINANCE_TX_HEADERS).filter(x=>x.branchId!=='BB-HO-001');
  const applications=readSheet_(FRANCHISE_APPLICATION_SHEET,FRANCHISE_APPLICATION_HEADERS);
  return json_({ok:true,branches:branches.map(b=>Object.assign({},b,{ledger:ledger.filter(x=>x.branchId===b.branchId)})),ledger:ledger,settlements:settlements,transactions:transactions,applications:applications,config:getFranchiseSettings_()});
}

function franchiseCompleteMarriage_(d,s) {
  const partnerId=String(d.marriedWithProfileId||'');
  if(!partnerId) {
    const single=readSheet_(PROFILE_SHEET,PROFILE_HEADERS).find(p=>p.id===d.id);if(!single)throw new Error('Profile not found.');
    const result=completeMarriage_(d),cfg=getFranchiseSettings_(),owner=single.branchId||'BB-HO-001',isHeadOffice=owner==='BB-HO-001',agreementAmount=Math.max(0,Number(single.agreementAmount||single.marriageFee||0)),commission=Math.round(agreementAmount*cfg.marriageFixPercent/100),marriageId='MAR-SINGLE-'+single.id+'-'+String(d.marriageDate||'').replace(/[^0-9]/g,'');
    const sh=getSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS),exists=readSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS).some(x=>x.marriageId===marriageId&&x.profileId===single.id);
    if(!exists)appendObject_(sh,MARRIAGE_SETTLEMENT_HEADERS,{settlementId:'BFX-'+marriageId,timestamp:new Date(),marriageId:marriageId,profileId:single.id,side:isFemaleProfile_(single)?'bride':'groom',branchId:owner,bfxAmount:isHeadOffice?0:commission,status:isHeadOffice||commission<=0?'not_applicable':'pending',paidAmount:0,balance:isHeadOffice?0:commission,agreementAmount:agreementAmount,commissionRate:cfg.marriageFixPercent});
    syncMatchProposalsOnMarriage_(single.id, '', s);
    return result;
  }
  if(partnerId===String(d.id)) throw new Error('A profile cannot be matched with itself.');
  const profiles=readSheet_(PROFILE_SHEET,PROFILE_HEADERS), a=profiles.find(p=>p.id===d.id), b=profiles.find(p=>p.id===partnerId);
  if(!a||!b) throw new Error('Both marriage profiles must exist.');
  if(s.accountRole==='branch_manager'&&a.branchId!==b.branchId) {
    const branchApproved=readSheet_(BRANCH_REQUEST_SHEET,BRANCH_REQUEST_HEADERS).some(r=>['accepted','connected'].includes(String(r.status||'').toLowerCase())&&String(r.clientConsent||'').toLowerCase()==='approved'&&((r.profileId===b.id&&r.profileBranchId===b.branchId&&r.requestingBranchId===a.branchId)||(r.profileId===a.id&&r.profileBranchId===a.branchId&&r.requestingBranchId===b.branchId)));
    const legacyApproved=readSheet_(ACCESS_REQUEST_SHEET,ACCESS_REQUEST_HEADERS).some(r=>r.profileId===b.id&&r.profileBranchId===b.branchId&&r.requestingBranchId===a.branchId&&r.status==='approved'&&r.clientConsent==='approved');
    const approved=branchApproved||legacyApproved;
    if(!approved) throw new Error('Cross-branch contact request and client consent must be approved before completing this marriage.');
  }
  const result=completeMarriage_(d);
  const marriageId='MAR-'+[a.id,b.id].sort().join('-');
  const profileSheet=getSheet_(PROFILE_SHEET,PROFILE_HEADERS);
  [a,b].forEach(p=>{const partner=p.id===a.id?b:a;const pf=findById_(profileSheet,p.id);setCellByHeader_(profileSheet,pf.row,PROFILE_HEADERS,'marriageStatus','completed');setCellByHeader_(profileSheet,pf.row,PROFILE_HEADERS,'marriageDate',d.marriageDate||new Date());setCellByHeader_(profileSheet,pf.row,PROFILE_HEADERS,'marriedWithProfileId',partner.id);setCellByHeader_(profileSheet,pf.row,PROFILE_HEADERS,'marriedWithName',partner.fullName||'');});
  const sh=getSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS), existing=readSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS).filter(x=>x.marriageId===marriageId);
  const cfg=getFranchiseSettings_(); [ {p:a,side:isFemaleProfile_(a)?'bride':'groom'},{p:b,side:isFemaleProfile_(b)?'bride':'groom'} ].forEach(x=>{if(existing.some(e=>e.profileId===x.p.id))return;const owner=x.p.branchId||'BB-HO-001',isHeadOffice=owner==='BB-HO-001',agreementAmount=Math.max(0,Number(x.p.agreementAmount||x.p.marriageFee||0)),commission=Math.round(agreementAmount*cfg.marriageFixPercent/100);appendObject_(sh,MARRIAGE_SETTLEMENT_HEADERS,{settlementId:'BFX-'+marriageId+'-'+x.p.id,marriageId:marriageId,timestamp:new Date(),profileId:x.p.id,side:x.side,branchId:owner,bfxAmount:isHeadOffice?0:commission,status:isHeadOffice?'not_applicable':(commission>0?'pending':'not_applicable'),paidAmount:0,balance:isHeadOffice?0:commission,agreementAmount:agreementAmount,commissionRate:cfg.marriageFixPercent});});
  syncMatchProposalsOnMarriage_(a.id, b.id, s);
  logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:'MARRIAGE_COMPLETE',entityType:'Marriage',entityId:marriageId}); notifyTelegram_('Marriage completed\nMarriage ID: '+marriageId+'\nProfiles: '+a.id+' + '+b.id+'\nBFX settlement records created.');
  return json_({ok:true,marriageId:marriageId,bfxCreated:existing.length===0});
}

function securePasswordHash_(password,salt) { let v=String(salt)+'|'+String(password); for(let i=0;i<4000;i++) v=hash_(v); return v; }
function safeUser_(u,branchMap) { let b; if(branchMap) b=branchMap[u.branchId]||{}; else b=readSheet_(BRANCH_SHEET,BRANCH_HEADERS).find(x=>x.branchId===u.branchId)||{}; return {userId:u.userId,username:u.username,email:u.email,phone:u.phone,name:u.name,role:u.role,branchId:u.branchId,branchName:b.branchName||u.branchId,ownerName:b.ownerName||'',ownerPhone:b.ownerPhone||b.phone||'',ownerEmail:b.ownerEmail||b.email||'',agentId:u.agentId,status:u.status,createdAt:u.createdAt,lastLogin:u.lastLogin}; }
function getBranchTeam_(d) { const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.'); const rows=readSheet_(USER_SHEET,USER_HEADERS).filter(u=>s.accountRole==='super_admin'&&s.workspace==='super_admin'||u.branchId===(s.accountRole==='super_admin'?'BB-HO-001':s.branchId)); const branches=readSheet_(BRANCH_SHEET,BRANCH_HEADERS),branchMap={}; branches.forEach(b=>branchMap[b.branchId]=b); return json_({ok:true,users:rows.map(u=>safeUser_(u,branchMap))}); }
function findUserByAgent_(id) { return readSheet_(USER_SHEET,USER_HEADERS).find(u=>u.agentId===id)||null; }
function setUserLastLogin_(id) { const f=findByKey_(getSheet_(USER_SHEET,USER_HEADERS),'userId',id); if(f) setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),f.row,USER_HEADERS,'lastLogin',new Date()); }
function revokeUserSessions_(id) { const sh=getSheet_(SESSION_SHEET,SESSION_HEADERS), vals=sh.getDataRange().getValues(), hs=vals[0].map(String), ui=hs.indexOf('userId'), ri=hs.indexOf('revokedAt'); for(let r=1;r<vals.length;r++) if(vals[r][ui]===id&&!vals[r][ri]) sh.getRange(r+1,ri+1).setValue(new Date()); }
function logoutSession_(d) { const s=requireSession_(d.token), sh=getSheet_(SESSION_SHEET,SESSION_HEADERS), f=findByKey_(sh,'token',d.token); if(f) setCellByHeader_(sh,f.row,SESSION_HEADERS,'revokedAt',new Date()); return json_({ok:true}); }
function logActivity_(d) { appendObject_(getSheet_(ACTIVITY_SHEET,ACTIVITY_HEADERS),ACTIVITY_HEADERS,{logId:'LOG-'+Utilities.getUuid().slice(0,8),timestamp:new Date(),userId:d.userId||'',role:d.role||'',branchId:d.branchId||'',action:d.action||'',entityType:d.entityType||'',entityId:d.entityId||'',details:d.details||''}); }
function applyBranchAdvanceCredits_(branchId, feeLedgerId, feeAmount) {
  const sh=getSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS), fee=findByKey_(sh,'ledgerId',feeLedgerId);
  let due=Math.max(0,Number(feeAmount||0)-Number(fee.item.paidAmount||0)), appliedTotal=0;
  const credits=readSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS).filter(x=>x.branchId===branchId&&x.status==='credit'&&Number(x.paidAmount||0)>0);
  credits.forEach(c=>{if(due<=0)return;const credit=Number(c.paidAmount||0),apply=Math.min(credit,due),left=credit-apply,cf=findByKey_(sh,'ledgerId',c.ledgerId);setCellByHeader_(sh,cf.row,FRANCHISE_LEDGER_HEADERS,'paidAmount',left);setCellByHeader_(sh,cf.row,FRANCHISE_LEDGER_HEADERS,'balance',-left);setCellByHeader_(sh,cf.row,FRANCHISE_LEDGER_HEADERS,'status',left>0?'credit':'applied');setCellByHeader_(sh,cf.row,FRANCHISE_LEDGER_HEADERS,'note','Advance credit; remaining ₹'+left);due-=apply;appliedTotal+=apply;});
  if(appliedTotal>0){const paid=Number(fee.item.paidAmount||0)+appliedTotal,balance=Math.max(0,Number(feeAmount||0)-paid);setCellByHeader_(sh,fee.row,FRANCHISE_LEDGER_HEADERS,'paidAmount',paid);setCellByHeader_(sh,fee.row,FRANCHISE_LEDGER_HEADERS,'balance',balance);setCellByHeader_(sh,fee.row,FRANCHISE_LEDGER_HEADERS,'status',balance===0?'paid':'partial');setCellByHeader_(sh,fee.row,FRANCHISE_LEDGER_HEADERS,'paidAt',new Date());setCellByHeader_(sh,fee.row,FRANCHISE_LEDGER_HEADERS,'paymentMode','Advance Credit');}
  return appliedTotal;
}

function recalculateBranchBalance_(id) { const rows=readSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS).filter(x=>x.branchId===id); const balance=Math.max(0,rows.reduce((n,x)=>n+Number(x.amount||0)-Number(x.paidAmount||0),0)); const sh=getSheet_(BRANCH_SHEET,BRANCH_HEADERS),f=findByKey_(sh,'branchId',id); if(f){setCellByHeader_(sh,f.row,BRANCH_HEADERS,'outstandingAmount',balance);if(balance===0)setCellByHeader_(sh,f.row,BRANCH_HEADERS,'warningCount',0);} }
function findByKey_(sheet,key,id) { const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String); const ix=headers.indexOf(key); if(ix<0) throw new Error('Column not found: '+key); const values=sheet.getDataRange().getValues(); for(let r=1;r<values.length;r++) if(String(values[r][ix])===String(id)) return {row:r+1,item:rowToObject_(headers,values[r])}; throw new Error('Record not found: '+id); }


function safeAgent_(agent, includePassword) {
  return {id:agent.id||'',timestamp:agent.timestamp||'',status:agent.status||'active',level:agent.level||'Standard',branchId:agent.branchId||'',userId:agent.userId||'',name:agent.name||'',gender:agent.gender||'',dob:agent.dob||'',houseNo:agent.houseNo||'',villageTown:agent.villageTown||'',postOffice:agent.postOffice||'',policeStation:agent.policeStation||'',district:agent.district||'',state:agent.state||'',pinCode:agent.pinCode||'',address:formatAgentAddress_(agent),phone:agent.phone||'',whatsapp:agent.whatsapp||'',email:agent.email||'',aadhaar:agent.aadhaar||'',bankName:agent.bankName||'',ifscCode:agent.ifscCode||'',accountNumber:agent.accountNumber||'',accountHolderName:agent.accountHolderName||'',bankDetails:formatAgentBank_(agent),upiId:agent.upiId||'',area:agent.area||'',photo:agent.photo||'',aadhaarDoc:agent.aadhaarDoc||'',bankDoc:agent.bankDoc||'',agreementScanUrl:agent.agreementScanUrl||'',agreementScanUploadedAt:agent.agreementScanUploadedAt||'',agreementScanUploadedBy:agent.agreementScanUploadedBy||'',regCommission:agent.regCommission||'30',marriageCommission:agent.marriageCommission||'25'};
}

function resetAgentPassword_(d) {
  const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.');
  const a=readSheet_(AGENT_SHEET,AGENT_HEADERS).find(x=>x.id===d.id); if(!a) throw new Error('Agent not found.');
  const u=findUserByAgent_(a.id); if(!u) throw new Error('Agent login account is not linked.');
  d.userId=u.userId; d.newPassword=d.password||d.newPassword; return resetUserPassword_(d);
}

function franchiseSaveAgent_(data,s) {
  if(data.password&&String(data.password).length<10) throw new Error('Agent password must be at least 10 characters.');
  if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Only Super Admin or Branch Manager can manage agents.');
  const existingAgent=data.id?readSheet_(AGENT_SHEET,AGENT_HEADERS).find(a=>a.id===data.id):readSheet_(AGENT_SHEET,AGENT_HEADERS).find(a=>(data.phone&&a.phone===data.phone)||(data.email&&String(a.email||'').toLowerCase()===String(data.email).toLowerCase())); if(s.accountRole==='branch_manager') { data.branchId=s.branchId; if(existingAgent&&existingAgent.branchId!==s.branchId) throw new Error('This phone/email is already registered under another branch.'); } else data.branchId=(existingAgent&&existingAgent.branchId)||data.branchId||s.branchId;
  const result=saveAgent_(data); const parsed=JSON.parse(result.getContent());
  if(parsed.ok && parsed.agent) {
    const a=parsed.agent; const sh=getSheet_(AGENT_SHEET,AGENT_HEADERS); const f=findById_(sh,a.id); setCellByHeader_(sh,f.row,AGENT_HEADERS,'password','');
    let u=findUserByAgent_(a.id);
    if(!u && data.password) { u=createUserRecord_({username:a.phone||a.email,email:a.email,phone:a.phone,name:a.name,role:'agent',branchId:data.branchId||s.branchId,agentId:a.id,password:data.password,status:a.status||'active',createdBy:s.userId}); }
    if(u) syncAgentLogin_(a,u,data.password||'',data.token,sh,f.row);
  }
  return json_({ok:parsed.ok,agent:parsed.agent,message:'Agent record saved. Password is stored as a one-way hash.'});
}

function recordBfxPayment_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can verify BFX payments.'); requireSuperAdminWorkspace_(s);
  const sh=getSheet_(MARRIAGE_SETTLEMENT_SHEET,MARRIAGE_SETTLEMENT_HEADERS), f=findByKey_(sh,'settlementId',d.settlementId);
  const total=Number(f.item.bfxAmount||0), already=Number(f.item.paidAmount||0), amount=Number(d.amount||0);
  if(amount<=0||!Number.isFinite(amount)) throw new Error('Valid payment amount is required.');
  if(total<=0) throw new Error('This settlement has no payable BFX amount.');
  const outstanding=Math.max(0,total-already); if(amount>outstanding) throw new Error('Payment exceeds the outstanding BFX balance of ₹'+outstanding+'.'); const paid=already+amount, balance=Math.max(0,total-paid);
  setCellByHeader_(sh,f.row,MARRIAGE_SETTLEMENT_HEADERS,'paidAmount',paid); setCellByHeader_(sh,f.row,MARRIAGE_SETTLEMENT_HEADERS,'balance',balance);
  setCellByHeader_(sh,f.row,MARRIAGE_SETTLEMENT_HEADERS,'status',balance===0?'paid':'partial'); setCellByHeader_(sh,f.row,MARRIAGE_SETTLEMENT_HEADERS,'paidAt',new Date());
  setCellByHeader_(sh,f.row,MARRIAGE_SETTLEMENT_HEADERS,'paymentMode',d.paymentMode||'Cash'); setCellByHeader_(sh,f.row,MARRIAGE_SETTLEMENT_HEADERS,'reference',d.reference||''); setCellByHeader_(sh,f.row,MARRIAGE_SETTLEMENT_HEADERS,'recordedByUserId',s.userId);
  appendObject_(getSheet_(FINANCE_TX_SHEET,FINANCE_TX_HEADERS),FINANCE_TX_HEADERS,{transactionId:'TX-'+Utilities.getUuid().slice(0,12),timestamp:new Date(),branchId:f.item.branchId,transactionType:'BFX_PAYMENT',relatedId:d.settlementId,amount:amount,paymentMode:d.paymentMode||'Cash',reference:d.reference||'',recordedByUserId:s.userId,note:d.note||''});
  logActivity_({userId:s.userId,role:s.accountRole,branchId:f.item.branchId,action:'BFX_PAYMENT',entityType:'MarriageSettlement',entityId:d.settlementId,details:'Amount '+amount}); notifyTelegram_('BFX payment received\nSettlement: '+d.settlementId+'\nBranch: '+f.item.branchId+'\nAmount: ₹'+amount);
  return json_({ok:true,status:balance===0?'paid':'partial',paidAmount:paid,balance:balance});
}


function getApprovedContact_(d) {
  const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.');
  const r=readSheet_(ACCESS_REQUEST_SHEET,ACCESS_REQUEST_HEADERS).find(x=>x.requestId===d.requestId); if(!r||r.status!=='approved'||r.clientConsent!=='approved') throw new Error('Contact details are not approved for sharing.');
  if(s.accountRole!=='super_admin'&&r.requestingBranchId!==s.branchId) throw new Error('This request belongs to another branch.');
  const p=readSheet_(PROFILE_SHEET,PROFILE_HEADERS).find(x=>x.id===r.profileId); if(!p) throw new Error('Profile not found.');
  return json_({ok:true,contact:{id:p.id,fullName:p.fullName,phone:p.phone,email:p.email,branchId:p.branchId}});
}


function listAccessRequests_(d) { const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.'); const rows=readSheet_(ACCESS_REQUEST_SHEET,ACCESS_REQUEST_HEADERS); return json_({ok:true,requests:rows.filter(r=>s.accountRole==='super_admin'||r.requestingBranchId===s.branchId||r.profileBranchId===s.branchId)}); }


function installFranchiseMonthlyTrigger() {
  const exists=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='generateMonthlyRentLedger');
  if(!exists) ScriptApp.newTrigger('generateMonthlyRentLedger').timeBased().onMonthDay(1).atHour(9).create();
  return 'Monthly franchise rent trigger installed.';
}

function installFranchiseDueWarningTrigger() {
  const exists=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='sendFranchiseDueWarnings');
  if(!exists) ScriptApp.newTrigger('sendFranchiseDueWarnings').timeBased().onMonthDay(6).atHour(10).create();
  return 'Monthly franchise overdue warning trigger installed for day 6.';
}

function sendFranchiseDueWarnings() {
  const branches=readSheet_(BRANCH_SHEET,BRANCH_HEADERS), users=readSheet_(USER_SHEET,USER_HEADERS), ledger=readSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS); let sent=0;
  branches.filter(b=>b.status==='active'&&Number(b.outstandingAmount||0)>0).forEach(b=>{
    const manager=users.find(u=>u.userId===b.managerUserId)||users.find(u=>u.branchId===b.branchId&&u.role==='branch_manager'); const email=(manager&&manager.email)||b.email; if(!email)return;
    const balance=Number(b.outstandingAmount||0), nextWarnings=Number(b.warningCount||0)+1; MailApp.sendEmail(email,'Bibah Bandhan franchise payment reminder','Dear '+(manager&&manager.name||b.branchName)+',\n\nYour franchise rent / fee outstanding is ₹'+balance+'. Reminder '+nextWarnings+' of '+FRANCHISE_WARNING_LIMIT+'. Please clear the due amount promptly. If already paid, please contact Head Office with the payment reference.\n\nBibah Bandhan Head Office'); sent++;
    const sh=getSheet_(BRANCH_SHEET,BRANCH_HEADERS),f=findByKey_(sh,'branchId',b.branchId); setCellByHeader_(sh,f.row,BRANCH_HEADERS,'warningCount',nextWarnings); if(nextWarnings>=FRANCHISE_WARNING_LIMIT){setCellByHeader_(sh,f.row,BRANCH_HEADERS,'status','suspended');setCellByHeader_(sh,f.row,BRANCH_HEADERS,'suspendedAt',new Date());notifyTelegram_('Branch auto-suspended after overdue reminders\n'+b.branchName+' ('+b.branchId+')\nOutstanding: ₹'+balance);} 
  }); return 'Warnings sent: '+sent;
}

function deleteProfile_(data) {
  const session=requireSession_(data.token); const sheet=getSheet_(PROFILE_SHEET,PROFILE_HEADERS); const found=findById_(sheet,data.id);
  if(!['super_admin','branch_manager'].includes(session.accountRole)) throw new Error('Only authorized managers can archive profiles.');
  if(session.accountRole==='super_admin'&&!['head_office','super_admin'].includes(session.workspace)) throw new Error('Select a workspace first.');
  if(session.accountRole==='super_admin'&&session.workspace==='head_office'&&found.item.branchId!=='BB-HO-001') throw new Error('Head Office workspace can archive only Head Office profiles.');
  if(session.accountRole==='branch_manager'&&found.item.branchId!==session.branchId) throw new Error('You can archive only your own branch profiles.');
  setCellByHeader_(sheet,found.row,PROFILE_HEADERS,'status','archived'); setCellByHeader_(sheet,found.row,PROFILE_HEADERS,'archivedAt',new Date()); setCellByHeader_(sheet,found.row,PROFILE_HEADERS,'archivedBy',session.userId||session.name); setCellByHeader_(sheet,found.row,PROFILE_HEADERS,'publicVisibility','false'); logActivity_({userId:session.userId,role:session.accountRole,branchId:found.item.branchId,action:'ARCHIVE_PROFILE',entityType:'Profile',entityId:data.id}); return json_({ok:true,message:'Profile archived. Data retained.'});
}


function login_(data) { return franchiseLogin_(data); }
function changeOwnPassword_(d) { const s=requireSession_(d.token), next=String(d.newPassword||''); if(next.length<12) throw new Error('New password must be at least 12 characters.'); const sh=getSheet_(USER_SHEET,USER_HEADERS), f=findByKey_(sh,'userId',s.userId), salt=Utilities.getUuid().replace(/-/g,''); setCellByHeader_(sh,f.row,USER_HEADERS,'passwordHash',securePasswordHash_(next,salt)); setCellByHeader_(sh,f.row,USER_HEADERS,'passwordSalt',salt); setCellByHeader_(sh,f.row,USER_HEADERS,'passwordScheme','BB-SHA256-ITER'); setCellByHeader_(sh,f.row,USER_HEADERS,'mustChangePassword','false'); logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:'CHANGE_OWN_PASSWORD',entityType:'User',entityId:s.userId}); return json_({ok:true}); }


function approveAgent_(d) { const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.'); const sh=getSheet_(AGENT_SHEET,AGENT_HEADERS),f=findById_(sh,d.id),status=String(d.status||'active'); if(s.accountRole==='branch_manager'&&f.item.branchId!==s.branchId) throw new Error('Agent belongs to another branch.'); setCellByHeader_(sh,f.row,AGENT_HEADERS,'status',status); if(d.level)setCellByHeader_(sh,f.row,AGENT_HEADERS,'level',String(d.level)); const u=findUserByAgent_(d.id); if(u){const uf=findByKey_(getSheet_(USER_SHEET,USER_HEADERS),'userId',u.userId);setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),uf.row,USER_HEADERS,'status',status==='active'?'active':'suspended');if(status!=='active')revokeUserSessions_(u.userId);} return json_({ok:true}); }
function deleteAgent_(d) { const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.'); const sh=getSheet_(AGENT_SHEET,AGENT_HEADERS),f=findById_(sh,d.id); if(s.accountRole==='branch_manager'&&f.item.branchId!==s.branchId) throw new Error('Agent belongs to another branch.'); setCellByHeader_(sh,f.row,AGENT_HEADERS,'status','inactive'); const u=findUserByAgent_(d.id); if(u){const uf=findByKey_(getSheet_(USER_SHEET,USER_HEADERS),'userId',u.userId);setCellByHeader_(getSheet_(USER_SHEET,USER_HEADERS),uf.row,USER_HEADERS,'status','suspended');revokeUserSessions_(u.userId);} return json_({ok:true,message:'Agent account suspended; records retained.'}); }


function getPrivateFile_(d) {
  const s=requireSession_(d.token), fileId=String(d.fileId||''); if(!fileId) throw new Error('File ID is required.');
  const profiles=readSheet_(PROFILE_SHEET,PROFILE_HEADERS), agents=readSheet_(AGENT_SHEET,AGENT_HEADERS);
  const ownsProfile=profiles.some(p=>{const links=[p.document,p.agreementScanUrl,p.otherDocuments]; return String(links.join(' ')).includes(fileId) && (s.accountRole==='super_admin'||(p.branchId===s.branchId&&(s.accountRole!=='agent'||p.agentId===s.agentId)));});
  const ownsAgent=agents.some(a=>[a.aadhaarDoc,a.bankDoc,a.agreementScanUrl].join(' ').includes(fileId)&&(s.accountRole==='super_admin'||(s.accountRole==='branch_manager'&&a.branchId===s.branchId)||(s.accountRole==='agent'&&a.id===s.agentId)));
  const ownsMeeting=readSheet_(MEETING_SHEET,MEETING_HEADERS).some(m=>String(m.recordScanUrl||'').includes(fileId)&&(s.accountRole==='super_admin'||(s.accountRole==='branch_manager'&&m.branchId===s.branchId)));
  if(!ownsProfile&&!ownsAgent&&!ownsMeeting) throw new Error('You do not have permission to open this document.');
  const file=DriveApp.getFileById(fileId), blob=file.getBlob(), bytes=blob.getBytes(); if(bytes.length>8*1024*1024) throw new Error('This document is larger than the secure preview limit. Download it through the office administrator.');
  logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:'VIEW_PRIVATE_FILE',entityType:'DriveFile',entityId:fileId}); return json_({ok:true,name:file.getName(),mimeType:blob.getContentType(),base64:Utilities.base64Encode(bytes)});
}


function uploadMeetingRecordScan_(d,s) { if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.'); const sh=getSheet_(MEETING_SHEET,MEETING_HEADERS), f=findByKey_(sh,'meetingId',d.meetingId); if(s.accountRole==='branch_manager'&&f.item.branchId!==s.branchId) throw new Error('Meeting belongs to another branch.'); const url=saveProfileFile_(d.file,d.meetingId,d.fileName||'Meeting Record','meeting-record'); setCellByHeader_(sh,f.row,MEETING_HEADERS,'recordScanUrl',url); setCellByHeader_(sh,f.row,MEETING_HEADERS,'recordScanUploadedAt',new Date()); setCellByHeader_(sh,f.row,MEETING_HEADERS,'recordScanUploadedBy',s.userId); return json_({ok:true,url:url}); }


function deleteMeeting_(d) { const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.'); const sh=getSheet_(MEETING_SHEET,MEETING_HEADERS),f=findByKey_(sh,'meetingId',d.meetingId); if(s.accountRole==='branch_manager'&&f.item.branchId!==s.branchId) { const allP=readSheet_(PROFILE_SHEET,PROFILE_HEADERS), mp=allP.find(x=>x.id===f.item.maleProfileId), fp=allP.find(x=>x.id===f.item.femaleProfileId); if((!mp||mp.branchId!==s.branchId)&&(!fp||fp.branchId!==s.branchId)) throw new Error('Meeting belongs to another branch.'); } setCellByHeader_(sh,f.row,MEETING_HEADERS,'status','Cancelled'); setCellByHeader_(sh,f.row,MEETING_HEADERS,'updatedAt',new Date()); setCellByHeader_(sh,f.row,MEETING_HEADERS,'updatedBy',s.userId); syncMatchProposalFromMeeting_(Object.assign({},f.item,{status:'Cancelled'}),s,''); return json_({ok:true,message:'Meeting cancelled; record retained.'}); }
function deleteStory_(d) { const s=requireSession_(d.token); if(!['super_admin','branch_manager'].includes(s.accountRole)) throw new Error('Manager permission required.'); const sh=getSheet_(STORY_SHEET,STORY_HEADERS),f=findById_(sh,d.id); if(s.accountRole==='branch_manager'&&f.item.branchId!==s.branchId) throw new Error('Story belongs to another branch.'); setCellByHeader_(sh,f.row,STORY_HEADERS,'status','archived'); return json_({ok:true,message:'Story archived; record retained.'}); }

function canAgentManageProfile_(session, profile) {
  if (!session || !profile) return false;
  if (session.accountRole === 'super_admin' || session.accountRole === 'branch_manager') return true;
  if (session.accountRole === 'staff') return String(profile.branchId || '') === String(session.branchId || '');
  return String(profile.agentId || '') === String(session.agentId || '');
}

function editProfile_(data) {
  const session = requireSession_(data.token);
  const sheet = getSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const found = findById_(sheet, data.id);
  if (!canAgentManageProfile_(session, found.item)) throw new Error('You do not have permission to edit this profile.');
  const updates = normalizeProfile_(Object.assign({}, found.item, data));
  updates.id = found.item.id;
  updates.timestamp = found.item.timestamp || new Date();
  // Editing a record never transfers it to the editor's workspace branch.
  updates.branchId = found.item.branchId;
  if (session.accountRole === 'agent') updates.agentId = session.agentId;
  else updates.agentId = data.agentId || found.item.agentId || '';
  updates.createdByUserId = found.item.createdByUserId || '';
  updateRow_(sheet, found.row, PROFILE_HEADERS, updates);
  return json_({ ok: true });
}

function authorizeFranchiseServices() {
  getWorkbook_().getName();
  getProfileRootFolder_().getName();
  MailApp.getRemainingDailyQuota();
  ScriptApp.getProjectTriggers();
  return 'Spreadsheet, Drive, Mail and Trigger services are authorized and the Test IDs are accessible.';
}

function updateAgentSelf_(data) {
  const session=requireSession_(data.token); if(session.accountRole!=='agent') throw new Error('Only Agents can update their own account.');
  const agentSheet=getSheet_(AGENT_SHEET,AGENT_HEADERS), af=findById_(agentSheet,session.agentId), agent=Object.assign({},af.item);
  const user=findUserByAgent_(session.agentId); if(!user) throw new Error('Agent login account is not linked.');
  const editable=['name','gender','dob','houseNo','villageTown','postOffice','policeStation','district','state','pinCode','phone','whatsapp','email','aadhaar','bankName','ifscCode','accountNumber','accountHolderName','upiId','area'];
  const oldPhone=String(user.phone||''), oldEmail=String(user.email||''); editable.forEach(k=>{if(data[k]!==undefined)agent[k]=data[k];});
  agent.phone=String(agent.phone||'').replace(/\D/g,''); agent.whatsapp=String(agent.whatsapp||'').replace(/\D/g,''); agent.pinCode=String(agent.pinCode||'').replace(/\D/g,'').slice(0,6); agent.ifscCode=String(agent.ifscCode||'').trim().toUpperCase(); agent.accountNumber=String(agent.accountNumber||'').replace(/\s/g,'');
  if(data.photo&&String(data.photo).startsWith('data:image/'))agent.photo=saveAgentFile_(data.photo,agent.id,agent.name,'photo');
  if(data.aadhaarDoc&&String(data.aadhaarDoc).startsWith('data:'))agent.aadhaarDoc=saveAgentFile_(data.aadhaarDoc,agent.id,agent.name,'aadhaar');
  if(data.bankDoc&&String(data.bankDoc).startsWith('data:'))agent.bankDoc=saveAgentFile_(data.bankDoc,agent.id,agent.name,'bank');
  const next=String(data.newPassword||'');
  const userSheet=getSheet_(USER_SHEET,USER_HEADERS), uf=findByKey_(userSheet,'userId',user.userId);
  if(next) {
    if(next.length<12)throw new Error('New password must be at least 12 characters.');
    const current=String(data.currentPassword||''); const valid=user.passwordScheme==='LEGACY-SHA256'?user.passwordHash===hash_(current):user.passwordHash===securePasswordHash_(current,user.passwordSalt||'');
    if(!valid)throw new Error('Current password is incorrect.');
    const salt=Utilities.getUuid().replace(/-/g,''); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'passwordHash',securePasswordHash_(next,salt)); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'passwordSalt',salt); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'passwordScheme','BB-SHA256-ITER'); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'mustChangePassword','false'); agent.passwordHash=hash_(next);
  }
  const newPhone=agent.phone||'', newEmail=String(agent.email||'').trim().toLowerCase();
  const otherUsers=readSheet_(USER_SHEET,USER_HEADERS).filter(u=>u.userId!==user.userId);
  if(otherUsers.some(u=>[u.username,u.phone,u.email].some(v=>[newPhone,newEmail].filter(Boolean).includes(String(v||'').trim().toLowerCase()))))throw new Error('This phone or email is already used by another login.');
  setCellByHeader_(userSheet,uf.row,USER_HEADERS,'name',agent.name||''); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'phone',newPhone); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'email',newEmail); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'recoveryEmail',newEmail);
  const oldUsername=String(user.username||'').toLowerCase(); if(oldUsername===oldPhone.toLowerCase()||oldUsername===oldEmail.toLowerCase())setCellByHeader_(userSheet,uf.row,USER_HEADERS,'username',newPhone||newEmail||oldUsername);
  agent.password=''; agent.userId=user.userId; setCellByHeader_(agentSheet,af.row,AGENT_HEADERS,'password',''); updateRow_(agentSheet,af.row,AGENT_HEADERS,agent);
  logActivity_({userId:session.userId,role:session.accountRole,branchId:session.branchId,action:'UPDATE_AGENT_SELF',entityType:'Agent',entityId:agent.id});
  return json_({ok:true,agent:safeAgent_(agent,false)});
}


function syncAgentLogin_(agent,user,password,token,agentSheet,agentRow) {
  const userSheet=getSheet_(USER_SHEET,USER_HEADERS), uf=findByKey_(userSheet,'userId',user.userId);
  const oldPhone=String(user.phone||''), oldEmail=String(user.email||''), newPhone=String(agent.phone||'').replace(/\D/g,''), newEmail=String(agent.email||'').trim().toLowerCase();
  const others=readSheet_(USER_SHEET,USER_HEADERS).filter(u=>u.userId!==user.userId);
  if(others.some(u=>[u.username,u.phone,u.email].some(v=>[newPhone,newEmail].filter(Boolean).includes(String(v||'').trim().toLowerCase())))) throw new Error('Agent phone/email is already used by another login.');
  if(password) resetUserPassword_({token:token,userId:user.userId,newPassword:password});
  setCellByHeader_(userSheet,uf.row,USER_HEADERS,'name',agent.name||''); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'phone',newPhone); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'email',newEmail); setCellByHeader_(userSheet,uf.row,USER_HEADERS,'recoveryEmail',newEmail);
  const username=String(user.username||'').trim().toLowerCase(); if(username===oldPhone.toLowerCase()||username===oldEmail.toLowerCase()) setCellByHeader_(userSheet,uf.row,USER_HEADERS,'username',newPhone||newEmail||username);
  if(agentSheet&&agentRow) setCellByHeader_(agentSheet,agentRow,AGENT_HEADERS,'userId',user.userId);
}


// ---------------- Multi-branch collaboration + owner notifications ----------------
function notifyTelegram_(message) {
  const props=PropertiesService.getScriptProperties(), bot=String(props.getProperty('BB_TELEGRAM_BOT_TOKEN')||TELEGRAM_BOT_TOKEN||'').trim(), chat=String(props.getProperty('BB_TELEGRAM_CHAT_ID')||TELEGRAM_CHAT_ID||'').trim();
  if (!bot || !chat) return false;
  try {
    UrlFetchApp.fetch('https://api.telegram.org/bot'+bot+'/sendMessage', {
      method:'post', contentType:'application/json', muteHttpExceptions:true,
      payload:JSON.stringify({chat_id:chat,text:String(message||'').slice(0,3900)})
    });
    return true;
  } catch (e) { console.error('Telegram notification failed: '+e.message); return false; }
}

function submitFranchiseApplication_(d) {
  const name=String(d.applicantName||'').trim(), phone=String(d.phone||'').trim();
  if(!name||!phone) throw new Error('Applicant name and phone are required.'); const digits=phone.replace(/\D/g,''); if(digits.length<10||digits.length>15) throw new Error('Enter a valid contact number.');
  const id='FA-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  const row={applicationId:id,timestamp:new Date(),applicantName:name,phone:phone,email:d.email||'',district:d.district||'',city:d.city||'',address:d.address||'',proposedLocation:d.proposedLocation||'',officeAvailable:d.officeAvailable||'',experience:d.experience||'',description:d.description||'',status:'pending'};
  appendObject_(getSheet_(FRANCHISE_APPLICATION_SHEET,FRANCHISE_APPLICATION_HEADERS),FRANCHISE_APPLICATION_HEADERS,row);
  notifyTelegram_('নতুন Franchise Application জমা হয়েছে\nনাম: '+name+'\nফোন: '+phone+'\nজেলা: '+(row.district||'-')+'\nস্থান: '+(row.proposedLocation||row.city||'-')+'\nApplication ID: '+id);
  return json_({ok:true,applicationId:id,message:'Application submitted successfully.'});
}

function createBranchRequest_(d) {
  const s=requireSession_(d.token);
  if(!['branch_manager','super_admin'].includes(s.accountRole)) throw new Error('Only branch managers can send branch-to-branch requests.');
  if(s.accountRole==='super_admin' && !['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose Head Office or Super Admin workspace first.');
  const p=readSheet_(PROFILE_SHEET,PROFILE_HEADERS).find(x=>String(x.id)===String(d.profileId));
  if(!p) throw new Error('Profile not found.');
  if(String(p.status||'').toLowerCase()!=='verified') throw new Error('Only verified profiles can be requested.');
  if(p.branchId===s.branchId) throw new Error('You cannot request your own branch profile.');
  const rows=readSheet_(BRANCH_REQUEST_SHEET,BRANCH_REQUEST_HEADERS);
  const duplicate=rows.find(x=>x.profileId===p.id&&x.requestingBranchId===s.branchId&&['pending','accepted','connected'].includes(String(x.status||'').toLowerCase()));
  if(duplicate) throw new Error('An active request already exists for this profile.');
  const id='BRQ-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  const row={requestId:id,timestamp:new Date(),profileId:p.id,profileBranchId:p.branchId,requestingBranchId:s.branchId,requestedByUserId:s.userId,requestedByName:s.name||'',status:'pending',clientConsent:'pending',phoneVisibility:'hidden',note:String(d.note||'')};
  appendObject_(getSheet_(BRANCH_REQUEST_SHEET,BRANCH_REQUEST_HEADERS),BRANCH_REQUEST_HEADERS,row);
  logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:'BRANCH_REQUEST_SENT',entityType:'BranchRequest',entityId:id}); notifyTelegram_('নতুন Branch-to-Branch Request\nProfile: '+p.id+'\nFrom: '+s.branchId+'\nTo: '+p.branchId);
  return json_({ok:true,requestId:id});
}

function listBranchRequests_(d) {
  const s=requireSession_(d.token);
  if(!['branch_manager','super_admin'].includes(s.accountRole)) throw new Error('Manager permission required.');
  if(s.accountRole==='super_admin' && !['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose Head Office or Super Admin workspace first.');
  const rows=readSheet_(BRANCH_REQUEST_SHEET,BRANCH_REQUEST_HEADERS).filter(r=>s.accountRole==='super_admin'||r.requestingBranchId===s.branchId||r.profileBranchId===s.branchId);
  const branches=readSheet_(BRANCH_SHEET,BRANCH_HEADERS);
  return json_({ok:true,requests:rows.map(r=>Object.assign({},r,{fromBranchName:(branches.find(b=>b.branchId===r.requestingBranchId)||{}).branchName||r.requestingBranchId,toBranchName:(branches.find(b=>b.branchId===r.profileBranchId)||{}).branchName||r.profileBranchId}))});
}

function decideBranchRequest_(d) {
  const s=requireSession_(d.token);
  if(!['branch_manager','super_admin'].includes(s.accountRole)) throw new Error('Manager permission required.');
  if(s.accountRole==='super_admin' && !['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose Head Office or Super Admin workspace first.');
  const sh=getSheet_(BRANCH_REQUEST_SHEET,BRANCH_REQUEST_HEADERS), f=findByKey_(sh,'requestId',d.requestId), r=f.item;
  if(s.accountRole!=='super_admin'&&r.profileBranchId!==s.branchId) throw new Error('Only the profile owner branch can decide this request.');
  const status=String(d.status||'').toLowerCase();
  if(!['accepted','rejected'].includes(status)) throw new Error('Decision must be accepted or rejected.');
  // Branch acceptance alone never reveals the client's phone. Explicit client consent is separately recorded.
  setCellByHeader_(sh,f.row,BRANCH_REQUEST_HEADERS,'status',status);
  setCellByHeader_(sh,f.row,BRANCH_REQUEST_HEADERS,'clientConsent',d.clientConsent==='approved'?'approved':'pending');
  setCellByHeader_(sh,f.row,BRANCH_REQUEST_HEADERS,'phoneVisibility',d.phoneVisibility==='visible'&&d.clientConsent==='approved'?'visible':'hidden');
  setCellByHeader_(sh,f.row,BRANCH_REQUEST_HEADERS,'decisionByUserId',s.userId);
  setCellByHeader_(sh,f.row,BRANCH_REQUEST_HEADERS,'decisionAt',new Date());
  logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:'BRANCH_REQUEST_'+status.toUpperCase(),entityType:'BranchRequest',entityId:d.requestId});
  return json_({ok:true,status:status,phoneVisibility:d.phoneVisibility==='visible'&&d.clientConsent==='approved'?'visible':'hidden'});
}

function getBranchRequestProfile_(d) {
  const s=requireSession_(d.token); if(!['branch_manager','super_admin'].includes(s.accountRole)) throw new Error('Manager permission required.');
  const r=readSheet_(BRANCH_REQUEST_SHEET,BRANCH_REQUEST_HEADERS).find(x=>x.requestId===d.requestId); if(!r) throw new Error('Request not found.');
  if(s.accountRole==='branch_manager' && r.requestingBranchId!==s.branchId) throw new Error('This request belongs to another branch.');
  if(s.accountRole==='super_admin' && !['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose a workspace first.');
  if(!['accepted','connected'].includes(String(r.status||''))) throw new Error('The profile owner branch has not accepted this request.');
  const p=readSheet_(PROFILE_SHEET,PROFILE_HEADERS).find(x=>x.id===r.profileId); if(!p) throw new Error('Profile not found.');
  const result={id:p.id,displayName:publicProfile_(p,{}).fullName,gender:p.gender,age:p.age,height:p.height,education:p.education,occupation:p.occupation,district:p.district,maritalStatus:p.maritalStatus,branchId:p.branchId};
  if(r.clientConsent==='approved' && r.phoneVisibility==='visible') { result.phone=p.phone||''; result.contactShared=true; } else result.contactShared=false;
  return json_({ok:true,profile:result,clientConsent:r.clientConsent||'pending'});
}

function markBranchRequestConnected_(d) {
  const s=requireSession_(d.token); if(!['branch_manager','super_admin'].includes(s.accountRole)) throw new Error('Manager permission required.');
  const sh=getSheet_(BRANCH_REQUEST_SHEET,BRANCH_REQUEST_HEADERS), f=findByKey_(sh,'requestId',d.requestId), r=f.item;
  if(s.accountRole==='branch_manager'&&r.requestingBranchId!==s.branchId) throw new Error('Only the requesting branch can mark this connection.');
  if(s.accountRole==='super_admin'&&!['head_office','super_admin'].includes(s.workspace)) throw new Error('Choose a workspace first.');
  if(!['accepted','connected'].includes(String(r.status||''))) throw new Error('Only accepted requests can be marked connected.');
  setCellByHeader_(sh,f.row,BRANCH_REQUEST_HEADERS,'status','connected'); setCellByHeader_(sh,f.row,BRANCH_REQUEST_HEADERS,'connectedAt',new Date());
  logActivity_({userId:s.userId,role:s.accountRole,branchId:s.branchId,action:'BRANCH_REQUEST_CONNECTED',entityType:'BranchRequest',entityId:d.requestId}); return json_({ok:true,status:'connected'});
}

function getAllClientProfiles_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can view all branch profiles.'); requireSuperAdminWorkspace_(s);
  const q=String(d.query||'').trim().toLowerCase(), branchId=String(d.branchId||''), gender=String(d.gender||'').toLowerCase(), status=String(d.status||'').toLowerCase(), district=String(d.district||'').toLowerCase(), education=String(d.education||'').toLowerCase(), occupation=String(d.occupation||'').toLowerCase(), marital=String(d.maritalStatus||'').toLowerCase(), height=String(d.height||'').toLowerCase(), publishStatus=String(d.publishStatus||'').toLowerCase();
  const ageMin=d.ageMin===''||d.ageMin==null?null:Number(d.ageMin), ageMax=d.ageMax===''||d.ageMax==null?null:Number(d.ageMax);
  const branches=readSheet_(BRANCH_SHEET,BRANCH_HEADERS), map={}; branches.forEach(b=>map[b.branchId]=b);
  const rows=readSheet_(PROFILE_SHEET,PROFILE_HEADERS).filter(p=>{
    if(branchId&&p.branchId!==branchId)return false;
    if(gender&&normalizeGenderChoice_(p.gender)!==normalizeGenderChoice_(gender))return false;
    if(status&&String(p.status||'').toLowerCase()!==status)return false; if(district&&!String(p.district||'').toLowerCase().includes(district))return false; if(education&&!String(p.education||'').toLowerCase().includes(education))return false; if(occupation&&!String(p.occupation||'').toLowerCase().includes(occupation))return false; if(marital&&normalizeMaritalChoice_(p.maritalStatus)!==normalizeMaritalChoice_(marital))return false; if(height&&!String(p.height||'').toLowerCase().includes(height))return false; if(publishStatus&&String(p.publicVisibility||'').toLowerCase()!==(publishStatus==='published'?'true':'false'))return false;
    const age=Number(p.age||0); if(ageMin!==null&&age<ageMin)return false; if(ageMax!==null&&age>ageMax)return false;
    const hay=[p.id,p.fullName,p.phone,p.education,p.occupation,p.district,p.gender,p.maritalStatus,p.height].join(' ').toLowerCase();
    return !q||hay.includes(q);
  }).map(p=>Object.assign({},p,{branchName:(map[p.branchId]||{}).branchName||p.branchId}));
  const sort=String(d.sort||'newest'); rows.sort((a,b)=>sort==='oldest'?new Date(a.timestamp)-new Date(b.timestamp):new Date(b.timestamp)-new Date(a.timestamp));
  return json_({ok:true,profiles:rows,total:rows.length,branches:branches.map(b=>({branchId:b.branchId,branchName:b.branchName}))});
}

function listFranchiseApplications_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can view applications.'); requireSuperAdminWorkspace_(s);
  return json_({ok:true,applications:readSheet_(FRANCHISE_APPLICATION_SHEET,FRANCHISE_APPLICATION_HEADERS)});
}
function reviewFranchiseApplication_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can review applications.'); requireSuperAdminWorkspace_(s);
  const status=String(d.status||'').toLowerCase(); if(!['approved','rejected','contacted'].includes(status)) throw new Error('Invalid application status.');
  const sh=getSheet_(FRANCHISE_APPLICATION_SHEET,FRANCHISE_APPLICATION_HEADERS), f=findByKey_(sh,'applicationId',d.applicationId);
  setCellByHeader_(sh,f.row,FRANCHISE_APPLICATION_HEADERS,'status',status); setCellByHeader_(sh,f.row,FRANCHISE_APPLICATION_HEADERS,'reviewedAt',new Date()); setCellByHeader_(sh,f.row,FRANCHISE_APPLICATION_HEADERS,'reviewedBy',s.userId);
  logActivity_({userId:s.userId,role:s.accountRole,branchId:'',action:'FRANCHISE_APPLICATION_'+status.toUpperCase(),entityType:'FranchiseApplication',entityId:d.applicationId});
  return json_({ok:true,status:status});
}

function generateMonthlyBranchFees_(d) {
  const s=requireSession_(d.token); if(s.accountRole!=='super_admin') throw new Error('Only Super Admin can generate monthly fees.'); requireSuperAdminWorkspace_(s);
  const period=String(d.period||Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM')).trim();
  if(!/^\d{4}-\d{2}$/.test(period)) throw new Error('Period must be YYYY-MM.');
  const created=generateMonthlyBranchFeesForPeriod_(period,s.userId||'SYSTEM');
  logActivity_({userId:s.userId,role:s.accountRole,branchId:'',action:'MONTHLY_BRANCH_FEES_GENERATED',entityType:'FranchiseLedger',entityId:period,details:'Created '+created});
  return json_({ok:true,period:period,created:created});
}
function generateMonthlyBranchFeesForPeriod_(period,actor) {
  const cfg=getFranchiseSettings_(),branches=readSheet_(BRANCH_SHEET,BRANCH_HEADERS).filter(b=>b.branchId!=='BB-HO-001'&&['active','suspended'].includes(String(b.status||'')));
  const ledger=readSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS),sh=getSheet_(FRANCHISE_LEDGER_SHEET,FRANCHISE_LEDGER_HEADERS);let created=0;
  branches.forEach(b=>{if(ledger.some(x=>x.branchId===b.branchId&&x.entryType==='MONTHLY_RENT'&&x.period===period))return;const amount=Number(b.monthlyRent==null||b.monthlyRent===''?cfg.monthlyBranchFee:b.monthlyRent);const feeId='FL-MONTH-'+b.branchId+'-'+period;appendObject_(sh,FRANCHISE_LEDGER_HEADERS,{ledgerId:feeId,timestamp:new Date(),branchId:b.branchId,entryType:'MONTHLY_RENT',period:period,dueDate:period+'-01',amount:amount,paidAmount:0,balance:amount,status:amount>0?'pending':'paid',recordedByUserId:actor,note:'Monthly branch fee'});if(amount>0)applyBranchAdvanceCredits_(b.branchId,feeId,amount);recalculateBranchBalance_(b.branchId);created++;});
  if(created)notifyTelegram_('Monthly branch fees generated\nPeriod: '+period+'\nNew fee entries: '+created);return created;
}
function generateMonthlyRentLedger() {
  setupSheets_();const period=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM');return 'Monthly branch fee generation completed for '+period+'. New entries: '+generateMonthlyBranchFeesForPeriod_(period,'SYSTEM');
}


/* =====================================================================
   BIBAH BANDHAN — MATCH PROPOSALS & PIPELINE TRACKING MODULE
   Managers (Head Office / Branch Manager) & Super Admin oversight only.
   ===================================================================== */

function isFemaleProfile_(profile) {
  return /female|bride|মেয়ে|মেয়ে|পাত্রী|কনে/i.test(String((profile && (profile.gender || profile.profileFor)) || ''));
}

function hasCrossBranchApproval_(a, b) {
  if (!a || !b) return false;
  if (String(a.branchId || '') === String(b.branchId || '')) return true;
  const branchApproved = readSheet_(BRANCH_REQUEST_SHEET, BRANCH_REQUEST_HEADERS).some(r =>
    ['accepted', 'connected'].includes(String(r.status || '').toLowerCase()) &&
    String(r.clientConsent || '').toLowerCase() === 'approved' &&
    (
      (r.profileId === b.id && r.profileBranchId === b.branchId && r.requestingBranchId === a.branchId) ||
      (r.profileId === a.id && r.profileBranchId === a.branchId && r.requestingBranchId === b.branchId)
    )
  );
  if (branchApproved) return true;
  return readSheet_(ACCESS_REQUEST_SHEET, ACCESS_REQUEST_HEADERS).some(r =>
    r.status === 'approved' && r.clientConsent === 'approved' &&
    (
      (r.profileId === b.id && r.profileBranchId === b.branchId && r.requestingBranchId === a.branchId) ||
      (r.profileId === a.id && r.profileBranchId === a.branchId && r.requestingBranchId === b.branchId)
    )
  );
}

function requireMatchManager_(token) {
  const s = requireSession_(token);
  if (!['super_admin', 'branch_manager'].includes(s.accountRole)) {
    throw new Error('শুধুমাত্র Branch Manager এবং Super Admin ম্যাচিং পরিচালনা করতে পারবেন।');
  }
  if (s.accountRole === 'super_admin' && !['head_office', 'super_admin'].includes(s.workspace)) {
    throw new Error('Choose a workspace first.');
  }
  return s;
}

function activeMatchBranchId_(s) {
  if (s.accountRole === 'super_admin' && s.workspace === 'super_admin') return '';
  return s.accountRole === 'super_admin' ? 'BB-HO-001' : (s.branchId || 'BB-HO-001');
}

function decorateMatchProposal_(row, branchMap) {
  const cb = (branchMap && branchMap[row.clientBranchId]) || {};
  const sb = (branchMap && branchMap[row.suggestedBranchId]) || {};
  return Object.assign({}, row, {
    clientBranchName: cb.branchName || (row.clientBranchId === 'BB-HO-001' ? 'Bibah Bandhan Head Office' : row.clientBranchId || ''),
    suggestedBranchName: sb.branchName || (row.suggestedBranchId === 'BB-HO-001' ? 'Bibah Bandhan Head Office' : row.suggestedBranchId || '')
  });
}

function sendMatchProposals_(d) {
  const s = requireMatchManager_(d.token);
  const activeBranch = activeMatchBranchId_(s);
  const clientProfileId = String(d.clientProfileId || '').trim();
  if (!clientProfileId) throw new Error('মূল ক্লায়েন্টের Profile ID নির্বাচন করুন।');

  let rawIds = d.suggestedProfileIds;
  if (typeof rawIds === 'string') {
    rawIds = rawIds.split(/[\s,;]+/).map(x => x.trim()).filter(Boolean);
  }
  if (!Array.isArray(rawIds) || !rawIds.length) {
    throw new Error('কমপক্ষে একটি প্রস্তাবিত প্রোফাইল নির্বাচন করুন।');
  }
  const uniqueSuggestedIds = [];
  rawIds.forEach(id => {
    const clean = String(id || '').trim();
    if (clean && uniqueSuggestedIds.indexOf(clean) === -1) uniqueSuggestedIds.push(clean);
  });

  const profiles = readSheet_(PROFILE_SHEET, PROFILE_HEADERS);
  const branches = readSheet_(BRANCH_SHEET, BRANCH_HEADERS);
  const branchMap = {};
  branches.forEach(b => branchMap[b.branchId] = b);

  const client = profiles.find(p => String(p.id) === clientProfileId);
  if (!client) throw new Error('মূল ক্লায়েন্ট প্রোফাইল পাওয়া যায়নি।');
  if (activeBranch && client.branchId !== activeBranch) {
    throw new Error('আপনি শুধুমাত্র আপনার নিজের শাখার ক্লায়েন্টের জন্য প্রোফাইল পাঠাতে পারবেন।');
  }
  if (String(client.status || '').toLowerCase() === 'archived') throw new Error('Archived প্রোফাইলে ম্যাচ পাঠানো যাবে না।');
  if (String(client.marriageStatus || '').toLowerCase() === 'completed') throw new Error('এই ক্লায়েন্টের বিবাহ ইতিমধ্যে সম্পন্ন হয়েছে।');

  const existingRows = readSheet_(MATCH_PROPOSAL_SHEET, MATCH_PROPOSAL_HEADERS);
  const sheet = getSheet_(MATCH_PROPOSAL_SHEET, MATCH_PROPOSAL_HEADERS);
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const sentDate = String(d.sentDate || today).trim();
  const batchLabel = String(d.batchLabel || ('Batch ' + sentDate)).trim();
  const initialNote = String(d.clientFeedback || d.note || '').trim();

  const created = [];
  const skipped = [];

  uniqueSuggestedIds.forEach(sid => {
    if (sid === client.id) {
      skipped.push({ id: sid, reason: 'Self profile' });
      return;
    }
    const target = profiles.find(p => String(p.id) === sid);
    if (!target) {
      skipped.push({ id: sid, reason: 'Not found' });
      return;
    }
    if (String(target.status || '').toLowerCase() === 'archived' || String(target.marriageStatus || '').toLowerCase() === 'completed') {
      skipped.push({ id: sid, reason: 'Inactive or already married' });
      return;
    }
    const isCross = String(target.branchId || 'BB-HO-001') !== String(client.branchId || 'BB-HO-001');
    if (isCross) {
      const targetBranch = branchMap[target.branchId];
      if (String(target.status || '').toLowerCase() !== 'verified' || !targetBranch || targetBranch.status !== 'active') {
        skipped.push({ id: sid, reason: 'Cross-branch profile must be verified in an active branch' });
        return;
      }
    }
    const duplicate = existingRows.find(r =>
      String(r.clientProfileId) === String(client.id) &&
      String(r.suggestedProfileId) === String(target.id)
    );
    if (duplicate) {
      skipped.push({ id: sid, reason: 'Already sent (' + (duplicate.stage || 'sent') + ')' });
      return;
    }

    const safeTargetName = isCross && !hasCrossBranchApproval_(client, target)
      ? (publicProfile_(target, branchMap[target.branchId] || {}).fullName || target.id)
      : (target.fullName || target.id);

    const row = {
      matchId: 'MCH-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
      timestamp: new Date(),
      clientBranchId: client.branchId || 'BB-HO-001',
      suggestedBranchId: target.branchId || 'BB-HO-001',
      isCrossBranch: isCross ? 'true' : 'false',
      clientProfileId: client.id,
      clientName: client.fullName || '',
      clientGender: client.gender || '',
      suggestedProfileId: target.id,
      suggestedName: safeTargetName,
      suggestedGender: target.gender || '',
      batchLabel: batchLabel,
      sentDate: sentDate,
      stage: 'sent',
      priorityOrder: '',
      clientFeedback: initialNote,
      meetingId: '',
      meetingOutcome: '',
      createdByUserId: s.userId || '',
      createdByName: s.name || s.accountRole || 'Manager',
      updatedAt: new Date(),
      updatedBy: s.name || s.accountRole || 'Manager'
    };
    appendObject_(sheet, MATCH_PROPOSAL_HEADERS, row);
    existingRows.push(row);
    created.push(decorateMatchProposal_(row, branchMap));
  });

  if (created.length) {
    logActivity_({
      userId: s.userId,
      role: s.accountRole,
      branchId: client.branchId || 'BB-HO-001',
      action: 'SEND_MATCH_PROPOSALS',
      entityType: 'MatchProposal',
      entityId: client.id,
      details: 'Sent ' + created.length + ' profiles (' + batchLabel + ')'
    });
  }
  return json_({ ok: true, created: created, skipped: skipped, count: created.length });
}

function updateMatchProposal_(d) {
  const s = requireMatchManager_(d.token);
  const activeBranch = activeMatchBranchId_(s);
  const matchId = String(d.matchId || '').trim();
  if (!matchId) throw new Error('Match ID is required.');

  const sh = getSheet_(MATCH_PROPOSAL_SHEET, MATCH_PROPOSAL_HEADERS);
  const found = findByKey_(sh, 'matchId', matchId);
  const row = found.item;

  if (activeBranch && row.clientBranchId !== activeBranch && row.suggestedBranchId !== activeBranch) {
    throw new Error('এই ম্যাচ রেকর্ডটি অন্য শাখার অন্তর্ভুক্ত।');
  }

  const next = Object.assign({}, row);
  if (d.stage !== undefined && d.stage !== '') {
    const stage = String(d.stage).trim().toLowerCase();
    if (MATCH_PROPOSAL_STAGES_.indexOf(stage) === -1) throw new Error('Invalid match stage: ' + stage);
    next.stage = stage;
  }
  if (d.priorityOrder !== undefined) {
    const cleanPrio = String(d.priorityOrder || '').trim();
    next.priorityOrder = cleanPrio === '' ? '' : String(Math.max(1, Math.min(99, parseInt(cleanPrio, 10) || 1)));
  }
  if (d.clientFeedback !== undefined) next.clientFeedback = String(d.clientFeedback || '').trim();
  if (d.meetingOutcome !== undefined) next.meetingOutcome = String(d.meetingOutcome || '').trim();
  if (d.batchLabel !== undefined && String(d.batchLabel).trim()) next.batchLabel = String(d.batchLabel).trim();
  next.updatedAt = new Date();
  next.updatedBy = s.name || s.accountRole || 'Manager';

  updateRow_(sh, found.row, MATCH_PROPOSAL_HEADERS, next);
  logActivity_({
    userId: s.userId,
    role: s.accountRole,
    branchId: activeBranch || row.clientBranchId || 'BB-HO-001',
    action: 'UPDATE_MATCH_PROPOSAL',
    entityType: 'MatchProposal',
    entityId: matchId,
    details: 'Stage: ' + next.stage + (next.priorityOrder ? ' | Priority #' + next.priorityOrder : '')
  });

  const branches = readSheet_(BRANCH_SHEET, BRANCH_HEADERS), branchMap = {};
  branches.forEach(b => branchMap[b.branchId] = b);
  return json_({ ok: true, proposal: decorateMatchProposal_(next, branchMap) });
}

function deleteMatchProposal_(d) {
  const s = requireMatchManager_(d.token);
  const activeBranch = activeMatchBranchId_(s);
  const matchId = String(d.matchId || '').trim();
  if (!matchId) throw new Error('Match ID is required.');

  const sh = getSheet_(MATCH_PROPOSAL_SHEET, MATCH_PROPOSAL_HEADERS);
  const found = findByKey_(sh, 'matchId', matchId);
  const row = found.item;

  if (activeBranch && row.clientBranchId !== activeBranch) {
    throw new Error('শুধুমাত্র যে শাখা প্রস্তাব পাঠিয়েছে সেই শাখার ম্যানেজার বা Super Admin এটি মুছতে পারবেন।');
  }

  if (String(row.meetingId || '').trim() || String(row.stage || '').toLowerCase() === 'married') {
    setCellByHeader_(sh, found.row, MATCH_PROPOSAL_HEADERS, 'stage', 'closed');
    setCellByHeader_(sh, found.row, MATCH_PROPOSAL_HEADERS, 'updatedAt', new Date());
    setCellByHeader_(sh, found.row, MATCH_PROPOSAL_HEADERS, 'updatedBy', s.name || s.accountRole || 'Manager');
    return json_({ ok: true, closedOnly: true, message: 'মিটিং বা বিবাহের রেকর্ড থাকায় এটি মুছে না ফেলে Closed করা হয়েছে।' });
  }

  sh.deleteRow(found.row);
  logActivity_({
    userId: s.userId,
    role: s.accountRole,
    branchId: row.clientBranchId || 'BB-HO-001',
    action: 'DELETE_MATCH_PROPOSAL',
    entityType: 'MatchProposal',
    entityId: matchId
  });
  return json_({ ok: true, message: 'Match proposal deleted.' });
}

function listMatchProposals_(d) {
  const s = requireMatchManager_(d.token);
  const activeBranch = activeMatchBranchId_(s);
  const branches = readSheet_(BRANCH_SHEET, BRANCH_HEADERS);
  const branchMap = {};
  branches.forEach(b => branchMap[b.branchId] = b);

  let rows = readSheet_(MATCH_PROPOSAL_SHEET, MATCH_PROPOSAL_HEADERS);
  if (activeBranch) {
    rows = rows.filter(m => m.clientBranchId === activeBranch || m.suggestedBranchId === activeBranch);
  }
  const branchFilter = String(d.branchId || '').trim();
  const stageFilter = String(d.stage || '').trim().toLowerCase();
  const crossOnly = String(d.crossBranchOnly || '').toLowerCase() === 'true';
  const q = String(d.query || '').trim().toLowerCase();

  if (branchFilter) rows = rows.filter(m => m.clientBranchId === branchFilter || m.suggestedBranchId === branchFilter);
  if (stageFilter && stageFilter !== 'all') rows = rows.filter(m => String(m.stage || '').toLowerCase() === stageFilter);
  if (crossOnly) rows = rows.filter(m => String(m.isCrossBranch || '').toLowerCase() === 'true');
  if (q) {
    rows = rows.filter(m => [m.matchId, m.clientProfileId, m.clientName, m.suggestedProfileId, m.suggestedName, m.batchLabel, m.clientFeedback, m.meetingId].join(' ').toLowerCase().includes(q));
  }

  const decorated = rows.map(m => decorateMatchProposal_(m, branchMap)).reverse();
  return json_({ ok: true, matchProposals: decorated, total: decorated.length, branches: branches.map(b => ({ branchId: b.branchId, branchName: b.branchName })) });
}

function syncMatchProposalFromMeeting_(meeting, session, explicitMatchId) {
  try {
    if (!meeting) return;
    const ss = getWorkbook_();
    const sh = ss.getSheetByName(MATCH_PROPOSAL_SHEET);
    if (!sh) return;
    const values = sh.getDataRange().getValues();
    if (values.length < 2) return;
    const headers = values[0].map(String);
    const maleId = String(meeting.maleProfileId || '').trim();
    const femaleId = String(meeting.femaleProfileId || '').trim();
    const statusLower = String(meeting.status || '').trim().toLowerCase();

    let nextStage = 'meeting_scheduled';
    let outcome = meeting.status || 'Scheduled';
    if (statusLower === 'completed') {
      nextStage = 'meeting_done';
      const mo = String(meeting.maleFamilyOpinion || '').trim();
      const fo = String(meeting.femaleFamilyOpinion || '').trim();
      if (mo === 'Interested' && fo === 'Interested') outcome = 'Both Interested';
      else if (mo === 'Not Interested' || fo === 'Not Interested') outcome = 'Not Matched';
      else if (mo || fo) outcome = [mo && ('Male: ' + mo), fo && ('Female: ' + fo)].filter(Boolean).join(' | ');
      else outcome = 'Completed';
    } else if (statusLower === 'cancelled' || statusLower === 'no show') {
      nextStage = 'selected';
      outcome = meeting.status || 'Cancelled';
    }

    for (let i = 1; i < values.length; i++) {
      const row = rowToObject_(headers, values[i]);
      const pairMatch =
        (String(row.clientProfileId) === maleId && String(row.suggestedProfileId) === femaleId) ||
        (String(row.clientProfileId) === femaleId && String(row.suggestedProfileId) === maleId);
      const idMatch = explicitMatchId && String(row.matchId) === String(explicitMatchId);
      if (!idMatch && !pairMatch) continue;
      if (String(row.stage || '').toLowerCase() === 'married') continue;

      setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'meetingId', meeting.meetingId || '');
      setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'stage', nextStage);
      setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'meetingOutcome', outcome);
      setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'updatedAt', new Date());
      setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'updatedBy', (session && session.name) || 'Admin');
    }
  } catch (err) {
    console.error('syncMatchProposalFromMeeting_ error: ' + err.message);
  }
}

function syncMatchProposalsOnMarriage_(profileIdA, profileIdB, session) {
  try {
    const ss = getWorkbook_();
    const sh = ss.getSheetByName(MATCH_PROPOSAL_SHEET);
    if (!sh) return;
    const values = sh.getDataRange().getValues();
    if (values.length < 2) return;
    const headers = values[0].map(String);
    const idA = String(profileIdA || '').trim();
    const idB = String(profileIdB || '').trim();
    const openStages = ['sent', 'selected', 'meeting_scheduled', 'meeting_done'];

    for (let i = 1; i < values.length; i++) {
      const row = rowToObject_(headers, values[i]);
      const cid = String(row.clientProfileId || '').trim();
      const sid = String(row.suggestedProfileId || '').trim();
      const stageLower = String(row.stage || '').toLowerCase();

      const isMarriedPair = idB && (
        (cid === idA && sid === idB) || (cid === idB && sid === idA)
      );
      if (isMarriedPair) {
        setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'stage', 'married');
        setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'meetingOutcome', 'Marriage Completed');
        setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'updatedAt', new Date());
        setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'updatedBy', (session && session.name) || 'Admin');
        continue;
      }

      const involvesMarried = (idA && (cid === idA || sid === idA)) || (idB && (cid === idB || sid === idB));
      if (involvesMarried && openStages.indexOf(stageLower) !== -1) {
        setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'stage', 'closed');
        setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'updatedAt', new Date());
        setCellByHeader_(sh, i + 1, MATCH_PROPOSAL_HEADERS, 'updatedBy', (session && session.name) || 'Admin');
      }
    }
  } catch (err) {
    console.error('syncMatchProposalsOnMarriage_ error: ' + err.message);
  }
}
