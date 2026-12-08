// README https://github.com/soetani/gas-sync-google-calendar
// [REQUIRED] Email address of the calendar which can be managed by your Google account.
//            No modification needed to sync with your default calendar.
const HOST_ID = CalendarApp.getDefaultCalendar().getId();
// [REQUIRED] Array of email address(es) to sync with your calendar
const GUEST_IDS = ['my-second-account@example.com'];
if (GUEST_IDS.some(email => /@example\.com$/i.test(email))) {
  throw new Error('Please set GUEST_IDS to your actual email address. Emails with @example.com are not allowed.');
}
// [REQUIRED] Date range to sync calendar. When MIN is -1 and MAX is 30, they mean events from yesterday to 30 days from today will be synced.
const MIN_SYNC_DATE = getRelativeDate(-1);
const MAX_SYNC_DATE = getRelativeDate(30);
// [OPTIONAL] Slack Incoming Webhook to notify warnings to Slack channel. If empty, warnings to be notified to your email address
const SLACK_INCOMING_WEBHOOK = '';
// [REQUIRED] Set true on ONE of the two accounts only. When responses already differ and no sync history exists
//            (e.g. right after introducing this logic), the response of the PRIMARY account wins.
const IS_PRIMARY = false; // The primary account also invites guest(s) to its out of office events
// [DO NOT UPDATE]
const CALENDAR_IDS = [HOST_ID, GUEST_IDS].flat();

function init() {
  ScriptApp.getProjectTriggers().forEach(trigger => ScriptApp.deleteTrigger(trigger));
  fullSync();
  ScriptApp.newTrigger('sync').timeBased().everyMinutes(5).create();
  oneShotSyncInInit();
}

function oneShotSyncInInit() {
  const DAYS_LOOKBACK = 60;
  const MIN_DATE = getRelativeDate(-DAYS_LOOKBACK);
  const MAX_DATE = getRelativeDate(0);

  const listOpts = {
    timeMin: MIN_DATE.toISOString(),
    timeMax: MAX_DATE.toISOString(),
    singleEvents: true,
    maxResults: 5000
  };

  const parentIdSet = new Set();

  let pageToken, events;
  do {
    listOpts.pageToken = pageToken;
    events = Calendar.Events.list(HOST_ID, listOpts);

    if (events.items && events.items.length) {
      events.items.forEach(ev => {
        if (ev.recurringEventId) parentIdSet.add(ev.recurringEventId);
      });
    }
    pageToken = events.nextPageToken;
  } while (pageToken);

  Logger.log(`Number of target parent events: ${parentIdSet.size}`);

  // Fetch parent events and add invitations
  for (const parentId of parentIdSet) {
    try {
      const parent = Calendar.Events.get(HOST_ID, parentId);
      if (parent.eventType === 'default' && inviteAttendees(parent)) {
        Calendar.Events.update(
          parent,
          HOST_ID,
          parent.id,
          { sendUpdates: 'none' }
        );
        Logger.log(`Added invitation: ${parent.summary}`);
      }
    } catch (e) {
      Logger.log(`Failed to get and update event (id: ${parentId}): ${e.message}`)
    }
  }

  Logger.log('oneShotSyncRecentRecurringParents completed');
}

function fullSync() {
  PropertiesService.getUserProperties().deleteProperty('syncToken');
  sync();
}

function sync() {
  const properties = PropertiesService.getUserProperties();
  const syncToken = properties.getProperty('syncToken');
  let events;
  let pageToken;

  const options = { maxResults: 100 };
  if (syncToken) options.syncToken = syncToken;
  else options.timeMin = MIN_SYNC_DATE.toISOString();

  do {
    try {
      options.pageToken = pageToken;
      events = Calendar.Events.list(HOST_ID, options);
    } catch (e) {
      if (e.message.includes('Sync token is no longer valid, a full sync is required.')) {
        fullSync();
        return;
      } else {
        throw new Error(e.message);
      }
    }

    if (events.items && events.items.length > 0) events.items.forEach(event => syncEvent(event));
    pageToken = events.nextPageToken;
  } while (pageToken);

  properties.setProperty('syncToken', events.nextSyncToken);

  if (IS_PRIMARY) {
    try {
      syncOutOfOfficeOnly();
    } catch (e) {
      warn(`Out of office sync failed: ${e.message}`);
      Logger.log(`Out of office sync failed: ${e.message}`);
    }
  }
}

function getRelativeDate(daysOffset) {
  let date = new Date();
  date.setDate(date.getDate() + daysOffset);
  return date;
}

function syncEvent(event) {
  if (event.status === 'cancelled' || event.eventType !== 'default') return;
  const start = event.start.date ? new Date(event.start.date) : new Date(event.start.dateTime);
  if (start < MIN_SYNC_DATE || start > MAX_SYNC_DATE) return;
  const attendeesInvited = inviteAttendees(event);
  const responseStatusSynced = syncResponseStatus(event);
  if (attendeesInvited || responseStatusSynced) {
    Calendar.Events.update(event, HOST_ID, event.id, { sendUpdates: 'none' });
  }
}

// Add attendee(s) to the event when needed. Return true when the event is modified
function inviteAttendees(event) {
  if (!event.attendees) {
    event.attendees = GUEST_IDS.map(email => ({ email: email }));
    if (event.organizer.email === HOST_ID) event.attendees.push({ email: HOST_ID, responseStatus: 'accepted' });
    else event.attendees.push({ email: HOST_ID });

    Logger.log(`Inviting attendee(s): ${getSummaryForLog(event)}`);
    return true; // Event is modified
  }

  const attendeesEmailArray = event.attendees.map(attendees => attendees.email);
  const additionalAttendees = CALENDAR_IDS.filter(email => !attendeesEmailArray.includes(email)).map(email => ({ email: email }));
  if (additionalAttendees.length > 0) {
    event.attendees = event.attendees.concat(additionalAttendees);
    Logger.log(`Inviting attendee(s): ${getSummaryForLog(event)}`);
    return true; // Event is modified
  }

  Logger.log(`No invitation needed: ${getSummaryForLog(event)}`);
  return false; // Event is not modified
}

// Sync status of the event when needed. Return true when the event is modified.
// The last synced status is stored in the private extended property of this calendar's copy of the event,
// so that we can tell which side changed its response since the last sync (the side that changed wins).
// This script can only change the response status of HOST_ID, so deploy it on each account.
function syncResponseStatus(event) {
  const me = event.attendees.find(attendee => attendee.email === HOST_ID);
  if (!me) return false;
  const myStatus = me.responseStatus || 'needsAction';
  const otherStatuses = event.attendees
    .filter(attendee => GUEST_IDS.includes(attendee.email))
    .map(attendee => attendee.responseStatus || 'needsAction')
    .filter(status => status !== 'needsAction');
  const recordedStatus = getLastSyncedStatus(event);
  const lastSynced = recordedStatus || 'needsAction';

  if (otherStatuses.some(status => status !== otherStatuses[0])) {
    warn(`Calendar sync failed: ${getSummaryForLog(event)}`);
    Logger.log(`Syncing status failed: ${getSummaryForLog(event)}`);
    return false;
  }
  if (otherStatuses.length === 0) {
    Logger.log(`No response from other calendar(s): ${getSummaryForLog(event)}`);
    return false;
  }

  const otherStatus = otherStatuses[0];
  if (myStatus === otherStatus) {
    if (lastSynced === myStatus) {
      Logger.log(`Status already synced: ${getSummaryForLog(event)}`);
      return false;
    }
    setLastSyncedStatus(event, myStatus); // Both sides agree. Remember it.
    Logger.log(`Recording synced status: ${getSummaryForLog(event)}`);
    return true; // Event is modified
  }

  // First sync of an event whose responses already differ: we cannot tell which side changed,
  // so the side configured as PRIMARY wins.
  if (!recordedStatus && myStatus !== 'needsAction') {
    if (IS_PRIMARY) {
      setLastSyncedStatus(event, myStatus); // Keep my response; the other side will follow
      Logger.log(`Initial sync, keeping my status: ${getSummaryForLog(event)}`);
    } else {
      me.responseStatus = otherStatus; // Follow the primary side
      setLastSyncedStatus(event, otherStatus);
      Logger.log(`Initial sync, following primary status: ${getSummaryForLog(event)}`);
    }
    return true; // Event is modified
  }

  const myChanged = myStatus !== lastSynced;
  const otherChanged = otherStatus !== lastSynced;
  if (otherChanged && !myChanged) {
    // The other side changed: follow it
    me.responseStatus = otherStatus;
    setLastSyncedStatus(event, otherStatus);
    Logger.log(`Syncing status: ${getSummaryForLog(event)}`);
    return true; // Event is modified
  }
  if (myChanged && !otherChanged) {
    // I changed: the other calendar's script is responsible for following it
    Logger.log(`Waiting for the other calendar to follow: ${getSummaryForLog(event)}`);
    return false;
  }

  // Both sides changed to different responses
  warn(`Calendar sync failed: ${getSummaryForLog(event)}`);
  Logger.log(`Syncing status failed: ${getSummaryForLog(event)}`);
  return false; // Event is not modified
}

// Out of office events cannot have attendees, and calendars cannot be shared across the organizations in detail.
// So the primary account (IS_PRIMARY = true) creates, for each of its own out of office events, a regular event
// "[Out of office] ..." in its own calendar and invites the guest(s). The guest account then follows the response
// by the usual response status sync. Copies whose source no longer exists are removed (= cancelled for the guests).
// Can also be run manually from the editor. It does not use or update the syncToken.
function syncOutOfOfficeOnly() {
  if (!IS_PRIMARY) {
    Logger.log('IS_PRIMARY is false. Out of office events are invited from the primary account.');
    return;
  }
  const keptCopyIds = new Set();
  const options = {
    maxResults: 100,
    timeMin: MIN_SYNC_DATE.toISOString(),
    timeMax: MAX_SYNC_DATE.toISOString(),
    eventTypes: ['outOfOffice'],
  };
  do {
    const events = Calendar.Events.list(HOST_ID, options);
    (events.items || []).filter(event => event.status !== 'cancelled' && !event.recurringEventId).forEach(event => {
      if (copyOutOfOffice(event)) keptCopyIds.add(getOutOfOfficeCopyId(event));
    });
    options.pageToken = events.nextPageToken;
  } while (options.pageToken);
  removeStaleOutOfOfficeCopies(keptCopyIds);
}

// Event id of the copy. Deterministic (hex of the source id) so no mapping needs to be stored.
// Calendar event ids only accept a-v and 0-9, and hex digits satisfy it.
function getOutOfOfficeCopyId(event) {
  const hex = event.id.split('').map(c => c.charCodeAt(0).toString(16).padStart(4, '0')).join('');
  return `ooo${hex}`;
}

// Create or update the regular event that invites guests to an out of office. Return false when it failed.
function copyOutOfOffice(event) {
  const copyId = getOutOfOfficeCopyId(event);
  const desired = {
    summary: `[Out of office] ${event.summary || ''}`.trim(),
    description: event.description,
    start: event.start,
    end: event.end,
    recurrence: event.recurrence,
  };
  try {
    let existing = null;
    try {
      existing = Calendar.Events.get(HOST_ID, copyId);
    } catch (e) {
      existing = null; // Not found
    }

    if (!existing) {
      const body = Object.assign({ id: copyId, status: 'confirmed', transparency: 'opaque' }, desired, {
        attendees: GUEST_IDS.map(email => ({ email: email })).concat([{ email: HOST_ID, responseStatus: 'accepted' }]),
        extendedProperties: { private: { oooCopy: 'true' } },
      });
      Calendar.Events.insert(body, HOST_ID, { sendUpdates: 'all' });
      Logger.log(`Created out of office invitation: ${getSummaryForLog(event)}`);
    } else if (isOutOfOfficeCopyChanged(existing, desired)) {
      // Update only when needed, to avoid sending update notifications every time
      Object.assign(existing, desired, { status: 'confirmed' });
      Calendar.Events.update(existing, HOST_ID, copyId, { sendUpdates: 'all' });
      Logger.log(`Updated out of office invitation: ${getSummaryForLog(event)}`);
    }
    return true;
  } catch (e) {
    warn(`Out of office copy failed: ${getSummaryForLog(event)} (${e.message})`);
    Logger.log(`Out of office copy failed: ${getSummaryForLog(event)} (${e.message})`);
    return false;
  }
}

function isOutOfOfficeCopyChanged(existing, desired) {
  if (existing.status === 'cancelled') return true;
  return ['summary', 'description', 'start', 'end', 'recurrence']
    .some(key => JSON.stringify(existing[key] || null) !== JSON.stringify(desired[key] || null));
}

// Remove copies in the sync range whose source out of office no longer exists
function removeStaleOutOfOfficeCopies(keptCopyIds) {
  const options = {
    maxResults: 100,
    timeMin: MIN_SYNC_DATE.toISOString(),
    timeMax: MAX_SYNC_DATE.toISOString(),
    privateExtendedProperty: ['oooCopy=true'],
  };
  do {
    const copies = Calendar.Events.list(HOST_ID, options);
    (copies.items || []).filter(copy => !keptCopyIds.has(copy.id)).forEach(copy => {
      Calendar.Events.remove(HOST_ID, copy.id, { sendUpdates: 'all' });
      Logger.log(`Removed stale out of office invitation: ${getSummaryForLog(copy)}`);
    });
    options.pageToken = copies.nextPageToken;
  } while (options.pageToken);
}

function getLastSyncedStatus(event) {
  return event.extendedProperties && event.extendedProperties.private && event.extendedProperties.private.lastSyncedStatus;
}

function setLastSyncedStatus(event, status) {
  event.extendedProperties = event.extendedProperties || {};
  event.extendedProperties.private = event.extendedProperties.private || {};
  event.extendedProperties.private.lastSyncedStatus = status;
}

function getSummaryForLog(event) {
  let start = event.start.date ? new Date(event.start.date).toLocaleDateString() : new Date(event.start.dateTime).toLocaleString();
  return `${event.summary} (${start})`;
}

function warn(message) {
  if (SLACK_INCOMING_WEBHOOK) {
    // Send message to Slack if webhook is provided
    const data = { text: `Warning: ${message}` };
    const options = { method: 'post', contentType: 'application/json', payload: JSON.stringify(data) };
    UrlFetchApp.fetch(SLACK_INCOMING_WEBHOOK, options);
  } else {
    // Send email if webhook is not provided
    const email = CalendarApp.getDefaultCalendar().getId();
    GmailApp.sendEmail(email, 'Warning: Google Calendar Sync', `Warning: ${message}`);
  }
}
