// Explicit self-authored data, matching frozen design EXAMPLES.json. Not a real
// mailbox export or a backend default; the Host must pass a complete seed.
export function createSyntheticSettingsSeed() {
  return {
    contractVersion: '0.1.0',
    binding: { principal_id: 'synthetic-principal', tenant_id: 'synthetic-tenant', mailbox_id: 'synthetic-mailbox' },
    mailboxSettings: {
      archiveFolder: 'synthetic-archive-folder',
      automaticRepliesSetting: {
        externalAudience: 'none', externalReplyMessage: '', internalReplyMessage: '',
        scheduledEndDateTime: { dateTime: '2026-11-02T18:00:00', timeZone: 'UTC' },
        scheduledStartDateTime: { dateTime: '2026-11-02T09:00:00', timeZone: 'UTC' }, status: 'disabled',
      },
      dateFormat: 'yyyy-MM-dd', delegateMeetingMessageDeliveryOptions: 'sendToDelegateAndInformationToPrincipal',
      language: { locale: 'en-US', displayName: 'English (United States)' }, timeFormat: 'HH:mm', timeZone: 'UTC',
      userPurpose: 'user',
      workingHours: { daysOfWeek: ['monday', 'tuesday', 'wednesday', 'thursday', 'friday'],
        startTime: '09:00:00.0000000', endTime: '17:00:00.0000000', timeZone: { name: 'UTC' } },
    },
  };
}
