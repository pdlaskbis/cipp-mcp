// Tests for the mail-diagnostics additions (Shilston T20261212.0010, 2026-12-13):
//   - messageTraceDetail: the payload that returned the defer reasons live
//   - listMailboxUsage: CSV report parsing, GB/percent maths, filters
//   - summarizeSignIns / listSignIns({ summarize }): counts instead of rows
import { CippService, parseCsv, summarizeSignIns } from '../src/services/cipp.service.js';
import { Logger } from '../src/utils/logger.js';

const logger = new Logger('error');

function jsonResponse(payload: unknown): Response {
  const text = JSON.stringify(payload);
  return {
    ok: true,
    status: 200,
    text: async () => text,
    json: async () => JSON.parse(text),
  } as unknown as Response;
}

describe('mail diagnostics', () => {
  let svc: CippService;

  beforeEach(() => {
    svc = new CippService(
      { cipp: { baseUrl: 'https://cipp.example', apiKey: 'test-key' } },
      logger
    );
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  function mockFetch(payload: unknown) {
    const fetchMock = jest.fn<Promise<Response>, [string, RequestInit]>(() =>
      Promise.resolve(jsonResponse(payload))
    );
    global.fetch = fetchMock as unknown as typeof fetch;
    return fetchMock;
  }

  describe('messageTraceDetail', () => {
    it('POSTs ID, recipient and traceDetail:true to ListMessageTrace', async () => {
      const events = [
        { Date: '2026-12-12 14:31:17Z', Event: 'Defer', Action: '', Detail: '432 4.3.2 STOREDRV.Deliver' },
      ];
      const fetchMock = mockFetch(events);
      const out = await svc.messageTraceDetail(
        'contoso.com',
        '7025ac8b-837d-4c2e-4bf1-08df585c7b1c',
        'alice@contoso.com'
      );
      const [url, init] = fetchMock.mock.calls[0];
      expect(url).toContain('/api/ListMessageTrace');
      expect(init.method).toBe('POST');
      expect(JSON.parse(String(init.body))).toEqual({
        tenantFilter: 'contoso.com',
        ID: '7025ac8b-837d-4c2e-4bf1-08df585c7b1c',
        recipient: 'alice@contoso.com',
        traceDetail: true,
      });
      expect(out).toEqual(events);
    });
  });

  describe('listMailboxUsage', () => {
    const csv =
      'Report Refresh Date,User Principal Name,Display Name,Is Deleted,Deleted Date,Created Date,Last Activity Date,Item Count,Storage Used (Byte),Issue Warning Quota (Byte),Prohibit Send Quota (Byte),Prohibit Send/Receive Quota (Byte),Deleted Item Count,Deleted Item Size (Byte),Deleted Item Quota (Byte),Has Archive,Recipient Type,Report Period\r\n' +
      '2026-12-11,alice@contoso.com,Alice,False,,2020-04-07,2026-12-11,58515,6621856292,52613349376,53150220288,53687091200,63,8735566,32212254720,False,User,7\r\n' +
      '2026-12-11,bob@contoso.com,"Bob, Jr.",False,,2020-04-07,2026-12-11,494410,103211468403,105226698752,106300440576,107374182400,2544,434765749,32212254720,False,User,7\r\n';

    it('calls ListGraphRequest with the usage report endpoint', async () => {
      const fetchMock = mockFetch({ Results: [{ value: csv }] });
      await svc.listMailboxUsage('contoso.com');
      const [url, init] = fetchMock.mock.calls[0];
      expect(init.method ?? 'GET').toBe('GET');
      expect(decodeURIComponent(url)).toContain('/api/ListGraphRequest');
      expect(decodeURIComponent(url)).toContain("Endpoint=reports/getMailboxUsageDetail(period='D7')");
    });

    it('parses CSV into GB figures and percent of the receive quota, fullest first', async () => {
      mockFetch({ Results: [{ value: csv }] });
      const out = await svc.listMailboxUsage('contoso.com');
      expect(out.map((m) => m.userPrincipalName)).toEqual(['bob@contoso.com', 'alice@contoso.com']);
      expect(out[0].displayName).toBe('Bob, Jr.');
      expect(out[0].percentOfReceiveQuota).toBe(96.1);
      expect(out[1].storageUsedGB).toBe(6.17);
      expect(out[1].prohibitSendReceiveQuotaGB).toBe(50);
      expect(out[1].itemCount).toBe(58515);
      expect(out[1].hasArchive).toBe(false);
    });

    it('filters by upn (case-insensitive) and by nearLimitPercent', async () => {
      mockFetch({ Results: [{ value: csv }] });
      expect((await svc.listMailboxUsage('contoso.com', { upn: 'ALICE@contoso.com' })).length).toBe(1);
      mockFetch({ Results: [{ value: csv }] });
      const near = await svc.listMailboxUsage('contoso.com', { nearLimitPercent: 90 });
      expect(near.map((m) => m.userPrincipalName)).toEqual(['bob@contoso.com']);
    });

    it('keeps every tenant report for allTenants and tags each row with its tenant', async () => {
      const other = csv.replace(/contoso\.com/g, 'fabrikam.com');
      mockFetch({ Results: [{ value: csv, Tenant: 'contoso.com' }, { value: other, Tenant: 'fabrikam.com' }] });
      const out = await svc.listMailboxUsage('allTenants', { upn: 'alice@fabrikam.com' });
      expect(out.length).toBe(1);
      expect(out[0].tenant).toBe('fabrikam.com');
      mockFetch({ Results: [{ value: csv, Tenant: 'contoso.com' }, { value: other, Tenant: 'fabrikam.com' }] });
      expect((await svc.listMailboxUsage('allTenants')).length).toBe(4);
    });

    it('throws on an unexpected shape instead of returning an empty list', async () => {
      mockFetch({ Results: [] });
      await expect(svc.listMailboxUsage('contoso.com')).rejects.toThrow(/unexpected shape/);
    });
  });

  describe('sign-in summary', () => {
    const rows = [
      { createdDateTime: '2026-12-12T17:20:00Z', appDisplayName: 'OfficeHome', resourceDisplayName: 'OfficeHome', ipAddress: '198.51.100.1', userPrincipalName: 'a@contoso.com', status: { errorCode: 0 }, deviceDetail: { displayName: '' } },
      { createdDateTime: '2026-12-12T17:25:00Z', appDisplayName: 'OfficeHome', resourceDisplayName: 'Microsoft Graph', ipAddress: '198.51.100.1', userPrincipalName: 'a@contoso.com', status: { errorCode: 50126 }, deviceDetail: { displayName: 'PC1' } },
      { createdDateTime: '2026-12-11T05:00:00Z', appDisplayName: 'Outlook Mobile', resourceDisplayName: 'Exchange', ipAddress: '203.0.113.9', userPrincipalName: 'a@contoso.com', status: { errorCode: 0 } },
    ];

    it('counts totals, failures and top values', () => {
      const s = summarizeSignIns(rows);
      expect(s.total).toBe(3);
      expect(s.failures).toBe(1);
      expect(s.firstSeen).toBe('2026-12-11T05:00:00Z');
      expect(s.lastSeen).toBe('2026-12-12T17:25:00Z');
      expect((s.byApp as { value: string; count: number }[])[0]).toEqual({ value: 'OfficeHome', count: 2 });
      expect((s.byHourUtc as { value: string; count: number }[])[0]).toEqual({ value: '2026-12-12T17', count: 2 });
      expect((s.byDevice as { value: string }[]).map((d) => d.value)).toContain('(none)');
    });

    it('orders first/last seen by time even when fractional-second precision differs', () => {
      const s = summarizeSignIns([
        { createdDateTime: '2026-12-12T17:20:00.500Z' },
        { createdDateTime: '2026-12-12T17:20:00Z' },
      ]);
      expect(s.firstSeen).toBe('2026-12-12T17:20:00Z');
      expect(s.lastSeen).toBe('2026-12-12T17:20:00.500Z');
    });

    it('accepts a { Results } envelope', () => {
      expect(summarizeSignIns({ Results: rows }).total).toBe(3);
    });

    it('listSignIns returns the summary when summarize is true and never sends it to CIPP', async () => {
      const fetchMock = mockFetch(rows);
      const out = (await svc.listSignIns('contoso.com', { days: 2, summarize: true })) as Record<string, unknown>;
      expect(out.total).toBe(3);
      expect(decodeURIComponent(fetchMock.mock.calls[0][0])).not.toContain('summarize');
    });
  });

  it('parseCsv handles quotes, doubled quotes and a BOM', () => {
    expect(parseCsv('﻿a,b\r\n"x, y","he said ""hi"""\r\n')).toEqual([
      ['a', 'b'],
      ['x, y', 'he said "hi"'],
    ]);
  });
});
