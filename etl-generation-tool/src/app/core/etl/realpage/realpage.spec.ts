import { describe, expect, it } from 'vitest';
import { buildAffBuilding } from '../modules/building.etl';
import { buildResidents } from '../modules/resident.etl';
import { buildResident50059 } from '../modules/resident50059.etl';
import { buildRoommates } from '../modules/roommate.etl';
import { runModule } from '../etl-engine';
import { SourceBook } from '../source-book';
import { MriBostonPostEtlService } from '../sources/mri-boston-post-etl.service';
import { RealPageEtlService } from '../sources/realpage-etl.service';
import { etlServiceFor } from '../sources/etl-service.factory';
import { ModuleId } from '../../models/etl.models';
import { buildAffUnitsRealPage } from './aff-units.realpage';
import { buildChargesPrepayRealPage } from './charges-prepay.realpage';
import { buildLeaseChargesRealPage } from './lease-charges.realpage';
import { moduleFor, modulesFor } from './realpage-registry';
import { buildResidentsRealPage } from './resident.realpage';
import { buildRoommatesRealPage } from './roommate.realpage';
import { buildFinDepositsRealPage } from './security-deposit.realpage';
import { MODULES } from '../module-registry';

const withRole = (b: SourceBook, role: string) => Object.assign(b, { role });
const book = (name: string, role: string, sheets: Record<string, unknown[][]>) => withRole(SourceBook.fromAoas(name, sheets), role);
const iso = (v: unknown) => (v as Date).toISOString().slice(0, 10);
const col = (t: { headers: string[] }, h: string) => t.headers.indexOf(h);
const ALL_IDS = MODULES.map((m) => m.id) as ModuleId[];

describe('ETL Source factory (strategy)', () => {
  it('picks the service of the selected source and defaults to MRI BostonPost', () => {
    expect(etlServiceFor(undefined)).toBeInstanceOf(MriBostonPostEtlService);
    expect(etlServiceFor('mri-boston-post')).toBeInstanceOf(MriBostonPostEtlService);
    expect(etlServiceFor('realpage')).toBeInstanceOf(RealPageEtlService);
    expect(etlServiceFor('realpage')).toBe(etlServiceFor('realpage')); // created once
  });

  it('both sources can generate every module', () => {
    for (const id of ALL_IDS) {
      expect(etlServiceFor('mri-boston-post').isImplemented(id), `boston ${id}`).toBe(true);
      expect(etlServiceFor('realpage').isImplemented(id), `realpage ${id}`).toBe(true);
    }
  });

  it('MRI BostonPost keeps its own generators; RealPage uses its own for the modules whose macro differs', () => {
    const boston = etlServiceFor('mri-boston-post');
    const realpage = etlServiceFor('realpage');
    expect(boston.builderFor('resident')).toBe(buildResidents);
    expect(boston.builderFor('resident', { is50059: true })).toBe(buildResident50059);
    expect(boston.builderFor('roommate')).toBe(buildRoommates);
    expect(realpage.builderFor('resident')).toBe(buildResidentsRealPage);
    expect(realpage.builderFor('roommate')).toBe(buildRoommatesRealPage);
    expect(realpage.builderFor('lease-charges')).toBe(buildLeaseChargesRealPage);
    expect(realpage.builderFor('security-deposit')).toBe(buildFinDepositsRealPage);
    expect(realpage.builderFor('charges-prepayments')).toBe(buildChargesPrepayRealPage);
    expect(realpage.builderFor('building')).toBe(buildAffBuilding); // identical macro, same generator
    expect(realpage.builderFor('resident', { is50059: true })).toBe(buildResident50059);
  });

  it('the Boston module catalogue is the original one; RealPage only changes the modules it needs', () => {
    expect(modulesFor('mri-boston-post')).toEqual(MODULES);
    expect(modulesFor(undefined)).toEqual(MODULES);
    expect(moduleFor('realpage', 'building')).toBe(MODULES.find((m) => m.id === 'building'));
    expect(moduleFor('realpage', 'security-deposit')?.options?.some((o) => o.id === 'postMonth')).toBe(true);
    expect(moduleFor('mri-boston-post', 'security-deposit')?.options?.some((o) => o.id === 'postMonth')).toBe(false);
    expect(modulesFor('realpage').map((m) => m.id)).toEqual(MODULES.map((m) => m.id));
  });

  it('runModule runs only the selected source (RealPage needs its own security-deposit settings)', () => {
    const r = runModule('security-deposit', [], undefined, { source: 'realpage' });
    expect(r.issues.some((i) => i.message === 'Missing Post Month.')).toBe(true);
    const b = runModule('security-deposit', [], undefined, {});
    expect(b.issues.some((i) => i.message === 'Missing Post Month.')).toBe(false);
  });
});

// ------------------------------------------------------------------ Resident

const rentRoll = () =>
  book('b09 country club_rent roll.xls', 'rentroll', {
    Sheet1: [
      ['Bldg/Unit', 'Name', 'Unit/Lease Status', 'Move-In', 'Lease Start', 'Lease End', 'Move-Out'],
      ['101', 'Smith, John A', 'Occupied', '1/15/2024', '1/1/2026', '', ''],
      ['102', 'Lee, Ann', 'Occupied', '3/1/2023', '', '', ''],
      ['103', 'VACANT', 'Vacant', '', '', '', ''],
      ['104', 'Roe, Rich', 'Vacant', '', '', '', ''],
    ],
  });

const contact = () =>
  book('b09 country club_contact.xls', 'active', {
    Sheet1: [
      ['Unit #', 'First Name', 'Last Name', 'Relationship', 'Middle Name', 'E-mail', 'Cell Phone'],
      ['101', 'John', 'Smith', 'Head of Household', 'Quentin', 'j@x.com', '555-1111'],
      ['101', 'Jane', 'Smith', 'Spouse', 'Z', 'jane@x.com', '555-2222'],
    ],
  });

describe('RealPage Resident', () => {
  const ctx = { lookup: null, options: { source: 'realpage' as const, values: { today: '2026-10-29' } } };

  it('takes the Occupied Rent Roll rows, splits the name, builds the key and fills the lease dates', () => {
    const r = buildResidentsRealPage([rentRoll(), contact()], ctx);
    const t = r.tables[0];
    expect(t.rows).toHaveLength(2); // vacant rows are not residents
    const [john, ann] = t.rows;
    expect(john[col(t, 'Property_Code')]).toBe('b09');
    expect(john[col(t, 'Unit_Code')]).toBe('101');
    expect(john[col(t, 'First_Name')]).toBe('John');
    expect(john[col(t, 'Last_Name')]).toBe('Smith');
    expect(john[col(t, 'Ext_Ref_Tenant_Id')]).toBe('101SmithJohn');
    expect(john[col(t, 'Status')]).toBe(0);
    expect(iso(john[col(t, 'Lease_Sign_Date')])).toBe('2024-01-15'); // blank sign date = move-in date
    expect(iso(john[col(t, 'Lease_To_Date')])).toBe('2025-01-14'); // blank lease end = move-in + 365 days (Lease Start on roll is kept for From only)
    expect(ann[col(t, 'Ext_Ref_Tenant_Id')]).toBe('102LeeAnn');
  });

  it('takes Middle_Name, e-mail and phone from the head of household of the Contact Level Contact report', () => {
    const t = buildResidentsRealPage([rentRoll(), contact()], ctx).tables[0];
    const john = t.rows[0];
    expect(john[col(t, 'Middle_Name')]).toBe('Q');
    expect(john[col(t, 'Email')]).toBe('j@x.com');
    expect(t.rows[1][col(t, 'Middle_Name')] ?? '').toBe(''); // Ann has no row in the report
  });

  it('fills a blank Lease_From_Date from the Move-In date only above the last Lease_From_Date row (FixLeaseDates)', () => {
    const t = buildResidentsRealPage([rentRoll()], ctx).tables[0];
    // Ann (row 2) is below the last row that has a Lease_From_Date (John, row 1): the macro leaves her blank
    expect(t.rows[1][col(t, 'Lease_From_Date')] ?? '').toBe('');
  });

  it('without a status filter column every row is taken', () => {
    const r = buildResidentsRealPage([rentRoll()], { lookup: null, options: { source: 'realpage' as const, values: { today: '2026-10-29', statusFilterColumn: '' } } });
    expect(r.tables[0].rows.length).toBeGreaterThan(2);
  });

  it('drops the building number from the unit ("1-00 FUL1A" -> "FUL1A") and keeps plain units as they are', () => {
    const rr = book('b09 rent roll.xls', 'rentroll', {
      Sheet1: [
        ['Bldg/Unit', 'Name', 'Unit/Lease Status', 'Move-In', 'Lease Start', 'Lease End', 'Move-Out'],
        ['1-00 FUL1A', 'Smith, John A', 'Occupied', '1/15/2024', '1/1/2026', '', ''],
        ['B-2 204', 'Lee, Ann', 'Occupied', '3/1/2023', '', '', ''],
        ['101', 'Roe, Rich', 'Occupied', '3/1/2023', '', '', ''],
      ],
    });
    const t = buildResidentsRealPage([rr], ctx).tables[0];
    expect(t.rows.map((r) => String(r[col(t, 'Unit_Code')]))).toEqual(['FUL1A', '204', '101']);
    expect(t.rows[0][col(t, 'Ext_Ref_Tenant_Id')]).toBe('FUL1ASmithJohn'); // the tenant key has no building number either
  });

  it('never writes the header line of the Rent Roll as a resident, even when a title line also contains a mapped word', () => {
    const rr = book('b09 rent roll.xls', 'rentroll', {
      Sheet1: [
        ['Fullerton Court', '', ''],
        ['Rent Roll Unit Name Report', '', ''],
        ['Unit', 'Name', 'Move in'],
        ['1-00 FUL1A', 'Smith, John', '1/15/2024'],
        ['1-00 FUL1B', 'Lee, Ann', '3/1/2023'],
      ],
    });
    const mappings = {
      'resident-columns': [
        { source: 'Unit', target: 'Unit_Code' },
        { source: 'Name', target: 'First_Name' },
        { source: 'Name', target: 'Last_Name' },
        { source: 'Move in', target: 'Move_In_Date' },
      ],
    };
    const t = buildResidentsRealPage([rr], { lookup: null, options: { source: 'realpage' as const, values: { today: '2026-10-29' }, mappings } }).tables[0];
    expect(t.rows).toHaveLength(2);
    expect(t.rows.map((r) => String(r[col(t, 'Unit_Code')]))).toEqual(['FUL1A', 'FUL1B']);
  });

  it('reports a Rent Roll that has none of the mapped columns', () => {
    const r = buildResidentsRealPage([book('b09 odd.xls', 'rentroll', { Sheet1: [['x', 'y'], [1, 2]] })], ctx);
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues.length).toBeGreaterThan(0);
  });
});

// ------------------------------------------------------------------ Roommate

describe('RealPage Roommate', () => {
  it('writes the household members of the Contact Level Contact report', () => {
    const rep = book('b09 country club_contact.xls', 'active', {
      Sheet1: [
        ['Unit #', 'First Name', 'Last Name', 'Relationship', 'Middle Name', 'E-mail', 'Cell Phone'],
        ['101', 'John', 'Smith', 'Head of Household', '', 'j@x.com', ''],
        ['101', 'Jane', 'Smith', 'Spouse', '', 'jane@x.com', '555-2222'],
      ],
    });
    const r = buildRoommatesRealPage([rep], { lookup: null, options: { source: 'realpage' as const, values: { today: '2026-10-29' } } });
    const t = r.tables[0];
    expect(r.issues).toHaveLength(0);
    expect(t.rows).toHaveLength(1);
    expect(t.rows[0][col(t, 'Roommate_FirstName')]).toBe('Jane');
    expect(t.rows[0][col(t, 'Unit_Code')]).toBe('101');
    expect(t.rows[0][col(t, 'Property_Code')]).toBe('b09');
  });

  describe('First and Last Name mapped to the same column ("Last, First")', () => {
    const report = () =>
      book('b09 country club_allactiveresidents.xls', 'active', {
        Sheet1: [
          ['Apt#', 'Household Member Name', 'Relation'],
          ['1', 'Hernandez Ramirez, Librada', 'Head of household'],
          ['1', 'Garcia, Stephanie', 'Dependent'],
          ['1', 'Maria Del Carmen Lopez', 'Adult'],
        ],
      });
    const mappings = {
      'roommate-columns': [
        ['Household Member Name', 'Roommate_FirstName'],
        ['Household Member Name', 'Roommate_LastName'],
        ['Relation', 'Relationship'],
      ].map(([source, target]) => ({ source, target, flags: {} })),
    };

    it('the text before the comma is the last name and the text after it the first name', () => {
      const r = buildRoommatesRealPage([report()], { lookup: null, options: { source: 'realpage' as const, values: { today: '2026-10-29' }, mappings } });
      const t = r.tables[0];
      expect(t.rows).toHaveLength(2);
      expect(t.rows[0][col(t, 'Roommate_LastName')]).toBe('Garcia');
      expect(t.rows[0][col(t, 'Roommate_FirstName')]).toBe('Stephanie');
      // without a comma: the last word is the last name, the rest the first name
      expect(t.rows[1][col(t, 'Roommate_LastName')]).toBe('Lopez');
      expect(t.rows[1][col(t, 'Roommate_FirstName')]).toBe('Maria Del Carmen');
      // the head of household is split the same way for the Ext_Ref_Tenant_Id (Unit + last + first)
      expect(t.rows[0][col(t, 'Ext_Ref_Tenant_Id')]).toBe('1HernandezRamirezLibrada');
    });
  });

  describe('report with other column names (Source to Voyager Mapping > Roommate columns)', () => {
    const activity = () =>
      book('p0107 Resident Activity.xlsx', 'active', {
        Sheet1: [
          ['Resident Activity', '', '', '', ''],
          ['Unit', 'Resident First', 'Resident Last', 'Household Role', 'Status'],
          ['101', 'John', 'Smith', 'Head of Household', 'Current resident'],
          ['101', 'Jane', 'Smith', 'Spouse', 'Current resident'],
          ['102', 'Old', 'Tenant', 'Spouse', 'Past resident'],
        ],
      });
    const rows = (pairs: [string, string][]) => ({
      'roommate-columns': pairs.map(([source, target]) => ({ source, target, flags: {} })),
    });
    const run = (mappings?: Record<string, { source: string; target: string; flags: Record<string, string> }[]>) =>
      buildRoommatesRealPage([activity()], { lookup: null, options: { source: 'realpage' as const, values: { today: '2026-10-29' }, mappings } });

    it('without a mapping it still reports the missing header row (the standard behaviour)', () => {
      const r = run();
      expect(r.tables[0].rows).toHaveLength(0);
      expect(r.issues[0].message).toContain("Cannot find header row in source (looked for 'Household Member Name' or 'Relationship')");
    });

    it('uses the mapped columns to find the header row and the roommate columns', () => {
      const r = run(
        rows([
          ['Unit', 'Unit_Code'],
          ['Resident First', 'Roommate_FirstName'],
          ['Resident Last', 'Roommate_LastName'],
          ['Household Role', 'Relationship'],
          ['Status', 'Occupancy Status'],
        ]),
      );
      const t = r.tables[0];
      expect(r.issues).toHaveLength(0);
      expect(t.rows).toHaveLength(1); // the head of household and the past resident are not roommates
      expect(t.rows[0][col(t, 'Roommate_FirstName')]).toBe('Jane');
      expect(String(t.rows[0][col(t, 'Unit_Code')])).toBe('101');
      expect(t.rows[0][col(t, 'Occupant_Type')]).toBe(1);
    });
  });
});

// ------------------------------------------------------------------ Lease Charges

describe('RealPage Lease Charges', () => {
  const rr = () =>
    book('b09 country club_rent roll.xls', 'rentroll', {
      Sheet1: [
        ['Bldg/Unit', 'Name', 'Rent', 'VOUCHERHOUSING'],
        ['101', 'Smith, John A', 1200, 300],
        ['102', 'Lee, Ann', 950, 0],
      ],
    });
  const ctx = (values: Record<string, string> = {}) => ({ lookup: null, options: { source: 'realpage' as const, values: { goLiveDate: '2026-11-17', ...values } } });

  it('writes a row for each non-zero charge column with the RealPage rent roll headers', () => {
    const r = buildLeaseChargesRealPage([rr()], ctx());
    const t = r.tables[0];
    expect(r.issues).toHaveLength(0);
    expect(t.rows).toHaveLength(3); // Smith rent + subsidy, Lee rent
    const smithRent = t.rows[0];
    expect(smithRent[col(t, 'Charge_Code')]).toBe('rent');
    expect(smithRent[col(t, 'Amount')]).toBe(1200);
    expect(smithRent[col(t, 'Property_Code')]).toBe('b09');
    expect(iso(smithRent[col(t, 'From_Date')])).toBe('2026-11-01');
    expect(t.rows[1][col(t, 'Charge_Code')]).toBe('sub');
  });

  it('stops when a Rent Roll header setting is not found', () => {
    const r = buildLeaseChargesRealPage([rr()], ctx({ tenantHeader: 'Resident' }));
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues.length).toBeGreaterThan(0);
  });

  it('reads Affordable GPR Rent Roll headers below the title block (Actual Rent / Subsidy Charge)', () => {
    const sheet: unknown[][] = [];
    for (let i = 0; i < 16; i++) sheet.push(['']);
    sheet.push(['Unit', 'Name', 'Lease Rent', 'Actual Rent Charge', 'Actual Subsidy Charge']);
    sheet.push(['1-00 FUL1A', 'BELL, JAHARI', 2375, 517, 1858]);
    const affordable = book('Fullerton Court - Rent Roll_20000017.xls', 'rentroll', { Sheet1: sheet });
    const r = buildLeaseChargesRealPage([affordable], ctx({ unitHeader: 'Unit', tenantHeader: 'Name' }));
    const t = r.tables[0];
    expect(r.issues).toHaveLength(0);
    expect(t.rows).toHaveLength(2);
    expect(String(t.rows[0][col(t, 'Property_Code')])).toBe('20000017');
    expect(t.rows.map((row) => row[col(t, 'Charge_Code')])).toEqual(['rent', 'sub']);
    expect(t.rows[0][col(t, 'Amount')]).toBe(517);
    expect(t.rows[1][col(t, 'Amount')]).toBe(1858);
    expect(t.rows[1][col(t, 'Is_Hold')]).toBe(-1);
  });
// ------------------------------------------------------------------ Security Deposit

describe('RealPage Security Deposit', () => {
  const report = () =>
    book('b09 country club_depositsonhand.xls', 'deposit', {
      Sheet1: [
        ['Unit Number', 'Resident HouseHold Name', 'Deposit End Balance', 'Move In'],
        ['101', 'Smith, John A', 500, '1/15/2024'],
        ['102', 'Lee, Ann', 0, '3/1/2023'],
      ],
    });
  const ctx = (values: Record<string, string> = {}) => ({ lookup: null, options: { source: 'realpage' as const, values: { postMonth: '10/2026', ...values } } });

  it('writes one deposit row per resident with an amount above 0', () => {
    const r = buildFinDepositsRealPage([report()], ctx());
    const t = r.tables[0];
    expect(r.issues).toHaveLength(0);
    expect(t.rows).toHaveLength(1);
    const row = t.rows[0];
    expect(row[col(t, 'Tenant_Code')]).toBe('101SmithJohn'); // a one-letter second name is dropped
    expect(row[col(t, 'Charge_Code')]).toBe('sdunit');
    expect(row[col(t, 'Amount')]).toBe(500);
    expect(row[col(t, 'Property_Code')]).toBe('b09');
    expect(iso(row[col(t, 'Post_Month')])).toBe('2026-10-01');
    expect(row[col(t, 'IsReverse_JE')]).toBe(1);
    expect(row[col(t, 'Notes')]).toBe('Beginning Balance Deposit');
  });

  it('needs the Post Month', () => {
    const r = buildFinDepositsRealPage([report()], ctx({ postMonth: '' }));
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues.some((i) => i.message.includes('Post Month'))).toBe(true);
  });
});

// ------------------------------------------------------------------ Charges & Prepayments

describe('RealPage Charges & Prepayments', () => {
  const aging = () =>
    book('b09 country club_aged receivable.xls', 'aging', {
      Sheet1: [
        ['Bldg/Unit', 'Name', 'Code Description', 'Total Delinquent', 'Total Prepaid'],
        ['101', 'Smith, John A', 'RENT', 250, 0],
        ['102', 'Lee, Ann', 'RENT', 0, 75],
      ],
    });
  const coa = [{ source: 'RENT', voyager: 'rent', description: 'Rent', subsidy: '', suspense: '' }];
  const ctx = { lookup: null, options: { source: 'realpage' as const, values: { goLiveDate: '2026-11-17' }, coa } };

  it('splits the AR Aging into charges and prepayments', () => {
    const r = buildChargesPrepayRealPage([aging()], ctx);
  it('reads OneSite Delinquent and Prepaid (resident row + charge detail lines)', () => {
    const row = (cells: Record<number, string | number>) => {
      const out = Array(32).fill('');
      for (const [c, v] of Object.entries(cells)) out[Number(c) - 1] = v;
      return out;
    };
    const sheet: unknown[][] = [];
    for (let i = 0; i < 17; i++) sheet.push(['']);
    sheet.push(row({ 5: 'Name' }));
    sheet.push(row({ 1: 'Bldg/Unit', 18: 'Code Description', 24: 'Total Prepaid', 30: 'Total Delinquent' }));
    sheet.push(row({ 1: '1 - 00 FUL1A', 5: 'BELL, JAHARI', 9: 'Current resident' }));
    sheet.push(row({ 18: 'RENT', 29: 100 }));
    sheet.push(row({ 1: '1 - 00 FUL1B', 5: 'KINDER, EMILY', 9: 'Current resident' }));
    sheet.push(row({ 18: 'PMTOPIRD', 23: -19 }));
    const agingBook = book('Fullerton Delinquent+and+Prepaid 9-18.xls', 'aging', { Sheet1: sheet });
    const coa = [{ source: 'RENT', voyager: 'rent', description: 'Rent', subsidy: '', suspense: '' }];
    const r = buildChargesPrepayRealPage([agingBook], {
      lookup: null,
      options: { source: 'realpage', values: { goLiveDate: '2026-12-11', propertyCode: '20000017' }, coa },
    });
    expect(r.issues.filter((i) => i.column === 'PROPERTY')).toHaveLength(0);
    expect(r.tables[0].rows.length).toBe(1);
    expect(r.tables[1].rows.length).toBe(1);
  });

    expect(r.tables).toHaveLength(2);
    expect(r.tables[0].rows.length).toBeGreaterThan(0); // FinCharges
    expect(r.tables[1].rows.length).toBeGreaterThan(0); // FinPrePayments
  });
});

    ['p1', '01', '101', '1 Main St, Lincoln, CA 95648', '2 Br', '1', 851, 'T2', 'Two bed', 2048],
  ];
  const compliance = (rentHeader: string) =>
    book('p1 compliance.xlsx', 'compliance', {
      'Property Control': [[], [], ['Voyager Property Code (mandatory)', 'p1']],
      'Building Info': [[], ['Voyager Property ID', 'Voyager Building ID', 'Building Address', 'Building City', 'Building State', 'Building ZIP'], ['p1', '01', '1 Main St', 'Lincoln', 'CA', 95648]],
      'AMI & Unit Type Mapping': ami(rentHeader),
    });

  it('Boston stops with the macro error, RealPage reads Basic Unit Rent as the Market Unit Rent', () => {
    const boston = etlServiceFor('mri-boston-post').builderFor('unit-type')!([compliance('Basic Unit Rent')], { lookup: null });
    expect(boston.tables[0].rows).toHaveLength(0);
    expect(boston.issues.some((i) => i.message.includes('required columns not found'))).toBe(true);

    const rp = etlServiceFor('realpage').builderFor('unit-type')!([compliance('Basic Unit Rent')], { lookup: null });
    expect(rp.issues).toHaveLength(0);
    expect(rp.tables[0].rows).toHaveLength(1);
    expect(rp.log.some((l) => l.includes('Basic Unit Rent'))).toBe(true);
  });

  it('Unit Type: Bedroom Size with text keeps only the number ("2 Br" -> 2)', () => {
    const wb = book('p1 compliance.xlsx', 'compliance', {
      'Property Control': [[], [], ['Voyager Property Code (mandatory)', 'p1']],
      'Building Info': [[], ['Voyager Property ID', 'Voyager Building ID', 'Building Address', 'Building City', 'Building State', 'Building ZIP'], ['p1', '01', '1 Main St', 'Lincoln', 'CA', 95648]],
      'AMI & Unit Type Mapping': [
        ['Property Code\n', 'Voyager Building ID\n', 'Unit Code', 'Unit Address with City, State, and ZIP', 'Bedroom Size', 'Bathroom Size', 'Unit Square Footage', 'Voyager Unit Type\n(8 character max)', 'Voyager Unit Type Description', 'Market Unit Rent'],
        ['p1', '01', '101', 'a', '2 Br', '1', 851, 'T2', 'Two bed', 1000],
        ['p1', '01', '102', 'a', '3 Bedroom', '1', 900, 'T3', 'Three bed', 1000],
        ['p1', '01', '103', 'a', 1, '1', 700, 'T1', 'One bed', 1000],
        ['p1', '01', '104', 'a', 'Studio', '1', 500, 'T0', 'Studio', 1000],
      ],
    });
    for (const id of ['mri-boston-post', 'realpage'] as const) {
      const r = etlServiceFor(id).builderFor('unit-type')!([wb], { lookup: null });
      const t = r.tables[0];
      const beds = Object.fromEntries(t.rows.map((row) => [row[col(t, 'UnitType_Code')], row[col(t, 'Beds')]]));
      expect(beds['T2']).toBe(2);
      expect(beds['T3']).toBe(3);
      expect(beds['T1']).toBe(1);
      expect(beds['T0'] ?? null).toBeNull(); // no number in the text
    }
  });

  it('CommUnits gets its Rent from the chosen column; a workbook that has Market Unit Rent is not touched', () => {
    const ctx = { lookup: null, options: { source: 'realpage' as const, values: { rentHeader: 'Basic Unit Rent' } } };
    const r = etlServiceFor('realpage').builderFor('unit')!([compliance('Basic Unit Rent')], ctx);
    expect(r.issues).toHaveLength(0);
    const t = r.tables[0];
    expect(t.rows[0][col(t, 'Rent')]).toBe(2048);

    const plain = etlServiceFor('realpage').builderFor('unit-type')!([compliance('Market Unit Rent')], { lookup: null });
    expect(plain.log.some((l) => l.includes('Basic Unit Rent'))).toBe(false);
    expect(plain.tables[0].rows).toHaveLength(1);
  });
});

// ------------------------------------------------------------------ AffUnits

describe('RealPage AffUnits', () => {
  const compliance = () =>
    book('b09 compliance.xlsx', 'compliance', {
      'AMI & Unit Type Mapping': [
        ['Property Code', 'Bldg', 'Unit Code', 'Bedroom Size', 'Utility Allowance (UA)', 'Market Unit Rent', 'Accessibility (mobility, vision, hearing)'],
        ['b09', 'A', '101', 2, '$1,234.56', 1400, 'Mobility, Hearing'],
        ['b09', 'A', '102', 1, '50', 1100, ''],
      ],
    });
  const baselineText = 'x'.repeat(202) + 'CONTRACT123' + 'y'.repeat(10);
  const ssn = () =>
    book('b09 ssn.xlsx', 'ssn', {
      Pivot: [[], [], ['Type of Resident', 'First Name', 'Last Name', 'Aff Unit'], ['Head of household', 'John', 'Smith', 'A-1']],
      Baseline: [[baselineText]],
    });
  const rr = (tenantHeader = 'Name') =>
    book('b09 rent roll.xls', 'rentroll', { Sheet1: [['Bldg/Unit', tenantHeader], ['101', 'Smith, John A'], ['102', 'Lee, Ann']] });

  it('builds the units and flags from the Compliance Workbook', () => {
    const r = buildAffUnitsRealPage([compliance()], [], [], { lookup: null });
    const t = r.tables[0];
    expect(t.rows).toHaveLength(2);
    expect(t.rows[0][col(t, 'Unit_Code')]).toBe('101');
    expect(t.rows[0][col(t, 'Utility_Allowance')]).toBe('1234');
    expect(t.rows[0][col(t, 'Is_Mobility_Impaired')]).toBe('Y');
    expect(t.rows[0][col(t, 'Is_Hearing_Impaired')]).toBe('Y');
    expect(t.rows[1][col(t, 'Alternate_Id')] ?? '').toBe('');
  });

  it('fills Alternate_Id, Contract_Number and Contract_Rent with a Rent Roll and an SSN Extract', () => {
    const r = buildAffUnitsRealPage([compliance()], [rr()], [ssn()], { lookup: null });
    const t = r.tables[0];
    expect(t.rows[0][col(t, 'Alternate_Id')]).toBe('A-1');
    expect(t.rows[0][col(t, 'Contract_Number')]).toBe('CONTRACT123');
    expect(t.rows[0][col(t, 'Contract_Rent')]).toBe(1400);
    expect(t.rows[1][col(t, 'Alternate_Id')] ?? '').toBe('');
  });

  it('uses the Rent Roll header names of the settings and stops when one is missing', () => {
    const ok = buildAffUnitsRealPage([compliance()], [rr('Tenant')], [ssn()], { lookup: null, options: { values: { tenantHeader: 'Tenant' } } });
    expect(ok.tables[0].rows[0][col(ok.tables[0], 'Alternate_Id')]).toBe('A-1');
    const bad = buildAffUnitsRealPage([compliance()], [rr()], [ssn()], { lookup: null, options: { values: { tenantHeader: 'Resident' } } });
    expect(bad.tables[0].rows).toHaveLength(0);
    expect(bad.issues.some((i) => i.message.includes("Tenant header 'Resident' not found"))).toBe(true);
  });
});
