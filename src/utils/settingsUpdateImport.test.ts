import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { INITIAL_SEED_STATE } from '../data/seedData';
import type { AppState } from '../types/payroll';
import {
  SYSTEM_UPDATE_PACKAGE_TYPE,
  applySystemUpdateFromData,
  buildSystemUpdateJsonPackage,
  buildSystemUpdateWorkbookXlsx,
} from './settingsUpdateImport';
import { parseAllXlsxSheets } from './xlsxImport';

function cloneSeed(): AppState {
  return JSON.parse(JSON.stringify(INITIAL_SEED_STATE)) as AppState;
}

describe('settingsUpdateImport', () => {
  it('round-trips a multi-sheet XLSX workbook with settings, tax brackets, and employee overtime', async () => {
    const state = cloneSeed();
    const workbookBytes = buildSystemUpdateWorkbookXlsx(state, 1405);
    const sheets = await parseAllXlsxSheets(workbookBytes);

    assert.equal(sheets.length, 3);
    assert.equal(sheets[0].sheetName, 'تنظیمات و مزایا');
    assert.equal(sheets[1].sheetName, 'جدول مالیات');
    assert.equal(sheets[2].sheetName, 'اضافه‌کار کارمندان');

    // Modify the seed slightly first, then restore from the exported workbook
    const targetEmp = state.employees[0];
    state.settings.housingAllowance = 100;
    state.settings.overtimeMultiplier = 1.1;
    state.settings.taxBrackets = [
      { id: 'tb-old', minMonthly: 0, maxMonthly: null, ratePercent: 5 },
    ];
    state.employees[0] = {
      ...targetEmp,
      overtimeEligible: false,
      overtimeCalculationBase: 'custom',
      customOvertimeBase: 555_000,
    };

    const result = await applySystemUpdateFromData({
      fileName: 'system-update-1405.xlsx',
      bytes: workbookBytes,
      currentState: state,
      preferredYear: 1405,
    });

    assert.equal(result.ok, true);
    assert.equal(result.mode, 'xlsx-update');
    assert.ok(result.nextState);
    assert.equal(
      result.nextState.settings.housingAllowance,
      INITIAL_SEED_STATE.settings.housingAllowance
    );
    assert.equal(
      result.nextState.settings.overtimeMultiplier,
      INITIAL_SEED_STATE.settings.overtimeMultiplier
    );
    assert.equal(
      result.nextState.settings.taxBrackets.length,
      INITIAL_SEED_STATE.settings.taxBrackets.length
    );
    assert.equal(
      result.nextState.employees[0].overtimeEligible,
      targetEmp.overtimeEligible !== false
    );
  });

  it('applies a JSON update package containing new version, overtime rules, overtime hours, and tax brackets', async () => {
    const state = cloneSeed();
    const firstEmp = state.employees[0];

    const customPackage = {
      packageType: SYSTEM_UPDATE_PACKAGE_TYPE,
      version: '1405.2',
      targetYear: 1405,
      settings: {
        housingAllowance: 3_500_000,
        overtimeMultiplier: 1.5,
      },
      taxBrackets: [
        { id: 'tb-1', minMonthly: 0, maxMonthly: 45_000_000, ratePercent: 0 },
        { id: 'tb-2', minMonthly: 45_000_000, maxMonthly: null, ratePercent: 12 },
      ],
      overtimeUpdates: [
        {
          personnelCode: firstEmp.personnelCode,
          overtimeEligible: true,
          overtimeCalculationBase: 'custom' as const,
          customOvertimeBase: 22_000_000,
          overtimeHours: 18,
        },
      ],
    };

    const res = await applySystemUpdateFromData({
      fileName: 'update-1405-2.json',
      text: JSON.stringify(customPackage),
      currentState: state,
    });

    assert.equal(res.ok, true);
    assert.equal(res.mode, 'update-package');
    assert.equal(res.versionLabel, '1405.2');
    assert.ok(res.nextState);
    assert.equal(res.nextState.settings.housingAllowance, 3_500_000);
    assert.equal(res.nextState.settings.overtimeMultiplier, 1.5);
    assert.equal(res.nextState.settings.taxBrackets.length, 2);
    assert.equal(res.nextState.settings.taxBrackets[1].ratePercent, 12);

    const updatedEmp = res.nextState.employees.find((e) => e.id === firstEmp.id);
    assert.ok(updatedEmp);
    assert.equal(updatedEmp.overtimeCalculationBase, 'custom');
    assert.equal(updatedEmp.customOvertimeBase, 22_000_000);

    const ts = res.nextState.timesheets.find(
      (t) => t.employeeId === firstEmp.id
    );
    assert.ok(ts);
    assert.equal(ts.overtimeHours, 18);
  });

  it('restores a full AppState backup JSON file via applySystemUpdateFromData', async () => {
    const state = cloneSeed();
    const modifiedTarget = cloneSeed();
    modifiedTarget.settings.companyName = 'نسخه جدید شرکت لک';
    if (modifiedTarget.yearlySettings?.[modifiedTarget.selectedPeriod.year]) {
      modifiedTarget.yearlySettings[modifiedTarget.selectedPeriod.year].companyName =
        'نسخه جدید شرکت لک';
    }

    const res = await applySystemUpdateFromData({
      fileName: 'lak-full-version.json',
      text: JSON.stringify(modifiedTarget),
      currentState: state,
    });

    assert.equal(res.ok, true);
    assert.equal(res.mode, 'full-backup');
    assert.equal(res.nextState?.settings.companyName, 'نسخه جدید شرکت لک');
  });

  it('exports valid JSON package via buildSystemUpdateJsonPackage and rejects invalid spreadsheets', async () => {
    const state = cloneSeed();
    const jsonPkg = buildSystemUpdateJsonPackage(state, 1405, '1405.3');
    const parsed = JSON.parse(jsonPkg) as { packageType: string; version: string };
    assert.equal(parsed.packageType, SYSTEM_UPDATE_PACKAGE_TYPE);
    assert.equal(parsed.version, '1405.3');

    const badRes = await applySystemUpdateFromData({
      fileName: 'invalid.csv',
      text: 'colA,colB\nfoo,bar',
      currentState: state,
    });
    assert.equal(badRes.ok, false);
    assert.ok(badRes.error);
  });

  it('detects the circular year from Excel workbook and stores settings in that corresponding year', async () => {
    const state = cloneSeed();
    // Create a circular workbook explicitly exported for year 1406 with custom housing
    const next1406 = {
      ...state,
      yearlySettings: {
        ...(state.yearlySettings ?? {}),
        1406: {
          ...state.settings,
          housingAllowance: 4_200_000,
        },
      },
    };
    const bytes1406 = buildSystemUpdateWorkbookXlsx(next1406, 1406);

    // Upload into a state whose active selectedPeriod.year is 1405
    const result = await applySystemUpdateFromData({
      fileName: 'circular-1406.xlsx',
      bytes: bytes1406,
      currentState: state,
      preferredYear: 1405,
    });

    assert.equal(result.ok, true);
    assert.equal(result.targetYear, 1406);
    assert.equal(
      result.nextState?.yearlySettings?.[1406]?.housingAllowance,
      4_200_000
    );
    // Does not overwrite 1405 active settings with 1406 values
    assert.equal(
      result.nextState?.settings.housingAllowance,
      state.settings.housingAllowance
    );
  });
});
