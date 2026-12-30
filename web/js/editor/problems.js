// What the engine reports while someone works, as the keys of our texts.
const KINDS = {
  brackets: ['FrmlWrongCountParentheses', 'FrmlParenthesesCorrectCount'],
  values: ['FrmlWrongCountArgument', 'FrmlWrongMaxArgument'],
  unfinished: ['FrmlOperandExpected'],
  formula: ['FrmlAnotherParsingError', 'FrmlWrongOperator', 'FrmlWrongFunctionName', 'FrmlWrongReferences', 'FrmlWrongArgumentRange', 'FrmlMaxLength', 'FrmlMaxTextLength', 'FrmlMaxReference', 'ErrorInFormula'],
  contents: ['ComplexFieldEmptyTOC', 'ComplexFieldNoTOC'],
  circle: ['CircularReference'],
  merged: ['PastInMergeAreaError'],
  mergedSizes: ['CannotFillRange'],
  arrayFormula: ['CannotChangeFormulaArray', 'MultiCellsInTablesFormulaArray'],
  tableCells: ['DataRangeError', 'AutoFilterDataRangeError', 'FTRangeIncludedOtherTables'],
  tableLarge: ['LargeRangeWarning'],
  tableSize: ['FTChangeTableRangeError'],
  tableStays: ['AutoFilterChangeFormatTableError', 'ChangeFilteredRangeError'],
  pivotName: ['PivotFieldNameExists', 'FormulaInPivotFieldName'],
  pivotOverlap: ['PivotOverlap'],
  pivotGroup: ['PivotGroup'],
  pivotNames: ['PivotLabledColumns'],
  pivotPart: ['LockedCellPivot', 'PasteInPivot'],
  pivotEmpty: ['PivotWithoutUnderlyingData'],
  noArrowsTo: ['TracePrecedentsNoValidReference'],
  noArrowsFrom: ['TraceDependentsNoFormulas'],
  protected: ['ChangeOnProtectedSheet', 'DeleteColumnContainsLockedCell', 'DeleteRowContainsLockedCell', 'CannotUseCommandProtectedSheet', 'ProtectedRangeByOtherUser', 'EditProtectedRange'],
};

/** @param {number} code  from asc_onError */
export function kindOfProblem({ c_oAscError: { ID } }, code) {
  return Object.keys(KINDS).find((kind) => KINDS[kind].some((name) => ID[name] === code)) ?? 'other';
}
