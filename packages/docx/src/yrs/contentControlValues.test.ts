import { expect, test } from 'bun:test';
import { applyContentControlValue } from './contentControlValues';

test('the stored dropdown attribute omits forbidden XML characters and escapes quotes', () => {
  const { properties } = applyContentControlValue({
    sdtType: 'dropDownList',
    listItems: [{ displayText: 'Choice', value: 'A\u0008"\uFFFE&B' }],
    rawPropertiesXml: '<w:sdtPr><w:dropDownList/></w:sdtPr>',
  }, { kind: 'dropdown', value: 'Choice' });
  expect(properties.rawPropertiesXml).toContain('w:lastValue="A&quot;&amp;B"');
});
