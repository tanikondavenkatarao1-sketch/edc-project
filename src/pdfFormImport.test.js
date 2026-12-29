import { buildCrfDraftsFromPages } from './pdfFormImport';

test('groups matching PDF pages into editable drafts and strips filled-in answers', () => {
  const drafts = buildCrfDraftsFromPages([
    {
      pageNumber: 1,
      lines: [
        'Section I: Volunteer Medical Screening Record',
        'Demographic Details',
        'Date of birth: 01/02/1980',
        'Do you have any allergy?: Yes',
        'Do you smoke? No',
        'Vital Signs',
        'Height (cm): 168'
      ]
    },
    {
      pageNumber: 2,
      lines: [
        'Volunteer Medical Screening Record',
        'Vital Signs',
        'Weight 60 kg'
      ]
    },
    {
      pageNumber: 3,
      lines: [
        'Adverse Event Recording Form',
        'Date of event: 02/03/2024',
        'Remarks: Mild headache'
      ]
    }
  ], 'client-crf');

  expect(drafts).toHaveLength(2);
  expect(drafts[0].formName).toBe('Volunteer Medical Screening Record');
  expect(drafts[0].pageNumbers).toEqual([1, 2]);
  expect(drafts[0].sections.map(section => section.sectionTitle)).toEqual([
    'Demographic Details',
    'Vital Signs'
  ]);
  expect(drafts[0].sections.flatMap(section => section.fields).map(field => field.label)).toEqual([
    'Date of birth',
    'Do you have any allergy?',
    'Do you smoke?',
    'Height (cm)',
    'Weight'
  ]);
  expect(drafts[0].sections[0].fields[1]).toMatchObject({
    fieldType: 'radio',
    options: 'Yes, No, NA'
  });
  expect(drafts[0].sections[1].fields[0]).toMatchObject({
    fieldType: 'number',
    unit: 'cm'
  });
  expect(JSON.stringify(drafts)).not.toMatch(/01\/02\/1980|168|60 kg|Mild headache/);
  expect(drafts[1].formName).toBe('Adverse Event Recording');
  expect(drafts[1].sections[0].fields[0].fieldType).toBe('date');
  expect(drafts[1].sections[0].fields[1].fieldType).toBe('textarea');
});

test('keeps disease-type headings and maps screening age from DOB to screening date', () => {
  const [draft] = buildCrfDraftsFromPages([{
    pageNumber: 1,
    lines: [
      'Volunteer Medical Screening Record',
      'Date of Birth:',
      'Date of Screening:',
      'Age',
      'Medical History',
      'Family History',
      {
        text: 'SI. No. Type of diseases Yes I No Remarks',
        cells: ['SI. No. Type of diseases Yes I No', 'Remarks']
      },
      {
        text: '1 Hypertension No Nil',
        cells: ['1 Hypertension No', 'Nil']
      },
      {
        text: 'SI. No. Type of allergy Yes I No Remarks',
        cells: ['SI. No. Type of allergy Yes I No', 'Remarks']
      },
      {
        text: '1 Food Allergy No Nil',
        cells: ['1 Food Allergy No', 'Nil']
      }
    ]
  }]);
  const fields = draft.sections.flatMap(section => section.fields);
  const diseaseGrid = fields.find(field => field.rowHeaderLabel === 'Type of diseases');
  const allergyGrid = fields.find(field => field.rowHeaderLabel === 'Type of allergy');
  expect(diseaseGrid).toMatchObject({
    fieldType: 'table_grid',
    rowNumberHeader: 'SI. No.',
    gridColumns: [
      { colLabel: 'Yes / No', colType: 'radio', options: 'Yes, No' },
      { colLabel: 'Remarks', colType: 'text' }
    ]
  });
  expect(diseaseGrid.gridRows.map(row => row.rowLabel)).toEqual(['Hypertension']);
  expect(allergyGrid.gridRows.map(row => row.rowLabel)).toEqual(['Food Allergy']);
  expect(fields.find(field => field.label === 'Age')).toMatchObject({
    fieldType: 'age',
    dobFieldRef: 'date_of_birth',
    screeningFieldRef: 'date_of_screening'
  });
  expect(JSON.stringify(draft)).not.toMatch(/Nil/);
});
