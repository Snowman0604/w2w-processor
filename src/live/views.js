// What the live page can show. Each view names a server resource and how to lay out its rows.
// Future processor features (call-off scoring, sick-leave checks...) plug in here as new views
// that fetch rows the same way and hand them to src/policy.js.

const fullName = r => [r.LAST_NAME, r.FIRST_NAME].filter(Boolean).join(', ');
const span = (date, time) => [date, time].filter(Boolean).join(' ');

export const VIEWS = [
  {
    id: 'shifts',
    label: 'Upcoming shifts',
    resource: 'shifts',
    dated: true,
    columns: [
      { header: 'Employee', value: fullName },
      { header: 'Starts', value: r => span(r.START_DATE, r.START_TIME) },
      { header: 'Ends', value: r => span(r.END_DATE, r.END_TIME) },
      { header: 'Position', value: r => r.POSITION_NAME },
      { header: 'Published', value: r => r.PUBLISHED }
    ]
  },
  {
    id: 'employees',
    label: 'Employee list',
    resource: 'employees',
    dated: false,
    columns: [
      { header: 'Employee', value: fullName },
      { header: 'Employee #', value: r => r.EMPLOYEE_NUMBER },
      { header: 'W2W ID', value: r => r.W2W_EMPLOYEE_ID }
    ]
  },
  {
    id: 'timeoff',
    label: 'Approved time off',
    resource: 'timeoff',
    dated: true,
    columns: [
      { header: 'Employee', value: fullName },
      { header: 'From', value: r => span(r.START_DATE, r.START_TIME) },
      { header: 'To', value: r => span(r.END_DATE, r.END_TIME) },
      { header: 'Comment', value: r => r.DESCRIPTION },
      { header: 'Requested', value: r => r.WHEN_REQUESTED_TS }
    ]
  },
  {
    id: 'positions',
    label: 'Positions',
    resource: 'positions',
    dated: false,
    columns: [
      { header: 'Position', value: r => r.POSITION_NAME },
      { header: 'Position ID', value: r => r.POSITION_ID }
    ]
  }
];
