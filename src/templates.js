// Starter templates for new files.

const today = () => new Date().toLocaleDateString(undefined, { year: 'numeric', month: 'long', day: 'numeric' });

const cell = (v, s) => (s ? { v: String(v), s } : { v: String(v) });

export const TEMPLATES = {
  doc: [
    { key: 'blank', name: 'Blank document' },
    {
      key: 'letter', name: 'Letter',
      data: () => ({ html: `<p>Your Name<br>Street Address<br>City, Postcode<br>email@example.com</p><p>${today()}</p><p>Recipient Name<br>Company<br>Address</p><p>Dear Recipient,</p><p>I am writing to… Use this paragraph to introduce the purpose of your letter.</p><p>Add supporting details here. Keep each paragraph focused on one idea.</p><p>Thank you for your time and consideration. I look forward to hearing from you.</p><p>Sincerely,</p><p><b>Your Name</b></p>` }),
    },
    {
      key: 'resume', name: 'Resume',
      data: () => ({ html: `<h1 style="text-align:center">Your Name</h1><p style="text-align:center">City, Country · +000 000 0000 · email@example.com · linkedin.com/in/you</p><h2>Profile</h2><p>Two or three sentences that summarise your experience, strengths and what you are looking for.</p><h2>Experience</h2><h3>Job Title — Company</h3><p><i>Month Year – Present</i></p><ul><li>Achievement with a measurable result</li><li>Responsibility or project you led</li></ul><h3>Job Title — Company</h3><p><i>Month Year – Month Year</i></p><ul><li>Achievement with a measurable result</li></ul><h2>Education</h2><p><b>Degree</b>, University — Year</p><h2>Skills</h2><ul><li>Skill one · Skill two · Skill three</li></ul>` }),
    },
    {
      key: 'notes', name: 'Meeting notes',
      data: () => ({ html: `<h1>Meeting notes</h1><p><b>Date:</b> ${today()}<br><b>Attendees:</b> </p><h2>Agenda</h2><ol><li>Topic one</li><li>Topic two</li></ol><h2>Discussion</h2><p></p><h2>Action items</h2><table><tr><th>Task</th><th>Owner</th><th>Due</th></tr><tr><td></td><td></td><td></td></tr><tr><td></td><td></td><td></td></tr></table>` }),
    },
  ],
  sheet: [
    { key: 'blank', name: 'Blank spreadsheet' },
    {
      key: 'budget', name: 'Monthly budget',
      data: () => {
        const b = { b: true };
        const cells = {
          A1: cell('Monthly Budget', { b: true, size: 16 }),
          A3: cell('Income', { b: true, bg: '#dcfce7' }), B3: cell('Amount', { b: true, bg: '#dcfce7' }),
          A4: cell('Salary'), B4: cell(250000), A5: cell('Side income'), B5: cell(40000),
          A6: cell('Total income', b), B6: cell('=SUM(B4:B5)', b),
          A8: cell('Expenses', { b: true, bg: '#fee2e2' }), B8: cell('Amount', { b: true, bg: '#fee2e2' }),
          A9: cell('Rent'), B9: cell(80000), A10: cell('Food'), B10: cell(45000), A11: cell('Transport'), B11: cell(20000),
          A12: cell('Utilities'), B12: cell(15000), A13: cell('Savings'), B13: cell(50000),
          A14: cell('Total expenses', b), B14: cell('=SUM(B9:B13)', b),
          A16: cell('Balance', { b: true, bg: '#e0e7ff' }), B16: cell('=B6-B14', { b: true, bg: '#e0e7ff' }),
        };
        return { sheets: [{ name: 'Budget', cells, colWidths: { 0: 160, 1: 120 } }] };
      },
    },
    {
      key: 'invoice', name: 'Invoice',
      data: () => {
        const h = { b: true, bg: '#e0e7ff' };
        const cells = {
          A1: cell('INVOICE', { b: true, size: 18 }), D1: cell('Invoice #'), E1: cell('0001'),
          D2: cell('Date'), E2: cell(new Date().toISOString().slice(0, 10)),
          A3: cell('Bill to:', { b: true }), A4: cell('Customer name'), A5: cell('Address'),
          A7: cell('Item', h), B7: cell('Description', h), C7: cell('Qty', h), D7: cell('Unit price', h), E7: cell('Amount', h),
        };
        for (let r = 8; r <= 12; r++) cells[`E${r}`] = cell(`=C${r}*D${r}`);
        cells.A8 = cell('Service'); cells.B8 = cell('Description of work'); cells.C8 = cell(1); cells.D8 = cell(50000);
        cells.D14 = cell('Subtotal', { b: true }); cells.E14 = cell('=SUM(E8:E12)', { b: true });
        cells.D15 = cell('Tax (7.5%)'); cells.E15 = cell('=ROUND(E14*0.075,2)');
        cells.D16 = cell('Total', { b: true, bg: '#e0e7ff' }); cells.E16 = cell('=E14+E15', { b: true, bg: '#e0e7ff' });
        return { sheets: [{ name: 'Invoice', cells, colWidths: { 0: 110, 1: 220, 2: 60, 3: 100, 4: 110 } }] };
      },
    },
  ],
  slides: [
    { key: 'blank', name: 'Blank presentation' },
    { key: 'pitch', name: 'Pitch deck', data: async () => (await import('./editors/slides-templates.js')).pitchDeck() },
  ],
};
