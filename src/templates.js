// Built-in templates for new files.
const today = () => new Date().toLocaleDateString([], { day: 'numeric', month: 'long', year: 'numeric' });

export const TEMPLATES = {
  word: [
    { id: 'blank', name: 'Blank document', icon: 'file', html: () => '<p><br></p>' },
    { id: 'resume', name: 'Resume', icon: 'user', color: '#2B579A', html: () => `
<h1 style="text-align:center">Your Name</h1>
<p style="text-align:center"><span style="color:#595959">City, State · phone · email@example.com · linkedin.com/in/you</span></p>
<h2>Summary</h2><p>Results-driven professional with X years of experience in … Describe your strengths in two or three lines.</p>
<h2>Experience</h2>
<p><b>Job Title</b> — Company Name<br><span style="color:#595959">Month Year – Present</span></p>
<ul><li>Key achievement with a measurable result.</li><li>Responsibility or project you led.</li><li>Tool, system or process you improved.</li></ul>
<p><b>Previous Job Title</b> — Company Name<br><span style="color:#595959">Month Year – Month Year</span></p>
<ul><li>Key achievement with a measurable result.</li><li>Responsibility or project you led.</li></ul>
<h2>Education</h2><p><b>Degree</b>, Institution — Year</p>
<h2>Skills</h2><ul><li>Skill one · Skill two · Skill three</li><li>Languages: English, Hindi, Marathi</li></ul>` },
    { id: 'letter', name: 'Formal letter', icon: 'mail', color: '#1F3864', html: () => `
<p>Your Name<br>Your Address<br>City, PIN</p><p>${today()}</p>
<p>Recipient Name<br>Designation<br>Company Name<br>Address</p>
<p><b>Subject: Write the subject of the letter here</b></p>
<p>Dear Sir/Madam,</p>
<p>Write the opening paragraph explaining why you are writing.</p>
<p>Add supporting details in the second paragraph.</p>
<p>Close with what you expect next and thank the reader.</p>
<p>Yours faithfully,</p><p><br></p><p>Your Name</p>` },
    { id: 'report', name: 'Work report', icon: 'clipboard-list', color: '#2E75B6', html: () => `
<h1>Daily Work Report</h1>
<p><b>Date:</b> ${today()}<br><b>Prepared by:</b> <br><b>Site / Project:</b> </p>
<h2>Work completed</h2>
<table><tbody><tr><th>#</th><th>Task</th><th>Location</th><th>Status</th></tr>
<tr><td>1</td><td></td><td></td><td>Done</td></tr><tr><td>2</td><td></td><td></td><td>In progress</td></tr><tr><td>3</td><td></td><td></td><td></td></tr></tbody></table>
<h2>Issues / observations</h2><ul><li></li></ul>
<h2>Plan for tomorrow</h2><ul><li></li></ul>` },
    { id: 'notes', name: 'Meeting notes', icon: 'notebook-pen', color: '#7030A0', html: () => `
<h1>Meeting Notes</h1><p><b>Date:</b> ${today()} &nbsp; <b>Attendees:</b> </p>
<h2>Agenda</h2><ol><li></li><li></li></ol>
<h2>Discussion</h2><p></p>
<h2>Action items</h2><ul class="checklist"><li>☐ Task — Owner — Due date</li><li>☐ Task — Owner — Due date</li></ul>` },
    { id: 'quotation', name: 'Quotation', icon: 'file-spreadsheet', color: '#0F766E', html: () => `
<h1>QUOTATION / ESTIMATE</h1>
<p><b>From:</b> Your Business Name · Phone · Email<br><b>To:</b> Client Name<br><b>Quote #:</b> QT-001 &nbsp; <b>Date:</b> ${today()}</p>
<table><tbody><tr><th>#</th><th>Item / Service</th><th>Qty</th><th>Rate (₹)</th><th>Amount (₹)</th></tr>
<tr><td>1</td><td>Item or service description</td><td>1</td><td>0.00</td><td>0.00</td></tr>
<tr><td>2</td><td></td><td></td><td></td><td></td></tr>
<tr><td colspan="4" style="text-align:right"><b>Subtotal</b></td><td>0.00</td></tr>
<tr><td colspan="4" style="text-align:right"><b>GST (18%)</b></td><td>0.00</td></tr>
<tr><td colspan="4" style="text-align:right"><b>Grand Total</b></td><td><b>0.00</b></td></tr></tbody></table>
<p><b>Terms:</b> Valid for 15 days. Payment due upon delivery.</p>` },
    { id: 'invoice', name: 'Invoice', icon: 'receipt', color: '#00B050', html: () => `
<h1 style="text-align:right">INVOICE</h1>
<p><b>Your Business Name</b><br>Address · Phone · GSTIN</p>
<p><b>Bill to:</b><br>Client Name<br>Address</p>
<p><b>Invoice #:</b> 001 &nbsp; <b>Date:</b> ${today()}</p>
<table><tbody><tr><th>Description</th><th>Qty</th><th>Rate (₹)</th><th>Amount (₹)</th></tr>
<tr><td>Service / item</td><td>1</td><td>0.00</td><td>0.00</td></tr><tr><td></td><td></td><td></td><td></td></tr>
<tr><td colspan="3" style="text-align:right"><b>Total</b></td><td><b>0.00</b></td></tr></tbody></table>
<p>Thank you for your business!</p>` },
  ],
  excel: [
    { id: 'blank', name: 'Blank sheet', icon: 'sheet' },
    { id: 'ledger', name: 'Expense ledger', icon: 'indian-rupee', color: '#0F766E', rows: [
      ['Expense & GST Ledger'], [], ['Date', 'Particulars', 'Category', 'Amount (₹)', 'GST (₹)', 'Total (₹)'],
      ['01-12-2026', 'Office supplies', 'Admin', 1200, '=D4*0.18', '=D4+E4'],
      ['05-12-2026', 'Internet & phone', 'Utilities', 999, '=D5*0.18', '=D5+E5'],
      ['10-12-2026', 'Travel / fuel', 'Travel', 1500, 0, '=D6+E6'],
      ['Total', '', '', '=SUM(D4:D6)', '=SUM(E4:E6)', '=SUM(F4:F6)']], bold: [0, 2, 6], fmt: { D: 'num2', E: 'num2', F: 'num2' }, widths: { A: 100, B: 160, C: 100, D: 100, E: 90, F: 105 } },
    { id: 'budget', name: 'Monthly budget', icon: 'wallet', color: '#1E7145', rows: [
      ['Monthly Budget'], [], ['Category', 'Planned (₹)', 'Actual (₹)', 'Difference'],
      ['Rent', 15000, 15000, '=B4-C4'], ['Groceries', 8000, 7200, '=B5-C5'], ['Electricity', 1500, 1750, '=B6-C6'],
      ['Transport', 3000, 2600, '=B7-C7'], ['Phone & Internet', 1200, 1200, '=B8-C8'], ['Savings', 10000, 10000, '=B9-C9'], ['Other', 3000, 4100, '=B10-C10'],
      ['Total', '=SUM(B4:B10)', '=SUM(C4:C10)', '=SUM(D4:D10)']], bold: [0, 2, 10], fmt: { B: 'num2', C: 'num2', D: 'num2' }, widths: { A: 150, B: 110, C: 110, D: 110 } },
    { id: 'invoice', name: 'Invoice', icon: 'receipt', color: '#00B050', rows: [
      ['INVOICE'], ['Invoice #', 'INV-001', '', 'Date', '=TODAY()'], ['Bill to', 'Client name'], [],
      ['Item', 'Qty', 'Rate', 'Amount'], ['Service 1', 2, 1500, '=B6*C6'], ['Service 2', 1, 2500, '=B7*C7'], ['Material', 5, 120, '=B8*C8'], [],
      ['', '', 'Subtotal', '=SUM(D6:D8)'], ['', '', 'GST 18%', '=D10*0.18'], ['', '', 'Total', '=D10+D11']], bold: [0, 4, 11], fmt: { D: 'num2', C: 'num2', E: 'date' }, widths: { A: 140, B: 70, C: 90, D: 110, E: 100 } },
    { id: 'todo', name: 'Task tracker', icon: 'list-checks', color: '#0070C0', rows: [
      ['Task', 'Owner', 'Due date', 'Status', 'Priority'], ['Install route board', '', '', 'Pending', 'High'], ['CCTV maintenance', '', '', 'In progress', 'Medium'],
      ['GPS device check', '', '', 'Done', 'Low'], [], ['Done', '=COUNTIF(D2:D4,"Done")'], ['Pending', '=COUNTIF(D2:D4,"Pending")']], bold: [0], widths: { A: 180, B: 100, C: 100, D: 100, E: 80 } },
    { id: 'attendance', name: 'Attendance', icon: 'calendar-check', color: '#7030A0', rows: [
      ['Name', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Present'], ['Employee 1', 'P', 'P', 'A', 'P', 'P', 'P', '=COUNTIF(B2:G2,"P")'],
      ['Employee 2', 'P', 'P', 'P', 'P', 'A', 'P', '=COUNTIF(B3:G3,"P")'], ['Employee 3', 'P', 'A', 'P', 'P', 'P', 'P', '=COUNTIF(B4:G4,"P")']], bold: [0], widths: { A: 130 } },
  ],
  ppt: [
    { id: 'blank', name: 'Blank deck', icon: 'presentation', theme: 'office', slides: [{ layout: 'title', title: '', body: '' }] },
    { id: 'pitch', name: 'Business pitch', icon: 'rocket', color: '#C43E1C', bg: '#1E2A4A', theme: 'midnight', slides: [
      { layout: 'title', title: 'Company Name', body: 'Investor presentation · ' + new Date().getFullYear() },
      { layout: 'content', title: 'The problem', body: 'What pain does your customer have?\nWhy existing solutions fall short\nHow big is it?' },
      { layout: 'content', title: 'Our solution', body: 'What you built\nHow it works\nWhy now' },
      { layout: 'two', title: 'Market', body: 'Total market size\nTarget segment', body2: 'Competitors\nOur advantage' },
      { layout: 'content', title: 'Business model', body: 'How you make money\nPricing\nTraction so far' },
      { layout: 'section', title: 'Thank you', body: 'email@company.com' }] },
    { id: 'project', name: 'Project update', icon: 'bar-chart-3', color: '#1E7145', theme: 'fresh', slides: [
      { layout: 'title', title: 'Project Update', body: new Date().toLocaleDateString([], { month: 'long', year: 'numeric' }) },
      { layout: 'content', title: 'Progress this month', body: 'Milestone 1 completed\nMilestone 2 at 70%\nTeam onboarded' },
      { layout: 'two', title: 'Risks & next steps', body: 'Risk 1\nRisk 2', body2: 'Next step 1\nNext step 2' },
      { layout: 'section', title: 'Questions?', body: '' }] },
    { id: 'lesson', name: 'Lesson / training', icon: 'graduation-cap', color: '#7030A0', theme: 'violet', slides: [
      { layout: 'title', title: 'Training Session', body: 'Presenter name' },
      { layout: 'content', title: 'Learning goals', body: 'Goal one\nGoal two\nGoal three' },
      { layout: 'content', title: 'Key concepts', body: 'Concept and explanation\nExample\nCommon mistakes' },
      { layout: 'section', title: 'Summary', body: 'Recap of the main points' }] },
  ],
};
