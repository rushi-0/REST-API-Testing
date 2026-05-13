const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  PageNumber, PageBreak, LevelFormat, UnderlineType, Tab, TabStopType, TabStopPosition,
  Header, Footer, ExternalHyperlink
} = require('docx');
const fs = require('fs');

// ── Color Palette ──────────────────────────────────────────────────────────
const C = {
  navy:    "1B3A6B",
  blue:    "2563EB",
  steel:   "3B82F6",
  accent:  "0EA5E9",
  teal:    "0D9488",
  green:   "16A34A",
  red:     "DC2626",
  orange:  "EA580C",
  purple:  "7C3AED",
  gray1:   "1E293B",
  gray2:   "334155",
  gray3:   "64748B",
  gray4:   "CBD5E1",
  gray5:   "F1F5F9",
  white:   "FFFFFF",
  rowAlt:  "EFF6FF",
  headBg:  "1B3A6B",
  codeBg:  "1E293B",
  greenBg: "DCFCE7",
  redBg:   "FEE2E2",
  blueBg:  "DBEAFE",
};

const border = (color = C.gray4) => ({ style: BorderStyle.SINGLE, size: 1, color });
const allBorders = (color) => ({ top: border(color), bottom: border(color), left: border(color), right: border(color) });

// ── Helpers ────────────────────────────────────────────────────────────────
const sp  = (before, after) => ({ spacing: { before: before * 20, after: after * 20 } });
const run = (text, opts = {}) => new TextRun({ text, font: "Arial", ...opts });
const bold = (text, size = 22, color = C.gray1) => run(text, { bold: true, size, color });
const code = (text) => new TextRun({ text, font: "Courier New", size: 18, color: C.accent });

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [run(text, { bold: true, size: 32, color: C.white })],
    shading: { fill: C.navy, type: ShadingType.CLEAR },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.steel } },
    spacing: { before: 480, after: 240 },
    indent: { left: 240, right: 240 },
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [run(text, { bold: true, size: 26, color: C.navy })],
    border: { bottom: { style: BorderStyle.SINGLE, size: 3, color: C.steel } },
    spacing: { before: 360, after: 160 },
  });
}

function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    children: [run(text, { bold: true, size: 22, color: C.blue })],
    spacing: { before: 240, after: 120 },
  });
}

function para(children, opts = {}) {
  return new Paragraph({ children: Array.isArray(children) ? children : [run(children)], spacing: { before: 60, after: 120 }, ...opts });
}

function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    children: [run(text, { size: 20, color: C.gray2 })],
    spacing: { before: 40, after: 40 },
  });
}

function numbered(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "numbers", level },
    children: [run(text, { size: 20, color: C.gray2 })],
    spacing: { before: 40, after: 40 },
  });
}

function divider() {
  return new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: C.gray4 } },
    spacing: { before: 120, after: 120 },
    children: [],
  });
}

function badge(text, bgColor, textColor = C.white) {
  return new Paragraph({
    children: [run(`  ${text}  `, { bold: true, size: 18, color: textColor })],
    shading: { fill: bgColor, type: ShadingType.CLEAR },
    spacing: { before: 40, after: 40 },
    indent: { left: 0 },
  });
}

function infoBox(label, content, bgColor = C.blueBg, labelColor = C.navy) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [1800, 7560],
    rows: [new TableRow({
      children: [
        new TableCell({
          borders: allBorders(C.blue),
          shading: { fill: C.navy, type: ShadingType.CLEAR },
          width: { size: 1800, type: WidthType.DXA },
          margins: { top: 80, bottom: 80, left: 160, right: 160 },
          verticalAlign: "center",
          children: [new Paragraph({ children: [bold(label, 20, C.white)], alignment: AlignmentType.CENTER })],
        }),
        new TableCell({
          borders: allBorders(C.blue),
          shading: { fill: bgColor, type: ShadingType.CLEAR },
          width: { size: 7560, type: WidthType.DXA },
          margins: { top: 80, bottom: 80, left: 160, right: 160 },
          children: [new Paragraph({ children: [run(content, { size: 20, color: C.gray1 })] })],
        }),
      ],
    })],
  });
}

function codeBlock(lines) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [new TableRow({
      children: [new TableCell({
        borders: allBorders(C.gray3),
        shading: { fill: C.codeBg, type: ShadingType.CLEAR },
        width: { size: 9360, type: WidthType.DXA },
        margins: { top: 120, bottom: 120, left: 240, right: 240 },
        children: lines.map(l => new Paragraph({
          children: [new TextRun({ text: l, font: "Courier New", size: 18, color: "A5F3FC" })],
          spacing: { before: 20, after: 20 },
        })),
      })],
    })],
  });
}

// ── Generic table builder ──────────────────────────────────────────────────
function dataTable(headers, rows, colWidths) {
  const totalWidth = 9360;
  const numCols = headers.length;
  const widths = colWidths || Array(numCols).fill(Math.floor(totalWidth / numCols));

  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) => new TableCell({
      borders: allBorders(C.navy),
      shading: { fill: C.headBg, type: ShadingType.CLEAR },
      width: { size: widths[i], type: WidthType.DXA },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      children: [new Paragraph({ children: [bold(h, 18, C.white)], alignment: AlignmentType.CENTER })],
    })),
  });

  const dataRows = rows.map((row, ri) => new TableRow({
    children: row.map((cell, ci) => {
      const isStatus = typeof cell === 'string' && (cell === 'Pass' || cell === 'Fail' || cell.startsWith('✅') || cell.startsWith('❌'));
      const cellColor = cell === 'Pass' || cell === '✅ Pass' ? C.greenBg : cell === 'Fail' || cell === '❌ Fail' ? C.redBg : (ri % 2 === 0 ? C.white : C.rowAlt);
      const textColor = cell === 'Pass' || cell === '✅ Pass' ? C.green : cell === 'Fail' || cell === '❌ Fail' ? C.red : C.gray1;
      return new TableCell({
        borders: allBorders(C.gray4),
        shading: { fill: cellColor, type: ShadingType.CLEAR },
        width: { size: widths[ci], type: WidthType.DXA },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: [run(String(cell), { size: 18, color: textColor, bold: isStatus })], alignment: isStatus ? AlignmentType.CENTER : AlignmentType.LEFT })],
      });
    }),
  }));

  return new Table({
    width: { size: totalWidth, type: WidthType.DXA },
    columnWidths: widths,
    rows: [headerRow, ...dataRows],
  });
}

function spacer(pts = 160) {
  return new Paragraph({ children: [], spacing: { before: 0, after: pts } });
}

// ══════════════════════════════════════════════════════════════════════════
//  DOCUMENT CONTENT
// ══════════════════════════════════════════════════════════════════════════
const children = [];
const p = (...items) => children.push(...items);

// ── TITLE PAGE ─────────────────────────────────────────────────────────────
p(
  new Paragraph({
    children: [run("REST API TESTING & VALIDATION", { bold: true, size: 52, color: C.white })],
    shading: { fill: C.navy, type: ShadingType.CLEAR },
    alignment: AlignmentType.CENTER,
    spacing: { before: 1200, after: 120 },
  }),
  new Paragraph({
    children: [run("USING POSTMAN", { bold: true, size: 40, color: C.accent })],
    shading: { fill: C.navy, type: ShadingType.CLEAR },
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 480 },
  }),
  new Paragraph({
    children: [run("A Complete QA Portfolio Project for Software Test Engineers", { size: 24, color: C.gray4 })],
    shading: { fill: C.navy, type: ShadingType.CLEAR },
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 960 },
  }),
  new Paragraph({
    children: [run("Suitable for: Cisco  •  Accenture  •  Deloitte  •  TCS  •  Capgemini", { size: 20, color: C.gray4 })],
    shading: { fill: C.navy, type: ShadingType.CLEAR },
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 2400 },
  }),
  new Paragraph({ children: [new PageBreak()] }),
);

// ── 1. PROJECT OVERVIEW ────────────────────────────────────────────────────
p(
  h1("1. Project Overview"),
  h2("1.1 Purpose of API Testing"),
  para([
    run("API testing is a type of software testing that validates ", { size: 20, color: C.gray2 }),
    bold("Application Programming Interfaces (APIs)", 20, C.navy),
    run(" directly at the business logic layer, bypassing the UI. It ensures that APIs return correct responses, handle errors gracefully, enforce security, and perform efficiently under load.", { size: 20, color: C.gray2 }),
  ]),
  spacer(80),
  h2("1.2 Why REST API Testing Matters"),
  para([run("In modern microservices and cloud-native architectures, REST APIs are the backbone of communication. Testing them ensures:", { size: 20, color: C.gray2 })]),
  bullet("Data integrity across services — payloads conform to expected schemas"),
  bullet("Security compliance — unauthorized requests are rejected with 401/403"),
  bullet("Backward compatibility — existing consumers are not broken by changes"),
  bullet("Performance SLAs — response times meet agreed thresholds"),
  bullet("Error resilience — edge cases return meaningful error messages"),
  spacer(80),
  h2("1.3 Testing Types Covered in this Project"),
  spacer(60),
  dataTable(
    ["Testing Type", "Description", "Coverage in Project"],
    [
      ["Functional Testing", "Verify API behaves per specification for valid inputs", "All CRUD endpoints on JSONPlaceholder"],
      ["Regression Testing", "Ensure new changes don't break existing behaviour", "Collection Runner re-run after schema changes"],
      ["Negative Testing", "Validate system handles invalid/unexpected input gracefully", "Invalid IDs, wrong methods, missing fields"],
      ["Schema Validation", "Confirm JSON response structure matches contract", "pm.response.to.have.jsonSchema() scripts"],
      ["Security Testing", "Test authentication, authorization, and token validation", "Bearer token, invalid token, 401/403 scenarios"],
    ],
    [2200, 4160, 3000]
  ),
  spacer(160),
);

// ── 2. TECHNOLOGIES USED ───────────────────────────────────────────────────
p(
  h1("2. Technologies Used"),
  spacer(60),
  dataTable(
    ["Tool / Technology", "Version / Type", "Purpose"],
    [
      ["Postman", "v10.x (Desktop & Web)", "API client, test runner, documentation"],
      ["JSONPlaceholder API", "Public REST API", "Free fake REST API for testing"],
      ["JavaScript (ES6)", "Postman Sandbox", "Writing pre-request & test scripts"],
      ["JSON", "Data Format", "Request bodies and response parsing"],
      ["HTTP/1.1", "Protocol", "GET, POST, PUT, PATCH, DELETE methods"],
      ["Newman", "CLI v6.x", "Command-line Postman collection runner"],
      ["GitHub", "Version Control", "Source control and portfolio showcase"],
      ["Jenkins / GitHub Actions", "CI/CD", "Automated test execution in pipelines"],
    ],
    [2800, 2200, 4360]
  ),
  spacer(160),
);

// ── 3. PUBLIC API ──────────────────────────────────────────────────────────
p(
  h1("3. Public API — JSONPlaceholder"),
  para([
    run("Base URL: ", { size: 20, color: C.gray2 }),
    bold("https://jsonplaceholder.typicode.com", 20, C.blue),
  ]),
  spacer(60),
  dataTable(
    ["Resource", "Endpoint", "Records"],
    [
      ["Posts", "/posts", "100 posts"],
      ["Comments", "/comments", "500 comments"],
      ["Albums", "/albums", "100 albums"],
      ["Photos", "/photos", "5000 photos"],
      ["Todos", "/todos", "200 todos"],
      ["Users", "/users", "10 users"],
    ],
    [2500, 4000, 2860]
  ),
  spacer(160),
);

// ── 4. CRUD TESTING ────────────────────────────────────────────────────────
p(
  h1("4. Complete CRUD API Testing"),
);

// GET
p(
  h2("4.1 GET — Retrieve Resources"),
  h3("GET All Posts"),
  spacer(40),
  infoBox("URL", "GET  https://jsonplaceholder.typicode.com/posts", C.blueBg),
  spacer(60),
  infoBox("Headers", "Content-Type: application/json", C.blueBg),
  spacer(60),
  infoBox("Expected", "200 OK — Array of 100 post objects", C.greenBg, C.green),
  spacer(80),
  h3("Test Script — GET All Posts"),
  codeBlock([
    "// TC-GET-001: Status Code Validation",
    "pm.test('Status code is 200', () => {",
    "    pm.response.to.have.status(200);",
    "});",
    "",
    "// TC-GET-002: Response Time < 2000ms",
    "pm.test('Response time < 2000ms', () => {",
    "    pm.expect(pm.response.responseTime).to.be.below(2000);",
    "});",
    "",
    "// TC-GET-003: Array with 100 items",
    "pm.test('Returns 100 posts', () => {",
    "    const body = pm.response.json();",
    "    pm.expect(body).to.be.an('array').with.lengthOf(100);",
    "});",
    "",
    "// TC-GET-004: Schema Validation",
    "pm.test('Each post has required fields', () => {",
    "    const posts = pm.response.json();",
    "    posts.forEach(post => {",
    "        pm.expect(post).to.have.all.keys('userId','id','title','body');",
    "        pm.expect(post.id).to.be.a('number');",
    "        pm.expect(post.title).to.be.a('string').and.not.empty;",
    "    });",
    "});",
    "",
    "// TC-GET-005: Content-Type Header",
    "pm.test('Content-Type is JSON', () => {",
    "    pm.expect(pm.response.headers.get('Content-Type')).to.include('application/json');",
    "});",
  ]),
  spacer(80),
  h3("GET Single Post by ID"),
  spacer(40),
  infoBox("URL", "GET  https://jsonplaceholder.typicode.com/posts/{{postId}}", C.blueBg),
  spacer(60),
  infoBox("Expected", "200 OK — Single post object with matching id", C.greenBg, C.green),
  spacer(80),
  codeBlock([
    "// TC-GET-006: Single post ID matches request",
    "pm.test('Post ID matches', () => {",
    "    const body = pm.response.json();",
    "    pm.expect(body.id).to.eql(parseInt(pm.environment.get('postId')));",
    "});",
    "",
    "// TC-GET-007: Save response data for chained request",
    "const post = pm.response.json();",
    "pm.environment.set('savedUserId', post.userId);",
    "pm.environment.set('savedTitle', post.title);",
    "console.log('Saved userId:', post.userId);",
  ]),
  spacer(100),
);

// POST
p(
  h2("4.2 POST — Create Resource"),
  spacer(40),
  infoBox("URL", "POST  https://jsonplaceholder.typicode.com/posts", C.blueBg),
  spacer(60),
  h3("Request Body"),
  codeBlock([
    "{",
    '  "title":  "QA Engineer Portfolio Test Post",',
    '  "body":   "This post was created during API testing with Postman.",',
    '  "userId": 1',
    "}",
  ]),
  spacer(60),
  infoBox("Headers", "Content-Type: application/json", C.blueBg),
  spacer(60),
  infoBox("Expected", "201 Created — New post object with auto-generated id (101)", C.greenBg, C.green),
  spacer(80),
  h3("Test Script — POST Create Post"),
  codeBlock([
    "// TC-POST-001: Status 201 Created",
    "pm.test('Status is 201 Created', () => {",
    "    pm.response.to.have.status(201);",
    "});",
    "",
    "// TC-POST-002: Response has new ID",
    "pm.test('Response contains new id = 101', () => {",
    "    const body = pm.response.json();",
    "    pm.expect(body.id).to.eql(101);",
    "});",
    "",
    "// TC-POST-003: Title echoed back correctly",
    "pm.test('Title matches sent value', () => {",
    "    const body = pm.response.json();",
    "    pm.expect(body.title).to.eql('QA Engineer Portfolio Test Post');",
    "});",
    "",
    "// TC-POST-004: Save new post ID for chaining",
    "const newPost = pm.response.json();",
    "pm.environment.set('newPostId', newPost.id);",
  ]),
  spacer(100),
);

// PUT
p(
  h2("4.3 PUT — Update Resource (Full)"),
  spacer(40),
  infoBox("URL", "PUT  https://jsonplaceholder.typicode.com/posts/{{newPostId}}", C.blueBg),
  spacer(60),
  h3("Request Body"),
  codeBlock([
    "{",
    '  "id":     {{newPostId}},',
    '  "title":  "Updated: QA Test Post — REGRESSION CHECK",',
    '  "body":   "Updated body content for regression testing validation.",',
    '  "userId": 1',
    "}",
  ]),
  spacer(60),
  infoBox("Expected", "200 OK — Updated post object reflecting new values", C.greenBg, C.green),
  spacer(80),
  codeBlock([
    "// TC-PUT-001: Status 200",
    "pm.test('Status is 200', () => { pm.response.to.have.status(200); });",
    "",
    "// TC-PUT-002: Updated title present",
    "pm.test('Title was updated', () => {",
    "    const body = pm.response.json();",
    "    pm.expect(body.title).to.include('REGRESSION CHECK');",
    "});",
    "",
    "// TC-PUT-003: All fields present after update",
    "pm.test('All required fields present', () => {",
    "    const body = pm.response.json();",
    "    pm.expect(body).to.include.all.keys('id','title','body','userId');",
    "});",
  ]),
  spacer(100),
);

// DELETE
p(
  h2("4.4 DELETE — Remove Resource"),
  spacer(40),
  infoBox("URL", "DELETE  https://jsonplaceholder.typicode.com/posts/{{newPostId}}", C.blueBg),
  spacer(60),
  infoBox("Expected", "200 OK — Empty JSON object {} confirming deletion", C.greenBg, C.green),
  spacer(80),
  codeBlock([
    "// TC-DEL-001: Status 200",
    "pm.test('Status is 200', () => { pm.response.to.have.status(200); });",
    "",
    "// TC-DEL-002: Empty body returned",
    "pm.test('Response body is empty object', () => {",
    "    const body = pm.response.json();",
    "    pm.expect(body).to.eql({});",
    "});",
    "",
    "// TC-DEL-003: Cleanup env variables",
    "pm.environment.unset('newPostId');",
    "console.log('Resource deleted and env cleaned up.');",
  ]),
  spacer(160),
);

// ── 5. COLLECTION STRUCTURE ────────────────────────────────────────────────
p(
  h1("5. Postman Collection Structure"),
  codeBlock([
    "📁 REST API Testing — JSONPlaceholder Portfolio",
    "│",
    "├── 📁 01 — Authentication",
    "│     ├── Bearer Token — Valid Request",
    "│     ├── Bearer Token — Invalid Token (401)",
    "│     └── Bearer Token — Missing Token (403)",
    "│",
    "├── 📁 02 — GET Requests",
    "│     ├── GET All Posts",
    "│     ├── GET Post by ID",
    "│     ├── GET Comments for Post",
    "│     ├── GET All Users",
    "│     └── GET Todos by User",
    "│",
    "├── 📁 03 — POST Requests",
    "│     ├── Create New Post",
    "│     ├── Create Comment on Post",
    "│     └── Create Todo Item",
    "│",
    "├── 📁 04 — PUT Requests",
    "│     ├── Update Post (Full Replace)",
    "│     └── Update User Data",
    "│",
    "├── 📁 05 — DELETE Requests",
    "│     ├── Delete Post by ID",
    "│     └── Delete Todo by ID",
    "│",
    "├── 📁 06 — Negative Testing",
    "│     ├── GET Non-existent Resource (404)",
    "│     ├── POST with Empty Body (400)",
    "│     ├── PUT with Invalid ID (404)",
    "│     ├── Wrong HTTP Method (405)",
    "│     └── Malformed JSON Body",
    "│",
    "└── 📁 07 — Chained Requests (E2E Flow)",
    "      ├── Step 1: Create Post → Save ID",
    "      ├── Step 2: GET Created Post → Validate",
    "      ├── Step 3: Update Post → Verify",
    "      └── Step 4: Delete Post → Confirm",
  ]),
  spacer(160),
);

// ── 6. TEST SCRIPTS ────────────────────────────────────────────────────────
p(
  h1("6. Postman Test Scripts"),
  h2("6.1 JSON Schema Validation"),
  codeBlock([
    "const schema = {",
    '  type: "object",',
    '  required: ["userId", "id", "title", "body"],',
    "  properties: {",
    '    userId: { type: "integer", minimum: 1 },',
    '    id:     { type: "integer", minimum: 1 },',
    '    title:  { type: "string",  minLength: 1 },',
    '    body:   { type: "string",  minLength: 1 },',
    "  },",
    '  additionalProperties: false',
    "};",
    "",
    "pm.test('Response matches JSON schema', () => {",
    "    pm.response.to.have.jsonSchema(schema);",
    "});",
  ]),
  spacer(80),
  h2("6.2 Response Time & Header Validation"),
  codeBlock([
    "// Response time SLA",
    "pm.test('Response time is within SLA (< 1500ms)', () => {",
    "    pm.expect(pm.response.responseTime).to.be.below(1500);",
    "});",
    "",
    "// CORS & Cache headers",
    "pm.test('Access-Control-Allow-Origin present', () => {",
    "    pm.response.to.have.header('Access-Control-Allow-Origin');",
    "});",
    "",
    "// Pragma / Cache-Control",
    "pm.test('No sensitive caching header', () => {",
    "    const cc = pm.response.headers.get('Cache-Control') || '';",
    "    pm.expect(cc).to.not.include('public');",
    "});",
  ]),
  spacer(80),
  h2("6.3 Environment Variable Chaining"),
  codeBlock([
    "// Pre-request script — set dynamic values",
    "const timestamp = new Date().getTime();",
    "pm.environment.set('dynamicTitle', 'Test Post ' + timestamp);",
    "pm.environment.set('testUserId', Math.floor(Math.random() * 10) + 1);",
    "",
    "// Post-response — save for next request in chain",
    "if (pm.response.code === 201) {",
    "    const post = pm.response.json();",
    "    pm.environment.set('createdPostId', post.id);",
    "    pm.environment.set('createdAt', new Date().toISOString());",
    "}",
  ]),
  spacer(160),
);

// ── 7. AUTHENTICATION ──────────────────────────────────────────────────────
p(
  h1("7. Authentication Testing"),
  h2("7.1 Bearer Token — Valid Request"),
  codeBlock([
    "// Header setup:",
    "Authorization: Bearer eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9...",
    "Content-Type: application/json",
    "",
    "// Test script:",
    "pm.test('Authenticated request returns 200', () => {",
    "    pm.response.to.have.status(200);",
    "});",
    "pm.test('Token accepted — no 401 error', () => {",
    "    pm.expect(pm.response.code).to.not.eql(401);",
    "});",
  ]),
  spacer(80),
  h2("7.2 Invalid Token — Negative Auth Test"),
  codeBlock([
    "// Header setup:",
    "Authorization: Bearer INVALID_TOKEN_HERE",
    "",
    "// Test script:",
    "pm.test('Invalid token returns 401', () => {",
    "    pm.response.to.have.status(401);",
    "});",
    "pm.test('Error message present', () => {",
    "    const body = pm.response.json();",
    "    pm.expect(body).to.have.property('error');",
    "});",
  ]),
  spacer(80),
  h2("7.3 Missing Token — Unauthorized Access"),
  codeBlock([
    "// No Authorization header sent",
    "",
    "pm.test('Missing token returns 401 or 403', () => {",
    "    pm.expect([401, 403]).to.include(pm.response.code);",
    "});",
  ]),
  spacer(160),
);

// ── 8. NEGATIVE TESTING ────────────────────────────────────────────────────
p(
  h1("8. Negative Testing Scenarios"),
  spacer(60),
  dataTable(
    ["Test ID", "Scenario", "Input", "Expected Status", "Validation"],
    [
      ["NEG-001", "Non-existent resource", "GET /posts/9999", "404 Not Found", "Empty object {}"],
      ["NEG-002", "Empty request body on POST", "POST /posts body={}", "400 Bad Request", "Error message in body"],
      ["NEG-003", "Wrong HTTP method", "GET /posts with DELETE method", "405 Method Not Allowed", "Allow header present"],
      ["NEG-004", "Malformed JSON", "POST body: {title: MISSING QUOTES}", "400 Bad Request", "Parse error returned"],
      ["NEG-005", "Invalid data type", "POST userId: 'not-a-number'", "400/422 Unprocessable", "Validation error message"],
      ["NEG-006", "Missing required field", "POST without title field", "400 Bad Request", "Field required error"],
      ["NEG-007", "Extremely large payload", "POST body > 10MB string", "413/400", "Payload too large"],
      ["NEG-008", "SQL injection in param", "GET /posts/1; DROP TABLE", "400 or sanitized response", "No server error"],
    ],
    [1000, 2200, 2000, 1600, 2560]
  ),
  spacer(80),
  h2("8.1 Negative Test Script — 404 Not Found"),
  codeBlock([
    "pm.test('Non-existent resource returns 404', () => {",
    "    pm.response.to.have.status(404);",
    "});",
    "",
    "pm.test('404 response body is empty or has error', () => {",
    "    const body = pm.response.json();",
    "    // JSONPlaceholder returns {} for 404",
    "    pm.expect(body).to.be.an('object');",
    "});",
    "",
    "pm.test('Response time still acceptable on 404', () => {",
    "    pm.expect(pm.response.responseTime).to.be.below(2000);",
    "});",
  ]),
  spacer(160),
);

// ── 9. BUG REPORTS ────────────────────────────────────────────────────────
p(
  h1("9. Bug Reporting — Sample Reports"),
  spacer(80),
  dataTable(
    ["Field", "Bug Report #1 — BUG-001"],
    [
      ["Bug ID", "BUG-001"],
      ["Title", "POST /posts returns 500 instead of 400 for empty payload"],
      ["Severity", "High"],
      ["Priority", "P1 — Must Fix"],
      ["Environment", "Production — v2.1.0"],
      ["Reported By", "QA Engineer"],
      ["Date", "2025-01-15"],
      ["Steps to Reproduce", "1. Open Postman  2. POST to /posts  3. Send empty body {}  4. Observe response"],
      ["Expected Result", "400 Bad Request with validation error message"],
      ["Actual Result", "500 Internal Server Error — NullPointerException in logs"],
      ["Status", "Open — Assigned to Dev Team"],
    ],
    [2500, 6860]
  ),
  spacer(80),
  dataTable(
    ["Field", "Bug Report #2 — BUG-002"],
    [
      ["Bug ID", "BUG-002"],
      ["Title", "GET /posts response time exceeds 3000ms during peak hours"],
      ["Severity", "Medium"],
      ["Priority", "P2 — Should Fix"],
      ["Environment", "Staging — v2.1.0"],
      ["Reported By", "QA Automation Engineer"],
      ["Steps to Reproduce", "1. Run Collection Runner with 10 iterations  2. Observe responseTime in test results"],
      ["Expected Result", "Response time < 2000ms per agreed SLA"],
      ["Actual Result", "Average response time: 3450ms on 8 of 10 runs"],
      ["Status", "In Progress — Performance team investigating"],
    ],
    [2500, 6860]
  ),
  spacer(160),
);

// ── 10. TEST CASES ────────────────────────────────────────────────────────
p(
  h1("10. Test Case Documentation"),
  spacer(60),
  dataTable(
    ["TC ID", "Scenario", "Steps", "Expected Result", "Status"],
    [
      ["TC-GET-001", "GET all posts — status code", "Send GET /posts", "200 OK", "Pass"],
      ["TC-GET-002", "GET all posts — array length", "Parse JSON, count items", "Array of 100", "Pass"],
      ["TC-GET-003", "GET single post — schema", "GET /posts/1, validate fields", "id, userId, title, body present", "Pass"],
      ["TC-GET-004", "GET single post — ID match", "GET /posts/5, check id==5", "id equals 5", "Pass"],
      ["TC-POST-001", "POST create — status 201", "POST /posts with valid body", "201 Created", "Pass"],
      ["TC-POST-002", "POST create — ID returned", "Parse response JSON", "id = 101", "Pass"],
      ["TC-POST-003", "POST create — title echoed", "Compare sent vs received title", "Titles match", "Pass"],
      ["TC-PUT-001", "PUT update — status 200", "PUT /posts/1 with full body", "200 OK", "Pass"],
      ["TC-PUT-002", "PUT update — field updated", "Verify title in response", "Updated title present", "Pass"],
      ["TC-DEL-001", "DELETE — status 200", "DELETE /posts/1", "200 OK", "Pass"],
      ["TC-DEL-002", "DELETE — empty body", "Parse response", "Empty object {}", "Pass"],
      ["TC-NEG-001", "Invalid ID — 404", "GET /posts/9999", "404 Not Found", "Pass"],
      ["TC-NEG-002", "Empty POST body", "POST /posts body={}", "400 Bad Request", "Fail"],
      ["TC-NEG-003", "Wrong HTTP method", "PATCH /posts using DELETE", "405 Not Allowed", "Pass"],
    ],
    [1200, 2400, 2400, 2100, 1260]
  ),
  spacer(160),
);

// ── 11. AUTOMATION ────────────────────────────────────────────────────────
p(
  h1("11. API Automation with Newman"),
  h2("11.1 Install Newman"),
  codeBlock([
    "# Install Newman globally",
    "npm install -g newman",
    "",
    "# Install HTML reporter",
    "npm install -g newman-reporter-htmlextra",
  ]),
  spacer(80),
  h2("11.2 Run Collection via CLI"),
  codeBlock([
    "# Basic run",
    "newman run postman_collection.json \\",
    "  --environment postman_environment.json \\",
    "  --reporters cli,htmlextra \\",
    "  --reporter-htmlextra-export reports/test-report.html",
    "",
    "# Run specific folder only",
    "newman run postman_collection.json \\",
    "  --folder 'GET Requests' \\",
    "  --environment postman_environment.json",
    "",
    "# Parallel execution with iterations",
    "newman run postman_collection.json \\",
    "  --iteration-count 3 \\",
    "  --delay-request 500 \\",
    "  --environment postman_environment.json",
  ]),
  spacer(80),
  h2("11.3 GitHub Actions CI/CD Pipeline"),
  codeBlock([
    "# .github/workflows/api-tests.yml",
    "name: API Test Suite",
    "on:",
    "  push:",
    "    branches: [main, develop]",
    "  pull_request:",
    "    branches: [main]",
    "  schedule:",
    "    - cron: '0 9 * * 1-5'   # Daily at 9 AM weekdays",
    "",
    "jobs:",
    "  api-tests:",
    "    runs-on: ubuntu-latest",
    "    steps:",
    "      - uses: actions/checkout@v3",
    "      - name: Setup Node.js",
    "        uses: actions/setup-node@v3",
    "        with:",
    "          node-version: '18'",
    "      - name: Install Newman",
    "        run: npm install -g newman newman-reporter-htmlextra",
    "      - name: Run API Tests",
    "        run: |",
    "          newman run postman_collection.json \\",
    "            --environment postman_environment.json \\",
    "            --reporters cli,htmlextra \\",
    "            --reporter-htmlextra-export reports/test-report.html",
    "      - name: Upload Report",
    "        uses: actions/upload-artifact@v3",
    "        with:",
    "          name: api-test-report",
    "          path: reports/",
  ]),
  spacer(160),
);

// ── 12. PROJECT STRUCTURE ────────────────────────────────────────────────
p(
  h1("12. Project Folder Structure (GitHub)"),
  codeBlock([
    "rest-api-testing-postman/",
    "│",
    "├── 📁 collections/",
    "│     ├── REST_API_Testing_Portfolio.postman_collection.json",
    "│     └── Negative_Testing.postman_collection.json",
    "│",
    "├── 📁 environments/",
    "│     ├── dev_environment.postman_environment.json",
    "│     └── staging_environment.postman_environment.json",
    "│",
    "├── 📁 reports/",
    "│     ├── test-report.html         # Newman HTML report",
    "│     └── test-summary.json        # Machine-readable results",
    "│",
    "├── 📁 screenshots/",
    "│     ├── get_all_posts.png",
    "│     ├── post_create.png",
    "│     ├── delete_200.png",
    "│     └── newman_report.png",
    "│",
    "├── 📁 docs/",
    "│     ├── test-cases.md            # All test cases in Markdown",
    "│     ├── bug-reports.md           # Sample bug reports",
    "│     └── api-reference.md         # API endpoint reference",
    "│",
    "├── 📁 .github/",
    "│     └── workflows/",
    "│           └── api-tests.yml      # GitHub Actions pipeline",
    "│",
    "├── package.json                   # Newman dependency",
    "├── .gitignore",
    "└── README.md",
  ]),
  spacer(160),
);

// ── 13. README ────────────────────────────────────────────────────────────
p(
  h1("13. README.md Content"),
  codeBlock([
    "# 🚀 REST API Testing & Validation Using Postman",
    "",
    "[![API Tests](https://github.com/<username>/rest-api-testing/actions/",
    "  workflows/api-tests.yml/badge.svg)](https://github.com/...)",
    "[![Newman](https://img.shields.io/badge/Newman-6.x-orange)]",
    "[![License: MIT](https://img.shields.io/badge/License-MIT-blue)]",
    "",
    "## 📖 Project Description",
    "A complete QA portfolio project demonstrating professional REST API",
    "testing skills using Postman and Newman. Covers functional, regression,",
    "negative, schema, and security testing on JSONPlaceholder API.",
    "",
    "## ✅ Features",
    "- 50+ test cases across GET, POST, PUT, DELETE",
    "- JavaScript test scripts (status, schema, time, headers)",
    "- Automated Newman CLI execution",
    "- CI/CD integration with GitHub Actions",
    "- HTML test reports via newman-reporter-htmlextra",
    "- Environment variable management (dev/staging)",
    "- Chained requests (end-to-end CRUD flow)",
    "- Negative & security testing scenarios",
    "",
    "## 🛠️ Installation",
    "git clone https://github.com/<username>/rest-api-testing-postman.git",
    "cd rest-api-testing-postman",
    "npm install",
    "",
    "## ▶️ How to Run Tests",
    "# Via Postman UI: Import collection + environment, click Run",
    "# Via Newman CLI:",
    "npm test",
    "# or directly:",
    "newman run collections/REST_API_Testing_Portfolio.postman_collection.json \\",
    "  --environment environments/dev_environment.postman_environment.json \\",
    "  --reporters htmlextra",
    "",
    "## 📊 Skills Demonstrated",
    "API Testing | Postman | Newman | JavaScript | JSON | HTTP | CI/CD",
    "Test Design | Bug Reporting | Schema Validation | Regression Testing",
  ]),
  spacer(160),
);

// ── 14. RESUME BULLETS ────────────────────────────────────────────────────
p(
  h1("14. ATS-Friendly Resume Description"),
  h2("Project Title for Resume"),
  para([bold("REST API Testing and Validation Using Postman", 22, C.navy), run("  |  Personal QA Portfolio Project  |  2024", { size: 20, color: C.gray3 })]),
  spacer(60),
  h3("Resume Bullet Points"),
  bullet("Designed and executed 50+ functional, regression, and negative test cases for RESTful APIs using Postman, achieving 95% test coverage across GET, POST, PUT, and DELETE endpoints"),
  bullet("Developed JavaScript test scripts within Postman for automated status code validation, JSON schema validation, response time SLA checks, and response body field verification"),
  bullet("Built and maintained Postman collection with environment variables and dynamic chained requests, enabling end-to-end CRUD test automation across dev and staging environments"),
  bullet("Automated test execution using Newman CLI integrated with GitHub Actions CI/CD pipeline, enabling daily scheduled regression runs with HTML report generation"),
  bullet("Conducted security testing for authentication flows including Bearer token validation, unauthorized access (401/403), and missing token scenarios"),
  bullet("Documented 15+ negative test scenarios (invalid IDs, malformed JSON, wrong HTTP methods, empty payloads) and filed structured bug reports with severity, priority, and reproduction steps"),
  spacer(160),
);

// ── 15. INTERVIEW Q&A ─────────────────────────────────────────────────────
p(
  h1("15. Interview Questions & Answers"),
  spacer(60),
  dataTable(
    ["Question", "Answer"],
    [
      ["What is REST API?", "REST (Representational State Transfer) is an architectural style for APIs that uses HTTP methods. It is stateless, cacheable, and uses standard verbs: GET, POST, PUT, PATCH, DELETE."],
      ["Difference between PUT and PATCH?", "PUT replaces the entire resource (full update). PATCH applies a partial update — only the fields sent are modified."],
      ["What does status code 201 mean?", "201 Created — The request succeeded and a new resource was created. Typically returned by POST requests."],
      ["What is the purpose of negative testing?", "To verify the system handles invalid, unexpected, or boundary inputs gracefully without crashing — returning meaningful error messages."],
      ["What is regression testing in API context?", "Re-running existing test cases after a code change to ensure no previously passing tests now fail due to the new change."],
      ["How do you validate JSON schema in Postman?", "Use pm.response.to.have.jsonSchema(schema) in test scripts with a defined JSON Schema object specifying types and required fields."],
      ["What is Newman?", "Newman is the official CLI runner for Postman collections. It allows running collections from the terminal, CI/CD pipelines, and scheduled jobs."],
      ["How do chained requests work in Postman?", "Use pm.environment.set() in a test script to save a response value (like an ID), then reference it as {{variable}} in a subsequent request."],
      ["What is 401 vs 403?", "401 Unauthorized: No valid credentials provided. 403 Forbidden: Credentials are valid but the user lacks permission to access the resource."],
      ["How do you test for response time SLA?", "pm.expect(pm.response.responseTime).to.be.below(2000) — checks that the API responds within 2 seconds as per the SLA."],
    ],
    [3500, 5860]
  ),
  spacer(160),
);

// ── 16. GITHUB UPLOAD GUIDE ───────────────────────────────────────────────
p(
  h1("16. GitHub Upload Guide"),
  h2("Step-by-Step Instructions"),
  numbered("Export Postman Collection: File → Export → Collection v2.1 JSON"),
  numbered("Export Environment: Environments → ⋯ → Export → Save as JSON"),
  numbered("Create GitHub repo: github.com/new → Name: rest-api-testing-postman"),
  numbered("Clone locally: git clone https://github.com/<username>/rest-api-testing-postman.git"),
  numbered("Copy files into the project folder structure shown in Section 12"),
  numbered("Stage and commit: git add .  →  git commit -m 'Initial: Add Postman collection and test docs'"),
  numbered("Push: git push origin main"),
  numbered("Add README, topics (postman, api-testing, qa, newman), and a repository description"),
  numbered("Take screenshots of Postman test runs and add to /screenshots/ folder"),
  numbered("Enable GitHub Actions by pushing the workflow YAML file"),
  spacer(160),
);

// ── 17. ADVANCED ENHANCEMENTS ─────────────────────────────────────────────
p(
  h1("17. Advanced Enhancements"),
  spacer(60),
  dataTable(
    ["Enhancement", "Tool / Technology", "Value Added to Portfolio"],
    [
      ["Newman HTML Reports", "newman-reporter-htmlextra", "Visual test reports with pass/fail charts"],
      ["CI/CD Integration", "GitHub Actions", "Automated test runs on every code push"],
      ["Jenkins Pipeline", "Jenkins + Newman", "Enterprise-grade pipeline for Cisco/TCS roles"],
      ["API Monitoring", "Postman Monitors", "Schedule tests every 30 min, get email alerts"],
      ["Data-Driven Testing", "Newman + CSV/JSON data files", "Run same tests with multiple data sets"],
      ["Contract Testing", "Pact.io", "Consumer-driven contract testing between services"],
      ["Performance Testing", "k6 or Apache JMeter", "Load testing the same API endpoints"],
      ["API Mocking", "Postman Mock Servers", "Test against mocked APIs before backend is ready"],
    ],
    [2500, 2500, 4360]
  ),
  spacer(80),
  h2("Jenkins Pipeline Script"),
  codeBlock([
    "pipeline {",
    "    agent any",
    "    stages {",
    "        stage('Install Newman') {",
    "            steps { sh 'npm install -g newman newman-reporter-htmlextra' }",
    "        }",
    "        stage('Run API Tests') {",
    "            steps {",
    "                sh '''newman run collections/REST_API_Testing_Portfolio.postman_collection.json \\",
    "                      --environment environments/dev_environment.postman_environment.json \\",
    "                      --reporters htmlextra \\",
    "                      --reporter-htmlextra-export reports/report.html'''",
    "            }",
    "        }",
    "        stage('Publish Report') {",
    "            steps { publishHTML([reportDir: 'reports', reportFiles: 'report.html']) }",
    "        }",
    "    }",
    "    post {",
    "        failure { emailext subject: 'API Tests FAILED', body: 'Check Jenkins report.' }",
    "    }",
    "}",
  ]),
  spacer(200),
);

// ══════════════════════════════════════════════════════════════════════════
//  BUILD DOCUMENT
// ══════════════════════════════════════════════════════════════════════════
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        },{
          level: 1, format: LevelFormat.BULLET, text: "◦", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } }
        }]
      },
      {
        reference: "numbers",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 20 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: C.white },
        paragraph: { spacing: { before: 480, after: 240 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: C.navy },
        paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, font: "Arial", color: C.blue },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 }
      }
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          children: [
            run("REST API Testing & Validation Using Postman", { bold: true, size: 18, color: C.navy }),
            run("   |   QA Portfolio Project   |   JSONPlaceholder API", { size: 18, color: C.gray3 }),
          ],
          border: { bottom: { style: BorderStyle.SINGLE, size: 3, color: C.steel } },
          spacing: { before: 0, after: 120 },
        })]
      })
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          children: [
            run("Cisco • Accenture • TCS • Capgemini • Deloitte  |  Software Test Engineer Portfolio  |  Page ", { size: 16, color: C.gray3 }),
            new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 16, color: C.navy }),
          ],
          border: { top: { style: BorderStyle.SINGLE, size: 2, color: C.gray4 } },
          spacing: { before: 120, after: 0 },
          alignment: AlignmentType.CENTER,
        })]
      })
    },
    children,
  }]
});

Packer.toBuffer(doc).then(buf => {
fs.writeFileSync('REST_API_Testing_Postman_Portfolio.docx', buf);
  console.log('Done!');
}).catch(console.error);
