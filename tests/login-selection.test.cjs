const assert = require('node:assert/strict');
const { readFileSync } = require('node:fs');
const path = require('node:path');
const html = readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const login = html.slice(html.indexOf('id="loginSection"'), html.indexOf('id="registerSection"'));
const loginHandler = html.slice(html.indexOf('async function handleLogin'), html.indexOf('async function doRegister'));
assert.doesNotMatch(login, /lgTadikaSearch|lgTadikaSuggest|lgSelInfo/);
assert.doesNotMatch(loginHandler, /autoReg\.lg\.selected|ยังไม่ได้เลือกศูนย์/);
assert.match(loginHandler, /clearTadikaSelection\(\)/);
assert.match(html, /id="tadikaSearch"/);
console.log('Login does not require a center; center selection is available after login.');

// รายชื่อสาธารณะต้องไม่พาข้อมูลส่วนบุคคลเข้ามาเก็บในเครื่อง
{
  const assert = require('node:assert/strict');
  const page = require('node:fs').readFileSync(require('node:path').join(__dirname, '../index.html'), 'utf8');
  const source = page.slice(page.indexOf('    const PRIVATE_FIELDS'), page.indexOf('    async function sendRequest('));
  const stripPrivate = new Function(source + 'return stripPrivate;')();
  assert.deepEqual(stripPrivate([{ id: '1', name: 'ก', head: 'x', phone: 'x', generalEducation: 'x', religiousEducation: 'x' }]), [{ id: '1', name: 'ก' }]);
  assert.match(page, /timestamp: h\.timestamp/);
  assert.match(page, /h\.canEdit === false/);
  console.log('Public list is stripped of personal fields.');
}
