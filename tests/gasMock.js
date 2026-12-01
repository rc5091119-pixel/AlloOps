/**
 * Faithful in-memory mock of Google Apps Script services for local Node.js testing.
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');

class MockRange {
  constructor(sheet, row, col, numRows = 1, numCols = 1) {
    this.sheet = sheet;
    this.row = row;
    this.col = col;
    this.numRows = numRows;
    this.numCols = numCols;
  }
  getRow() { return this.row; }
  getLastRow() { return this.row + this.numRows - 1; }
  getColumn() { return this.col; }
  getLastColumn() { return this.col + this.numCols - 1; }
  getSheet() { return this.sheet; }
  getValue() { return this.sheet._getCell(this.row, this.col); }
  setValue(val) {
    this.sheet._setCell(this.row, this.col, val);
    return this;
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c));
      }
      out.push(rowArr);
    }
    return out;
  }
  setValues(values) {
    for (let r = 0; r < values.length; r++) {
      for (let c = 0; c < values[r].length; c++) {
        this.sheet._setCell(this.row + r, this.col + c, values[r][c]);
      }
    }
    return this;
  }
  clearContent() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._setCell(this.row + r, this.col + c, '');
      }
    }
    return this;
  }
  clearDataValidations() {
    if (!this.sheet._checkboxes) this.sheet._checkboxes = {};
    if (!this.sheet._validations) this.sheet._validations = {};
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const key = (this.row + r) + ':' + (this.col + c);
        delete this.sheet._checkboxes[key];
        delete this.sheet._validations[key];
      }
    }
    return this;
  }
  removeCheckboxes() {
    if (!this.sheet._checkboxes) this.sheet._checkboxes = {};
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        delete this.sheet._checkboxes[(this.row + r) + ':' + (this.col + c)];
      }
    }
    return this;
  }
  setDataValidation(rule) {
    if (!this.sheet._validations) this.sheet._validations = {};
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._validations[(this.row + r) + ':' + (this.col + c)] = rule;
      }
    }
    return this;
  }
  getDataValidation() {
    return (this.sheet._validations && this.sheet._validations[this.row + ':' + this.col]) || null;
  }
  insertCheckboxes() {
    if (!this.sheet._checkboxes) this.sheet._checkboxes = {};
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._checkboxes[(this.row + r) + ':' + (this.col + c)] = true;
      }
    }
    return this;
  }
  hasCheckbox() {
    return !!(this.sheet._checkboxes && this.sheet._checkboxes[this.row + ':' + this.col]);
  }
  _setFmt(prop, val) {
    if (!this.sheet._formats) this.sheet._formats = {};
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        const key = (this.row + r) + ':' + (this.col + c);
        if (!this.sheet._formats[key]) this.sheet._formats[key] = {};
        this.sheet._formats[key][prop] = val;
      }
    }
    return this;
  }
  _getFmt(prop, defVal) {
    const cell = this.sheet._formats && this.sheet._formats[this.row + ':' + this.col];
    return (cell && cell[prop] !== undefined) ? cell[prop] : defVal;
  }
  clearFormat() {
    if (!this.sheet._formats) this.sheet._formats = {};
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        delete this.sheet._formats[(this.row + r) + ':' + (this.col + c)];
      }
    }
    return this;
  }
  setBackground(v) { return this._setFmt('background', v); }
  getBackground() { return this._getFmt('background', '#FFFFFF'); }
  setFontColor(v) { return this._setFmt('fontColor', v); }
  getFontColor() { return this._getFmt('fontColor', '#000000'); }
  setFontWeight(v) { return this._setFmt('fontWeight', v); }
  getFontWeight() { return this._getFmt('fontWeight', 'normal'); }
  setFontSize(v) { return this._setFmt('fontSize', v); }
  getFontSize() { return this._getFmt('fontSize', 10); }
  setFontStyle(v) { return this._setFmt('fontStyle', v); }
  getFontStyle() { return this._getFmt('fontStyle', 'normal'); }
  setWrap(v) { return this._setFmt('wrap', !!v); }
  setHorizontalAlignment(v) { return this._setFmt('hAlign', v); }
  setVerticalAlignment(v) { return this._setFmt('vAlign', v); }
  setNumberFormat(v) { return this._setFmt('numberFormat', v); }
}

class MockSheet {
  constructor(name, parent) {
    this.name = name;
    this.parent = parent;
    this.rows = [];
  }
  getName() { return this.name; }
  getParent() { return this.parent; }
  getLastRow() {
    for (let r = this.rows.length - 1; r >= 0; r--) {
      if (this.rows[r] && this.rows[r].some((v) => v !== '' && v !== null && v !== undefined)) {
        return r + 1;
      }
    }
    return 0;
  }
  getMaxRows() { return Math.max(this.rows.length, 100); }
  _getCell(r, c) {
    const row = this.rows[r - 1];
    if (!row) return '';
    return row[c - 1] === undefined ? '' : row[c - 1];
  }
  _setCell(r, c, val) {
    while (this.rows.length < r) this.rows.push([]);
    const row = this.rows[r - 1];
    while (row.length < c) row.push('');
    row[c - 1] = val;
  }
  getRange(rowOrA1, col, numRows, numCols) {
    if (typeof rowOrA1 === 'string') {
      const parsed = parseA1Range(rowOrA1);
      return new MockRange(this, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
    }
    return new MockRange(this, rowOrA1, col, numRows || 1, numCols || 1);
  }
  getDataRange() {
    const lastRow = Math.max(this.getLastRow(), 1);
    let maxCol = 1;
    for (let r = 0; r < lastRow; r++) {
      if (this.rows[r]) maxCol = Math.max(maxCol, this.rows[r].length);
    }
    return new MockRange(this, 1, 1, lastRow, maxCol);
  }
  appendRow(arr) {
    const nextRow = this.getLastRow() + 1;
    for (let c = 0; c < arr.length; c++) {
      this._setCell(nextRow, c + 1, arr[c]);
    }
    return this;
  }
  deleteRow(rowIndex) {
    if (rowIndex >= 1 && rowIndex <= this.rows.length) {
      this.rows.splice(rowIndex - 1, 1);
    }
  }
  setFrozenRows() {}
  setConditionalFormatRules(rules) { this._condRules = (rules || []).slice(); }
  getConditionalFormatRules() { return (this._condRules || []).slice(); }
  clearConditionalFormatRules() { this._condRules = []; }
  setColumnWidth() {}
}

function parseA1(cell) {
  const m = /^([A-Z]+)(\d+)$/i.exec(cell.trim());
  if (!m) throw new Error('Invalid A1: ' + cell);
  let col = 0;
  const letters = m[1].toUpperCase();
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return { row: parseInt(m[2], 10), col };
}

function parseA1Range(a1) {
  const parts = a1.split(':');
  const start = parseA1(parts[0]);
  if (parts.length === 1) {
    return { row: start.row, col: start.col, numRows: 1, numCols: 1 };
  }
  const end = parseA1(parts[1]);
  return {
    row: start.row,
    col: start.col,
    numRows: end.row - start.row + 1,
    numCols: end.col - start.col + 1
  };
}

class MockSpreadsheet {
  constructor(url = 'https://docs.google.com/spreadsheets/d/mock-alloops', id = 'mock-alloops-id') {
    this.sheets = {};
    this.url = url;
    this.id = id;
    this.toasts = [];
  }
  getSheetByName(name) { return this.sheets[name] || null; }
  insertSheet(name) {
    const s = new MockSheet(name, this);
    this.sheets[name] = s;
    return s;
  }
  getId() { return this.id; }
  setId(id) { this.id = id; }
  getUrl() { return this.url; }
  toast(msg, title) { this.toasts.push({ msg, title }); }
}

function createGasContext(options = {}) {
  const ss = new MockSpreadsheet(
    options.spreadsheetUrl || 'https://docs.google.com/spreadsheets/d/mock-alloops',
    options.spreadsheetId || 'mock-alloops-id'
  );
  const sentEmails = [];
  const driveFiles = {};
  const createdMenus = [];
  const alerts = [];
  const makeMockMenu = (title) => {
    const m = { title, items: [], subMenus: [] };
    m.addItem = (label, fn) => { m.items.push({ label, fn }); return m; };
    m.addSeparator = () => { m.items.push({ separator: true }); return m; };
    m.addSubMenu = (sub) => { m.subMenus.push(sub); return m; };
    m.addToUi = () => { createdMenus.push(m); return m; };
    return m;
  };
  const driveFolders = {
    'folder-default': {
      id: 'folder-default',
      name: 'AlloOps_Evidence',
      getId: () => 'folder-default',
      createFile: (blob) => {
        const id = 'file-' + (Object.keys(driveFiles).length + 1);
        const f = {
          id,
          name: blob.name,
          mimeType: blob.mimeType,
          bytes: blob.bytes,
          access: null,
          viewers: [],
          getId: () => id,
          getUrl: () => 'https://drive.google.com/file/d/' + id + '/view',
          setSharing: (acc) => { f.access = acc; },
          addViewer: (email) => {
            if (shareShouldFail) throw new Error('Drive sharing permission denied');
            f.viewers.push(email);
          }
        };
        driveFiles[id] = f;
        return f;
      }
    }
  };

  let activeUserEmail = options.activeUserEmail !== undefined ? options.activeUserEmail : 'system/anonymous';
  let mailFailCount = 0;
  let mailQuota = options.mailQuota !== undefined ? options.mailQuota : 100;
  let lockShouldFail = false;
  let shareShouldFail = false;
  const scriptProps = {};
  const triggers = [];
  const lockState = { isLocked: false, acquireCount: 0, releaseCount: 0, nestedViolation: false };

  const sandbox = {
    console,
    Date,
    RegExp,
    Math,
    JSON,
    Error,
    parseInt,
    isNaN,
    String,
    Array,
    Object,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getUi: () => ({
        createMenu: (title) => makeMockMenu(title),
        alert: (msg) => { alerts.push(msg); }
      }),
      newDataValidation: () => ({
        requireValueInList: (vals) => ({
          setAllowInvalid: () => ({ build: () => ({ values: vals }) })
        }),
        requireDate: () => ({
          setAllowInvalid: () => ({ build: () => ({ type: 'DATE' }) })
        })
      }),
      newConditionalFormatRule: null
    },
    DriveApp: {
      Access: { PRIVATE: 'PRIVATE' },
      Permission: { NONE: 'NONE' },
      getFolderById: (id) => {
        if (!driveFolders[id]) throw new Error('Folder not found');
        return driveFolders[id];
      },
      getFoldersByName: () => {
        throw new Error('Specified permissions are not sufficient to call DriveApp.getFoldersByName.');
      },
      createFolder: (name) => {
        const id = 'folder-' + (Object.keys(driveFolders).length + 1);
        driveFolders[id] = { ...driveFolders['folder-default'], id, name, getId: () => id };
        return driveFolders[id];
      },
      createFile: (blob) => driveFolders['folder-default'].createFile(blob)
    },
    Drive: {
      Files: {
        get: (id) => {
          if (!driveFolders[id]) throw new Error('File not found');
          return { id: driveFolders[id].id, name: driveFolders[id].name, trashed: false };
        },
        list: (opts) => {
          const matches = Object.values(driveFolders).filter((f) => opts && opts.q && opts.q.includes(f.name));
          return { files: matches.map((f) => ({ id: f.id, name: f.name })) };
        },
        create: (resource, mediaBlob) => {
          if (resource && resource.mimeType === 'application/vnd.google-apps.folder') {
            const id = 'folder-' + (Object.keys(driveFolders).length + 1);
            driveFolders[id] = { ...driveFolders['folder-default'], id, name: resource.name, getId: () => id };
            return { id, name: resource.name };
          }
          const parentId = (resource && resource.parents && resource.parents[0]) || 'folder-default';
          const folder = driveFolders[parentId] || driveFolders['folder-default'];
          const f = folder.createFile({
            name: (resource && resource.name) || (mediaBlob && mediaBlob.name),
            mimeType: mediaBlob && mediaBlob.mimeType,
            bytes: mediaBlob && mediaBlob.bytes
          });
          f.access = 'PRIVATE';
          return { id: f.getId(), webViewLink: f.getUrl() };
        }
      },
      Permissions: {
        create: (perm, fileId) => {
          if (shareShouldFail) throw new Error('Drive sharing permission denied');
          if (driveFiles[fileId] && perm && perm.emailAddress) {
            driveFiles[fileId].viewers.push(perm.emailAddress);
          }
          return { id: 'perm-1' };
        }
      }
    },
    Utilities: {
      base64Decode: (b64) => Buffer.from(b64, 'base64'),
      newBlob: (bytes, mimeType, name) => ({ bytes, mimeType, name })
    },
    MailApp: {
      getRemainingDailyQuota: () => mailQuota,
      sendEmail: (opts) => {
        if (mailFailCount > 0) {
          mailFailCount--;
          throw new Error('Transient MailApp error');
        }
        sentEmails.push(opts);
        mailQuota = Math.max(0, mailQuota - 1);
      }
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => {
          if (lockShouldFail) return false;
          if (lockState.isLocked) {
            lockState.nestedViolation = true;
            return false;
          }
          lockState.isLocked = true;
          lockState.acquireCount++;
          return true;
        },
        releaseLock: () => {
          if (lockState.isLocked) {
            lockState.isLocked = false;
            lockState.releaseCount++;
          }
        }
      })
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (Object.prototype.hasOwnProperty.call(scriptProps, k) ? scriptProps[k] : null),
        setProperty: (k, v) => { scriptProps[k] = String(v); }
      }),
      getUserProperties: () => {
        const userKey = String(activeUserEmail || 'anonymous').trim().toLowerCase();
        if (!scriptProps.__userProps) scriptProps.__userProps = {};
        if (!scriptProps.__userProps[userKey]) scriptProps.__userProps[userKey] = {};
        const bag = scriptProps.__userProps[userKey];
        return {
          getProperty: (k) => (Object.prototype.hasOwnProperty.call(bag, k) ? bag[k] : null),
          setProperty: (k, v) => { bag[k] = String(v); }
        };
      }
    },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => {
        const idx = triggers.indexOf(t);
        if (idx !== -1) triggers.splice(idx, 1);
      },
      newTrigger: (fnName) => ({
        timeBased: () => ({
          everyMinutes: () => ({ create: () => triggers.push({ getHandlerFunction: () => fnName }) }),
          atHour: () => ({
            nearMinute: () => ({
              everyDays: () => ({
                inTimezone: () => ({ create: () => triggers.push({ getHandlerFunction: () => fnName }) })
              })
            })
          })
        })
      })
    },
    Session: {
      getActiveUser: () => ({
        getEmail: () => activeUserEmail === 'system/anonymous' ? '' : activeUserEmail
      })
    }
  };

  const context = vm.createContext(sandbox);
  const srcDir = path.join(__dirname, '..', 'src');
  const files = fs.readdirSync(srcDir).filter((f) => f.endsWith('.js')).sort();
  for (const file of files) {
    const code = fs.readFileSync(path.join(srcDir, file), 'utf8');
    vm.runInContext(code, context, { filename: file });
  }

  return {
    ctx: context,
    ss,
    sentEmails,
    driveFiles,
    lockState,
    scriptProps,
    triggers,
    createdMenus,
    alerts,
    setActiveUser: (email) => { activeUserEmail = email; },
    setMailFailCount: (n) => { mailFailCount = n; },
    setMailQuota: (q) => { mailQuota = q; },
    setLockShouldFail: (b) => { lockShouldFail = b; },
    setShareShouldFail: (b) => { shareShouldFail = b; }
  };
}

module.exports = { createGasContext };
