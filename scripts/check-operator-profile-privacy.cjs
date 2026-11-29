"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const source = fs.readFileSync("squad-operator-profile.js","utf8");
const anchor = /\}\)\(\);\s*$/;
assert.match(source, anchor);
const sandbox = {
  window: {},
  document: {readyState:"loading",addEventListener(){}},
  currentUser: {uid:"u1",email:"a@example.invalid",emailVerified:true,displayName:"Mario Rossi"},
  platformUsers: [{uid:"u1",email:"a@example.invalid",displayName:"Mario Rossi"}],
  canManageData: ()=>false
};
vm.createContext(sandbox);
vm.runInContext(source.replace(anchor,
  "window.__profileTest = {isCurrentOperator,findLinkedAccount,currentAuthProfile,isManager,fieldMarkup,safeHref,formatDate,splitOperatorNames,matchNameScore};})();"),sandbox);
const t=sandbox.window.__profileTest;
assert.equal(t.isCurrentOperator({linkedUserId:"u1"},null),true);
assert.equal(t.isCurrentOperator({email:"a@example.invalid"},null),true);
assert.equal(t.isCurrentOperator({linkedUserId:"u2"}, {uid:"u1"}),false);
assert.equal(t.isCurrentOperator(null,{uid:"u1"}),false);
assert.equal(t.findLinkedAccount({nomeCompleto:"Mario Rossi"},"Mario Rossi"),null);
assert.equal(t.currentAuthProfile({nomeCompleto:"Mario Rossi"},"Mario Rossi"),null);
sandbox.currentUser.emailVerified=false;
assert.equal(t.isCurrentOperator({email:"a@example.invalid"},null),false);
assert.equal(t.isManager(),false);
sandbox.canManageData=()=>true;
assert.equal(t.isManager(),true);
assert.match(source,/const privateFields = showPrivate \?/);
assert.ok(!fs.existsSync("operator-profile-feature.js"));
assert.ok(!fs.existsSync("operator-profile-feature.css"));
assert.match(fs.readFileSync("header-menu-runtime.js","utf8"),/squad-operator-profile\.js/);
assert.equal(t.formatDate("1990-04-15"), "15/04/1990");
assert.equal(t.matchNameScore("Mario Rossi", "Rossi Mario"), 96);
assert.deepEqual(Array.from(t.splitOperatorNames("Mario Rossi, Luca Bianchi")), ["Mario Rossi", "Luca Bianchi"]);
assert.equal(t.safeHref("phone", "+39 123 456"), "tel:+39123456");
assert.equal(t.safeHref("email", "a@example.invalid"), "mailto:a%40example.invalid");
assert.equal(t.safeHref("unknown", "javascript:alert(1)"), "");
const markup = t.fieldMarkup("Nome", '<img src=x onerror=alert(1)>');
assert.ok(markup.includes("&lt;img"));
assert.ok(!markup.includes("<img"));
assert.match(source,/ROOT_SELECTORS = \["#squadre-lista", "#snow-squadre-lista"\]/);
console.log("PASS: synthetic team names, birth date, contact links, escaped markup and snow team integration.");
console.log("PASS: explicit identity, verified email, private fields and single profile module.");
