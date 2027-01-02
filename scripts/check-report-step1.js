#!/usr/bin/env node
/**
 * Runs handleStep1 with stubbed Google services: which screen does the user
 * get for each verify response? Part of `npm test`.
 */
"use strict";
const assert = require("assert");
const fs = require("fs");
const path = require("path");
const vm = require("vm");

const ROOT = path.resolve(__dirname, "..");
const TRAINING_LINK = "training-link";

/** Chainable CardService stub that records card texts and opened URLs. */
function cardService(seen) {
  const chain = () => new Proxy({}, {
    get: (_, method) => {
      if (method === "then") return undefined; // not a promise: handleStep1's result is awaited
      return (...args) => {
        if (method === "setText") seen.texts.push(args[0]);
        if (method === "setUrl") seen.urls.push(args[0]);
        return chain();
      };
    },
  });
  // newX() builders are functions, enums such as TextButtonStyle are objects
  return new Proxy({}, { get: (_, name) => (/^[A-Z]/.test(name) ? chain() : chain) });
}

async function runStep1(verifyResponse, body = "") {
  const seen = { texts: [], urls: [] };
  const sandbox = {
    console: { log() {}, warn() {}, error() {} },
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: () => null }),
      getUserProperties: () => ({ getProperty: () => null, setProperty() {} }),
    },
    Session: { getActiveUser: () => ({ getEmail: () => "john@school.org" }), getActiveUserLocale: () => "en" },
    UrlFetchApp: { fetch() { throw new Error("no network in checks"); } },
    CardService: cardService(seen),
    Logger: { log() {} },
  };
  vm.createContext(sandbox);
  for (const f of fs.readdirSync(ROOT).filter((name) => name.endsWith(".gs")).sort()) {
    vm.runInContext(fs.readFileSync(path.join(ROOT, f), "utf8"), sandbox, { filename: f });
  }
  const html = body === TRAINING_LINK ? `https://${sandbox.env().trainingHost}/x` : body;
  sandbox.GmailApp = {
    getMessageById: () => ({
      getBody: () => html,
      getFrom: () => "Tonda <tonda@school.org>",
      getId: () => "gmail-1",
      getHeader: () => "<forward-id@mail.gmail.com>",
      getThread: () => ({ isInSpam: () => false }),
    }),
  };
  sandbox.initLocale = async () => {};
  sandbox.region = async () => ({ aws_region: "us-east-1" });
  sandbox.callErrorReportingApi = async () => {};
  sandbox.verifyDomain = async () => verifyResponse;
  await sandbox.handleStep1({ parameters: { messageId: "gmail-1" } });
  return {
    urls: seen.urls,
    showsMessage: seen.texts.includes(sandbox.MESSAGES.en.step1.sentToSomeoneElse),
    showsReportForm: seen.texts.includes(sandbox.MESSAGES.en.step1.selectPrompt),
  };
}

const noMatch = { messageExists: false, matchedBy: "none", campaignVersion: "v1", isV2Campaign: false, sentToSomeoneElse: false };
const v2Match = { messageExists: true, matchedId: "sim-id", campaignVersion: "v2", isV2Campaign: true, sentToSomeoneElse: false };

process.exitCode = 1; // cleared at the end, so a run that never finishes fails
(async () => {
  // a simulation sent to someone else (v2 or v1), even when its training link is still in the body
  for (const match of [v2Match, { ...v2Match, campaignVersion: "v1", isV2Campaign: false }]) {
    for (const body of ["", TRAINING_LINK]) {
      const r = await runStep1({ ...match, sentToSomeoneElse: true }, body);
      assert.deepStrictEqual(r, { urls: [], showsMessage: true, showsReportForm: false });
    }
  }

  // the user's own simulation still opens its report page
  let r = await runStep1(v2Match);
  assert.strictEqual(r.showsMessage, false);
  assert.strictEqual(r.urls.length, 1);
  assert.match(r.urls[0], /\/report\?messageid=sim-id&/);

  // a verify that predates the flag: same as today
  const { sentToSomeoneElse, ...olderVerify } = v2Match;
  assert.deepStrictEqual(await runStep1(olderVerify), r);

  // an ordinary email still gets the report form
  r = await runStep1(noMatch);
  assert.deepStrictEqual(r, { urls: [], showsMessage: false, showsReportForm: true });

  process.exitCode = 0;
  console.log("report step 1 checks passed");
})().catch((err) => {
  console.error(err);
  process.exit(1);
});
