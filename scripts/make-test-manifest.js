/*
 * Tạo manifest thử (manifest-hsk-test.xml) trỏ tới bản build thử trên gh-pages/hsk-test/,
 * với Id và tên tab riêng để cài song song với add-in đang dùng.
 *
 *   node scripts/make-test-manifest.js
 */
"use strict";
const fs = require("fs");
const path = require("path");

const root = path.join(__dirname, "..");
const BASE = "https://dbao8425.github.io/Thesis-Support-Tool-for-Word-macOS-_VN/";
let s = fs.readFileSync(path.join(root, "manifest.xml"), "utf8");

s = s.split(BASE).join(BASE + "hsk-test/");
s = s.replace(/<Id>[^<]+<\/Id>/, "<Id>6f1c2e7a-4b8d-4f3e-9a51-2d7c0b9e8a14</Id>");
s = s.replace(/<DisplayName DefaultValue="([^"]*)"/, '<DisplayName DefaultValue="$1 (thử HSK)"');
s = s.replace('id="ThesisTab.Label" DefaultValue="Duy Bảo"', 'id="ThesisTab.Label" DefaultValue="Duy Bảo (thử)"');
s = s.replace(/<CustomTab id="ThesisTab">/, '<CustomTab id="ThesisTabTest">');
s = s.replace(/<Group id="ThesisGroup">/, '<Group id="ThesisGroupTest">');

fs.writeFileSync(path.join(root, "manifest-hsk-test.xml"), s);
console.log("Đã ghi manifest-hsk-test.xml");
