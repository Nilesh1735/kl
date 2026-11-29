import assert from "node:assert/strict";
import { test } from "node:test";
import { extractOtp } from "../src/otp.mjs";

const finds = [
  ["Your verification code is 4821", "4821"],
  ["Security code: 482913", "482913"],
  ["code:482913", "482913"],
  ["123456 is your Instagram code. Don't share it.", "123456"],
  ["Use 992133 to sign in to your account", "992133"],
  ["Use 9921 to sign in", "9921"],
  ["Your code is G-582913", "582913"],
  ["Your one-time passcode is 123 456", "123456"],
  ["Your code is ABC123", "ABC123"],
  [
    "Please use the following security code for the Microsoft account sh***@outlook.com.\n\nSecurity code: 330192\n\nIf you don't recognize the Microsoft account sh***@outlook.com, you can click here to remove your email address from that account.",
    "330192",
  ],
  ["Account ending in 4321. Your code: 556677", "556677"],
  ["Hi there,\n\n774411\n\nThanks", "774411"],
  ["Tu código es 889900", "889900"],
];

for (const [text, code] of finds) {
  test(`finds ${code} in: ${text.slice(0, 50)}`, () => {
    assert.equal(extractOtp(text)?.code, code);
  });
}

const ignores = [
  "Your order #123456 has shipped",
  "Order 123456 shipped today",
  "Sign-in attempt on Nov 29, 2026 at 10:42 PM",
  "Call us on 425-555-0100 to verify",
  "You were charged $1234 for your login plan",
  "Verify here: https://example.com/verify?id=123456",
  "Order number 12345678",
  "Save 50% with code SPRING",
  "Welcome to your new account",
  "",
];

for (const text of ignores) {
  test(`finds nothing in: ${text.slice(0, 50) || "(empty)"}`, () => {
    assert.equal(extractOtp(text), null);
  });
}
