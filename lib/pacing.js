'use strict';
const { sleep: realSleep } = require('./util');

/** Enforces a minimum interval between sends (delay and/or per-minute cap). */
class Pacer {
  constructor({ delayMs = 0, perMinute = 0, sleep = realSleep, now = () => Date.now() } = {}) {
    this.minIntervalMs = Math.max(
      Math.max(0, Number(delayMs) || 0),
      perMinute > 0 ? Math.ceil(60000 / perMinute) : 0,
    );
    this.sleep = sleep;
    this.now = now;
    this.lastSendAt = null;
  }
  async waitTurn() {
    if (this.minIntervalMs <= 0) { this.lastSendAt = this.now(); return 0; }
    const t = this.now();
    let waited = 0;
    if (this.lastSendAt != null) {
      waited = Math.max(0, this.lastSendAt + this.minIntervalMs - t);
      if (waited > 0) await this.sleep(waited);
    }
    this.lastSendAt = this.now();
    return waited;
  }
}
module.exports = { Pacer };
