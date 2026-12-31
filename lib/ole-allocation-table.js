
const ALLOCATION_TABLE_SEC_ID_FREE               = -1;
const ALLOCATION_TABLE_SEC_ID_END_OF_CHAIN       = -2;   // eslint-disable-line no-unused-vars
const ALLOCATION_TABLE_SEC_ID_SAT                = -3;   // eslint-disable-line no-unused-vars
const ALLOCATION_TABLE_SEC_ID_MSAT               = -4;   // eslint-disable-line no-unused-vars

class AllocationTable {

  constructor(doc) {
    this._doc = doc;
  }

  load(secIds) {
    const doc = this._doc;
    const header = doc._header;
    this._table = new Array(secIds.length * (header.secSize / 4));
    return doc._readSectors(secIds)
      .then((buffer) => {
        for (let i = 0; i < buffer.length / 4; i++) {
          this._table[i] = buffer.readInt32LE(i * 4);
        }
      });
  }
  
  /**
   * The sectors of a stream, in order.
   * @param {number} startSecId - the first sector
   * @param {number} count - how many sectors the stream needs, if that is known
   */
  getSecIdChain(startSecId, count = Infinity) {
    const limit = Math.min(this._table.length, this._maxLength || Infinity);
    const secIds = [];
    let secId = startSecId;
    while (secId > ALLOCATION_TABLE_SEC_ID_FREE && secIds.length < count) {
      if (secIds.length > limit) {
        throw new Error("Invalid compound document: a chain of sectors never ends");
      }
      secIds.push(secId);
      const secIdPrior = secId;
      secId = this._table[secId];
      if (secId === secIdPrior) { // Some damaged files end a chain like this
        break;
      }
    }
  
    return secIds;
  }
  
}

module.exports = AllocationTable;
