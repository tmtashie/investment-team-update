const crypto=require("node:crypto");

// Ephemeral capability for one exact metadata-only preview row. No token,
// message content, sender or Graph identity is written to disk or logs.
function createHistoricalSelectionStore({now=()=>Date.now(),makeToken=()=>crypto.randomBytes(32).toString("hex"),ttlMs=20*60*1000,maxEntries=1000}={}) {
  const records=new Map();
  const owner=user=>user?.role==="master-editor"?String(user.email||"").trim().toLowerCase():"";
  const reject=()=>Object.assign(new Error("Historical selection expired or is no longer available. Run a fresh preview."),{statusCode:409});
  function sweep(){for(const [token,row] of records)if(row.expiresAt<=now())records.delete(token);}
  function issue(user,messages) {
    const key=owner(user);
    if(!key)throw reject();
    sweep();
    for(const [token,row] of records)if(row.owner===key)records.delete(token);
    const result=[];
    for(const message of (messages||[]).slice(0,20)){
      const {graphMessageId,internetMessageId,sender,receivedDateTime,eligibilityStatus}=message;
      if(!graphMessageId || !internetMessageId || !sender || !Number.isFinite(Date.parse(receivedDateTime)) ||
        !["not-yet-ingested","previously-skipped","retry-eligible"].includes(eligibilityStatus))continue;
      const token=makeToken();
      if(typeof token!=="string"||!/^[a-f0-9]{64}$/.test(token)||records.has(token))throw reject();
      while(records.size>=maxEntries)records.delete(records.keys().next().value);
      records.set(token,{owner:key,expiresAt:now()+ttlMs,candidate:{graphMessageId,internetMessageId,sender,receivedDateTime,eligibilityStatus}});
      result.push({sender,receivedDateTime,eligibilityStatus,subject:message.subject,hasAttachments:message.hasAttachments===true,eligibilityReason:message.eligibilityReason,attention:message.attention||null,recoveryToken:token});
    }
    return result;
  }
  function resolve(user,token) {
    sweep();
    const key=owner(user);
    const row=typeof token==="string"&&/^[a-f0-9]{64}$/.test(token)?records.get(token):null;
    if(!key||!row||row.owner!==key)throw reject();
    return {...row.candidate};
  }
  // Acceptance already resolved this token synchronously; deleting it must not
  // fail if its expiry passes while the job record is being persisted.
  function consume(user,token){
    const key=owner(user);
    if(key && records.get(token)?.owner===key)for(const [issued,row] of records)if(row.owner===key)records.delete(issued);
  }
  return {issue,resolve,consume};
}
module.exports={createHistoricalSelectionStore};
