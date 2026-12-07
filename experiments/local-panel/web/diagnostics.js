"use strict";
window.probeDiagnostics={version:"0.1.0",started:new Date().toISOString(),host:null,platform:null,officeReady:false,readSelection:false,readMarks:false,blocked:[],errors:[]};
// Record only destination origins and policy names, never document values or query strings.
function probeRecordError(code){window.probeDiagnostics.errors.push(String(code).slice(0,120));window.dispatchEvent(new Event("probe-diagnostic"));}
window.addEventListener("securitypolicyviolation",event=>{let destination="non-network";try{destination=new URL(event.blockedURI).origin}catch{}window.probeDiagnostics.blocked.push({directive:event.effectiveDirective,destination});window.dispatchEvent(new Event("probe-diagnostic"));});
window.addEventListener("error",()=>probeRecordError("script-error"));
window.addEventListener("unhandledrejection",()=>probeRecordError("unhandled-rejection"));
