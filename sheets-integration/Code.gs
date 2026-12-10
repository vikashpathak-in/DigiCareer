/**
 * DigiCareer LinkedIn Premium lead and affiliate tracker.
 * Deploy as a Google Apps Script Web App; bind to a dedicated Google Sheet.
 * Do not store passwords, OTPs, card details, or LinkedIn login credentials.
 */
const CONFIG = {
  SHEET_ID: 'PASTE_GOOGLE_SHEET_ID_HERE',
  ADMIN_KEY: 'REPLACE_WITH_A_LONG_RANDOM_SECRET',
  TABS: ['Leads','Customers','Orders','Affiliate_Revenue','Settings']
};
function doPost(e) {
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const action = String(body.action || '');
    if (action === 'new_lead') return json_(createLead_(body));
    if (action === 'admin') {
      if (!secureEqual_(String(body.admin_key || ''), CONFIG.ADMIN_KEY)) return json_({ok:false,error:'Unauthorized'});
      return json_(adminAction_(body));
    }
    return json_({ok:false,error:'Unknown action'});
  } catch (err) { return json_({ok:false,error:String(err.message || err)}); }
}
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'health') return json_({ok:true,service:'DigiCareer Sheets CRM'});
  if (p.action !== 'admin' || !secureEqual_(String(p.admin_key || ''), CONFIG.ADMIN_KEY)) return json_({ok:false,error:'Unauthorized'});
  return json_(dashboardData_());
}
function setupSheets() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const headers = {
    Leads:['Lead ID','Created At','Name','Email','Plan','Duration','Service Route','Notes','Status','Source','Customer ID','Follow-up Date','Last Contacted'],
    Customers:['Customer ID','Created At','Name','Email','Phone/WhatsApp','Notes'],
    Orders:['Order ID','Lead ID','Customer ID','Plan','Duration','Order Date','Status','LinkedIn Checkout URL','Affiliate Click Ref','Expected Commission','Currency','Commission Status','Notes'],
    Affiliate_Revenue:['Revenue ID','Order ID','Date','Affiliate Network','Programme','Click/Conversion Ref','Gross Commission','Currency','Status','Paid Date','Notes'],
    Settings:['Key','Value','Notes']
  };
  Object.keys(headers).forEach(name=>{
    let sh=ss.getSheetByName(name); if(!sh) sh=ss.insertSheet(name);
    if(sh.getLastRow()===0){sh.appendRow(headers[name]);sh.setFrozenRows(1);sh.getRange(1,1,1,headers[name].length).setFontWeight('bold').setBackground('#dce8ff');}
  });
  const settings=ss.getSheetByName('Settings');
  if(settings.getLastRow()===1) settings.appendRow(['Affiliate programme status','Not approved / not configured','Only enter approved programme details after written acceptance.']);
  return 'Sheets initialized';
}
function createLead_(b) {
  const name=clean_(b.name,100), email=clean_(b.email,150), plan=clean_(b.plan,60);
  if(!name || !plan || !email) throw new Error('Name, email and plan are required.');
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Enter a valid email.');
  const sh=sheet_('Leads'), id='DCL-'+Utilities.getUuid().slice(0,8).toUpperCase();
  sh.appendRow([id,new Date(),name,email,plan,clean_(b.duration,40),clean_(b.route,120),clean_(b.notes,800),'New','DigiCareer website','','','']);
  try { MailApp.sendEmail('digicafe.admin@gmail.com','New DigiCareer LinkedIn Premium enquiry: '+id,'Lead: '+id+'\\nName: '+name+'\\nEmail: '+email+'\\nPlan: '+plan+'\\nDuration: '+clean_(b.duration,40)+'\\nPlease review the Leads tab in your CRM Sheet.'); } catch (mailErr) { console.log('Notification email failed: '+mailErr); }
  return {ok:true,lead_id:id,message:'Enquiry recorded'};
}
function adminAction_(b) {
  const action=String(b.admin_action||'');
  if(action==='dashboard') return dashboardData_();
  if(action==='update_lead') {
    const sh=sheet_('Leads'), rows=sh.getDataRange().getValues(), id=String(b.lead_id||'');
    for(let i=1;i<rows.length;i++) if(String(rows[i][0])===id) {
      if(b.status) sh.getRange(i+1,9).setValue(clean_(b.status,40));
      if(b.customer_id!==undefined) sh.getRange(i+1,11).setValue(clean_(b.customer_id,60));
      if(b.follow_up!==undefined) sh.getRange(i+1,12).setValue(clean_(b.follow_up,30));
      if(b.last_contacted) sh.getRange(i+1,13).setValue(new Date());
      if(String(b.status||'')==='Converted' && !String(rows[i][10]||'')) {
        const customerId='DCC-'+Utilities.getUuid().slice(0,8).toUpperCase();
        sheet_('Customers').appendRow([customerId,new Date(),rows[i][2],rows[i][3],'','Created from converted lead '+id]);
        sh.getRange(i+1,11).setValue(customerId);
      }
      return {ok:true};
    }
    throw new Error('Lead not found');
  }
  if(action==='add_order') {
    const sh=sheet_('Orders'), id='DCO-'+Utilities.getUuid().slice(0,8).toUpperCase();
    sh.appendRow([id,clean_(b.lead_id,60),clean_(b.customer_id,60),clean_(b.plan,60),clean_(b.duration,40),new Date(),clean_(b.status||'Enquiry',40),clean_(b.checkout_url,500),clean_(b.click_ref,120),Number(b.commission||0),'INR','Pending',clean_(b.notes,500)]);
    return {ok:true,order_id:id};
  }
  if(action==='add_revenue') {
    const sh=sheet_('Affiliate_Revenue'), id='DCR-'+Utilities.getUuid().slice(0,8).toUpperCase();
    sh.appendRow([id,clean_(b.order_id,60),new Date(),clean_(b.network,100),clean_(b.programme,100),clean_(b.ref,120),Number(b.amount||0),clean_(b.currency||'INR',8),clean_(b.status||'Pending',40),'',clean_(b.notes,500)]);
    return {ok:true,revenue_id:id};
  }
  throw new Error('Unknown admin action');
}
function dashboardData_() {
  const read=name=>{const v=sheet_(name).getDataRange().getValues();return v.slice(1).map(r=>r.map(x=>x instanceof Date?x.toISOString():x));};
  const leads=read('Leads'), customers=read('Customers'), orders=read('Orders'), revenue=read('Affiliate_Revenue');
  return {ok:true,leads,customers,orders,revenue,summary:{
    leads:leads.length,customers:customers.length,orders:orders.length,
    pending:leads.filter(r=>String(r[8])==='New'||String(r[8])==='Contacted').length,
    confirmedRevenue:revenue.filter(r=>String(r[8])==='Approved'||String(r[8])==='Paid').reduce((s,r)=>s+(Number(r[6])||0),0),
    paidRevenue:revenue.filter(r=>String(r[8])==='Paid').reduce((s,r)=>s+(Number(r[6])||0),0)
  }};
}
function sheet_(name){const ss=SpreadsheetApp.openById(CONFIG.SHEET_ID);const sh=ss.getSheetByName(name);if(!sh)throw new Error('Run setupSheets() first');return sh;}
function clean_(v,n){return String(v||'').replace(/[<>]/g,'').trim().slice(0,n);}
function secureEqual_(a,b){if(!a||!b)return false;return a===b;}
function json_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
