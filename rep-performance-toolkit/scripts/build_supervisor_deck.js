const pptxgen = require('pptxgenjs');
let applyTheme = null; try { applyTheme = require('./apply_theme.js').applyTheme; } catch (e) { /* optional theme helper */ }
const NAVY="0B3C49", TEAL="1C7C7D", ORG="F28C28", LT="EEF4F3", INK="1F2D33", WH="FFFFFF", TO="FDEBD8", TT="DDEFEC", OD="B45F06", MUT="6B7C82";
const THEME={name:"Cushy Supervisor",headFontFace:"Cambria",bodyFontFace:"Calibri",colors:{dk1:INK,lt1:WH,dk2:NAVY,lt2:LT,accent1:TEAL,accent2:ORG,accent3:NAVY,accent4:"5FB3A8",accent5:OD,accent6:MUT,hlink:TEAL,folHlink:MUT}};
const pres=new pptxgen(); pres.layout='LAYOUT_16x9';
pres.theme={headFontFace:"Cambria",bodyFontFace:"Calibri"};
pres.title="Customer Rep Supervisor Training"; pres.author="HR / Employee Development"; pres.company="Cushy Access";
const ph=(o,c)=>({placeholder:{options:Object.assign({name:"title",type:"title",fontFace:"Cambria",bold:true,valign:"middle",margin:0},o,{color:c}),text:""}});
pres.defineSlideMaster({title:"LIGHT",background:{color:WH},objects:[ph({x:.5,y:.3,w:9,h:.8,fontSize:32},NAVY),{text:{text:"Cushy Access  |  Supervisor Training",options:{x:.5,y:5.2,w:5,h:.3,fontSize:10,fontFace:"Calibri",color:MUT,margin:0}}}],slideNumber:{x:9,y:5.2,w:.5,h:.3,fontFace:"Calibri",fontSize:10,color:MUT,align:"right"}});
pres.defineSlideMaster({title:"DARK",background:{color:NAVY},objects:[ph({x:.6,y:1.0,w:6.3,h:1.8,fontSize:34,valign:"top"},WH)]});
const T=(s,t,x,y,w,h,o)=>s.addText(t,Object.assign({x,y,w,h,isTextBox:true,fontFace:"Calibri",fontSize:14,color:INK,valign:"top",margin:0},o));
const B=(s,a,x,y,w,h,o)=>T(s,a.map((t,i)=>({text:t,options:{bullet:true,breakLine:i<a.length-1,paraSpaceAfter:8}})),x,y,w,h,o);
const card=(s,x,y,w,h,f)=>s.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y,w,h,rectRadius:.1,fill:{color:f},line:{color:f}});
const num=(s,n,x,y,d,f,c)=>s.addText(String(n),{shape:pres.shapes.OVAL,x,y,w:d,h:d,fill:{color:f||TEAL},color:c||WH,bold:true,fontSize:14,fontFace:"Calibri",align:"center",valign:"middle",margin:0});
const mk=(sec,title,notes)=>{const s=pres.addSlide({masterName:"LIGHT",sectionTitle:sec});T(s,title,0,0,0,0,{placeholder:"title"});s.addNotes(notes);return s;};

// 1 Title
pres.addSection({title:"Welcome"});
let s=pres.addSlide({masterName:"DARK",sectionTitle:"Welcome"});
T(s,"Supervising for Speed and Excellence",0,0,0,0,{placeholder:"title"});
T(s,"Monitoring speed, attitude, quality and timeliness across your assigned groups",.6,3.1,6.2,.8,{fontSize:18,color:"BFE3DE"});
T(s,"Cushy Access  |  HR & Employee Development",.6,4.7,6,.3,{fontSize:12,color:"BFE3DE"});
s.addShape(pres.shapes.OVAL,{x:7.2,y:.6,w:2.4,h:2.4,fill:{color:TEAL},line:{color:TEAL}});
s.addShape(pres.shapes.OVAL,{x:8.3,y:2.7,w:1.3,h:1.3,fill:{color:ORG},line:{color:ORG}});
s.addNotes("Welcome supervisors. Purpose: equip you to monitor your assigned groups consistently, coach early, and protect service standards. Based on the Cushy Access Induction Manual, Sections 3, 4, 6 and 7. Duration: about 90 minutes with the scenario activity.");

// 2 Role
s=mk("Welcome","The Supervisor's Role","A supervisor is responsible for both people and results (Manual 4.1). You are not just a more experienced rep; do not drift back into doing only the rep's work.");
[["People","Coordinate, coach and support every rep in your assigned groups."],["Results","Own the speed, accuracy and customer outcomes of your team's orders."],["Standards","Lead by example and apply company standards fairly and consistently."]].forEach((c,i)=>{const x=.5+i*3.1;card(s,x,1.4,2.8,2.9,LT);num(s,i+1,x+.25,1.65,.5);T(s,c[0],x+.25,2.35,2.4,.5,{fontSize:26,bold:true,fontFace:"Cambria",color:TEAL});T(s,c[1],x+.25,3.0,2.35,1.2);});
T(s,"A supervisor is not simply a more experienced Customer Rep.",.5,4.55,9,.4,{fontSize:16,italic:true,color:NAVY});

// 3 Eight checks
pres.addSection({title:"The Eight Checks"});
s=pres.addSlide({masterName:"LIGHT",sectionTitle:"The Eight Checks"});T(s,"Your Eight Supervisor Checks",0,0,0,0,{placeholder:"title"});
s.addNotes("These eight checks structure every shift. Each is covered on the following slides. Speed, attitude, excellence, timeliness and updates were your core asks; records, escalation and conduct complete the picture.");
[["Speed","Orders acknowledged fast?"],["Timeliness","On time, every time?"],["Attitude","Respectful and calm?"],["Excellence","Accurate, complete work?"],["Updates","Sellers kept informed?"],["Records","CRM matches reality?"],["Escalation","Problems raised early?"],["Conduct","Policies and data protected?"]].forEach((c,i)=>{const x=.5+(i%4)*2.3,y=1.3+Math.floor(i/4)*1.9;card(s,x,y,2.1,1.75,LT);num(s,i+1,x+.15,y+.15,.4);T(s,c[0],x+.15,y+.65,1.85,.3,{fontSize:16,bold:true,color:NAVY});T(s,c[1],x+.15,y+1.0,1.8,.65);});

// 4 Speed & timeliness
s=mk("The Eight Checks","Speed and Timeliness","Use the response-time and reporting targets in your approved SOP; agree any unclear targets with management. Look at timestamps, not impressions. Manual 3.3, 3.4, 2.2.");
card(s,.5,1.3,5.4,3.6,LT);T(s,"What to check",.75,1.5,4.9,.4,{fontSize:18,bold:true,color:TEAL});
B(s,["Every new order acknowledged promptly","Customers contacted early, not at dispatch","Delays and stock gaps reported at once","Reports submitted within approved timelines","Reps resume on time and stay reachable"],.75,2.05,4.9,2.7);
card(s,6.2,1.3,3.3,3.6,TO);T(s,"Red flags",6.45,1.5,2.8,.4,{fontSize:18,bold:true,color:OD});
B(s,["Replies only after repeated tagging","Orders with no named owner","Late calls and late reports"],6.45,2.05,2.8,2.7);

// 5 Attitude
s=mk("The Eight Checks","Attitude and Professionalism","Review chat tone and call quality weekly. Correct disrespect or defensiveness early and privately. Manual 2.3, 2.5, 6.3.");
[["Respect","Polite with customers, sellers, riders and colleagues. No insults or shouting."],["Ownership","Takes responsibility. No blaming, hiding errors or waiting for reminders."],["Composure","Calm in complaints. Listens first, then explains with facts."]].forEach((c,i)=>{const x=.5+i*3.1;card(s,x,1.3,2.8,2.6,LT);T(s,c[0],x+.25,1.5,2.4,.4,{fontSize:22,bold:true,fontFace:"Cambria",color:TEAL});T(s,c[1],x+.25,2.15,2.35,1.6);});
s.addText("Supervisor test: would you be comfortable if the customer read this chat?",{shape:pres.shapes.ROUNDED_RECTANGLE,rectRadius:.1,x:.5,y:4.15,w:9,h:.75,fill:{color:NAVY},color:WH,fontSize:16,bold:true,fontFace:"Calibri",align:"center",valign:"middle",margin:.1});

// 6 Excellence
s=mk("The Eight Checks","Excellence and Accuracy","Spot-check a sample of orders each day against the records. Praise accuracy publicly; correct errors privately. Manual 3.5, 3.8, 2.4.");
[["Complete order details","Name, phone, address, item, quantity and amount all confirmed."],["Accurate stock information","Checked against the approved record, never assumed."],["Honest reporting","No false 'delivered' status and no hidden errors."],["Complaints closed properly","Heard, verified, resolved or escalated, then followed up."]].forEach((c,i)=>{const x=.5+(i%2)*4.65,y=1.3+Math.floor(i/2)*1.8;card(s,x,y,4.35,1.65,LT);num(s,i+1,x+.2,y+.2,.45);T(s,c[0],x+.85,y+.2,3.3,.35,{fontSize:16,bold:true,color:NAVY});T(s,c[1],x+.85,y+.65,3.3,.9);});

// 7 Updates
s=mk("The Eight Checks","Quality of Updates","Never accept 'Noted' or 'Still working on it' as an update. Coach reps to state what they know, what they are doing and when the next update comes. Manual 6.1, 3.7.");
T(s,"Weak update",.5,1.25,4.2,.35,{fontSize:18,bold:true,color:OD});T(s,"Strong update",5.3,1.25,4.2,.35,{fontSize:18,bold:true,color:TEAL});
[["“Noted.”","“Noted. I am confirming stock with the warehouse and will update you by 2pm.”"],["“Customer is not picking.”","“Called at 10:15am and 10:40am, no answer. WhatsApp sent; next attempt by 12 noon.”"],["“No stock.”","“Out of stock here. Checking restock date and other locations; update by 3pm.”"]].forEach((r,i)=>{const y=1.7+i*.95;card(s,.5,y,4.2,.85,TO);card(s,5.3,y,4.2,.85,TT);T(s,r[0],.7,y+.1,3.8,.65,{valign:"middle",italic:true});T(s,r[1],5.5,y+.1,3.8,.65,{valign:"middle"});});
T(s,"A good update says what you know, what you are doing, and when the next update comes.",.5,4.65,9,.4,{fontSize:15,bold:true,color:NAVY});

// 8 Records
s=mk("The Eight Checks","Records and Handover","The CRM must reflect what actually happened. No order is marked delivered until receipt and payment status are confirmed. Manual 3.9, 3.10.");
["Order received","Customer contacted","Stock confirmed","Rider assigned","Delivered","Payment confirmed"].forEach((t,i)=>s.addText(t,{shape:pres.shapes.ROUNDED_RECTANGLE,rectRadius:.1,x:.5+i*1.53,y:1.35,w:1.35,h:.85,fill:{color:TEAL},color:WH,bold:true,fontSize:14,fontFace:"Calibri",align:"center",valign:"middle",margin:.05}));
card(s,.5,2.55,9,2.35,LT);T(s,"Supervisor spot-checks",.75,2.7,8,.4,{fontSize:18,bold:true,color:TEAL});
B(s,["CRM entries match what actually happened","No order marked delivered before receipt and payment are confirmed","Call attempts logged before a customer is called unreachable","End of day: statuses updated and open orders handed over"],.75,3.2,8.5,1.6);

// 9 Escalation
s=mk("The Eight Checks","Handling Escalations","Step in for unreachable customers, serious delays, unresolved complaints, rider misconduct, payment discrepancies and lost or damaged orders. Manual 4.5.");
["Understand the issue","Review the records","Speak with the rep","Contact the right department","Decide within your authority","Communicate the decision","Follow up until resolved"].forEach((t,i)=>{const x=.5+(i%4)*2.3,y=1.35+Math.floor(i/4)*1.75;num(s,i+1,x,y,.5);T(s,t,x,y+.65,2.1,.8);});
card(s,7.4,3.1,2.1,1.7,TO);T(s,"Never just pass a problem on. Someone must own it.",7.55,3.25,1.8,1.4,{bold:true,color:OD});

// 10 Conduct + coaching
s=mk("The Eight Checks","Conduct, Coaching and Fairness","Coach before failure. Focus on behaviour, not personality. Serious misconduct goes to HR. Manual 4.4, 4.7, 4.11, 6.2.");
card(s,.5,1.3,5.4,3.6,LT);T(s,"Feedback that works",.75,1.45,4.9,.4,{fontSize:18,bold:true,color:TEAL});
["Be prompt and private","Describe behaviour and impact, not the person","Agree the fix and a date","Follow up and recognise progress"].forEach((t,i)=>{const y=2.05+i*.7;num(s,i+1,.75,y,.4);T(s,t,1.35,y,4.35,.5,{valign:"middle"});});
card(s,6.2,1.3,3.3,3.6,TO);T(s,"Supervisors must avoid",6.45,1.45,2.8,.4,{fontSize:18,bold:true,color:OD});
B(s,["Intimidation","Favouritism","Blaming before investigating","Hiding problems from management","Unauthorised promises"],6.45,2.05,2.8,2.7);

// 11 Daily rhythm
pres.addSection({title:"In Practice"});
s=pres.addSlide({masterName:"LIGHT",sectionTitle:"In Practice"});T(s,"Your Daily Monitoring Rhythm",0,0,0,0,{placeholder:"title"});
s.addNotes("Walk through a typical shift. Encourage supervisors to adapt timings to their groups and shift patterns.");
[["Start of shift",["Name a rep for every group","Review pending orders and handovers","Brief the team on changes"]],["During shift",["Scan groups for unanswered orders","Sample calls and chat quality","Chase delays and unreachable customers"]],["End of shift",["Check CRM statuses are current","Collect handovers for next shift","Submit the daily report"]]].forEach((c,i)=>{const x=.5+i*3.1;card(s,x,1.3,2.8,3.6,LT);num(s,i+1,x+.25,1.5,.45);T(s,c[0],x+.85,1.5,1.9,.45,{fontSize:18,bold:true,color:NAVY,valign:"middle"});B(s,c[1],x+.25,2.3,2.35,2.5);});

// 12 Scenarios
s=mk("In Practice","Practice: Two Scenarios","Expected answers: A) Speak privately, set a clear update standard (action plus time), monitor the group, and log the coaching. B) Speak privately, understand the reason, clarify expectations, agree an improvement plan, monitor, and escalate persistent non-compliance (Manual Scenario 6).");
[["Scenario A","A seller tags a rep on an order. The reply is “On it”, then silence for three hours."],["Scenario B","One rep repeatedly submits reports late, despite reminders."]].forEach((c,i)=>{const x=.5+i*4.65;card(s,x,1.3,4.35,2.6,LT);T(s,c[0],x+.25,1.5,3.8,.4,{fontSize:20,bold:true,fontFace:"Cambria",color:TEAL});T(s,c[1],x+.25,2.15,3.85,1.6,{fontSize:16});});
s.addText("In groups (10 min): What do you check? What do you say? What do you record?",{shape:pres.shapes.ROUNDED_RECTANGLE,rectRadius:.1,x:.5,y:4.15,w:9,h:.75,fill:{color:NAVY},color:WH,fontSize:16,bold:true,fontFace:"Calibri",align:"center",valign:"middle",margin:.1});

// 13 Scorecard
s=mk("In Practice","Supervisor Scorecard","Adapt frequencies to your approved reporting timelines. Report facts, not opinions (Manual 4.6, 4.9).");
const H=t=>({text:t,options:{bold:true,color:WH,fill:{color:NAVY}}});
const rows=[[H("Check"),H("What to look at"),H("How often")],["Speed","Acknowledgement and first-contact time","Daily"],["Timeliness","Punctuality and report submission","Daily"],["Attitude","Tone in chats, calls and complaints","Weekly sample"],["Excellence","Accuracy of order and stock details","Daily spot-check"],["Updates","Proactive, informative seller updates","Daily"],["Records","CRM accuracy and handovers","End of day"],["Escalation","Issues raised early and closed","Weekly"]];
s.addTable(rows,{x:.5,y:1.3,w:9,colW:[1.7,4.9,2.4],rowH:.44,fontSize:14,fontFace:"Calibri",color:INK,valign:"middle",border:{type:"solid",color:"C9D8D5",pt:.75}});

// 14 Close
s=pres.addSlide({masterName:"DARK",sectionTitle:"In Practice"});
T(s,"Your Team, Your Standard",0,0,0,0,{placeholder:"title"});
["Lead by example","Monitor early, coach early","Apply standards fairly"].forEach((t,i)=>{num(s,i+1,.6,2.5+i*.6,.4,ORG,INK);T(s,t,1.2,2.5+i*.6,5.5,.4,{fontSize:20,color:WH,valign:"middle"});});
T(s,"Your position gives you responsibility, not permission to mistreat people.",.6,4.45,6.3,.6,{fontSize:15,italic:true,color:"BFE3DE"});
s.addShape(pres.shapes.OVAL,{x:7.4,y:.9,w:2.2,h:2.2,fill:{color:TEAL},line:{color:TEAL}});
s.addShape(pres.shapes.OVAL,{x:8.4,y:3.0,w:1.2,h:1.2,fill:{color:ORG},line:{color:ORG}});
s.addNotes("Close by asking each supervisor to name one check they will strengthen this week. Reiterate: supervisors are responsible for people and results.");

const out="Customer_Rep_Supervisor_Training.pptx";
pres.writeFile({fileName:out}).then(()=>applyTheme ? applyTheme(out,THEME) : null).then(()=>console.log("ok"));
