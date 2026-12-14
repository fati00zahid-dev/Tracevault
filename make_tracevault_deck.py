from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE as SH
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
r=Presentation();r.slide_width=Inches(13.333);r.slide_height=Inches(7.5)
D='070D0B'; P='0E1714'; L='F2F6F3'; W='FFFFFF'; I='13241C'; S='4B6055'; M='34D399'; G='6EE7B7'; E='D5E3D9'; A='8B501F'; AM='F7E8D5'; R='943B3C'; RM='F6E1E0'; T='10734E'
def rgb(h): return RGBColor.from_string(h)
def rect(sl,x,y,w,h,fill,line=None,kind=SH.RECTANGLE):
 q=sl.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h)); q.fill.solid(); q.fill.fore_color.rgb=rgb(fill); q.line.fill.background() if not line else None
 if line:q.line.color.rgb=rgb(line);q.line.width=Pt(1)
 return q
def text(sl,x,y,w,h,val,size=18,color=I,bold=False,mono=False,align=None):
 b=sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); f=b.text_frame; f.word_wrap=True; f.margin_left=f.margin_right=f.margin_top=f.margin_bottom=0
 for i,line in enumerate(val.split('\n')):
  p=f.paragraphs[0] if i==0 else f.add_paragraph();p.text=line;p.space_after=Pt(0);p.space_before=Pt(0);p.font.name='Consolas' if mono else 'Aptos';p.font.size=Pt(size);p.font.bold=bold;p.font.color.rgb=rgb(color)
  if align:p.alignment=align
 return b
def line(sl,x,y,w,h=.014,c=E):rect(sl,x,y,w,h,c)
def tag(sl,x,y,t,c=T,w=10):text(sl,x,y,w,.23,t,11,c,True,True)
def base(n,section,dark=False):
 sl=r.slides.add_slide(r.slide_layouts[6]);rect(sl,0,0,13.333,7.5,D if dark else L)
 if dark:
  for i in range(29): line(sl,i*.48,0,.008,7.5,'14221B')
  for i in range(17): line(sl,0,i*.48,13.333,.008,'14221B')
 line(sl,.65,.55,.30,.05,M);tag(sl,1.04,.48,'TRACEVAULT  /  '+section,G if dark else T)
 line(sl,.65,6.93,12.03,.014,'243B2E' if dark else E)
 tag(sl,.65,7.08,'CYBERSECURITY & DIGITAL FORENSICS', 'A1B9AD' if dark else S)
 text(sl,11.62,7.07,1.05,.25,f'{n:02d} / 11',11,G if dark else T,True,True,PP_ALIGN.RIGHT)
 return sl
def head(sl,title,sub):
 text(sl,.65,.88,12.02,.73,title,35,I,True);text(sl,.67,1.72,12,.4,sub,17,S)
def notes(sl,t,s):sl.notes_slide.notes_text_frame.text=f'{t} seconds\n\n{s}'
def card(sl,x,y,w,h,k,title,body,fill=W,accent=T):
 rect(sl,x,y,w,h,fill,E);line(sl,x+.20,y+.24,.24,.04,M if accent==T else accent);tag(sl,x+.54,y+.17,k,accent,w-.66);text(sl,x+.22,y+.60,w-.43,.78,title,22,I,True);text(sl,x+.22,y+1.39,w-.44,h-1.44,body,16,S)
def banner(sl,y,label,msg):
 rect(sl,.65,y,12.03,.72,AM);line(sl,.65,y,.055,.72,A);tag(sl,.86,y+.25,label,A,2.6);text(sl,3.45,y+.14,8.96,.51,msg,15,I)
def radar(sl):
 for i in range(5):
  z=3.60-i*.51;x=10.31-z/2;y=3.52-z/2
  a=sl.shapes.add_shape(SH.OVAL, Inches(x), Inches(y), Inches(z), Inches(z));a.fill.background();a.line.color.rgb=rgb('2C5944');a.line.width=Pt(1)
 line(sl,8.44,3.52,3.74,.013,'2C5944');line(sl,10.31,1.65,.013,3.74,'2C5944');rect(sl,10.25,3.46,.12,.12,M,kind=SH.OVAL);rect(sl,11.50,2.33,.08,.08,G,kind=SH.OVAL);tag(sl,9.43,5.62,'EVIDENCE NODE / 01',G,3)
sl=base(1,'PROJECT BRIEF',True);radar(sl);tag(sl,.68,1.82,'EVIDENCE INTEGRITY  /  ACCOUNTABILITY',G);text(sl,.63,2.18,8.35,1.29,'TRACEVAULT',72,W,True);text(sl,.7,3.64,7.58,1.12,'Tamper-Evident Digital Evidence Locker\n& Chain-of-Custody System',25,'DBEDE3',True);line(sl,.70,5.07,.55,.044,M);text(sl,.70,5.37,7.5,.38,'Cybersecurity & Digital Forensics Project',18,G);notes(sl,35,'Introduce TRACEVAULT as a university training project. The project explores two different questions: do the bytes still match registration, and can we explain how the evidence was handled? The classroom demo implements the workflow with a non-cryptographic fingerprint; the SHA-256 workflow describes the target design.')
sl=base(2,'THE PROBLEM');head(sl,'Digital evidence is easy to change.','Disk images, logs, and databases can change in seconds.');card(sl,.65,2.48,5.87,2.63,'01 / FRAGILE BYTES','One altered bit matters','Unexpected changes can undermine integrity claims and may affect admissibility.');card(sl,6.8,2.48,5.88,2.63,'02 / MANUAL TRACKING','Handoffs get lost','Unlogged access and transfers create accountability gaps and hide accidental or malicious changes.');banner(sl,5.68,'FORENSIC QUESTION','Can we show what changed and who handled the evidence?');notes(sl,50,'Use an example of a log exported twice, with one export re-saved in a text editor. Even if the text looks unchanged, the bytes may differ. A changed bit does not automatically make evidence legally invalid; the circumstances, documentation, and applicable evidentiary rules matter. A paper or spreadsheet-only process also leaves room for missed handoffs.')
sl=base(3,'THE SOLUTION');head(sl,'One locker. One custody trail.','TRACEVAULT links evidence, investigations, and handling records.');
for i,(k,t,b) in enumerate([('01','Acquire','Record source and collection context'),('02','Register','Store artifact and baseline'),('03','Control','Verify bytes and log handoffs'),('04','Present','Review trail and export records')]):
 x=.65+i*3.05;rect(sl,x,2.65,2.89,2.55,W,E);tag(sl,x+.18,2.9,'STAGE / '+k);text(sl,x+.18,3.42,2.5,.47,t,25,I,True);text(sl,x+.18,4.10,2.52,.67,b,16,S)
banner(sl,5.70,'SCOPE','Supports presentation of evidence; does not certify admissibility.');notes(sl,50,'Walk left to right from seizure or acquisition to presentation. TRACEVAULT begins tracking when an artifact is registered. Acquisition procedures and source documentation still belong to the examiner. The classroom ledger is append-only through the app, but the underlying files are not immutable.')
sl=base(4,'PILLAR 01 / INTEGRITY');head(sl,'Cryptographic integrity: SHA-256','Target design: hash exact bytes at registration and again on demand.');
for x,lab,head2,body in [(.65,'01 / REGISTER','Baseline digest','Save the SHA-256 digest with the evidence ID.'),(4.71,'02 / VERIFY','Observed digest','Re-hash the stored artifact and compare both digests.')]:
 card(sl,x,2.40,3.91,2.61,lab,head2,body)
rect(sl,8.76,2.40,3.92,2.61,W,E);tag(sl,8.95,2.62,'03 / CLASSIFY');rect(sl,8.95,3.11,3.49,.53,'DDF6E9');tag(sl,9.13,3.28,'MATCH  →  INTACT',T,3.1);rect(sl,8.95,3.79,3.49,.53,RM);tag(sl,9.13,3.96,'MISMATCH  →  TAMPERED',R,3.1);text(sl,.68,5.17,12,.32,'Classroom build: same workflow, non-cryptographic fingerprint.',15,S,True);banner(sl,5.77,'FORENSIC NUANCE','A match supports unchanged bytes since registration, not original source provenance.');notes(sl,75,'Describe SHA-256 as the cryptographic target, not the algorithm running in the classroom demo. SHA-256 creates a 256-bit digest. A match is strong evidence of byte-level consistency when the baseline is trusted; it is not an absolute guarantee or a provenance claim. A mismatch indicates changed bytes, not who made the change or whether it was malicious.')
sl=base(5,'PILLAR 02 / CUSTODY');head(sl,'Every recorded handoff has a trail.','Chronological ledger · append-only through the application');
for i,(k,v) in enumerate([('WHO','Actor + role'),('WHAT','Action + evidence ID'),('WHEN','UTC timestamp'),('WHY','Reason or notes')]):
 x=.65+i*3.05;rect(sl,x,2.41,2.89,1.25,W,E);tag(sl,x+.18,2.64,k);text(sl,x+.18,3.04,2.57,.32,v,17,I,True)
rect(sl,.65,3.98,12.03,1.34,W,E);tag(sl,.87,4.24,'EVENT SEQUENCE');text(sl,.87,4.68,11.59,.35,'Register  →  Verify  →  Transfer custody  →  Export report',20,I,True);banner(sl,5.71,'CLASSROOM LIMIT','Text files can be edited outside the app; independent sealing is future work.');notes(sl,55,'Explain the four W fields. A transfer records both the previous and new custodian as well as the actor and reason. Views also create audit entries in the demo. Application-level append-only behavior does not make local files tamper-proof; independently anchored audit records would strengthen that claim.')
sl=base(6,'PILLAR 03 / CASES');head(sl,'Cases give evidence context.','Link artifacts to investigations and use Command Overview to triage.');
for i,(k,v) in enumerate([('ACTIVE CASES','2 open'),('REGISTERED ITEMS','4 artifacts'),('INTEGRITY STATUS','3 intact / 1 tampered'),('LAB ACTIVITY','Recent events')]):
 x=.65+i*3.05;rect(sl,x,2.44,2.89,1.36,W,E);tag(sl,x+.17,2.67,k,T,2.58);text(sl,x+.17,3.08,2.59,.41,v,18,I,True)
rect(sl,.65,4.1,12.03,1.86,W,E);tag(sl,.89,4.33,'CASE REGISTRY / SEEDED EXAMPLE');text(sl,.89,4.78,8,.38,'CASE-001  /  Unauthorized Network Access',20,I,True);text(sl,.91,5.35,9,.34,'Lead investigator: Maya Chen  ·  Linked evidence: 2 items',15,S);rect(sl,10.21,4.8,.98,.39,'DDF6E9');tag(sl,10.37,4.89,'OPEN',T,.65);rect(sl,11.34,4.8,1.07,.39,L);tag(sl,11.45,4.89,'CLOSED',S,.9);notes(sl,50,'A case supplies title, incident type, status, lead investigator, and summary. Evidence is registered against a case ID. The four top cards are illustrative seeded values, not a live screenshot. Integrity counts show the last recorded checks, not continuous monitoring. OPEN and CLOSED are supported case statuses.')
sl=base(7,'PILLAR 04 / ACCESS CONTROL');head(sl,'Three roles. Clear boundaries.','Role-based access control is checked in C++, not just in the interface.');
card(sl,.65,2.48,3.88,3.02,'01 / OVERSIGHT','Admin','Full oversight and investigator actions.\nClassroom: fixed account directory.');card(sl,4.72,2.48,3.88,3.02,'02 / OPERATIONS','Investigator','Create cases; register and verify evidence; log transfers.');card(sl,8.80,2.48,3.88,3.02,'03 / READ-ONLY','Viewer','Auditor or legal reviewer: inspect cases, fingerprints, and audit records.');banner(sl,5.78,'ENFORCEMENT','Viewer write requests are rejected. User and role management is an upgrade.');notes(sl,55,'The interface hides write controls for viewers, but the C++ role check is the real boundary. Direct viewer requests for registration, verification, and transfer receive 403. Admin accesses the fixed demo account directory and investigator functions. Editable roles and system configuration are deployment capabilities, not features being demonstrated in this classroom build.')
sl=base(8,'SYSTEM ARCHITECTURE');head(sl,'Foundational C++ behind a web UI.','A thin local helper connects the browser to the C++ application.');
for i,(k,t,b) in enumerate([('01 / BROWSER','Web dashboard','Responsive HTML, CSS, and JavaScript\nQuantum Forest Slate'),('02 / LOCAL BRIDGE','HTTP helper','Python standard library\nSessions and JSON translation'),('03 / APPLICATION','C++ locker','struct  ·  std::vector\nfstream  ·  if-else roles')]):
 x=.65+i*4.07;card(sl,x,2.43,3.88,2.65,k,t,b)
rect(sl,.65,5.37,12.03,.78,'DDF6E9');tag(sl,.87,5.65,'FILE STORAGE',T,2.1);text(sl,3.03,5.59,9.35,.41,'Case records   /   Evidence bytes   /   Audit events',18,I,True,True);notes(sl,60,'Explain the request path: a browser request reaches the same-origin Python helper, which translates it into stdin fields for the C++ executable. C++ decides roles and business rules, reads and writes files, and calculates the fingerprint. The helper translates program output to JSON. No web framework or external C++ library is needed for the classroom build.')
sl=base(9,'LIVE DEMO');head(sl,'From sign-in to integrity verdict.','Use the Investigator demo role for the complete workflow.');
for i,(a,b) in enumerate([('Sign in','Open Command Overview as Investigator.'),('Register evidence','Select a case, upload a file, and inspect the baseline.'),('Transfer and verify','Record the new custodian and reason, then run verification.')]):
 y=2.35+i*1.02;rect(sl,.65,y,12.03,.84,W,E);rect(sl,.82,y+.15,.55,.52,'DDF6E9');tag(sl,.96,y+.30,f'{i+1:02d}',T,.40);text(sl,1.58,y+.19,3.82,.48,a,20,I,True);text(sl,5.40,y+.23,7,.37,b,16,S)
banner(sl,5.71,'DEMO CHECK','New artifact → INTACT. Seeded EV-003 → TAMPERED.');notes(sl,95,'Before presenting, start the local helper and have a small text file ready. Sign in as Investigator, use an existing case, and register the text file. Transfer it to another custodian, enter a reason, and verify it. Open EV-003, mail_headers.txt, then verify to show TAMPERED. If time permits, switch to Viewer and point out that write controls are absent. If the live application is unavailable, use this slide to narrate the expected results instead.')
sl=base(10,'TAKEAWAYS / ROADMAP');head(sl,'A training prototype with a clear upgrade path.','The current build demonstrates integrity checks, traceable handling, and role enforcement.');
rect(sl,.65,2.46,5.86,3.02,W,E);rect(sl,6.82,2.46,5.86,3.02,W,E);tag(sl,.9,2.73,'DEMONSTRATED TODAY');tag(sl,7.08,2.73,'FUTURE SCOPE');
for i,(a,b) in enumerate([('Repeatable integrity checks','SHA-256 and PKI-signed checkpoints'),('Chronological custody records','Multi-node database storage'),('Server-side role enforcement','Automated forensic PDF reports')]):
 y=3.21+i*.62;text(sl,.91,y,5.24,.35,'•  '+a,18,I,True);text(sl,7.08,y,5.24,.35,'•  '+b,18,I,True)
banner(sl,5.78,'DEPLOYMENT NOTE','Courtroom use requires validated procedures, protected storage, and legal review.');notes(sl,55,'Summarize the prototype without claiming guaranteed admissibility or zero gaps. It makes recorded activity reviewable, but cannot capture actions outside the application. Discuss how SHA-256 and signed checkpoints, a resilient database, and automatic PDF exports would improve a deployment-ready system.')
sl=base(11,'Q&A',True);radar(sl);tag(sl,.68,1.92,'END OF BRIEFING',G);text(sl,.65,2.47,8.2,1.7,'Thank You\n& Questions',56,W,True);line(sl,.7,4.65,.57,.042,M);text(sl,.7,5.01,7.8,1.02,'TRACEVAULT — Securing Digital Truth\nfrom Seizure to Courtroom',22,'DBEDE3');notes(sl,20,'Invite questions. If needed, ask: What would you trust as an independent checkpoint for the audit trail? The planned speaking time across these eleven slides totals ten minutes, before extended questions.')
r.core_properties.title='TRACEVAULT — Digital Evidence Locker';r.core_properties.subject='Cybersecurity & Digital Forensics University Project';r.save('TRACEVAULT-Presentation.pptx')
