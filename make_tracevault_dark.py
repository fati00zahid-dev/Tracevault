from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE as SH
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
r=Presentation();r.slide_width=Inches(13.333);r.slide_height=Inches(7.5)
D='070D0B'; P='0E1714'; L='F2F6F3'; W='FFFFFF'; I='13241C'; S='4B6055'; M='34D399'; G='6EE7B7'; E='D5E3D9'; A='D97706'; AM='F7E8D5'; R='991B1B'; RM='F6E1E0'; T='10734E'
DARK_CONTENT=set(range(1,12))
DARK_SLIDES=set()

def rgb(h): return RGBColor.from_string(h)
def rect(sl,x,y,w,h,fill,line=None,kind=SH.RECTANGLE):
 if sl.slide_id in DARK_SLIDES:
  fill={W:P,L:'13221B',E:'1C2E28',AM:'271C13',RM:'351A1B','DDF6E9':'123326'}.get(fill,fill)
  line={E:'1C2E28'}.get(line,line)
 q=sl.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h)); q.fill.solid(); q.fill.fore_color.rgb=rgb(fill); q.line.fill.background() if not line else None
 if line:q.line.color.rgb=rgb(line);q.line.width=Pt(1)
 return q
def text(sl,x,y,w,h,val,size=18,color=I,bold=False,mono=False,align=None):
 if sl.slide_id in DARK_SLIDES:
  color={I:'F8FAFC',S:'A5BAAE',T:G,A:'F59E0B',R:'F87171'}.get(color,color)
 b=sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); f=b.text_frame; f.word_wrap=True; f.margin_left=f.margin_right=f.margin_top=f.margin_bottom=0
 for i,line in enumerate(val.split('\n')):
  p=f.paragraphs[0] if i==0 else f.add_paragraph();p.text=line;p.space_after=Pt(0);p.space_before=Pt(0);p.font.name='JetBrains Mono' if mono else 'Aptos';p.font.size=Pt(size);p.font.bold=bold;p.font.color.rgb=rgb(color)
  if align:p.alignment=align
 return b
def line(sl,x,y,w,h=.014,c=E):rect(sl,x,y,w,h,c)
def tag(sl,x,y,t,c=T,w=10):text(sl,x,y,w,.23,t,11,c,True,True)
def base(n,section,dark=False):
 sl=r.slides.add_slide(r.slide_layouts[6]);
 if n in DARK_CONTENT: DARK_SLIDES.add(sl.slide_id);dark=True
 rect(sl,0,0,13.333,7.5,D if dark else L)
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
sl=base(2,'THE PROBLEM');head(sl,'One bit can put evidence in doubt.','Disk images, logs, and databases are fragile. Manual handoffs make changes harder to explain.')
for x,k,digit,b,accent in [(.65,'01 / ORIGINAL FILE','0','Byte captured at registration',G),(4.76,'02 / ALTERED FILE','1','Single-bit difference detected','F87171')]:
 rect(sl,x,2.48,3.47,2.68,P,'1C2E28');tag(sl,x+.21,2.74,k,accent,3.08);text(sl,x+.22,3.13,3.02,1.03,digit,64,accent,True,True);text(sl,x+.22,4.60,3.03,.31,b,14,S)
text(sl,4.19,3.49,.53,.42,'→',24,G,True);text(sl,8.31,3.49,.53,.42,'→',24,G,True)
rect(sl,8.94,2.48,3.74,2.68,'311617','991B1B');tag(sl,9.16,2.74,'03 / LEGAL RISK','F87171',3.2);text(sl,9.16,3.20,3.21,1.03,'Integrity claim challenged',26,'F8FAFC',True);text(sl,9.16,4.46,3.24,.52,'The discrepancy needs an explanation.',15,'F1B7B7');banner(sl,5.71,'FORENSIC CAUTION','A changed bit may affect admissibility; it does not automatically invalidate evidence.')
notes(sl,50,'Use the one-bit graphic to explain why comparing exact bytes matters. A mismatch prompts investigation. A changed bit does not automatically invalidate court evidence; documentation, circumstances, and applicable rules determine how it is treated. Manual tracking makes it harder to identify when a change could have happened.')
sl=base(3,'THE SOLUTION');head(sl,'One locker. One custody trail.','TRACEVAULT links evidence, investigations, and handling records.');
for i,(k,t,b) in enumerate([('01','Acquire','Record source and collection context'),('02','Register','Store artifact and baseline'),('03','Control','Verify bytes and log handoffs'),('04','Present','Review trail and export records')]):
 x=.65+i*3.05;rect(sl,x,2.65,2.89,2.55,W,E);tag(sl,x+.18,2.9,'STAGE / '+k);text(sl,x+.18,3.42,2.5,.47,t,25,I,True);text(sl,x+.18,4.10,2.52,.67,b,16,S)
banner(sl,5.70,'SCOPE','Supports presentation of evidence; does not certify admissibility.');notes(sl,50,'Walk left to right from seizure or acquisition to presentation. TRACEVAULT begins tracking when an artifact is registered. Acquisition procedures and source documentation still belong to the examiner. The classroom ledger is append-only through the app, but the underlying files are not immutable.')
sl=base(4,'PILLAR 01 / INTEGRITY');head(sl,'Cryptographic integrity: SHA-256','Target design: hash exact file bytes at registration and again on demand.')
for x,k,h,b in [(.65,'01 / INPUT','Evidence file','Read exact stored bytes.'),(3.70,'02 / COMPUTE','SHA-256 engine','Produce a 256-bit digest.'),(6.75,'03 / STORE','64-char baseline','Save digest against the evidence ID.')]:
 card(sl,x,2.48,2.79,2.61,k,h,b)
for x in [3.46,6.51,9.55]:text(sl,x,3.36,.24,.33,'›',20,G,True)
rect(sl,9.80,2.48,2.88,2.61,P,'1C2E28');tag(sl,9.99,2.70,'04 / COMPARE',G,2.45);text(sl,9.99,3.10,2.49,.49,'Re-hash and compare',17,I,True);rect(sl,9.99,3.78,2.48,.39,'123326','27513D');tag(sl,10.11,3.87,'● INTACT',G,2.22);rect(sl,9.99,4.30,2.48,.39,'311617','991B1B');tag(sl,10.11,4.39,'● TAMPERED','F87171',2.22)
text(sl,.68,5.27,12,.30,'Classroom implementation: same workflow, non-cryptographic fingerprint.',15,S,True);banner(sl,5.78,'FORENSIC NUANCE','A digest match supports unchanged bytes since registration, not source provenance.')
notes(sl,75,'Explain the four steps. SHA-256 returns a 256-bit digest represented by 64 hexadecimal characters. The current classroom build runs the same workflow using a non-cryptographic training fingerprint, not SHA-256. A mismatch indicates a difference in bytes, not who changed them or why.')
sl=base(5,'PILLAR 02 / CUSTODY');head(sl,'Every recorded handoff has a trail.','WHO · WHAT · WHEN · WHY  /  chronological ledger, append-only through the app')
line(sl,1.03,2.93,10.96,.025,'27513D')
for i,(stamp,title,actor,why) in enumerate([('09:01:03Z','Registered','INVESTIGATOR','Initial intake'),('09:04:12Z','Verified','INVESTIGATOR','Baseline matched'),('09:12:47Z','Transferred','INVESTIGATOR','Moved to vault'),('10:03:22Z','Exported','ADMIN','Review packet')]):
 x=.65+i*3.05;tag(sl,x+.24,2.52,stamp,G,2.51);rect(sl,x+.32,2.86,.17,.17,M,kind=SH.OVAL);rect(sl,x,3.23,2.88,2.09,P,'1C2E28');text(sl,x+.16,3.52,2.45,.4,title,21,I,True);rect(sl,x+.16,4.04,2.01,.37,'123326','27513D');tag(sl,x+.26,4.13,actor,G,1.84);text(sl,x+.16,4.65,2.45,.3,why,14,S);text(sl,x+2.28,4.10,.38,.32,'🔒',14,G)
banner(sl,5.75,'CLASSROOM LIMIT','Lock icons mark app-level append-only controls. Local files are not sealed.')
notes(sl,55,'Walk through the illustrative UTC timeline. A transfer records who acted, the previous and new custodian, and the reason. Lock icons depict restrictions in the application, not immutable files: an operator with file access can still edit the records.')
sl=base(6,'PILLAR 03 / CASES');head(sl,'Cases give evidence context.','The Command Overview links case status, evidence health, and lab activity.');
# Editable UI reconstruction, using the actual website palette and navigation labels.
rect(sl,.65,2.31,12.03,4.33,'0A120F','294639');rect(sl,.65,2.31,2.02,4.33,'0B1510','294639');rect(sl,2.68,2.31,10,4.33,P,'294639');
rect(sl,.83,2.56,.35,.36,'123127','2C5944',SH.ROUNDED_RECTANGLE);text(sl,.88,2.60,.3,.25,'✓',15,G,True);tag(sl,1.29,2.64,'TRACEVAULT',G,1.27);tag(sl,.88,3.18,'WORKSPACE','87A297',1.65)
for i,v in enumerate(['Command Overview','Case Registry','Evidence Locker','Custody Audit']):
 y=3.53+i*.47
 if i==0:rect(sl,.82,y-.09,1.70,.37,'162F23','294639')
 text(sl,.92,y,1.62,.24,v,10,G if i==0 else 'A6BAAE',i==0)
tag(sl,.89,6.21,'● SYSTEM ONLINE',G,1.63)
rect(sl,2.91,2.52,9.54,.38,'271C13','624426');tag(sl,3.08,2.61,'FICTIONAL UNIVERSITY TRAINING ENVIRONMENT','F59E0B',8.74)
text(sl,2.92,3.08,7,.45,'Command overview',26,I,True);tag(sl,10.62,3.24,'● LIVE LAB',G,1.51)
for i,(title,num,cap) in enumerate([('Total Evidence','04','REGISTERED'),('Active Cases','02','OPEN INVESTIGATIONS'),('Integrity Status','100%','INTACT / EXAMPLE'),('Audit Events','15+','FILE-BACKED LEDGER')]):
 x=2.92+i*2.40;rect(sl,x,3.68,2.30,1.15,'111E18','294639');text(sl,x+.12,3.82,2.05,.24,title,12,'B4C7BC',True);text(sl,x+.12,4.06,2.05,.40,num,24,I,True);text(sl,x+.13,4.54,2.10,.19,cap,8,G,True,True)
rect(sl,2.92,5.02,5.48,1.28,'111E18','294639');rect(sl,8.55,5.02,3.90,1.28,'111E18','294639');tag(sl,3.08,5.18,'RECENT CASES',G,4.4);tag(sl,8.71,5.18,'LAB ACTIVITY',G,3.38);text(sl,3.09,5.56,5.11,.21,'Unauthorized Network Access   •   OPEN',12,I,True);text(sl,3.09,5.90,5.10,.21,'Research Archive Review   •   CLOSED',12,S);text(sl,8.72,5.56,3.4,.21,'Integrity verified   ·   EV-001',12,I,True);text(sl,8.72,5.90,3.4,.21,'Case viewed   ·   CASE-001',12,S)
notes(sl,50,'This editable dashboard illustration reflects the website. The 100% intact KPI is an illustrative all-intact scenario, not the seeded lab result. A case supplies title, incident type, status, lead investigator, and summary. Evidence is registered against a case ID. Integrity counts reflect the last recorded checks, not continuous monitoring. Audit totals change as the app is used.')
sl=base(7,'PILLAR 04 / ACCESS CONTROL');head(sl,'Three roles. Clear boundaries.','C++ enforces permissions even if a request bypasses the web interface.')
x0=.65; y0=2.41; rect(sl,x0,y0,12.03,3.03,P,'1C2E28')
for x,w,t in [(.89,4.12,'PERMISSION'),(5.0,2.21,'ADMIN'),(7.45,2.48,'INVESTIGATOR'),(10.12,2.20,'VIEWER')]:tag(sl,x,2.66,t,G,w)
for i,(label,flags) in enumerate([('Inspect cases, evidence, and audit',(1,1,1)),('Create cases and register evidence',(1,1,0)),('Verify integrity and transfer custody',(1,1,0)),('Inspect demo account directory',(1,0,0))]):
 y=3.13+i*.53;line(sl,.87,y-.09,11.56,.012,'1C2E28');text(sl,.89,y,4.04,.35,label,15,I)
 for x,ok in zip([5.0,7.45,10.12],flags):tag(sl,x,y+.08,'✓ ALLOWED' if ok else '▣ LOCKED',G if ok else '92A69C',2.1)
banner(sl,5.77,'ENFORCEMENT','Viewer write requests return 403. Editable roles are a future upgrade.')
notes(sl,55,'Read the matrix by row, emphasizing the difference between seeing evidence and changing or verifying it. The viewer can inspect cases and audit trails. Only Admin sees the fixed account directory. The C++ role check remains authoritative even when frontend controls are bypassed.')
sl=base(8,'SYSTEM ARCHITECTURE');head(sl,'Two tiers. One local connection.','The browser presents the workflow. C++ owns the evidence and permissions.')
rect(sl,.65,2.46,4.66,2.96,P,'1C2E28');tag(sl,.88,2.74,'TIER 01 / PRESENTATION',G,4.21);text(sl,.88,3.24,4.12,.73,'Quantum Forest Slate Web UI',24,I,True);text(sl,.88,4.25,4.15,.71,'Responsive dashboard\nHTML · CSS · JavaScript',16,S)
rect(sl,8.02,2.46,4.66,2.96,P,'1C2E28');tag(sl,8.26,2.74,'TIER 02 / APPLICATION',G,4.03);text(sl,8.26,3.24,4.06,.73,'1st-Semester C++ Backend',24,I,True);text(sl,8.26,4.25,4.14,.79,'struct · vector · fstream · RBAC\nFingerprint now; SHA-256 target',14,S,False,True)
line(sl,5.31,3.86,2.71,.03,'34D399');rect(sl,5.53,3.32,2.26,1.12,'123326','27513D');tag(sl,5.68,3.52,'LOCAL HTTP BRIDGE',G,2.01);text(sl,5.68,3.87,1.99,.4,'Python stdlib · JSON',12,'B7D2C4',False,True)
rect(sl,.65,5.74,12.03,.67,'123326','27513D');tag(sl,.89,5.96,'PERSISTENT FILES',G,2.38);text(sl,3.44,5.91,9.02,.34,'Case records  /  Evidence bytes  /  Audit events',17,I,True,True)
notes(sl,60,'Follow the request from the browser to the local HTTP bridge, then to C++. The Python standard-library bridge translates HTTP and JSON into a narrow local command protocol. C++ enforces RBAC and owns file persistence and integrity checks. The prototype uses a deterministic fingerprint, with SHA-256 as the cryptographic upgrade.')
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
r.core_properties.title='TRACEVAULT — Digital Evidence Locker';r.core_properties.subject='Cybersecurity & Digital Forensics University Project';r.save('TRACEVAULT-Quantum-Forest-Slate.pptx')
# Native PowerPoint transitions and a click-to-reveal animation sequence.
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

def el(parent, name, **attrs):
    node=OxmlElement('p:'+name)
    for k,v in attrs.items(): node.set(k,str(v))
    parent.append(node)
    return node

def cond(parent, delay=0):
    el(el(parent,'stCondLst'),'cond',delay=delay)

def timing(slide, groups):
    tree=slide._element
    tr=el(tree,'transition',spd='med',advClick='1');el(tr,'fade')
    if not groups:return
    tm=el(tree,'timing');tn=el(tm,'tnLst');root=el(el(tn,'par'),'cTn',id=1,dur='indefinite',restart='never',nodeType='tmRoot')
    seq=el(el(root,'childTnLst'),'seq',concurrent='1',nextAc='seek'); main=el(seq,'cTn',id=2,dur='indefinite',nodeType='mainSeq');lst=el(main,'childTnLst')
    ct=2
    def node(parent,tag,**attrs):
        nonlocal ct
        ct+=1
        return el(el(parent,tag),'cTn',id=ct,**attrs)
    target_ids=[]
    for shapes in groups:
        outer=node(lst,'par',fill='hold');cond(outer,'indefinite')
        group=node(el(outer,'childTnLst'),'par',fill='hold');cond(group)
        effects=el(group,'childTnLst')
        for i,shape in enumerate(shapes):
            sid=shape.shape_id; target_ids.append(sid)
            fx=node(effects,'par',presetID=10,presetClass='entr',presetSubtype=0,fill='hold',nodeType='clickEffect' if i==0 else 'withEffect');cond(fx)
            children=el(fx,'childTnLst')
            setter=el(children,'set');behavior=el(setter,'cBhvr');ct+=1;setting=el(behavior,'cTn',id=ct,dur=1,fill='hold');cond(setting)
            el(el(behavior,'tgtEl'),'spTgt',spid=sid);el(el(behavior,'attrNameLst'),'attrName').text='style.visibility';el(el(setter,'to'),'strVal',val='visible')
            anim=el(children,'animEffect',transition='in',filter='fade');ab=el(anim,'cBhvr');ct+=1;el(ab,'cTn',id=ct,dur=330);el(el(ab,'tgtEl'),'spTgt',spid=sid)
    for listname,evt in [('prevCondLst','onPrev'),('nextCondLst','onNext')]:
        e=el(el(seq,listname),'cond',evt=evt,delay='0');el(el(e,'tgtEl'),'sldTgt')

def region(slide,x0,x1,y0,y1):
    eps=.001
    return [sh for sh in slide.shapes if x0-eps<=sh.left/914400<x1-eps and y0-eps<=sh.top/914400<y1-eps]

for index,slide in enumerate(r.slides,1):
    groups=[]
    if index==3:
        groups=[region(slide,.65+3.05*i,.65+3.05*(i+1),2.65,5.21) for i in range(4)]
    elif index==4:
        groups=[region(slide,a,b,2.48,5.1) for a,b in [(.65,3.70),(3.70,6.75),(6.75,9.80),(9.80,12.68)]]
    elif index==9:
        groups=[region(slide,.65,12.68,2.35+i*1.02,3.19+i*1.02) for i in range(3)]
    if groups:
        tf=slide.notes_slide.notes_text_frame
        tf.text += f'\n\nPresenter cue: advance {len(groups)} times to reveal the steps, then advance to the next slide.'
    timing(slide,[g for g in groups if g])
r.save('TRACEVAULT-Quantum-Forest-Slate.pptx')
