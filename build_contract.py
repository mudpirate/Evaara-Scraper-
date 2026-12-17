from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
import os

OUT = r"C:\Users\Nom\Evaara-Scraper-\Evaara_Technology_Nomesh_Singh_Contract.pdf"
DEV = "Nomesh Singh"
NAVY = HexColor("#1B2A4E"); ACCENT = HexColor("#B8922E"); GREY = HexColor("#F2F3F5")
DARK = HexColor("#222222"); MIDGREY = HexColor("#5A5A5A")
S = {}
S['title']=ParagraphStyle('title',fontName='Helvetica-Bold',fontSize=24,leading=28,alignment=TA_CENTER,textColor=NAVY,spaceAfter=2)
S['subtitle']=ParagraphStyle('subtitle',fontName='Helvetica',fontSize=10.5,leading=14,alignment=TA_CENTER,textColor=MIDGREY,spaceAfter=2)
S['h1']=ParagraphStyle('h1',fontName='Helvetica-Bold',fontSize=11.5,leading=15,textColor=NAVY,spaceBefore=14,spaceAfter=5,keepWithNext=True)
S['body']=ParagraphStyle('body',fontName='Helvetica',fontSize=10,leading=15,alignment=TA_JUSTIFY,textColor=DARK,spaceAfter=6)
S['bullet']=ParagraphStyle('bullet',parent=S['body'],leftIndent=18,bulletIndent=6,spaceAfter=4,alignment=TA_LEFT)
S['small']=ParagraphStyle('small',fontName='Helvetica',fontSize=8.5,leading=12,alignment=TA_CENTER,textColor=MIDGREY)
S['cell']=ParagraphStyle('cell',fontName='Helvetica',fontSize=9.5,leading=13,textColor=DARK)
S['cellH']=ParagraphStyle('cellH',fontName='Helvetica-Bold',fontSize=9.5,leading=13,textColor=white,alignment=TA_CENTER)
S['cellC']=ParagraphStyle('cellC',fontName='Helvetica',fontSize=9.5,leading=13,alignment=TA_CENTER,textColor=DARK)
def P(t,s='body'): return Paragraph(t,S[s])
def B(t): return Paragraph(t,S['bullet'],bulletText='•')
def footer(canvas,doc):
    canvas.saveState(); canvas.setFont("Helvetica",8); canvas.setFillColor(MIDGREY)
    canvas.drawCentredString(A4[0]/2,14*mm,f"Contract between Evaara Technology and {DEV}  -  JustDial Data Scraping - Lead Generation Only  -  Confidential")
    canvas.drawCentredString(A4[0]/2,10*mm,f"Page {doc.page}")
    if doc.page>1:
        canvas.setStrokeColor(ACCENT); canvas.setLineWidth(1.2)
        canvas.line(15*mm,A4[1]-12*mm,A4[0]-15*mm,A4[1]-12*mm)
        canvas.setFont("Helvetica-Bold",8); canvas.setFillColor(NAVY)
        canvas.drawString(15*mm,A4[1]-9*mm,"EVAARA TECHNOLOGY  -  CONTRACT AGREEMENT")
        canvas.setFont("Helvetica",8); canvas.setFillColor(MIDGREY)
        canvas.drawRightString(A4[0]-15*mm,A4[1]-9*mm,DEV)
    canvas.restoreState()
def styled(data,widths,header=True):
    t=Table(data,colWidths=widths)
    st=[('BOX',(0,0),(-1,-1),0.6,NAVY),('INNERGRID',(0,0),(-1,-1),0.4,HexColor("#CCCCCC")),
        ('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),8),('RIGHTPADDING',(0,0),(-1,-1),8),
        ('TOPPADDING',(0,0),(-1,-1),7),('BOTTOMPADDING',(0,0),(-1,-1),7)]
    if header: st+=[('BACKGROUND',(0,0),(-1,0),NAVY),('ROWBACKGROUNDS',(0,1),(-1,-1),[white,GREY])]
    t.setStyle(TableStyle(st)); return t

doc=SimpleDocTemplate(OUT,pagesize=A4,leftMargin=18*mm,rightMargin=18*mm,topMargin=18*mm,bottomMargin=18*mm,
    title=f"Contract - Evaara Technology and {DEV}",author="Evaara Technology")
story=[]
story.append(Spacer(1,6*mm)); story.append(P("CONTRACT AGREEMENT",'title'))
story.append(P("For JustDial Platform Data Scraping Services - Lead Generation Only",'subtitle'))
story.append(Spacer(1,3*mm)); story.append(HRFlowable(width="100%",thickness=1.4,color=ACCENT,spaceAfter=6,spaceBefore=2))
story.append(P("This Contract is made and entered into on this ______ day of ____________________, 20______."))
story.append(Spacer(1,2*mm))
party=[[P("<b>Party</b>",'cellH'),P("<b>Details</b>",'cellH')],
 [P("<b>1. Evaara Technology</b><br/>(<i>Company / Client</i>)",'cell'),P("Evaara Technology<br/>Address: ___________________________________________<br/>Authorised Person: ___________________________________________<br/>Email / Phone: ___________________________________________",'cell')],
 [P(f"<b>2. {DEV}</b><br/>(<i>Developer / Engineer</i>)",'cell'),P(f"{DEV}<br/>Address: ___________________________________________<br/>Role: Developer / Engineer - Scripting, Scraping, Monitoring &amp; Captcha Detection<br/>Email / Phone: ___________________________________________",'cell')]]
t=styled(party,[52*mm,122*mm]); t.setStyle(TableStyle([('BACKGROUND',(0,1),(0,-1),GREY)])); story.append(t)
story.append(Spacer(1,3*mm))
story.append(P("The Company and the Developer are hereinafter individually referred to as a <b>Party</b> and collectively as the <b>Parties.</b>"))
story.append(P(f"<b>WHEREAS</b> Evaara Technology requires data scraping services from the <b>JustDial</b> platform strictly for lead generation purposes; <b>AND WHEREAS</b> {DEV} has agreed to develop the required scraping script and perform the scraping, monitoring, and captcha detection work as described herein, on the terms and conditions set out below;"))
story.append(P("<b>NOW THEREFORE</b>, in consideration of the mutual covenants contained herein, the Parties agree as follows:"))

story.append(P("1. &nbsp; SCOPE OF WORK",'h1'))
story.append(P("1.1 &nbsp; The Developer shall develop a script and scrape data from the <b>JustDial platform only</b>, as per this Contract. No other platform is included unless separately agreed in writing."))
story.append(P("1.2 &nbsp; The work includes, end-to-end and without omission:"))
story.append(B("<b>(a) Script Making &amp; Scraping</b> - developing the JustDial scraping script and scraping the data;"))
story.append(B("<b>(b) Monitoring</b> - complete monitoring of the scraping process; and"))
story.append(B("<b>(c) Captcha Detection &amp; Handling</b> - captcha detection and all related handling during scraping."))
story.append(P("All three parameters above - <b>script making / scraping, monitoring, and captcha detection</b> - are included in this Contract and shall be performed by the Engineer (Developer). Nothing in this scope shall be treated as missing or excluded."))

story.append(P("2. &nbsp; DATA TO BE COLLECTED - FIELDS LIMITED TO THREE ONLY",'h1'))
story.append(P("The scraping shall be strictly limited to the following three fields only. No additional fields shall be collected under this Contract:"))
fields=[[P("<b>Sr. No.</b>",'cellH'),P("<b>Field</b>",'cellH'),P("<b>Included</b>",'cellH')],
 [P("1",'cellC'),P("Name",'cell'),P("Yes",'cellC')],[P("2",'cellC'),P("Address",'cell'),P("Yes",'cellC')],[P("3",'cellC'),P("Mobile Number",'cell'),P("Yes",'cellC')]]
story.append(styled(fields,[22*mm,110*mm,42*mm])); story.append(Spacer(1,2*mm))
story.append(P("2.1 &nbsp; Any field other than Name, Address, and Mobile Number is expressly excluded from this Contract."))

story.append(P("3. &nbsp; COVERAGE AREA",'h1'))
story.append(P("3.1 &nbsp; This Contract covers <b>three (3) districts</b> across the States of <b>Maharashtra, Goa, and Karnataka</b>, as listed in <b>Schedule A</b> attached hereto (to be filled and confirmed by both Parties before commencement)."))
story.append(P("3.2 &nbsp; No district beyond Schedule A shall be taken up under this Contract unless agreed in writing by both Parties."))
story.append(P("Schedule A - District List (to be completed)",'h1'))
sch=[[P("<b>Sr. No.</b>",'cellH'),P("<b>State</b>",'cellH'),P("<b>District</b>",'cellH'),P("<b>Delivery Date</b>",'cellH')],
 [P("1",'cellC'),P("Maharashtra",'cellC'),P("",'cell'),P("",'cell')],[P("2",'cellC'),P("Goa",'cellC'),P("",'cell'),P("",'cell')],[P("3",'cellC'),P("Karnataka",'cellC'),P("",'cell'),P("",'cell')]]
story.append(styled(sch,[22*mm,42*mm,60*mm,50*mm])); story.append(Spacer(1,2*mm))
story.append(P("<i>Note: Delivery dates in Schedule A shall be counted from the Start Date defined in Clause 4.5 (the day the advance token money is credited). If district names are not pre-decided, they shall be recorded above by mutual confirmation before scraping of each district begins.</i>"))

story.append(P("4. &nbsp; CONTRACT VALUE, PAYMENT SCHEDULE &amp; COMMENCEMENT",'h1'))
story.append(P("4.1 &nbsp; The <b>total contract value is Rs. 40,000/-</b> (Indian Rupees Forty Thousand only) for the complete scope in Clause 1, covering all three districts in Clause 3. No additional charge shall apply unless agreed in writing."))
pay=[[P("<b>Stage</b>",'cellH'),P("<b>Payment</b>",'cellH'),P("<b>Amount</b>",'cellH')],
 [P("1",'cellC'),P("<b>Advance token money / advance payment</b> - credited to the Developer's account at the start, before commencement of scraping",'cell'),P("<b>Rs. 15,000/-</b>",'cellC')],
 [P("2",'cellC'),P("<b>Balance payment after completion</b> - payable after completion of all three districts and final delivery of the data",'cell'),P("<b>Rs. 25,000/-</b>",'cellC')],
 [P("",'cell'),P("<b>Total Contract Value</b>",'cell'),P("<b>Rs. 40,000/-</b>",'cellC')]]
pt=styled(pay,[18*mm,108*mm,48*mm]); pt.setStyle(TableStyle([('BACKGROUND',(0,3),(-1,3),GREY),('LINEABOVE',(0,3),(-1,3),0.8,NAVY)]))
story.append(pt); story.append(Spacer(1,2*mm))
story.append(P("4.2 &nbsp; The advance token money of <b>Rs. 15,000</b> is included in, and forms part of, the total contract value of Rs. 40,000; it is not in addition to the total. The <b>rest / balance amount of Rs. 25,000 shall be paid after completion</b> of the work and final delivery."))
story.append(P("4.3 &nbsp; Mode of Payment: ________________________ &nbsp;|&nbsp; Each payment due within ______ days of the stage above / invoice."))
story.append(P("4.4 &nbsp; In short: <b>Rs. 15,000 advance + Rs. 25,000 after completion = Rs. 40,000 total contract value.</b>"))
story.append(P("4.5 &nbsp; <b>Commencement on Credit of Advance Token Money.</b> The scraping work shall start <b>as soon as the advance token money (Rs. 15,000) is credited in the Developer's account</b>, and the scraping shall <b>start from that day itself</b>. The date on which the advance token money is so credited shall be recorded as the <b>Start Date</b> for this Contract. No scraping is required to begin before such credit, unless otherwise agreed in writing by both Parties. The delivery schedule in Clause 5 shall be counted from the Start Date."))
story.append(P(f"4.6 &nbsp; <b>Start Date Record:</b> Advance Token Money Credited on (date): ____________________ &nbsp;|&nbsp; Credited to Developer's Account ({DEV}): ____________________ &nbsp;|&nbsp; Amount: Rs. 15,000/-"))

story.append(P("5. &nbsp; DELIVERY SCHEDULE &amp; IP BAN LIMITATION",'h1'))
story.append(P("5.1 &nbsp; <b>Delivery rate (from Start Date):</b> One (1) to two (2) district(s) per day, counted from the Start Date in Clause 4.5. <b>Not more than that</b> shall be delivered in a single day under this Contract."))
story.append(P("5.2 &nbsp; <b>Frequent IP bans:</b> Both Parties acknowledge that the JustDial platform frequently imposes IP bans / blocks during scraping. This is a known platform limitation and a reason for the delivery pace in Clause 5.1."))
story.append(P("5.3 &nbsp; Delays, pauses, or reduced output arising solely from such IP bans, rate-limiting, captcha challenges, or platform-side blocks shall not be treated as a breach by the Developer, provided the Developer resumes and completes the work diligently using reasonable measures (including monitoring and captcha handling under Clause 1). The timeline shall stand extended accordingly for the period of any such ban."))
story.append(P("5.4 &nbsp; Cost implications of IP bans, if any (e.g., IP rotation / replacement), shall be borne / mutually decided as follows: ___________________________________________ <i>(fill at signing; if left blank, no extra amount beyond Rs. 40,000 is payable by either Party for this head unless agreed in writing).</i>"))
story.append(P("5.5 &nbsp; Deliverables shall be provided district-wise in a mutually agreed format (e.g., Excel / CSV) containing only the fields in Clause 2."))

story.append(P("6. &nbsp; DATA USE - LEAD GENERATION ONLY",'h1'))
story.append(P("6.1 &nbsp; The data collected under this Contract shall be used <b>solely for lead generation</b> by Evaara Technology."))
story.append(P("6.2 &nbsp; The data shall <b>not</b> be used for making or operating any database company, database product/service for resale, or any redistribution medium, and shall not be sold, resold, rented, published, or redistributed in any form."))
story.append(P("6.3 &nbsp; Any use beyond lead generation under Clause 6.1 is prohibited under this Contract."))

story.append(P("7. &nbsp; NON-SHARING &amp; PROHIBITION ON MISUSE",'h1'))
story.append(P("7.1 &nbsp; Evaara Technology shall <b>not share</b> the data with any other organisation or third party for any other purpose, and shall not misuse the data in any manner."))
story.append(P("7.2 &nbsp; Evaara Technology shall keep the data secure and restrict its internal use to authorised personnel engaged only in lead generation."))
story.append(P("7.3 &nbsp; The Developer shall likewise not retain, copy, share, sell, or reuse the collected data after delivery, except as strictly necessary to complete the work under this Contract."))

story.append(P("8. &nbsp; SOLE RESPONSIBILITY, MISUSE &amp; LIABILITY",'h1'))
story.append(P("8.1 &nbsp; If the data is misused, shared, redistributed, or causes any harm, loss, complaint, breach, or legal case <b>because of sharing or misuse by Evaara Technology</b>, the <b>sole and complete responsibility shall lie on Evaara Technology</b>."))
story.append(P("8.2 &nbsp; The Developer shall have <b>no hand, role, or liability</b> in any such misuse, sharing, redistribution, breach, or downstream use by the Company or any third party. This Contract follows that regulation expressly."))
story.append(P("8.3 &nbsp; If any breach is found out or any legal case happens in relation to the use, sharing, or misuse of the data after delivery, the same shall be borne and answered by <b>Evaara Technology</b>, and Evaara Technology shall indemnify and keep the Developer harmless against all claims, losses, damages, penalties, and costs arising therefrom, except where caused solely by the Developer's wilful misconduct in performing Clause 1."))
story.append(P("8.4 &nbsp; Nothing in this Clause relieves either Party of responsibility for its own unlawful acts; however, as between the Parties, post-delivery use/sharing/misuse is the Company's sole responsibility."))

story.append(P("9. &nbsp; GENERAL TERMS",'h1'))
story.append(P("9.1 &nbsp; <b>Confidentiality.</b> Each Party shall keep the terms of this Contract and any non-public information confidential, except as required by law."))
story.append(P("9.2 &nbsp; <b>No assignment.</b> Neither Party shall assign this Contract or share the data in violation of Clauses 6-7 without the other Party's prior writing."))
story.append(P("9.3 &nbsp; <b>Amendments.</b> Any change to scope, districts, fields, value, or delivery rate must be recorded in writing and signed by both Parties."))
story.append(P("9.4 &nbsp; <b>Termination.</b> Either Party may terminate by written notice of ______ days. On termination, the Developer shall be paid for work/deliveries completed up to that date on a pro-rata basis of Rs. 40,000 (after adjusting the Rs. 15,000 advance already paid), unless otherwise agreed in writing."))
story.append(P("9.5 &nbsp; <b>Governing Law.</b> This Contract shall be governed by the laws of India. Courts at ____________________ shall have jurisdiction. <i>(fill at signing)</i>"))
story.append(P("9.6 &nbsp; <b>Entire Agreement.</b> This document, including Schedule A, is the entire agreement between the Parties for JustDial scraping described herein and supersedes prior oral discussions on this subject."))

story.append(P("10. &nbsp; ACCEPTANCE &amp; SIGNATURES",'h1'))
story.append(P("By signing below, both Parties acknowledge that they have read, understood, and agree to all clauses above - including the <b>total contract value of Rs. 40,000, comprising Rs. 15,000 advance token money and the balance of Rs. 25,000 payable after completion</b>; that <b>scraping shall start as soon as the advance token money is credited in the Developer's account, from that day itself (Start Date)</b>; delivery of one to two districts per day from the Start Date due to frequent IP bans, lead-generation-only use, non-sharing/no-misuse regulation, and sole responsibility of Evaara Technology for post-delivery sharing/misuse/breach/legal cases."))
story.append(Spacer(1,5*mm))
sig=[[P("<b>For Evaara Technology</b>",'cellH'),P("<b>Developer / Engineer</b>",'cellH')],
 [P("Name: __________________________<br/><br/>Signature: __________________________<br/><br/>Date: __________________________<br/><br/>Seal / Stamp (if applicable):",'cell'),
  P(f"Name: <b>{DEV}</b><br/><br/>Signature: __________________________<br/><br/>Date: __________________________",'cell')]]
sgt=styled(sig,[87*mm,87*mm]); sgt.setStyle(TableStyle([('BACKGROUND',(0,1),(0,1),GREY)])); story.append(sgt)
story.append(Spacer(1,8*mm)); story.append(HRFlowable(width="100%",thickness=0.6,color=ACCENT,spaceAfter=4,spaceBefore=2))
story.append(P("Signed at: ________________________________________ &nbsp;|&nbsp; Date: ____________________",'small'))
story.append(Spacer(1,3*mm))
story.append(P("This is a privately drafted contract template recording the Parties' agreed terms as above. Both Parties are advised to fill all blanks, complete Schedule A, and take independent legal advice before signing if desired.",'small'))

doc.build(story,onFirstPage=footer,onLaterPages=footer)
print("OK",OUT,os.path.getsize(OUT))
