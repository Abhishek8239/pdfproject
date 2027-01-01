import docx,openpyxl,datetime
from docx.shared import Pt,RGBColor,Inches
from openpyxl.chart import BarChart,Reference
from openpyxl.styles import Font,PatternFill
from PIL import Image
Image.new('RGB',(300,120),(20,90,160)).save('fx/a.png')
d=docx.Document();s=d.sections[0];s.header.paragraphs[0].text='HEADER KEEP';s.footer.paragraphs[0].text='FOOTER KEEP'
d.add_heading('Quarterly report',0);d.add_heading('Summary',1)
p=d.add_paragraph('Sales were ');r=p.add_run('strong');r.bold=True;p.add_run(' in the ');r=p.add_run('north');r.italic=True;r.font.color.rgb=RGBColor(200,0,0);r.font.size=Pt(16);p.add_run(' region.')
for t in('One','Two'):d.add_paragraph(t,style='List Bullet')
for t in('First','Second','Third'):d.add_paragraph(t,style='List Number')
t=d.add_table(3,3,style='Table Grid')
for i in range(3):
  for j in range(3):t.cell(i,j).text=f'r{i}c{j}'
d.add_picture('fx/a.png',Inches(2));d.add_paragraph('नमस्ते दुनिया');d.add_paragraph('Untouched last');d.save('fx/a.docx')
w=openpyxl.Workbook();x=w.active;x.title='Sales';x.append(['Item','Qty','Price','Total','Date','Pct'])
for i in range(2,8):x.append([f'Item {i}',i,i*10.5,f'=B{i}*C{i}',datetime.date(2026,12,i),.1*i])
for c in x[1]:c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='0A2540')
for i in range(2,8):x[f'F{i}'].number_format='0%'
x['D8']='=SUM(D2:D7)';x['A10']='Merged';x.merge_cells('A10:C10')
c=BarChart();c.add_data(Reference(x,min_col=2,min_row=1,max_row=7),titles_from_data=True);x.add_chart(c,'H2')
y=w.create_sheet('Sum up');y['A1']='=Sales!D8*2';y['A2']='=IF(A1>100,"big","small")';w.save('fx/a.xlsx')
open('fx/a.csv','w',newline='').write('id,name,amt\r\n00123,"Rao, A",10.50\r\n2,"He said ""hi""",3\r\n')
open('fx/a.yml','w').write('trigger:\n  - main\nsteps:\n  - script: echo hi\n')
from reportlab.pdfgen import canvas
c=canvas.Canvas('fx/a.pdf',pagesize=(595,842))
c.drawString(72,770,'Page one');c.acroForm.textfield(name='fullname',x=72,y=700,width=200,height=24);c.acroForm.checkbox(name='agree',x=72,y=660);c.showPage()
c.setPageRotation(90);c.drawString(72,770,'Page two rotated');c.showPage();c.drawString(72,770,'Page three');c.save()
