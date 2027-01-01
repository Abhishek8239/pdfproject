from pptx import Presentation
from pptx.util import Inches as I,Pt
from pptx.dml.color import RGBColor as C
from pptx.enum.shapes import MSO_SHAPE as M
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE as X
p=Presentation();L=p.slide_layouts
s=p.slides.add_slide(L[0]);s.shapes.title.text='Cloud migration';s.placeholders[1].text='Quarterly review';s.notes_slide.notes_text_frame.text='NOTE KEEP'
s=p.slides.add_slide(L[1]);s.shapes.title.text='Key points';t=s.placeholders[1].text_frame;t.text='First point'
q=t.add_paragraph();q.text='Nested point';q.level=1;q=t.add_paragraph();r=q.add_run();r.text='Bold ';r.font.bold=True;r=q.add_run();r.text='red';r.font.color.rgb=C(200,0,0);r=q.add_run();r.text=' नमस्ते'
s=p.slides.add_slide(L[5]);s.shapes.title.text='Objects'
tb=s.shapes.add_table(3,3,I(.5),I(1.6),I(4.5),I(1.5)).table
for i in range(3):
  for j in range(3):tb.cell(i,j).text=f'r{i}c{j}'
d=CategoryChartData();d.categories=['a','b'];d.add_series('s',(3,5));s.shapes.add_chart(X.COLUMN_CLUSTERED,I(5.3),I(1.6),I(4),I(2.4),d)
pic=s.shapes.add_picture('fx/a.png',I(.5),I(3.6),I(2));pic.crop_left=.5
a=s.shapes.add_shape(M.ROUNDED_RECTANGLE,I(3),I(4.3),I(2),I(1));a.text='Rounded';b=s.shapes.add_shape(M.RIGHT_ARROW,I(5.2),I(4.4),I(1.4),I(.8));b.rotation=20
g=s.shapes.add_group_shape();o=g.shapes.add_shape(M.OVAL,I(7),I(4.5),I(1),I(1));o.text='G1';g.shapes.add_shape(M.ISOSCELES_TRIANGLE,I(8.2),I(4.5),I(1),I(1))
s.shapes.add_connector(1,I(.5),I(6),I(9),I(6.5))
p.save('fx/a.pptx')
