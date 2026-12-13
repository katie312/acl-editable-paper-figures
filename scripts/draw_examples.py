"""Render two synthetic, editable style specimens. Requires python-pptx >= 1."""
import argparse
from math import cos, sin, pi
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE as Shape, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN, MSO_AUTO_SIZE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Pt

INK, WHITE, NIGHT = "22314A", "FFFFFF", "17273F"
TEAL, MINT = "26776C", "E0F3EC"
BLUE, ICE = "465D95", "E8EDFA"
RUST, PEACH = "A94428", "FCE6DB"
OCHRE, SAND = "845A16", "FFF1C4"
PLUM, LILAC = "705484", "EFE7F6"
SLATE, RULE, FOG = "536078", "B7C3D4", "F0F3F7"
CORAL, SUN = "DF835F", "F1BD54"
BODY, HEADING = "Times New Roman", "Comic Sans MS"
UNIT = 5760  # 1000 drawing units = 160 mm in EMUs


def u(value):
    return round(value * UNIT)


def color(value):
    return RGBColor.from_string(value)


class Canvas:
    def __init__(self, height):
        self.deck = Presentation()
        self.deck.slide_width = u(1000)
        self.deck.slide_height = u(height)
        self.shapes = self.deck.slides.add_slide(self.deck.slide_layouts[6]).shapes

    def group(self, start, name):
        group = self.shapes.add_group_shape(list(self.shapes)[start:])
        group.name = name
        return group

    def box(self, x, y, w, h, fill, stroke=None, radius=0, kind=None, shadow=False):
        kind = kind or (Shape.ROUNDED_RECTANGLE if radius else Shape.RECTANGLE)
        obj = self.shapes.add_shape(kind, u(x), u(y), u(w), u(h))
        if radius:
            obj.adjustments[0] = min(0.5, radius / min(w, h))
        obj.fill.solid()
        obj.fill.fore_color.rgb = color(fill)
        if stroke:
            obj.line.color.rgb = color(stroke)
            obj.line.width = Pt(.63)
        else:
            obj.line.fill.background()
        obj.shadow.inherit = False
        if shadow:
            effects = obj._element.spPr.find(qn("a:effectLst"))
            effects.append(parse_xml(
                f'<a:outerShdw {nsdecls("a")} blurRad="26500" dist="13700" '
                'dir="5400000" rotWithShape="0"><a:srgbClr val="263653">'
                '<a:alpha val="17000"/></a:srgbClr></a:outerShdw>'))
        return obj

    def dot(self, x, y, r, fill):
        return self.box(x-r, y-r, 2*r, 2*r, fill, kind=Shape.OVAL)

    def path(self, points, fill):
        obj = self.shapes.build_freeform(*map(u, points[0]))
        obj.add_line_segments([(u(x), u(y)) for x, y in points[1:]], close=True)
        shape = obj.convert_to_shape()
        shape.fill.solid()
        shape.fill.fore_color.rgb = color(fill)
        shape.line.fill.background()
        shape.shadow.inherit = False
        return shape

    def line(self, x1, y1, x2, y2, ink, weight=.8, arrow=False):
        obj = self.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(u, (x1,y1,x2,y2)))
        obj.line.width = Pt(weight)
        obj.line.color.rgb = color(ink)
        if arrow:
            obj._element.spPr.find(qn("a:ln")).append(parse_xml(
                f'<a:tailEnd {nsdecls("a")} type="triangle" w="med" len="med"/>'))
        return obj

    def text(self, x, cy, width, value, size=8.2, ink=INK, bold=False, center=False, font=BODY):
        obj = self.shapes.add_textbox(u(x), u(cy-14), u(width), u(28))
        obj.name = value
        frame = obj.text_frame
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.word_wrap = False
        frame.margin_top = frame.margin_bottom = frame.margin_left = frame.margin_right = 0
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = frame.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
        para.space_after = para.space_before = Pt(0)
        run = para.add_run()
        run.text = value
        run.font.name, run.font.size, run.font.bold = font, Pt(size), bold
        run.font.color.rgb = color(ink)
        return obj

    def badge(self, x, y, letter, ink):
        start = len(self.shapes)
        self.dot(x,y,10.9,ink)
        offset = 2.4 if letter == "Q" else 1.45
        self.text(x-11,y-offset,22,letter,7.6,WHITE,True,True)
        self.group(start, "Badge "+letter)

    def icon(self, x, y, name):
        start = len(self.shapes)
        if name == "lens":
            self.line(x+4,y+3,x+12,y+11,BLUE,2.8)
            self.dot(x-3,y-3,10,SLATE)
            self.dot(x-3,y-3,7,"B6E0EF")
            self.dot(x-5,y-5,2.5,WHITE)
        elif name == "clock":
            self.dot(x,y,12,BLUE)
            self.dot(x,y,9,WHITE)
            self.line(x,y-6,x,y,BLUE,1.2)
            self.line(x,y,x+5,y+3,RUST,1.2)
            self.dot(x,y,1.8,SLATE)
        elif name == "camera":
            self.box(x-14,y-8,28,18,BLUE,radius=3)
            self.box(x-8,y-12,12,5,SLATE,radius=1)
            self.dot(x,y+1,7,WHITE)
            self.dot(x,y+1,5,"58A8AE")
            self.dot(x+10,y-4,1.5,SUN)
        elif name == "check":
            self.box(x-11,y-11,22,22,"57A78D",radius=4)
            self.line(x-7,y,x-2,y+5,WHITE,1.6)
            self.line(x-2,y+5,x+7,y-6,WHITE,1.6)
        elif name == "buoy":
            self.dot(x,y-3,4,CORAL)
            self.path([(x-3,y),(x+3,y),(x+10,y+8),(x-10,y+8)],RUST)
            self.box(x-12,y+8,24,3,"5397B4")
        elif name == "ship":
            self.box(x-8,y-6,15,9,"6199BF",radius=2)
            self.box(x-4,y-11,7,5,BLUE)
            self.path([(x-14,y+2),(x+14,y+2),(x+8,y+10),(x-9,y+10)],CORAL)
            self.line(x-12,y+12,x+12,y+12,TEAL,1.1)
        elif name == "sun":
            for j in range(8):
                a = pi*j/4
                self.line(x+9*cos(a),y+9*sin(a),x+13*cos(a),y+13*sin(a),CORAL,1.1)
            self.dot(x,y,7.5,SUN)
        elif name == "agent":
            self.line(x,y-7,x,y-14,SLATE,1)
            self.dot(x,y-14,2.5,SUN)
            self.box(x-14,y-9,28,21,"94CFC4",TEAL,6)
            self.box(x-10,y-5,20,12,NIGHT,radius=4)
            for dx in (-5,5):
                self.dot(x+dx,y+1,2.3,WHITE)
        else:
            raise ValueError(name)
        self.group(start, "Icon "+name)

    def header(self, x, y, w, label, ink, icon):
        self.icon(x+14,y,icon)
        self.text(x+36,y-1,w-36,label,8.8,ink,True,font=HEADING)

    def scene(self, x, y, w, h, step, dusk=False):
        """Original vector illustration. Each frame is one replaceable group."""
        start = len(self.shapes)
        sky, water = ("EED0B3","799BAE") if dusk else ("CBE6ED","4C97AB")
        self.box(x,y,w,h,sky)
        self.dot(x+w*.75,y+h*.24,h*.135,"F4A25E" if dusk else "FFF0BB")
        for j in range(2):
            self.path([(x,y+h*.56),(x,y+h*.33),(x+w*.17,y+h*(.23+.11*j)),
                       (x+w*.38,y+h*.42),(x+w*.62,y+h*(.21+.12*j)),
                       (x+w*.81,y+h*.39),(x+w,y+h*.28),(x+w,y+h*.56)],
                      ("BEA59E","847F92")[j] if dusk else ("8EBCC4","518A91")[j])
        self.box(x,y+h*.5,w,h*.5,water)
        for j in range(7):
            xx=x+w*(.03+.129*j)
            yy=y+h*(.6+.12*((j+step)%3))
            self.line(xx,yy,xx+w*.08,yy,"BCE2E2",.52)
        self.path([(x,y+h*.51),(x+29,y+h*.47),(x+39,y+h*.61),(x,y+h*.61)],SLATE)
        self.path([(x+12,y+h*.50),(x+16,y+11),(x+23,y+11),(x+27,y+h*.50)],"FFF7E1")
        self.box(x+14,y+16,11,5,RUST)
        self.box(x+15,y+8,9,6,NIGHT)
        self.box(x+17,y+9,5,4,SUN)
        self.path([(x+12,y+8),(x+19,y+3),(x+26,y+8)],RUST)
        bx, by = x+w*(.35+.15*step), y+h*.69
        if dusk:
            self.line(bx,by,bx,by-27,NIGHT,.9)
            self.path([(bx-1,by-25),(bx-1,by-3),(bx-16,by-3)],WHITE)
            self.path([(bx+2,by-21),(bx+2,by-3),(bx+13,by-3)],SUN)
        else:
            self.box(bx-15,by-13,29,13,WHITE,radius=1)
            self.box(bx-10,by-19,18,6,RUST)
            for dx in (-11,-4,3):
                self.box(bx+dx,by-10,5,5,BLUE)
        self.path([(bx-22,by),(bx+22,by),(bx+14,by+8),(bx-16,by+8)],NIGHT)
        self.box(bx-14,by+6,27,2,CORAL)
        self.line(bx-29,by+10,bx+18,by+10,"CAF0EC",.85)
        self.dot(x+w*.56,y+h*.82,3.8,"F37842")
        self.line(x+w*.56-6,y+h*.82+4,x+w*.56+6,y+h*.82+4,WHITE,.65)
        self.group(start, f"Scene {step+1}")

    def strip(self, x, y, width, h, dusk=False, steps=(0,1,2,3)):
        fw = (width-3*(len(steps)-1))/len(steps)
        for i,step in enumerate(steps):
            left = x+i*(fw+3)
            self.scene(left,y,fw,h,step,dusk)
            last = step == 3
            self.box(left,y+h,fw,22,RUST if last else NIGHT)
            self.text(left,y+h+10,fw,("Ask " if last else "")+f"{step*3} s",7.7,WHITE,center=True)

    def bracket(self, x, end, y, label):
        for xx in (x,end):
            self.line(xx,y-6,xx,y,OCHRE,.65)
        self.line(x,y,end,y,OCHRE,.65)
        middle = (x+end)/2
        self.box(middle-68,y-10,136,21,SAND,radius=10)
        self.text(middle-68,y-1,136,label,7.7,OCHRE,True,True)

    def save(self, path):
        props = self.deck.core_properties
        props.author = props.last_modified_by = props.comments = ""
        for ref in self.shapes._spTree.xpath(".//a:effectRef"):
            ref.set("idx", "0")
        self.deck.save(path)


def overview(out):
    c = Canvas(462)
    c.header(8,21,320,"Harbor observations",INK,"camera")
    c.text(332,21,260,"Illustrative data",8.1,SLATE,True,True)
    for j,(title,ink,tint,icon,q,a) in enumerate([
        ("Scene recognition", TEAL,MINT,"lens","Which vessel is visible now?","A ferry with a red roof."),
        ("Motion tracking", BLUE,ICE,"clock","Which way did the sailboat move?","To the right, past the orange buoy.")]):
        start = len(c.shapes)
        y=46+j*208
        c.box(6,y,588,196,WHITE,ink,10,shadow=True)
        c.box(7,y+1,586,31,tint,radius=9)
        c.box(7,y+20,586,12,tint)
        c.header(16,y+16,343,title,ink,icon)
        c.text(388,y+16,195,"At the query" if not j else "Before the query",7.9,ink,center=True)
        c.strip(15,y+38,570,63,bool(j))
        c.bracket(444 if not j else 15,585 if not j else 441,y+135,"Evidence  9 s" if not j else "Evidence  0–6 s")
        c.badge(27,y+157,"Q",ink)
        c.badge(27,y+181,"A",ink)
        c.text(47,y+157,430,q,8.45,INK,True)
        c.text(47,y+181,430,a,8.4)
        c.icon(501,y+168,"camera" if not j else "ship")
        c.line(525,y+168,549,y+168,ink,.93,True)
        c.icon(571,y+168,"ship" if not j else "buoy")
        c.group(start,title)
    c.header(655,23,320,"Question distribution",BLUE,"sun")
    data = CategoryChartData()
    data.categories = ["Type","Color","Order","Motion"]
    data.add_series("Family", [40,0,40,0])
    data.add_series("Skill", [24,16,20,20])
    cx,cy,r = 799,249,192
    chart = c.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT,u(cx-r),u(cy-r),u(2*r),u(2*r),data).chart
    chart.has_legend = chart.has_title = False
    for series,palette in zip(chart.series,[[TEAL,TEAL,BLUE,BLUE],["B5DFD0","81C2B6","B2C1E1","D4DEF4"]]):
        for point,shade in zip(series.points,palette):
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = color(shade)
            point.format.line.color.rgb = color(WHITE)
            point.format.line.width = Pt(.8)
    area = chart._chartSpace.xpath(".//c:plotArea")[0]
    old = area.find(qn("c:layout"))
    if old is not None:
        area.remove(old)
    area.insert(0,parse_xml(f'<c:layout {nsdecls("c")}><c:manualLayout><c:layoutTarget val="inner"/>'
        '<c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="factor"/><c:hMode val="factor"/>'
        '<c:x val="0"/><c:y val="0"/><c:w val="1"/><c:h val="1"/></c:manualLayout></c:layout>'))
    ring = area.find(qn("c:doughnutChart"))
    for key,val in [("firstSliceAng",0),("holeSize",31)]:
        prop=ring.find(qn("c:"+key))
        if prop is None:
            prop=parse_xml(f'<c:{key} {nsdecls("c")} val="{val}"/>')
            ring.append(prop)
        prop.set("val",str(val))
    c.text(cx-45,cy-12,90,"80",11.1,INK,True,True)
    c.text(cx-50,cy+12,100,"questions",7.9,INK,center=True)
    for dx,word in [(-96,"Events"),(96,"Scenes")]:
        c.text(cx+dx-36,cy-13,72,word,7.7,WHITE,True,True)
        c.text(cx+dx-36,cy+13,72,"40",9.1,WHITE,True,True)
    # Place each label stack along the curvature of its sector.
    for offsets,icon,label,count in [
            (((109,-116),(124,-96),(135,-77)), "ship", "Type", 24),
            (((121,101),(104,121),(85,137)), "sun", "Color", 16),
            (((-129,89),(-116,110),(-97,129)), "clock", "Order", 20),
            (((-108,-118),(-125,-98),(-137,-77)), "buoy", "Motion", 20)]:
        (ix,iy),(tx,ty),(nx,ny) = offsets
        c.icon(cx+ix,cy+iy,icon)
        c.text(cx+tx-42,cy+ty,84,label,8.0,INK,True,True)
        c.text(cx+nx-40,cy+ny,80,str(count),7.9,INK,center=True)
    c.save(out/"overview.pptx")


def protocol(out):
    c = Canvas(399)
    c.header(8,20,490,"(a)  What the observer sees",BLUE,"camera")
    c.header(550,20,440,"(b)  How replies are scored",TEAL,"check")
    c.line(538,6,538,391,RULE,.6)
    c.strip(8,46,413,65)
    c.line(428,38,428,149,RUST,1.1)
    c.box(436,46,90,87,FOG,RULE,6)
    c.box(471,60,21,28,SLATE,radius=10)
    c.box(476,65,11,19,FOG,radius=5)
    c.box(463,74,37,25,SLATE,radius=5)
    c.dot(481,86,3,WHITE)
    c.text(436,116,90,"Future",8.0,SLATE,True,True)
    c.bracket(8,316,149,"Visible history")
    c.text(321,148,100,"Query",8.0,RUST,True,True)
    c.box(8,172,413,28,ICE,radius=14)
    c.text(8,185,413,"Frames up to and including 9 s",8.4,BLUE,True,True)
    c.box(436,172,90,28,FOG,radius=14)
    c.text(436,185,90,"Hidden",7.9,SLATE,True,True)
    c.box(8,232,233,68,"F5F7FC",BLUE,9)
    c.badge(28,251,"Q",BLUE)
    c.text(48,251,180,"What color is the",8.3,INK,True)
    c.text(48,276,185,"roof of the ferry?",8.3,INK,True)
    c.line(249,266,275,266,BLUE,.95,True)
    c.box(283,232,95,68,WHITE,TEAL,9,shadow=True)
    c.line(330,207,330,225,TEAL,.95,True)
    c.icon(330,256,"agent")
    c.text(283,282,95,"Observer",8,TEAL,True,True)
    c.line(385,266,409,266,TEAL,.95,True)
    c.box(416,232,110,68,MINT,TEAL,10)
    c.text(416,251,110,"Reply",7.8,TEAL,True,True)
    c.text(416,276,110,"Red",9,INK,True,True)
    c.box(8,334,233,52,"FFF8E7",OCHRE,6)
    c.text(8,348,233,"Answer key",8,OCHRE,True,True)
    c.text(8,371,233,"Red",8,INK,False,True)
    c.line(249,360,275,360,OCHRE,.95,True)
    c.line(470,307,470,327,TEAL,.95,True)
    c.box(283,334,243,52,"F1FAF7",TEAL,8)
    c.icon(323,360,"check")
    c.text(344,360,173,"Exact match",8.6,TEAL,True)
    c.text(553,60,437,"Three illustrative requests",8.6,INK,True)
    for j,(reply,score,hue,tint) in enumerate([
            ("Red","Correct",TEAL,MINT),("Blue","Wrong",RUST,PEACH),("No reply","Missing",SLATE,FOG)]):
        y=96+52*j
        c.box(553,y-20,135,40,tint,radius=7)
        c.text(553,y,135,reply,8.3,hue,True,True)
        c.line(697,y,740,y,hue,.92,True)
        c.box(749,y-20,240,40,tint,radius=7)
        if j == 0:
            c.icon(778,y,"check")
        elif j == 1:
            for sign in [-1,1]:
                c.line(770,y+sign*8,786,y-sign*8,CORAL,1.9)
        else:
            c.icon(778,y,"clock")
        c.text(802,y,170,score,8.3,hue,True)
    c.line(553,238,989,238,RULE,.65)
    c.header(552,263,436,"Reading the scores",PLUM,"lens")
    for j,(label,ratio) in enumerate([
            ("Coverage","2 replies / 3 requests"),
            ("Accuracy on replies","1 correct / 2 replies"),
            ("Overall accuracy","1 correct / 3 requests")]):
        y=299+j*34
        c.text(555,y,218,label,8.2,INK,True)
        c.text(788,y,205,ratio,8.2,TEAL)
    c.save(out/"protocol.pptx")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    folder = parser.parse_args().out
    folder.mkdir(parents=True, exist_ok=True)
    overview(folder)
    protocol(folder)
