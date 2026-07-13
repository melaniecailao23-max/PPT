#!/usr/bin/env python3
"""
Build the Time Management PowerPoint presentation with all homework requirements.
Uses raw XML manipulation since python-pptx is not available.
"""

import zipfile
import shutil
import os
import copy
from io import BytesIO

# File paths
BASE_DIR = "/projects/sandbox/PPT"
MAIN_PPTX = os.path.join(BASE_DIR, "Cailao_Exp22_PPT_Ch01_ML1_TimeManagement.pptx")
TIME_PPTX = os.path.join(BASE_DIR, "Time.pptx")
THEME_FILE = os.path.join(BASE_DIR, "Gallery 2.thmx")
STEAL_IMG = os.path.join(BASE_DIR, "Steal.jpg")
TIME_MARCHES_IMG = os.path.join(BASE_DIR, "TimeMarches.jpg")
OUTPUT_PPTX = os.path.join(BASE_DIR, "Cailao_Exp22_PPT_Ch01_ML1_TimeManagement.pptx")

# EMU constants (English Metric Units - 914400 EMU = 1 inch)
EMU_PER_INCH = 914400

def inches_to_emu(inches):
    return int(inches * EMU_PER_INCH)


# ============================================================
# ASPECT COLOR SCHEME (Step 3)
# ============================================================
ASPECT_COLOR_SCHEME = '''        <a:clrScheme name="Aspect">
            <a:dk1>
                <a:sysClr val="windowText" lastClr="000000"/>
            </a:dk1>
            <a:lt1>
                <a:sysClr val="window" lastClr="FFFFFF"/>
            </a:lt1>
            <a:dk2>
                <a:srgbClr val="323232"/>
            </a:dk2>
            <a:lt2>
                <a:srgbClr val="E3DED1"/>
            </a:lt2>
            <a:accent1>
                <a:srgbClr val="F07F09"/>
            </a:accent1>
            <a:accent2>
                <a:srgbClr val="9F2936"/>
            </a:accent2>
            <a:accent3>
                <a:srgbClr val="1B587C"/>
            </a:accent3>
            <a:accent4>
                <a:srgbClr val="4E8542"/>
            </a:accent4>
            <a:accent5>
                <a:srgbClr val="604878"/>
            </a:accent5>
            <a:accent6>
                <a:srgbClr val="C19859"/>
            </a:accent6>
            <a:hlink>
                <a:srgbClr val="6B9F25"/>
            </a:hlink>
            <a:folHlink>
                <a:srgbClr val="B26B02"/>
            </a:folHlink>
        </a:clrScheme>'''


# ============================================================
# CORBEL FONT SCHEME (Step 3)
# ============================================================
CORBEL_FONT_SCHEME = '''        <a:fontScheme name="Corbel">
            <a:majorFont>
                <a:latin typeface="Corbel" panose="020B0503020204020204"/>
                <a:ea typeface=""/>
                <a:cs typeface=""/>
                <a:font script="Jpan" typeface="HG&#65402;&#65438;&#65404;&#65391;&#65400;M"/>
                <a:font script="Hang" typeface="&#47569;&#51008; &#44256;&#46357;"/>
                <a:font script="Hans" typeface="&#23435;&#20307;"/>
                <a:font script="Hant" typeface="&#26032;&#32048;&#26126;&#39636;"/>
                <a:font script="Arab" typeface="Tahoma"/>
                <a:font script="Hebr" typeface="Gisha"/>
                <a:font script="Thai" typeface="DilleniaUPC"/>
                <a:font script="Ethi" typeface="Nyala"/>
                <a:font script="Beng" typeface="Vrinda"/>
                <a:font script="Gujr" typeface="Shruti"/>
                <a:font script="Khmr" typeface="DaunPenh"/>
                <a:font script="Knda" typeface="Tunga"/>
                <a:font script="Guru" typeface="Raavi"/>
                <a:font script="Cans" typeface="Euphemia"/>
                <a:font script="Cher" typeface="Plantagenet Cherokee"/>
                <a:font script="Yiii" typeface="Microsoft Yi Baiti"/>
                <a:font script="Tibt" typeface="Microsoft Himalaya"/>
                <a:font script="Thaa" typeface="MV Boli"/>
                <a:font script="Deva" typeface="Mangal"/>
                <a:font script="Telu" typeface="Gautami"/>
                <a:font script="Taml" typeface="Latha"/>
                <a:font script="Syrc" typeface="Estrangelo Edessa"/>
                <a:font script="Orya" typeface="Kalinga"/>
                <a:font script="Mlym" typeface="Kartika"/>
                <a:font script="Laoo" typeface="DokChampa"/>
                <a:font script="Sinh" typeface="Iskoola Pota"/>
                <a:font script="Mong" typeface="Mongolian Baiti"/>
                <a:font script="Viet" typeface="Tahoma"/>
                <a:font script="Uigh" typeface="Microsoft Uighur"/>
                <a:font script="Geor" typeface="Sylfaen"/>
            </a:majorFont>
            <a:minorFont>
                <a:latin typeface="Corbel" panose="020B0503020204020204"/>
                <a:ea typeface=""/>
                <a:cs typeface=""/>
                <a:font script="Jpan" typeface="HG&#65402;&#65438;&#65404;&#65391;&#65400;M"/>
                <a:font script="Hang" typeface="&#47569;&#51008; &#44256;&#46357;"/>
                <a:font script="Hans" typeface="&#23435;&#20307;"/>
                <a:font script="Hant" typeface="&#26032;&#32048;&#26126;&#39636;"/>
                <a:font script="Arab" typeface="Tahoma"/>
                <a:font script="Hebr" typeface="Gisha"/>
                <a:font script="Thai" typeface="DilleniaUPC"/>
                <a:font script="Ethi" typeface="Nyala"/>
                <a:font script="Beng" typeface="Vrinda"/>
                <a:font script="Gujr" typeface="Shruti"/>
                <a:font script="Khmr" typeface="DaunPenh"/>
                <a:font script="Knda" typeface="Tunga"/>
                <a:font script="Guru" typeface="Raavi"/>
                <a:font script="Cans" typeface="Euphemia"/>
                <a:font script="Cher" typeface="Plantagenet Cherokee"/>
                <a:font script="Yiii" typeface="Microsoft Yi Baiti"/>
                <a:font script="Tibt" typeface="Microsoft Himalaya"/>
                <a:font script="Thaa" typeface="MV Boli"/>
                <a:font script="Deva" typeface="Mangal"/>
                <a:font script="Telu" typeface="Gautami"/>
                <a:font script="Taml" typeface="Latha"/>
                <a:font script="Syrc" typeface="Estrangelo Edessa"/>
                <a:font script="Orya" typeface="Kalinga"/>
                <a:font script="Mlym" typeface="Kartika"/>
                <a:font script="Laoo" typeface="DokChampa"/>
                <a:font script="Sinh" typeface="Iskoola Pota"/>
                <a:font script="Mong" typeface="Mongolian Baiti"/>
                <a:font script="Viet" typeface="Tahoma"/>
                <a:font script="Uigh" typeface="Microsoft Uighur"/>
                <a:font script="Geor" typeface="Sylfaen"/>
            </a:minorFont>
        </a:fontScheme>'''


# ============================================================
# SLIDE XML TEMPLATES
# ============================================================

# Slide 1: Title Slide with "Time Management" and "Use Your Time Wisely"
SLIDE1_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="ctrTitle"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Time Management</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Subtitle 2"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Use Your Time Wisely</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''


# After importing Time.pptx slides and reorganizing:
# Original Time.pptx: slide1(TM Skills), slide2(Fact), slide3(TM definition), 
#   slide4(Time Marches), slide5(Self-Mgmt), slide6(Time Stealers), slide7(Routines), slide8(Conclusion)
# 
# After inserting Time.pptx slides after Slide 1:
# Slide 1: Title (Time Management / Use Your Time Wisely) 
# Slide 2: Time Management Skills (from Time slide 1)
# Slide 3: Fact: Poor Time Management... (from Time slide 2)
# Slide 4: Time Management definition (from Time slide 3)
# Slide 5: Time Marches on (from Time slide 4)
# Slide 6: Time Management is Self-Management (from Time slide 5)
# Slide 7: Possible Time Stealers (from Time slide 6)
# Slide 8: Establish Effective Routines (from Time slide 7)
# Slide 9: Conclusion (from Time slide 8)
#
# Step 6: Delete Slide 2, Move Slide 3 to become Slide 2:
# Delete "Time Management Skills" (slide 2)
# Move "Fact: Poor Time Management..." (was slide 3) to become Slide 2
# Result:
# Slide 1: Title (Time Management / Use Your Time Wisely)
# Slide 2: Fact: Poor Time Management... 
# Slide 3: Time Management definition
# Slide 4: Time Marches on
# Slide 5: Time Management is Self-Management
# Slide 6: Possible Time Stealers
# Slide 7: Establish Effective Routines
# Slide 8: Conclusion
#
# Step 7: Click Slide 5, add new slide after it (becomes Slide 6)
# Change layout to Content with Caption
# Result:
# Slide 1: Title
# Slide 2: Fact
# Slide 3: Time Management definition 
# Slide 4: Time Marches on
# Slide 5: Time Management is Self-Management
# Slide 6: NEW - What's Stealing Your Time? (Content with Caption)
# Slide 7: Possible Time Stealers
# Slide 8: Establish Effective Routines
# Slide 9: Conclusion

# Slide 2: Fact: Poor Time Management (from Time slide 2)
SLIDE2_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Fact: Poor Time Management Costs More Than Just Time</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Content Placeholder 2"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph idx="1"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Money</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Energy</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Credibility</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Career advancement potential</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Respect from peers and supervisors</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Even business</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''


# Slide 3: Time Management definition - will be converted to Basic Block List SmartArt (Step 13)
SLIDE3_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="557752" y="2565420"/>
            <a:ext cx="8771557" cy="1400530"/>
          </a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="6600" dirty="0"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr><a:t>Time Management</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr>
          <p:cNvPr id="4" name="Content Placeholder 3"/>
          <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
          <p:nvPr><p:ph idx="1"/></p:nvPr>
        </p:nvGraphicFramePr>
        <p:xfrm>
          <a:off x="633166" y="3822191"/>
          <a:ext cx="10925667" cy="1938992"/>
        </p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
            <dgm:relIds r:dm="rId2" r:lo="rId3" r:qs="rId4" r:cs="rId5"/>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''


# Slide 4: Time Marches on - with TimeMarches.jpg image (Steps 10-11)
# Layout changed to Title and Content, image inserted
SLIDE4_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Time Marches on Even if We Accomplish Nothing!</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="5" name="Content Placeholder 4"/>
          <p:cNvPicPr><a:picLocks noGrp="1"/></p:cNvPicPr>
          <p:nvPr><p:ph idx="1"/></p:nvPr>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rId2"/>
          <a:srcRect t="12000" b="12000"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm>
            <a:off x="2468880" y="2286000"/>
            <a:ext cx="7223760" cy="4114800"/>
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:ln w="12700">
            <a:solidFill><a:schemeClr val="bg2"/></a:solidFill>
          </a:ln>
          <a:effectLst>
            <a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0">
              <a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr>
            </a:outerShdw>
          </a:effectLst>
        </p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''


# Slide 5: Time Management is Self-Management - convert to Vertical Box List SmartArt (Step 12)
# Note: Spelling corrected from "Managmenet" to "Management" (Step 14)
SLIDE5_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="751234" y="906718"/>
            <a:ext cx="10689531" cy="1508760"/>
          </a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr><a:normAutofit/></a:bodyPr>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Time Management is Self-Management</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr>
          <p:cNvPr id="6" name="Content Placeholder 5"/>
          <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
          <p:nvPr><p:ph idx="1"/></p:nvPr>
        </p:nvGraphicFramePr>
        <p:xfrm>
          <a:off x="839788" y="2505075"/>
          <a:ext cx="10515600" cy="3684588"/>
        </p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
            <dgm:relIds r:dm="rId2" r:lo="rId3" r:qs="rId4" r:cs="rId5"/>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''


# Slide 6: NEW - "What's Stealing Your Time?" (Content with Caption layout)
# With Steal.jpg image, speaker note (Steps 7, 8, 9, 15)
SLIDE6_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="1534642" y="798973"/>
            <a:ext cx="3183128" cy="2247117"/>
          </a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="4400" b="1" dirty="0"/><a:t>What&#x2019;s Stealing Your Time?</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="4" name="Content Placeholder 3"/>
          <p:cNvPicPr><a:picLocks noGrp="1"/></p:cNvPicPr>
          <p:nvPr><p:ph idx="1"/></p:nvPr>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rId2"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm>
            <a:off x="4389120" y="1371600"/>
            <a:ext cx="5760720" cy="4658826"/>
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:ln w="12700">
            <a:solidFill><a:schemeClr val="bg2"/></a:solidFill>
          </a:ln>
          <a:scene3d>
            <a:camera prst="perspectiveLeft"/>
            <a:lightRig rig="threePt" dir="t"/>
          </a:scene3d>
          <a:sp3d>
            <a:bevelT w="120650" h="25400"/>
          </a:sp3d>
        </p:spPr>
      </p:pic>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="5" name="Text Placeholder 4"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="body" sz="half" idx="2"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="1534695" y="3205491"/>
            <a:ext cx="3184989" cy="2248181"/>
          </a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="2400" dirty="0"/><a:t>Identify aspects of your personal management that need to improve!</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''


# Slide 7: Possible Time Stealers (from Time slide 6)
SLIDE7_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Possible Time Stealers</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Content Placeholder 2"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph sz="half" idx="1"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="1376313" y="2554664"/>
            <a:ext cx="4565717" cy="3054285"/>
          </a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr><a:normAutofit/></a:bodyPr>
          <a:lstStyle/>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Socializing/Interruptions</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Stress</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Phone/Social Media</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Procrastination</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Acting with Incomplete Information</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="4" name="Content Placeholder 3"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph sz="half" idx="2"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="6249971" y="2554664"/>
            <a:ext cx="5071621" cy="3516198"/>
          </a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr><a:normAutofit/></a:bodyPr>
          <a:lstStyle/>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Unclear Communication</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Inadequate Technical Knowledge</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Inability to Say &#x201C;NO&#x201D;</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Lack of Planning</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Unclear Priorities</a:t></a:r></a:p>
          <a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="2800" dirty="0"/><a:t>Tasks You Should Have Delegated</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''


# Slide 8: Establish Effective Routines (from Time slide 7)
SLIDE8_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Establish Effective Routines</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Content Placeholder 2"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph idx="1"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr numCol="2" spcCol="457200"><a:normAutofit/></a:bodyPr>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="3500" dirty="0"/><a:t>Prepare Daily To-Do Lists</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" sz="3500" dirty="0"/><a:t>Organize Work Area</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" sz="3500" dirty="0"/><a:t>Overcome Procrastination</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" sz="3500" dirty="0"/><a:t>Set Priorities</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" sz="3500" dirty="0"/><a:t>Communicate Clearly</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" sz="3500" dirty="0"/><a:t>Handle Paperwork Once</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" sz="3500" dirty="0"/><a:t>Simplify Repetitive Tasks</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" sz="3500" dirty="0"/><a:t>Do Work Right the First Time</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''

# Slide 9: Conclusion (from Time slide 8)
SLIDE9_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Conclusion</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Content Placeholder 2"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph idx="1"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Workplace is rapidly changing and will continue to do so</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>You will need to be able to adapt and respond to these changes quickly</a:t></a:r></a:p>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Managing time in the workplace will become crucial</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''


# ============================================================
# SmartArt Data XML for Slide 3 (Basic Block List)
# ============================================================
SMARTART_DATA_SLIDE3 = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dgm:ptLst>
    <dgm:pt modelId="0" type="doc">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="1">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Refers to the way we manage ourselves and our tasks in relation to the time we have in a day, a week, or a year.</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
  </dgm:ptLst>
  <dgm:cxnLst>
    <dgm:cxn modelId="2" srcId="0" destId="1" type="parOf" parTransId="10" sibTransId="11"/>
  </dgm:cxnLst>
</dgm:dataModel>'''

# SmartArt Layout for Basic Block List
SMARTART_LAYOUT_SLIDE3 = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
  <dgm:title lang="" val="Basic Block List"/>
  <dgm:desc lang="" val=""/>
  <dgm:catLst><dgm:cat type="list" pri="400"/></dgm:catLst>
</dgm:layoutDef>'''

# SmartArt Style
SMARTART_STYLE = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1">
  <dgm:title lang="" val=""/>
  <dgm:desc lang="" val=""/>
  <dgm:catLst><dgm:cat type="simple" pri="10100"/></dgm:catLst>
</dgm:styleDef>'''

# SmartArt Colors
SMARTART_COLORS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:colorsDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2">
  <dgm:title lang="" val=""/>
  <dgm:desc lang="" val=""/>
  <dgm:catLst><dgm:cat type="accent1" pri="11200"/></dgm:catLst>
</dgm:colorsDef>'''


# ============================================================
# SmartArt Data XML for Slide 5 (Vertical Box List)
# ============================================================
SMARTART_DATA_SLIDE5 = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dgm:ptLst>
    <dgm:pt modelId="0" type="doc">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="1">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Skills needed to manage ourselves</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="2">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Ability to plan</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="3">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Delegate</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="4">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Organize</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="5">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Direct</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="6">
      <dgm:prSet/>
      <dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Control</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
  </dgm:ptLst>
  <dgm:cxnLst>
    <dgm:cxn modelId="10" srcId="0" destId="1" type="parOf" parTransId="100" sibTransId="101"/>
    <dgm:cxn modelId="11" srcId="1" destId="2" type="parOf" parTransId="102" sibTransId="103"/>
    <dgm:cxn modelId="12" srcId="1" destId="3" type="parOf" parTransId="104" sibTransId="105"/>
    <dgm:cxn modelId="13" srcId="1" destId="4" type="parOf" parTransId="106" sibTransId="107"/>
    <dgm:cxn modelId="14" srcId="1" destId="5" type="parOf" parTransId="108" sibTransId="109"/>
    <dgm:cxn modelId="15" srcId="1" destId="6" type="parOf" parTransId="110" sibTransId="111"/>
  </dgm:cxnLst>
</dgm:dataModel>'''

# SmartArt Layout for Vertical Box List
SMARTART_LAYOUT_SLIDE5 = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
  <dgm:title lang="" val="Vertical Box List"/>
  <dgm:desc lang="" val=""/>
  <dgm:catLst><dgm:cat type="list" pri="600"/></dgm:catLst>
</dgm:layoutDef>'''


# ============================================================
# Notes Slide for Slide 6 (Step 15)
# ============================================================
NOTES_SLIDE6 = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Slide Image Placeholder 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="sldImg"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Notes Placeholder 2"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="body" idx="1"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>To better manage your time it will be important to identify aspects of your personal management that may need to improve.</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="4" name="Slide Number Placeholder 3"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="sldNum" sz="quarter" idx="10"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:fld id="{B6F15528-F159-4107-1234-123456789ABC}" type="slidenum"><a:rPr lang="en-US"/><a:t>6</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>'''

# Notes Master
NOTES_MASTER = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Slide Image Placeholder 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="sldImg"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="1371600" y="685800"/>
            <a:ext cx="4114800" cy="3086100"/>
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
          <a:ln><a:noFill/></a:ln>
        </p:spPr>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Notes Placeholder 2"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="body" idx="1"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="685800" y="4400550"/>
            <a:ext cx="5486400" cy="3600450"/>
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:endParaRPr lang="en-US"/></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notesMaster>'''


# ============================================================
# MAIN BUILD FUNCTION
# ============================================================
def build_presentation():
    """Build the final presentation from components."""
    
    # Read the source files
    main_zip = zipfile.ZipFile(MAIN_PPTX, 'r')
    theme_zip = zipfile.ZipFile(THEME_FILE, 'r')
    
    # Create output in memory
    output = BytesIO()
    out_zip = zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED)
    
    # ----------------------------------------------------------
    # 1. Copy slide layouts and slide master from Gallery variant 2
    # ----------------------------------------------------------
    for i in range(1, 12):
        # Slide layouts
        layout_content = theme_zip.read(f'themeVariants/variant2/theme/slideLayouts/slideLayout{i}.xml')
        out_zip.writestr(f'ppt/slideLayouts/slideLayout{i}.xml', layout_content)
        
        # Slide layout rels
        rels_path = f'themeVariants/variant2/theme/slideLayouts/_rels/slideLayout{i}.xml.rels'
        rels_content = theme_zip.read(rels_path)
        out_zip.writestr(f'ppt/slideLayouts/_rels/slideLayout{i}.xml.rels', rels_content)
    
    # Slide master
    master_content = theme_zip.read('themeVariants/variant2/theme/slideMasters/slideMaster1.xml')
    out_zip.writestr('ppt/slideMasters/slideMaster1.xml', master_content)
    
    # Slide master rels (need to add image reference)
    master_rels = theme_zip.read('themeVariants/variant2/theme/slideMasters/_rels/slideMaster1.xml.rels')
    out_zip.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels', master_rels)
    
    # Media image from variant 2
    media_image = theme_zip.read('themeVariants/variant2/theme/media/image1.jpg')
    out_zip.writestr('ppt/media/image1.jpg', media_image)
    
    # ----------------------------------------------------------
    # 2. Build theme with Aspect colors and Corbel fonts
    # ----------------------------------------------------------
    # Start with Gallery variant 2 theme and replace colors/fonts
    theme_content = theme_zip.read('themeVariants/variant2/theme/theme/theme1.xml').decode('utf-8')
    
    # Replace color scheme
    import re
    theme_content = re.sub(
        r'<a:clrScheme[^>]*>.*?</a:clrScheme>',
        ASPECT_COLOR_SCHEME.strip(),
        theme_content,
        flags=re.DOTALL
    )
    
    # Replace font scheme
    theme_content = re.sub(
        r'<a:fontScheme[^>]*>.*?</a:fontScheme>',
        CORBEL_FONT_SCHEME.strip(),
        theme_content,
        flags=re.DOTALL
    )
    
    out_zip.writestr('ppt/theme/theme1.xml', theme_content.encode('utf-8'))
    
    # ----------------------------------------------------------
    # 3. Write all slides
    # ----------------------------------------------------------
    slides = [SLIDE1_XML, SLIDE2_XML, SLIDE3_XML, SLIDE4_XML, SLIDE5_XML, 
              SLIDE6_XML, SLIDE7_XML, SLIDE8_XML, SLIDE9_XML]
    
    for i, slide_xml in enumerate(slides, 1):
        out_zip.writestr(f'ppt/slides/slide{i}.xml', slide_xml.encode('utf-8'))
    
    # ----------------------------------------------------------
    # 4. Write slide relationships
    # ----------------------------------------------------------
    # Slide 1 - Title slide (layout 1)
    slide1_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide1.xml.rels', slide1_rels)
    
    # Slide 2 - Title and Content (layout 2)
    slide2_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide2.xml.rels', slide2_rels)
    
    # Slide 3 - Section Header (layout 3) with SmartArt
    slide3_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout3.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/drawingml/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/drawingml/2006/relationships/diagramLayout" Target="../diagrams/layout1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/drawingml/2006/relationships/diagramStyle" Target="../diagrams/style1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/drawingml/2006/relationships/diagramColors" Target="../diagrams/colors1.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide3.xml.rels', slide3_rels)


    # Slide 4 - Title and Content (layout 2) with TimeMarches.jpg
    slide4_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.jpg"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide4.xml.rels', slide4_rels)
    
    # Slide 5 - Title and Content (layout 2) with SmartArt
    slide5_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/drawingml/2006/relationships/diagramData" Target="../diagrams/data2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/drawingml/2006/relationships/diagramLayout" Target="../diagrams/layout2.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/drawingml/2006/relationships/diagramStyle" Target="../diagrams/style2.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/drawingml/2006/relationships/diagramColors" Target="../diagrams/colors2.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide5.xml.rels', slide5_rels)
    
    # Slide 6 - Content with Caption (layout 8) with Steal.jpg and notes
    slide6_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout8.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image3.jpg"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide6.xml.rels', slide6_rels)
    
    # Slide 7 - Two Content (layout 4)
    slide7_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout4.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide7.xml.rels', slide7_rels)
    
    # Slide 8 - Title and Content (layout 2)
    slide8_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide8.xml.rels', slide8_rels)
    
    # Slide 9 - Title and Content (layout 2)
    slide9_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/slides/_rels/slide9.xml.rels', slide9_rels)


    # ----------------------------------------------------------
    # 5. Write SmartArt diagram files
    # ----------------------------------------------------------
    # Slide 3 SmartArt (Basic Block List)
    out_zip.writestr('ppt/diagrams/data1.xml', SMARTART_DATA_SLIDE3.encode('utf-8'))
    out_zip.writestr('ppt/diagrams/layout1.xml', SMARTART_LAYOUT_SLIDE3.encode('utf-8'))
    out_zip.writestr('ppt/diagrams/style1.xml', SMARTART_STYLE.encode('utf-8'))
    out_zip.writestr('ppt/diagrams/colors1.xml', SMARTART_COLORS.encode('utf-8'))
    
    # Slide 5 SmartArt (Vertical Box List)
    out_zip.writestr('ppt/diagrams/data2.xml', SMARTART_DATA_SLIDE5.encode('utf-8'))
    out_zip.writestr('ppt/diagrams/layout2.xml', SMARTART_LAYOUT_SLIDE5.encode('utf-8'))
    out_zip.writestr('ppt/diagrams/style2.xml', SMARTART_STYLE.encode('utf-8'))
    out_zip.writestr('ppt/diagrams/colors2.xml', SMARTART_COLORS.encode('utf-8'))
    
    # ----------------------------------------------------------
    # 6. Write images
    # ----------------------------------------------------------
    # TimeMarches.jpg -> image2.jpg
    with open(TIME_MARCHES_IMG, 'rb') as f:
        out_zip.writestr('ppt/media/image2.jpg', f.read())
    
    # Steal.jpg -> image3.jpg
    with open(STEAL_IMG, 'rb') as f:
        out_zip.writestr('ppt/media/image3.jpg', f.read())
    
    # ----------------------------------------------------------
    # 7. Write Notes
    # ----------------------------------------------------------
    out_zip.writestr('ppt/notesSlides/notesSlide1.xml', NOTES_SLIDE6.encode('utf-8'))
    
    # Notes slide rels
    notes_slide1_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide6.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/notesSlides/_rels/notesSlide1.xml.rels', notes_slide1_rels)
    
    # Notes Master
    out_zip.writestr('ppt/notesMasters/notesMaster1.xml', NOTES_MASTER.encode('utf-8'))
    
    # Notes Master rels
    notes_master_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme2.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/notesMasters/_rels/notesMaster1.xml.rels', notes_master_rels)
    
    # Theme 2 for notes (simple)
    theme2 = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>'''
    out_zip.writestr('ppt/theme/theme2.xml', theme2.encode('utf-8'))


    # ----------------------------------------------------------
    # 8. Write presentation.xml
    # ----------------------------------------------------------
    presentation_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId2"/>
  </p:sldMasterIdLst>
  <p:notesMasterIdLst>
    <p:notesMasterId r:id="rId12"/>
  </p:notesMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId3"/>
    <p:sldId id="257" r:id="rId4"/>
    <p:sldId id="258" r:id="rId5"/>
    <p:sldId id="259" r:id="rId6"/>
    <p:sldId id="260" r:id="rId7"/>
    <p:sldId id="261" r:id="rId8"/>
    <p:sldId id="262" r:id="rId9"/>
    <p:sldId id="263" r:id="rId10"/>
    <p:sldId id="264" r:id="rId11"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle>
    <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
    <a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">
      <a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr>
    </a:lvl1pPr>
  </p:defaultTextStyle>
</p:presentation>'''
    out_zip.writestr('ppt/presentation.xml', presentation_xml.encode('utf-8'))
    
    # ----------------------------------------------------------
    # 9. Write presentation.xml.rels
    # ----------------------------------------------------------
    pres_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide4.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide5.xml"/>
  <Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide6.xml"/>
  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide7.xml"/>
  <Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide8.xml"/>
  <Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide9.xml"/>
  <Relationship Id="rId12" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>
  <Relationship Id="rId13" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rId14" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rId15" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
</Relationships>'''
    out_zip.writestr('ppt/_rels/presentation.xml.rels', pres_rels.encode('utf-8'))


    # ----------------------------------------------------------
    # 10. Write [Content_Types].xml
    # ----------------------------------------------------------
    content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide4.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide5.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide6.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide7.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide8.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide9.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/theme/theme2.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout4.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout5.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout6.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout7.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout8.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout9.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout10.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout11.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
  <Override PartName="/ppt/diagrams/data1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"/>
  <Override PartName="/ppt/diagrams/layout1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramLayoutDefinition+xml"/>
  <Override PartName="/ppt/diagrams/style1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"/>
  <Override PartName="/ppt/diagrams/colors1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"/>
  <Override PartName="/ppt/diagrams/data2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"/>
  <Override PartName="/ppt/diagrams/layout2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramLayoutDefinition+xml"/>
  <Override PartName="/ppt/diagrams/style2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"/>
  <Override PartName="/ppt/diagrams/colors2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''
    out_zip.writestr('[Content_Types].xml', content_types.encode('utf-8'))


    # ----------------------------------------------------------
    # 11. Write _rels/.rels
    # ----------------------------------------------------------
    root_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''
    out_zip.writestr('_rels/.rels', root_rels.encode('utf-8'))
    
    # ----------------------------------------------------------
    # 12. Write other required files
    # ----------------------------------------------------------
    # presProps.xml
    pres_props = main_zip.read('ppt/presProps.xml')
    out_zip.writestr('ppt/presProps.xml', pres_props)
    
    # viewProps.xml
    view_props = main_zip.read('ppt/viewProps.xml')
    out_zip.writestr('ppt/viewProps.xml', view_props)
    
    # tableStyles.xml
    table_styles = main_zip.read('ppt/tableStyles.xml')
    out_zip.writestr('ppt/tableStyles.xml', table_styles)
    
    # docProps/core.xml
    core_xml = main_zip.read('docProps/core.xml')
    out_zip.writestr('docProps/core.xml', core_xml)
    
    # docProps/app.xml
    app_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <TotalTime>0</TotalTime>
  <Words>0</Words>
  <Application>Microsoft Office PowerPoint</Application>
  <PresentationFormat>Widescreen</PresentationFormat>
  <Slides>9</Slides>
  <Notes>1</Notes>
  <HiddenSlides>0</HiddenSlides>
  <MMClips>0</MMClips>
  <ScaleCrop>false</ScaleCrop>
  <LinksUpToDate>false</LinksUpToDate>
  <SharedDoc>false</SharedDoc>
  <HyperlinksChanged>false</HyperlinksChanged>
  <AppVersion>16.0000</AppVersion>
</Properties>'''
    out_zip.writestr('docProps/app.xml', app_xml.encode('utf-8'))
    
    # Close zip files
    main_zip.close()
    theme_zip.close()
    out_zip.close()
    
    # Write output file
    with open(OUTPUT_PPTX, 'wb') as f:
        f.write(output.getvalue())
    
    print(f"Presentation saved to: {OUTPUT_PPTX}")
    print("Done!")

if __name__ == '__main__':
    build_presentation()
