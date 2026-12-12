"""
Générateur universel et multi-OS de présentations PowerPoint (.pptx)
Charte Graphique : La Chapelaine Handball · Porterie Handball (PHB) · Alliance Portes de l'Erdre (incl. HBC Gesvres)

Version 2.1 :
- Thème PowerPoint natif intégré par profil (ppt/theme/theme1.xml + slideMaster1.xml + 9 dispositions 16:9 en français).
- En-têtes et pieds de page compacts (+35 % d'espace utile par diapositive : contenu y = 0.88" -> 7.08", largeur 12.53").
- Zéro barre épaisse colorée, arrondis contenus (0.015–0.03), polices verrouillées Aptos Display & Aptos.
"""

from __future__ import annotations

import argparse
import base64
import json
import tempfile
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.shapes.shapetree import SlideShapes
from pptx.util import Inches, Pt

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"

# Géométrie compacte 16:9 (libère ~6.20" de hauteur utile sur 7.50")
MARGIN_X = 0.40
CONTENT_W = 12.533
HEADER_TITLE_Y = 0.16
HEADER_TITLE_H = 0.52
HEADER_TITLE_W = 9.40
HEADER_RULE_Y = 0.74
CONTENT_TOP = 0.88
CONTENT_H = 6.20
FOOTER_RULE_Y = 7.18
FOOTER_TEXT_Y = 7.21
FOOTER_TEXT_H = 0.22

FALLBACK_ASSETS_B64 = {
    "logo-hbc-gesvres.png": (
        "iVBORw0KGgoAAAANSUhEUgAAAIAAAABvCAMAAAAT8jiuAAAKHmlDQ1BJQ0MgUHJvZmlsZQAAeJy1Vnk8lGsbft73nX2xzZDd2LdGljDIvpPITpsxMxjLYMyg0iapcCJJthI5FTp0WpDTIi3ajtKmos7IEarT0SKVyvcOf+j7fefP812/3/O813v97vt+7ud+/3gvAMhjAAWMrhSBSBjs7caIjIpm4B8DBKgBRaAHtNicjDTwv4Dm6ceHc2/3mNLd+JPjs9Z3YS3Zbl/+vLHVjvoPuT9CjsvL4KDlPFC+NhY9HOVdKKfHhga7o/w+AAQKN4XLBYAoQfUd8bMxpARpTPwPMcniFD6q50j1FB47A+UlKNeLTUoTofyUVBfO5V6b5T/kingctB5pENUpmWIeehZJOpftWSJpLll6fzonTSjleSi35SSw0RjyWZQvnOt/FloZ0gH6errbWNjZ2DAtmRaM2GQ2J4mRwWEnS6v+25B+qzmmdxAAWbS3ttscsTBzTsNINywgAVlABypAE+gCI8AElsAWOAAX4An8QCAIBVFgNeCABJAChCAL5IAtIB8UghKwF1SBWtAAGkELOAHawVlwEVwFN8Ed8AAMAAkYAa/ABPgIpiEIwkNUiAapQFqQPmQKWUIsyAnyhJZCwVAUFAPFQwJIDOVAW6FCqBSqguqgRuhX6Ax0EboO9UGPoSFoHHoHfYERmALTYQ3YAF4Es2BX2B8OhVfB8XA6vA7Og3fBFXA9fAxugy/CN+EHsAR+BU8iACEjSog2wkRYiDsSiEQjcYgQ2YgUIOVIPdKCdCI9yD1EgrxGPmNwGBqGgWFiHDA+mDAMB5OO2YgpwlRhjmLaMJcx9zBDmAnMdywVq441xdpjfbGR2HhsFjYfW449jD2NvYJ9gB3BfsThcEo4Q5wtzgcXhUvErccV4fbjWnFduD7cMG4Sj8er4E3xjvhAPBsvwufjK/HH8Bfwd/Ej+E8EMkGLYEnwIkQTBIRcQjmhiXCecJcwSpgmyhH1ifbEQCKXuJZYTGwgdhJvE0eI0yR5kiHJkRRKSiRtIVWQWkhXSIOk92QyWYdsR15O5pM3kyvIx8nXyEPkzxQFignFnbKSIqbsohyhdFEeU95TqVQDqgs1miqi7qI2Ui9Rn1E/ydBkzGR8Zbgym2SqZdpk7sq8kSXK6su6yq6WXSdbLntS9rbsazminIGcuxxbbqNctdwZuX65SXmavIV8oHyKfJF8k/x1+TEFvIKBgqcCVyFP4ZDCJYVhGkLTpbnTOLSttAbaFdoIHUc3pPvSE+mF9F/ovfQJRQXFxYrhitmK1YrnFCVKiJKBkq9SslKx0gmlh0pfFmgscF3AW7BzQcuCuwumlNWUXZR5ygXKrcoPlL+oMFQ8VZJUdqu0qzxVxaiaqC5XzVI9oHpF9bUaXc1BjaNWoHZC7Yk6rG6iHqy/Xv2Q+i31SQ1NDW+NNI1KjUsarzWVNF00EzXLNM9rjmvRtJy0+FplWhe0XjIUGa6MZEYF4zJjQltd20dbrF2n3as9rWOoE6aTq9Oq81SXpMvSjdMt0+3WndDT0gvQy9Fr1nuiT9Rn6Sfo79Pv0Z8yMDSIMNhu0G4wZqhs6Gu4zrDZcNCIauRslG5Ub3TfGGfMMk4y3m98xwQ2sTZJMKk2uW0Km9qY8k33m/YtxC60WyhYWL+wn0lhujIzmc3MITMls6VmuWbtZm8W6S2KXrR7Uc+i7+bW5snmDeYDFgoWfha5Fp0W7yxNLDmW1Zb3rahWXlabrDqs3i42XcxbfGDxI2uadYD1dutu6282tjZCmxabcVs92xjbGtt+Fp0VxCpiXbPD2rnZbbI7a/fZ3sZeZH/C/m8HpkOSQ5PD2BLDJbwlDUuGHXUc2Y51jhInhlOM00EnibO2M9u53vm5i64L1+Wwy6irsWui6zHXN27mbkK3025T7vbuG9y7PBAPb48Cj15PBc8wzyrPZ146XvFezV4T3tbe6727fLA+/j67ffp9NXw5vo2+E362fhv8LvtT/EP8q/yfLzVZKlzaGQAH+AXsCRhcpr9MsKw9EAT6Bu4JfBpkGJQe9Nty3PKg5dXLXwRbBOcE94TQQtaENIV8DHULLQ4dCDMKE4d1h8uGrwxvDJ+K8IgojZBELorcEHkzSjWKH9URjY8Ojz4cPbnCc8XeFSMrrVfmr3y4ynBV9qrrq1VXJ68+t0Z2DXvNyRhsTERMU8xXdiC7nj0Z6xtbEzvBcefs47ziunDLuOM8R14pbzTOMa40bizeMX5P/HiCc0J5wmu+O7+K/zbRJ7E2cSopMOlI0kxyRHJrCiElJuWMQEGQJLicqpmandqXZpqWnyZJt0/fmz4h9BcezoAyVmV0iOjoD+aW2Ei8TTyU6ZRZnfkpKzzrZLZ8tiD71lqTtTvXjq7zWvfzesx6zvruHO2cLTlDG1w31G2ENsZu7N6kuylv08hm781Ht5C2JG35Pdc8tzT3w9aIrZ15Gnmb84a3eW9rzpfJF+b3b3fYXrsDs4O/o3en1c7Knd8LuAU3Cs0Lywu/FnGKbvxk8VPFTzO74nb1FtsUHyjBlQhKHu523n20VL50XenwnoA9bWWMsoKyD3vX7L1evri8dh9pn3ifpGJpRUelXmVJ5deqhKoH1W7VrTXqNTtrpvZz99894HKgpVajtrD2y0H+wUd13nVt9Qb15YdwhzIPvWgIb+j5mfVz42HVw4WHvx0RHJEcDT56udG2sbFJvam4GW4WN48fW3nszi8ev3S0MFvqWpVaC4+D4+LjL3+N+fXhCf8T3SdZJ1tO6Z+qOU07XdAGta1tm2hPaJd0RHX0nfE7093p0Hn6N7PfjpzVPlt9TvFc8XnS+bzzMxfWXZjsSut6fTH+4nD3mu6BS5GX7l9efrn3iv+Va1e9rl7qce25cM3x2tnr9tfP3GDdaL9pc7PtlvWt079b/36616a37bbt7Y47dnc6+5b0nb/rfPfiPY97V+/73r/5YNmDvodhDx/1r+yXPOI+Gnuc/Pjtk8wn0wObB7GDBU/lnpY/U39W/4fxH60SG8m5IY+hW89Dng8Mc4Zf/Znx59eRvBfUF+WjWqONY5ZjZ8e9xu+8XPFy5FXaq+nX+X/J/1XzxujNqb9d/r41ETkx8lb4duZd0XuV90c+LP7QPRk0+exjysfpqYJPKp+OfmZ97vkS8WV0Ousr/mvFN+Nvnd/9vw/OpMzM/OBNzFBbwpj3JR68OLY4WcSQGhb31ORUsZARksbm8BhMhtTE/N98SmwlAO3bAFB+Mq+hCJp7zPm2WUDgnwHP5yFK6LJCpYZ5LbUeANYkqpdk8ONnNffgUMYPc2AG8+J4Qp4AvWo4n5fFF8Sj9xdw+SJ+qoDBFzD+a0z/yuV/wHyf855ZxMsWzfaZmrZWyI9PEDF8BSKeUMCWdsROnv06QmmPGalCEV+cspBhaW5uB0BGnJXlbCmIgnpn7B8zM+8NAMCXAfCteGZmum5m5hs6C2QAgC7xfwAKP9n2U7+jGwAAAMBQTFRF2RthoiRi7i2b//8Afy8/sRWx/wA/ahVV////AAB//0iRAAD/qgAA/3//tkht1FV/AAAA5ix43ipz5it45St30ydv5St35Ct3/wB+/wAA2Shw3Slz4yp2+zx6/wD/4ip16yh0+zCDqgBVfwB/3ip0/wBV3Slzvz9/9S6A3ipz/1VVzjNp/1WqvwB//39/0xxz/wCquRtZsClT3ipzvwA/6Bt0tSRrqlVVqlWqfwAA+TSWf39//z8/vz8/mQBm1CpV6Lo22AAAAEB0Uk5TEAgFAQQDBAQBAgcBAwIHBgD8+8+PErFwAgEuUFEFAS8R/wMCrwNtBP6KAwcDBAIMAwoH0QQKCwMDAgUCBAQFBjCvO2wAAAtZSURBVHja7VuHctu6EpWT3PL6UmgEC0hRVrGqa5ye//+ru7sAmyTLcl4SzbwXzNhDQxBwsNhydkEP4Mxt8AvALwAnjhvHZwVgK4A4Ph+A9wBKIYRzAbDwIEUkUrg/DwAbKx1Ry36EDE4AkIOJhtiiqISPZwBgN2Md4er4YxDMGQB8XJ4XAKxAhiMofoASnACggiIKSujOY4YOEi30VQITfH51Dkc0BlhCcETbEv3CT3fF8b2N87GXRpF8V004NRg5W3vFwuTOnjEcu1xmMDsjgCUYiYZxTgCpUOdkRDNIo+9pCN8CYKjOCeACAZxVAqiEUf5TALjZ5qBPwtB08TOU0HoXvN/eCA2vfzwAB8vskM+NQUWSotIPBhBDISIkIHsIJpCNUlj/cAAzkCNmIHYvQRFRghzlBwOwr98gDRuisFe77CiLxPJ5YmLd2P1XAOCGAYhFzCKIc24Lez/RIxlv8RmRzfKmLXpntVjhn/Z6FoObxPns0b0cgH1kALsscIACwL6DbWEbNcH2oP7Nqlx/WNmX6cAarT1iADPSyIHkZiBBauifM1BG1s2YYlCnbtegMimwXZoEjL6SJlWY273O7UsA5LhVIsIc+ldgRkRKR1oJJuj8DEqMorYJc8sau8Zo2XTKMESb5A9w1QsAvIMBS4ABLOrU6A5TNKH98yUQmrbhKso6lIKJoravbTrFD8enO6J3lAxEaHFVAOCnGc4N99cA2gWGw7leOrKSthch6CQzUgQIcIBKPekJ3Ra/JgakRy0AtAv1BACfOS3L0Bn2P2SVrQrDGKTaRzA4kgyIkYRyvZ58qAGwUuwBqGWN281rAbQ/Gj58onVSyu9Egjp6ajREr4+qzvWJWxmWQs8EByUQFiz8p/QjIj8OTzGerNUrUNorVXwyH1Coz9JkzRnSdtRvOwBw99Mi02GxFMKTVmSx/CiyGz+dn8XsBJIjEoiViPpnjGy03AeAuqWohwGEPgpjdU4daWoSLWgqGcH1aTrwe0iKh50zRp98AMA43woPIIPwkFrlmnOLRtzoAAlB2gswTwFYfOT1eyKI9PggABjfiJ4E6EEFdeDvaX15ecn5NSIQSTevOAwA1xnIKNpZHyVQvRAAi0/7SdFAoqLSvI/jANwtoA3u7f9JAHF+cRDAvHYP47KqJiX5SLHMBQlicwwARjMlowPrI/QPfx8fU8Kk2geA27aPFtsjqiWqAQpC5K0x7gKwqKI3UzGPegcwrCUAe36ga4ZCqQYAupGEmp6LUFh6ZLMyBMO0HnEHwGQDF1MMYXfiLuq7GW/SmakX23dENG8LINhaEc1lLfCYo3mBBR+hbHwQQA5VisvLVMHfkmb+nbPw1t0DELxu2QPgkBhoNt5FmP53ln/CWvD5AABkLYnG5RNflml8PYbzxus3QWY3FrCb6gDAvUxFNPeCiRtKacKMY7sPoIJb/JiWj4leKSqOeQ+rzL4U9sIxLWRbAK8gj0ZIU4ieFPWR37skDG/Sy0GnEqX0CCvSMKlqaq5r/3YUwLAWQU8HKBjo6QObP8ombqq+uEXdCUqDNvhR+FXwadyyzIxnk2CPHcGwVQJR3nSsIEnfwufygdbUtzHzU5vjHhmTqbOrQUNAkOKZHmWxwC5ebD8FCQwPK6GWMhhkJxZ0UwdJ5r+MnatcQY9xwj6tDwCTXlw/rnYTYfIzNx4AYjFTY8QBR1SGTtmVQDFNqSliAr7KakkahSW/defGPQAbKOYY69xuHkiArxtK1nNEcQPA5TVC/bbrCT2VxqWp1JvlZVliwim2bCt3ZZBRAHCN8yZ2sVsgxZFIdVsAM5XPAgDdkYCyqffFQu1HwxSLKlmrqxIW7i27x7gDwP4jxxl36RoCknhi0JFAG4y04nDtAcBTAPjjnH0wuoQ5/ujlnxtMPNEOuwDGUCK0vcuA2CaDxRMA7gLpOwHAA6mhNlNs7BRWf+h5tCMB+0GYfcr8Dgz2rj51AKi4oZ3DUwGQR9MqhAY0wM2tJh0Yd3WgAp3uZf3v6ZinqCC2ARDH0DKtqOYD2/EeAFe6ACAj94j7fnV9fb9Y6vndf6jjbmB7ShjTXvP9aggnNKqWwCWsi6xxP2lrho2dbusQjZM1flQ2THRNdpiwRHb9AJTTvbrDBnyOjpwuiFyLNgdIbmpaniRpWFdfNLT8bRIOyYdfH3xmvLZk9zrZjQVqt/5pA9Hp+duodcXbbjAahryl0RBdpwX+AKpQONmyPVCGtXo2MaFEc+jnq51wNxa4Nlw3IDOvjd2fIROgVV1hug0yPBANrd0vVHGZ5qrDiQ7Fgk7esJyo3eSUSgeqzstZByQdw+cTUjObC5+OJtM27gkpDmbH4Vov30vPRdR6mAWwPrBSfn4WQOUJiSgnUFuBSJLGw+pdSkYJxxjNadotUGiiqaL0kce5kvRBMUGongUw8+eJ6vp1GeIKhvJ8pkd1iSaad0s0yCXWbLvdEk3uSOjhjif3gZl/rZ8/giXvBb+M/Cy5upJXV1fTyWQFqX/OIJ/yA7XpNG3eL5iASqXGIpWeIrvLPQUoP69WJZOjLTNjeHwewMQLu383YNv3KKp+Md0OJjGHc5t/JJumNx5AzZB+Y+gbNAl6Yjk32JyQnm+s59RsPuot/r7hW1O3wbbmjlK922yq5fLL6l3Adc+H/S++5Z/Q8Pd5TKQCiYwxbJCUnW5je0qJhpXMF2txWkxycHeKW6ny0FHiXw422FNyPw55oEf8uwxD8CRJRykU43aIlvfqNM8BYPJIl8f0dSw8Ct9UyR0qw6NG/o6/uTYpOkMKHiISU/sqCh9Z1HFLxwGMyRGTupDPLlmx52jCoTaZsC2MdMobyvDJp6I4xPSGRAKdiClQKLnhwtHubcPg6RoV5xBJw4hIHlkdlzPuwN2QXrF7C0FglGVz7xWy+jsq8RN+8KW6f07cCwCgxxgzYURxkw4Rx8eTVSZ4NClCvKXyj6asj4aI3hCcyzlcNLkjnbpfudOKVFUNwLFBsgOZM4BA9VmhzGVIuFMechUwAlOESLBsYlojT6RPE917eAkAXW1sC6A7+zBKStwnfYIMK0oYUhcAHUGhyHlTZC+nEitFKVQOXgRAksV4AF+Rd9B6WCTIysJLh/dJNfSIPtGIZG6yMKT04aGZDuD24sCrUM8CyGsAZF4mKGHi1bIAxwk//rwhCZOWFWYe0gHja7PrmgpswN2/4N7QK+G0BYAWOKoBFO5CegQkipTYYmDrV3XkzFwlo/6di7XwDQCWDQByS8ZX/ZBiMenVj+Qsgob42JwQAB7Cr/9QNcZ9083pmL1P2kpg21XC7c1bnp7S4UgMvY/XyJhZBy49x/RJbXb87acjV7fbPoC4VvFcbVeoEOaGyY4n31nfUHDIjIYseciXbwPwJ1lX5wh6ZihHI1n3DrkmTxIgjLIZMvdD9PEXPp4Oxwt2cATg2ld4gycUaZay1ae8PRNIbu0HZBiSmvAdefyid3DkkykB+Er6mAVmXhj/wI7e8yVPHGPoeEKvjVlgixm/BPUNAHLihIYAAHzhyDbX6yYa+uCHdzQJMkMkiKBH+BvFrptoKP13tsffOhocyUvQDq8YvoOHKb5NZraQ6UusvGu5zLnjgcrK2IVXO0ZrAyleTIQhSBNoiHzuonkAx+xwFA7Q8g3O3pUOHH2VA99yUGN47m2PI4nJAsV6Cf7S1/5WwXhm8SJhPZutZ7m1eDMd823suzzOY7pi+FTBZJn/5vyQNfI3GuK+/SWWGd7Y6vWmfolsvLOVvY4Dpvz8kGMAsNDm+QCc6dVuC1/EWQFwoVJBfD4AVKJJvuebcy8FQKlBulc9/JnvlOZUqFycEcAECjmz5/wHB2szBecE4KBU/+//Y2J//ZfNLwD/8wD+Alrt+X80yDX6AAAAAElFTkSuQmCC"
    ),
    "cross-x-light.png": (
        "iVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAYAAABXAvmHAAADk0lEQVR42u2Zv44cRRDGe+Z2l9CRRYYPMoj8BuYpnJLCQ6AzBAROiBBPAIEl3515Ab+AJYR0yZ1BMoKE1JY85536+kdA91EzN7fs7PXsndB2tH+7v6qu+uqrmhB2a7d261YuoCq5WQ1URTdd89zim0xphHfSG968f20jgFkIIRj2OfAUmBfzzDD4WQghCH1jsj+Bj9N3ext7HviMtISOgEU6rJ4I/KOL86Q/nBH1JjH/BRBNFk22TJselzTCgwcOAExmJmvTeX8B90cZkQyYCR2nDd8pCknL9L6IEen/e97zJjOLhsks3fqr8/PzT4DqgIN6VDIBc6HDtPFSUTjPHAGLKlQb5YQHDzxKYFt/BvCyodnfKO8yGwCLBBaT5QOW3oixB/Q8/1X2fNrbEvgzYH/jJO7lwiKFDUJLH07phtZmpw546WsX89GFzRlw71rgh4xICYykZe+qD10i1qvAP+f5LIQQWtpB8MDpW97e8zReshIvTPYMwPgnJ0TnJq404qqw6Xn+1Hl+NklZ7xjRS2zDjoaM6PC8OuDpgd8vEjarQqAKVTjhZOEotsMcqdjNe0ZfBt+lytOmaT6cFPzATcwT2CEjjoF5puI+z3u2MdkZsB3wA0bMUthcoliTPXvBi7mPecfzlsjAg5+FcANSN1XsQ0+x7iZ+NOzLq6iyaZqPtur5VUYkKr24CaFMi5gsdjyPXjbcMPihnDBdhFOOc5lM+XUC/2sGn2vCbWj/cp14T9IPScFKUWTwMUaAn0tTZSlNTwhhVlXVu7quT0MI/a6NqqqCon6vqupVurV4a5pvV2GzPFBKWPVpM1PsVJ3daPBD2sbHvP9MaJR22qbnB7WNyX5xsqMdo522AX4dbfNB+v0o7XQz4OMl8LnC1mO103bAr6ltXGe3UjudcJLb02pr4NfVNutqp03a02uBH6NtVmonukYUnTsNzW0S+NHaZqV2yj12ybnTVXMbRdGqzTE/Stv0+olD32Nnii01dwrrzG02aUZ8e+pGNkXnThd/mmpuA9QJ3H/Nneajp+JJXdaSHk85t1k1d+rdxN1RzyfcbPT7vGmO+dJzm6G5k8lakyk3RS3tpyGE8IQne6MfNLRqv3Xj7knmNh0j/q3YJikCDzeejbo8+A74zWmbvQk7u4Wkn4Bo2MPrzkbzlLp+zeu7U/ewTnbcWbJ8UPy8bShGn6ilq/HWnlCWfoS1W7v1f15/A/aZVS8Wc5/ZAAAAAElFTkSuQmCC"
    ),
    "cross-x-dark.png": (
        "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"
    ),
}

_TEMP_FALLBACK_CACHE: dict[str, Path] = {}


def resolve_file(rel_path: str | Path) -> Path | None:
    rel = Path(rel_path)
    candidates = [
        SKILL_ROOT / rel,
        SCRIPT_DIR / rel.name,
        Path.cwd() / rel,
        Path.cwd() / rel.name,
    ]
    for c in candidates:
        if c.exists():
            return c
    if rel.name in FALLBACK_ASSETS_B64:
        if rel.name not in _TEMP_FALLBACK_CACHE:
            out = Path(tempfile.gettempdir()) / f"pehb_{rel.name}"
            out.write_bytes(base64.b64decode(FALLBACK_ASSETS_B64[rel.name]))
            _TEMP_FALLBACK_CACHE[rel.name] = out
        return _TEMP_FALLBACK_CACHE[rel.name]
    return None


def load_tokens() -> dict[str, Any]:
    tok_p = resolve_file("assets/brand-tokens.json")
    if tok_p is None:
        raise FileNotFoundError("brand-tokens.json introuvable dans le dossier du skill ou le dossier courant.")
    return json.loads(tok_p.read_text(encoding="utf-8"))


def rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def clean_hex(hex_color: str) -> str:
    return hex_color.lstrip("#").upper()


def set_shape_alpha(shape, alpha_pct: int) -> None:
    spPr = shape._element.spPr
    solid = spPr.find(f"{{{A_NS}}}solidFill")
    if solid is not None and len(solid):
        clr = solid[0]
        for child in list(clr):
            if child.tag.endswith("alpha"):
                clr.remove(child)
        clr.append(parse_xml(f'<a:alpha {nsdecls("a")} val="{alpha_pct * 1000}"/>'))


def set_bg_color(container, hex_color: str) -> None:
    fill = container.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_color)


def send_shape_to_back(container, shape) -> None:
    """Place une forme juste après <p:grpSpPr> pour qu'elle reste en arrière-plan du conteneur."""
    sp_tree = container.shapes._spTree
    grp = sp_tree.find(qn("p:grpSpPr"))
    el = shape._element
    if grp is not None and el.getparent() is sp_tree:
        sp_tree.remove(el)
        grp.addnext(el)


def disable_shadow(shape) -> None:
    """Supprime l'ombre portée par défaut des formes PowerPoint pour des filets et aplats nets."""
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    eff = spPr.find(f"{{{A_NS}}}effectLst")
    if eff is not None:
        spPr.remove(eff)
    spPr.append(parse_xml(f'<a:effectLst {nsdecls("a")}/>'))
    style = shape._element.find(f"{{{P_NS}}}style")
    if style is not None:
        eff_ref = style.find(f"{{{A_NS}}}effectRef")
        if eff_ref is not None:
            eff_ref.set("idx", "0")


def normalize_shape_ids(container) -> None:
    """Garantit que tous les cNvPr/@id restent des entiers positifs séquentiels (< 2^31) acceptés par PowerPoint."""
    used: set[int] = set()
    all_cnv = list(container._element.iter(f"{{{P_NS}}}cNvPr"))
    nxt = 2
    for el in all_cnv:
        raw = el.get("id")
        if raw and raw.isdigit():
            val = int(raw)
            if 1 <= val <= 100000 and val not in used:
                used.add(val)
                nxt = max(nxt, val + 1)
    for el in all_cnv:
        raw = el.get("id")
        val = int(raw) if (raw and raw.isdigit()) else 0
        if val < 1 or val > 100000:
            while nxt in used:
                nxt += 1
            el.set("id", str(nxt))
            used.add(nxt)
            nxt += 1


def clear_bullet(paragraph) -> None:
    """Supprime explicitement la puce OOXML héritée quand une puce custom est ajoutée en texte."""
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buFont", "a:buClr"):
        for node in pPr.findall(qn(tag)):
            pPr.remove(node)
    pPr.append(parse_xml(f'<a:buNone {nsdecls("a")}/>'))


def shapes_api(container):
    """Retourne un objet supportant add_shape/add_textbox/add_picture pour Slide, SlideMaster ou SlideLayout."""
    return container.shapes if hasattr(container.shapes, "add_shape") else SlideShapes(container.shapes._spTree, container)


def add_picture_fit(container, path: Path, left: float, top: float,
                    max_w: float | None = None, max_h: float | None = None):
    with Image.open(path) as im:
        iw, ih = im.size
    ratio = iw / ih
    if max_h is not None and max_w is not None:
        w = max_w
        h = w / ratio
        if h > max_h:
            h = max_h
            w = h * ratio
    elif max_h is not None:
        h = max_h
        w = h * ratio
    elif max_w is not None:
        w = max_w
        h = w / ratio
    else:
        w, h = 1.0, 1.0 / ratio
    return shapes_api(container).add_picture(str(path), Inches(left), Inches(top), width=Inches(w), height=Inches(h))


def add_textbox(container, left: float, top: float, width: float, height: float,
                text: str = "", font_name: str = "Aptos", size_pt: float = 15,
                bold: bool = False, color_hex: str = "#111827",
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, word_wrap: bool = True):
    tb = shapes_api(container).add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = text
        r.font.name = font_name
        r.font.size = Pt(size_pt)
        r.font.bold = bold
        r.font.color.rgb = rgb(color_hex)
    return tb


def add_accent_decorations(container, profile: dict[str, Any], identity_id: str,
                           dark: bool = False, subtle: bool = False) -> None:
    """Ajoute les accents géométriques aux coins et les filigranes en arrière-plan."""
    primary = profile["primary"]
    secondary = profile["secondary"]
    sh_api = shapes_api(container)
    added_shapes = []

    a_main = 30 if dark else (8 if subtle else 13)
    a_sec = 22 if dark else (6 if subtle else 11)

    if identity_id in ("chapelaine", "alliance-chapelaine"):
        s1 = sh_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.8), Inches(4.9), Inches(3.6), Inches(3.6))
        s1.rotation = -28
        s1.line.fill.background()
        s1.fill.solid()
        s1.fill.fore_color.rgb = rgb(primary)
        set_shape_alpha(s1, a_main)
        disable_shadow(s1)
        added_shapes.append(s1)

        s2 = sh_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(11.4), Inches(5.45), Inches(3.0), Inches(3.0))
        s2.rotation = -5
        s2.line.fill.background()
        s2.fill.solid()
        s2.fill.fore_color.rgb = rgb(secondary)
        set_shape_alpha(s2, a_sec)
        disable_shadow(s2)
        added_shapes.append(s2)

    elif identity_id in ("porterie", "alliance-porterie"):
        s1 = sh_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(-1.1), Inches(-0.9), Inches(4.2), Inches(2.5))
        s1.rotation = -32
        s1.line.fill.background()
        s1.fill.solid()
        s1.fill.fore_color.rgb = rgb(primary)
        set_shape_alpha(s1, a_main)
        disable_shadow(s1)
        added_shapes.append(s1)

        s2 = sh_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(-0.6), Inches(-0.5), Inches(2.9), Inches(1.8))
        s2.rotation = -32
        s2.line.fill.background()
        s2.fill.solid()
        s2.fill.fore_color.rgb = rgb(secondary)
        set_shape_alpha(s2, a_sec)
        disable_shadow(s2)
        added_shapes.append(s2)

    elif identity_id == "alliance-gesvres":
        s1 = sh_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.9), Inches(-0.75), Inches(3.2), Inches(2.2))
        s1.rotation = 28
        s1.line.fill.background()
        s1.fill.solid()
        s1.fill.fore_color.rgb = rgb("#7C3AED")
        set_shape_alpha(s1, a_main)
        disable_shadow(s1)
        added_shapes.append(s1)

        s2 = sh_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(11.3), Inches(5.5), Inches(2.9), Inches(2.6))
        s2.rotation = -24
        s2.line.fill.background()
        s2.fill.solid()
        s2.fill.fore_color.rgb = rgb("#E5247A")
        set_shape_alpha(s2, a_sec)
        disable_shadow(s2)
        added_shapes.append(s2)

    else:
        s_tl = sh_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(-1.1), Inches(-0.9), Inches(3.9), Inches(2.3))
        s_tl.rotation = -32
        s_tl.line.fill.background()
        s_tl.fill.solid()
        s_tl.fill.fore_color.rgb = rgb("#F69200")
        set_shape_alpha(s_tl, a_main)
        disable_shadow(s_tl)
        added_shapes.append(s_tl)

        s_br = sh_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.9), Inches(5.2), Inches(3.4), Inches(3.2))
        s_br.rotation = -26
        s_br.line.fill.background()
        s_br.fill.solid()
        s_br.fill.fore_color.rgb = rgb("#36A611")
        set_shape_alpha(s_br, a_main)
        disable_shadow(s_br)
        added_shapes.append(s_br)

    wm_cfg = profile["watermarks"]
    if wm_cfg["position"] == "left":
        wm_path = resolve_file(wm_cfg["dark"] if dark else wm_cfg["light"])
        if wm_path and wm_path.suffix == ".png":
            added_shapes.append(add_picture_fit(container, wm_path, -0.35, 3.85, max_h=3.6))
    elif wm_cfg["position"] == "right":
        wm_path = resolve_file(wm_cfg["dark"] if dark else wm_cfg["light"])
        if wm_path and wm_path.suffix == ".png":
            added_shapes.append(add_picture_fit(container, wm_path, 11.45, 3.65, max_h=3.8))
    elif wm_cfg["position"] == "dual":
        wm_l = resolve_file(wm_cfg["dark"] if dark else wm_cfg["light"])
        wm_r = resolve_file(wm_cfg["dark_right"] if dark else wm_cfg["light_right"])
        if wm_l and wm_l.suffix == ".png":
            added_shapes.append(add_picture_fit(container, wm_l, -0.35, 3.95, max_h=3.5))
        if wm_r and wm_r.suffix == ".png":
            added_shapes.append(add_picture_fit(container, wm_r, 11.50, 3.70, max_h=3.7))

    for sh in reversed(added_shapes):
        send_shape_to_back(container, sh)


def add_compact_top_right_logos(container, profile: dict[str, Any], dark: bool = False) -> None:
    """Place le logo principal et les éventuels badges dans l'angle supérieur droit (<= 0.40" de haut)."""
    sh_api = shapes_api(container)
    logo_key = "dark_primary" if dark else "light_primary"
    logo_path = resolve_file(profile["logos"][logo_key])
    cursor_x = 12.93

    if logo_path:
        with Image.open(logo_path) as im:
            iw, ih = im.size
        ratio = iw / ih
        h_in = 0.40
        w_in = h_in * ratio
        if w_in > 1.65:
            w_in = 1.65
            h_in = w_in / ratio
        cursor_x -= w_in
        y_in = 0.13 + (0.40 - h_in) / 2.0
        sh_api.add_picture(str(logo_path), Inches(cursor_x), Inches(y_in), width=Inches(w_in), height=Inches(h_in))

    badges = profile["logos"].get("secondary_badges", [])
    if badges:
        cursor_x -= 0.14
        cross_path = resolve_file("assets/logos/" + ("cross-x-light.png" if dark else "cross-x-dark.png"))
        for idx, b_rel in enumerate(reversed(badges)):
            b_path = resolve_file(b_rel)
            if not b_path:
                continue
            with Image.open(b_path) as im:
                bw, bh = im.size
            bh_in = 0.30
            bw_in = bh_in * (bw / bh)
            cursor_x -= bw_in
            sh_api.add_picture(str(b_path), Inches(cursor_x), Inches(0.18), width=Inches(bw_in), height=Inches(bh_in))
            if idx < len(badges) - 1 and cross_path:
                cursor_x -= 0.16
                sh_api.add_picture(str(cross_path), Inches(cursor_x + 0.02), Inches(0.27), width=Inches(0.12), height=Inches(0.12))
                cursor_x -= 0.06
            else:
                cursor_x -= 0.06


def add_cover_logos(container, profile: dict[str, Any], dark: bool = False) -> None:
    """Grands logos pour la diapositive de couverture (mode clair ou sombre)."""
    sh_api = shapes_api(container)
    logo_key = "dark_primary" if dark else "light_primary"
    logo_path = resolve_file(profile["logos"][logo_key])
    if logo_path:
        add_picture_fit(container, logo_path, 0.65, 0.48, max_h=1.05)

    badges = profile["logos"].get("secondary_badges", [])
    if badges:
        cx = 12.68
        cross_path = resolve_file("assets/logos/" + ("cross-x-light.png" if dark else "cross-x-dark.png"))
        for b_idx, b_rel in enumerate(reversed(badges)):
            b_path = resolve_file(b_rel)
            if not b_path:
                continue
            with Image.open(b_path) as im:
                bw, bh = im.size
            h_in = 0.80
            w_in = h_in * (bw / bh)
            cx -= w_in
            sh_api.add_picture(str(b_path), Inches(cx), Inches(0.56), width=Inches(w_in), height=Inches(h_in))
            if b_idx < len(badges) - 1 and cross_path:
                cx -= 0.30
                sh_api.add_picture(str(cross_path), Inches(cx + 0.04), Inches(0.84), width=Inches(0.22), height=Inches(0.22))
                cx -= 0.10
            else:
                cx -= 0.10


def _customize_theme_xml(slide_master, profile: dict[str, Any], identity_id: str, fonts: dict[str, str]) -> None:
    """Personnalise ppt/theme/theme1.xml : couleurs du profil et polices Aptos Display / Aptos."""
    theme_rel = None
    for rel in slide_master.part.rels.values():
        if "theme" in rel.reltype:
            theme_rel = rel
            break
    if theme_rel is None:
        return

    root = etree.fromstring(theme_rel.target_part.blob)
    root.set("name", f"Portes de l'Erdre - {profile['short_name']}")

    accent3_map = {
        "alliance": "#418AB3",
        "alliance-gesvres": "#36A611",
    }
    accent4_map = {
        "alliance": "#7C3AED",
        "alliance-gesvres": "#F69200",
    }
    accent5_map = {
        "alliance": "#E5247A",
        "alliance-gesvres": "#418AB3",
    }
    palette = {
        "dk1": "#111827",
        "lt1": "#FFFFFF",
        "dk2": "#1F2937",
        "lt2": profile["light_tint"],
        "accent1": profile["primary"],
        "accent2": profile["secondary"],
        "accent3": accent3_map.get(identity_id, profile.get("deep_accent", "#418AB3")),
        "accent4": accent4_map.get(identity_id, "#418AB3"),
        "accent5": accent5_map.get(identity_id, "#7C3AED"),
        "accent6": "#5E5E5E",
        "hlink": profile["primary"],
        "folHlink": profile.get("deep_accent", "#5E5E5E"),
    }

    clr_scheme = root.find(f".//{{{A_NS}}}clrScheme")
    if clr_scheme is not None:
        clr_scheme.set("name", f"PEHB-{identity_id}")
        for tag_name, hex_val in palette.items():
            node = clr_scheme.find(f"{{{A_NS}}}{tag_name}")
            if node is not None:
                for child in list(node):
                    node.remove(child)
                srgb = etree.SubElement(node, f"{{{A_NS}}}srgbClr")
                srgb.set("val", clean_hex(hex_val))

    font_scheme = root.find(f".//{{{A_NS}}}fontScheme")
    if font_scheme is not None:
        font_scheme.set("name", "Portes-de-l-Erdre-Aptos")
        major_latin = font_scheme.find(f"{{{A_NS}}}majorFont/{{{A_NS}}}latin")
        if major_latin is not None:
            major_latin.set("typeface", fonts["display"])
        minor_latin = font_scheme.find(f"{{{A_NS}}}minorFont/{{{A_NS}}}latin")
        if minor_latin is not None:
            minor_latin.set("typeface", fonts["body"])

    # Élimine toute trace de Calibri ou Arial résiduelle dans theme1.xml
    for el in root.iter():
        tf = el.get("typeface")
        if tf and ("Calibri" in tf or "Arial" in tf):
            el.set("typeface", fonts["display"] if "Light" in tf else fonts["body"])

    theme_rel.target_part._blob = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def _customize_master_tx_styles(slide_master, fonts: dict[str, str]) -> None:
    """Remplace <p:txStyles> du slideMaster pour verrouiller Aptos Display / Aptos (zéro Arial)."""
    body_lvls = []
    specs = [
        (1, 228600, -228600, 1500, "▸", "accent1", 400),
        (2, 457200, -200000, 1350, "•", "accent2", 300),
        (3, 685800, -180000, 1200, "–", "tx2", 200),
        (4, 914400, -160000, 1100, "·", "tx2", 150),
        (5, 1143000, -160000, 1100, "·", "tx2", 150),
        (6, 1371600, -160000, 1100, "·", "tx2", 150),
        (7, 1600200, -160000, 1100, "·", "tx2", 150),
        (8, 1828800, -160000, 1100, "·", "tx2", 150),
        (9, 2057400, -160000, 1100, "·", "tx2", 150),
    ]
    for lvl, mar_l, indent, sz, ch, clr, spc in specs:
        body_lvls.append(
            f'<a:lvl{lvl}pPr marL="{mar_l}" indent="{indent}" algn="l" defTabSz="457200" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
            f'<a:lnSpc><a:spcPct val="112000"/></a:lnSpc>'
            f'<a:spcBef><a:spcPts val="{spc}"/></a:spcBef>'
            f'<a:spcAft><a:spcPts val="{max(200, spc - 100)}"/></a:spcAft>'
            f'<a:buClr><a:schemeClr val="{clr}"/></a:buClr>'
            f'<a:buFont typeface="{fonts["body"]}"/>'
            f'<a:buChar char="{ch}"/>'
            f'<a:defRPr sz="{sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
            f'<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr>'
            f'</a:lvl{lvl}pPr>'
        )

    other_lvls = []
    for lvl in range(1, 10):
        mar_l = (lvl - 1) * 342900
        other_lvls.append(
            f'<a:lvl{lvl}pPr marL="{mar_l}" algn="l" defTabSz="457200" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
            f'<a:defRPr sz="1300" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
            f'<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr>'
            f'</a:lvl{lvl}pPr>'
        )

    new_tx = parse_xml(
        f'<p:txStyles {nsdecls("p", "a", "r")}>'
        f'<p:titleStyle>'
        f'<a:lvl1pPr algn="l" defTabSz="457200" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
        f'<a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>'
        f'<a:defRPr sz="2200" b="1" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
        f'<a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr>'
        f'</a:lvl1pPr>'
        f'</p:titleStyle>'
        f'<p:bodyStyle>{"".join(body_lvls)}</p:bodyStyle>'
        f'<p:otherStyle><a:defPPr><a:defRPr lang="fr-FR"/></a:defPPr>{"".join(other_lvls)}</p:otherStyle>'
        f'</p:txStyles>'
    )
    old_tx = slide_master._element.find(f"{{{P_NS}}}txStyles")
    if old_tx is not None:
        slide_master._element.replace(old_tx, new_tx)
    else:
        slide_master._element.append(new_tx)


def _set_ph_box(ph, left: float, top: float, width: float, height: float,
                anchor: MSO_ANCHOR | None = None, margins: tuple[float, float, float, float] | None = None) -> None:
    ph.left = Inches(left)
    ph.top = Inches(top)
    ph.width = Inches(width)
    ph.height = Inches(height)
    tf = ph.text_frame
    tf.word_wrap = True
    if anchor is not None:
        tf.vertical_anchor = anchor
    if margins is not None:
        l_m, t_m, r_m, b_m = margins
        tf.margin_left = Inches(l_m)
        tf.margin_top = Inches(t_m)
        tf.margin_right = Inches(r_m)
        tf.margin_bottom = Inches(b_m)


def _style_ph_lst_style(ph, font_name: str, size_pt: float, bold: bool = False,
                        color_hex: str = "#111827", align_attr: str = "l", no_bullet: bool = False) -> None:
    """Injecte un style lvl1pPr propre dans <a:lstStyle> du placeholder et formate le texte d'aperçu."""
    tx_body = ph._element.find(f"{{{P_NS}}}txBody")
    if tx_body is not None:
        lst = tx_body.find(f"{{{A_NS}}}lstStyle")
        if lst is not None:
            for child in list(lst):
                lst.remove(child)
            bu_xml = "<a:buNone/>" if no_bullet else ""
            b_attr = ' b="1"' if bold else ' b="0"'
            lst.append(parse_xml(
                f'<a:lvl1pPr {nsdecls("a")} algn="{align_attr}">'
                f'{bu_xml}'
                f'<a:defRPr sz="{int(round(size_pt * 100))}"{b_attr} kern="1200">'
                f'<a:solidFill><a:srgbClr val="{clean_hex(color_hex)}"/></a:solidFill>'
                f'<a:latin typeface="{font_name}"/><a:ea typeface="{font_name}"/><a:cs typeface="{font_name}"/>'
                f'</a:defRPr></a:lvl1pPr>'
            ))
    pp_align = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align_attr]
    for p in ph.text_frame.paragraphs:
        p.alignment = pp_align
        if no_bullet:
            clear_bullet(p)
        for r in p.runs:
            r.font.name = font_name
            r.font.size = Pt(size_pt)
            r.font.bold = bold
            r.font.color.rgb = rgb(color_hex)


def _clear_ph_lst_style(ph) -> None:
    """Vide <a:lstStyle> pour que le placeholder hérite proprement de txStyles (15pt Aptos + puces charte)."""
    tx_body = ph._element.find(f"{{{P_NS}}}txBody")
    if tx_body is not None:
        lst = tx_body.find(f"{{{A_NS}}}lstStyle")
        if lst is not None:
            for child in list(lst):
                lst.remove(child)


def _style_footer_placeholders(container, profile: dict[str, Any], fonts: dict[str, str]) -> None:
    """Calibre uniquement les placeholders DATE / FOOTER / SLIDE_NUMBER par type exact."""
    for ph in container.placeholders:
        ptype = ph.placeholder_format.type
        if ptype == PP_PLACEHOLDER.DATE:
            _set_ph_box(ph, MARGIN_X, FOOTER_TEXT_Y, 2.00, FOOTER_TEXT_H, MSO_ANCHOR.MIDDLE, (0.02, 0.0, 0.02, 0.0))
            _style_ph_lst_style(ph, fonts["body"], 8.5, False, "#5E5E5E", "l", True)
        elif ptype == PP_PLACEHOLDER.FOOTER:
            _set_ph_box(ph, 2.50, FOOTER_TEXT_Y, 8.80, FOOTER_TEXT_H, MSO_ANCHOR.MIDDLE, (0.02, 0.0, 0.02, 0.0))
            _style_ph_lst_style(ph, fonts["body"], 8.5, False, "#5E5E5E", "ctr", True)
        elif ptype == PP_PLACEHOLDER.SLIDE_NUMBER:
            _set_ph_box(ph, 11.75, FOOTER_TEXT_Y, 1.18, FOOTER_TEXT_H, MSO_ANCHOR.MIDDLE, (0.02, 0.0, 0.02, 0.0))
            _style_ph_lst_style(ph, fonts["display"], 9.0, True, profile["primary"], "r", True)


def apply_club_theme(prs: Presentation, profile: dict[str, Any], identity_id: str, fonts: dict[str, str]) -> None:
    """
    Intègre le thème officiel du profil dans le .pptx :
    1. Theme XML (couleurs + Aptos Display / Aptos)
    2. Slide Master habillé avec en-tête et pied de page compacts
    3. 9 dispositions nommées en français + calibrage 16:9 haute densité
    """
    sm = prs.slide_master
    _customize_theme_xml(sm, profile, identity_id, fonts)
    _customize_master_tx_styles(sm, fonts)

    # Habillage du Slide Master (hérité automatiquement sur les diapositives de contenu)
    set_bg_color(sm, "#FFFFFF")
    sm_phs = {ph.placeholder_format.idx: ph for ph in sm.placeholders}
    if 0 in sm_phs:
        _set_ph_box(sm_phs[0], MARGIN_X, HEADER_TITLE_Y, HEADER_TITLE_W, HEADER_TITLE_H, MSO_ANCHOR.MIDDLE, (0.02, 0.01, 0.04, 0.01))
        _style_ph_lst_style(sm_phs[0], fonts["display"], 22.0, True, "#111827", "l", True)
    if 1 in sm_phs:
        _set_ph_box(sm_phs[1], MARGIN_X, CONTENT_TOP, CONTENT_W, CONTENT_H, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
    _style_footer_placeholders(sm, profile, fonts)

    # Décorations d'angles subtiles en arrière-plan
    add_accent_decorations(sm, profile, identity_id, dark=False, subtle=True)

    # Logo + badges compacts en haut à droite
    add_compact_top_right_logos(sm, profile, dark=False)

    # Filet fin de séparation sous l'en-tête compact (zéro barre épaisse)
    sm_api = shapes_api(sm)
    rule_bg = sm_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(HEADER_RULE_Y), Inches(CONTENT_W), Inches(0.012))
    rule_bg.line.fill.background()
    rule_bg.fill.solid()
    rule_bg.fill.fore_color.rgb = rgb("#E5E7EB")
    disable_shadow(rule_bg)

    rule_accent = sm_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(HEADER_RULE_Y - 0.002), Inches(1.25), Inches(0.018))
    rule_accent.line.fill.background()
    rule_accent.fill.solid()
    rule_accent.fill.fore_color.rgb = rgb(profile["primary"])
    disable_shadow(rule_accent)

    # Filet fin & texte pied de page compacts
    f_line = sm_api.add_shape(MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(FOOTER_RULE_Y), Inches(CONTENT_W), Inches(0.010))
    f_line.line.fill.background()
    f_line.fill.solid()
    f_line.fill.fore_color.rgb = rgb(profile["primary"])
    set_shape_alpha(f_line, 45)
    disable_shadow(f_line)

    add_textbox(
        sm, MARGIN_X, FOOTER_TEXT_Y, 11.10, FOOTER_TEXT_H,
        profile["footer_line"], font_name=fonts["body"], size_pt=8.5,
        color_hex="#5E5E5E", anchor=MSO_ANCHOR.MIDDLE,
    )

    # Recalibrage des 9 dispositions principales (+ ajustement 16:9 des 2 dispositions verticales)
    layouts = prs.slide_layouts

    # [0] Couverture (masque les décors de contenu du master pour afficher les grands logos)
    ly0 = layouts[0]
    ly0._element.find(f"{{{P_NS}}}cSld").set("name", "Couverture")
    ly0._element.set("showMasterSp", "0")
    set_bg_color(ly0, "#FFFFFF")
    add_accent_decorations(ly0, profile, identity_id, dark=False, subtle=False)
    add_cover_logos(ly0, profile, dark=False)

    cover_bar = shapes_api(ly0).add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(4.22), Inches(2.40), Inches(0.022))
    cover_bar.line.fill.background()
    cover_bar.fill.solid()
    cover_bar.fill.fore_color.rgb = rgb(profile["primary"])
    disable_shadow(cover_bar)

    add_textbox(
        ly0, 0.65, 6.96, 10.80, 0.25,
        profile["footer_line"], font_name=fonts["body"], size_pt=9.0, color_hex="#5E5E5E",
    )

    ly0_phs = {ph.placeholder_format.idx: ph for ph in ly0.placeholders}
    if 0 in ly0_phs:
        _set_ph_box(ly0_phs[0], 0.65, 2.25, 12.00, 1.85, MSO_ANCHOR.BOTTOM, (0.04, 0.02, 0.04, 0.02))
        _style_ph_lst_style(ly0_phs[0], fonts["display"], 40.0, True, "#111827", "l", True)
    if 1 in ly0_phs:
        _set_ph_box(ly0_phs[1], 0.65, 4.38, 11.80, 1.05, MSO_ANCHOR.TOP, (0.04, 0.02, 0.04, 0.02))
        _style_ph_lst_style(ly0_phs[1], fonts["display"], 19.0, False, profile["primary"], "l", True)
    _style_footer_placeholders(ly0, profile, fonts)

    # [1] Titre et contenu
    ly1 = layouts[1]
    ly1._element.find(f"{{{P_NS}}}cSld").set("name", "Titre et contenu")
    ly1._element.set("showMasterSp", "1")
    ly1_phs = {ph.placeholder_format.idx: ph for ph in ly1.placeholders}
    if 0 in ly1_phs:
        _set_ph_box(ly1_phs[0], MARGIN_X, HEADER_TITLE_Y, HEADER_TITLE_W, HEADER_TITLE_H, MSO_ANCHOR.MIDDLE, (0.02, 0.01, 0.04, 0.01))
        _style_ph_lst_style(ly1_phs[0], fonts["display"], 22.0, True, "#111827", "l", True)
    if 1 in ly1_phs:
        _set_ph_box(ly1_phs[1], MARGIN_X, CONTENT_TOP, CONTENT_W, CONTENT_H, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
    _style_footer_placeholders(ly1, profile, fonts)

    # [2] Intercalaire de section
    ly2 = layouts[2]
    ly2._element.find(f"{{{P_NS}}}cSld").set("name", "Intercalaire de section")
    ly2._element.set("showMasterSp", "1")
    ly2_phs = {ph.placeholder_format.idx: ph for ph in ly2.placeholders}
    if 1 in ly2_phs:
        _set_ph_box(ly2_phs[1], 0.65, 1.85, 11.80, 1.05, MSO_ANCHOR.BOTTOM, (0.04, 0.02, 0.04, 0.0))
        _style_ph_lst_style(ly2_phs[1], fonts["display"], 54.0, True, profile["primary"], "l", True)
    if 0 in ly2_phs:
        _set_ph_box(ly2_phs[0], 0.65, 3.00, 11.80, 1.20, MSO_ANCHOR.TOP, (0.04, 0.02, 0.04, 0.02))
        _style_ph_lst_style(ly2_phs[0], fonts["display"], 34.0, True, "#111827", "l", True)
    sec_bar = shapes_api(ly2).add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(4.32), Inches(2.60), Inches(0.022))
    sec_bar.line.fill.background()
    sec_bar.fill.solid()
    sec_bar.fill.fore_color.rgb = rgb(profile["primary"])
    disable_shadow(sec_bar)
    _style_footer_placeholders(ly2, profile, fonts)

    # [3] Deux colonnes
    ly3 = layouts[3]
    ly3._element.find(f"{{{P_NS}}}cSld").set("name", "Deux colonnes")
    ly3._element.set("showMasterSp", "1")
    ly3_phs = {ph.placeholder_format.idx: ph for ph in ly3.placeholders}
    if 0 in ly3_phs:
        _set_ph_box(ly3_phs[0], MARGIN_X, HEADER_TITLE_Y, HEADER_TITLE_W, HEADER_TITLE_H, MSO_ANCHOR.MIDDLE, (0.02, 0.01, 0.04, 0.01))
        _style_ph_lst_style(ly3_phs[0], fonts["display"], 22.0, True, "#111827", "l", True)
    if 1 in ly3_phs:
        _set_ph_box(ly3_phs[1], MARGIN_X, CONTENT_TOP, 6.12, CONTENT_H, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
        _clear_ph_lst_style(ly3_phs[1])
    if 2 in ly3_phs:
        _set_ph_box(ly3_phs[2], 6.81, CONTENT_TOP, 6.12, CONTENT_H, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
        _clear_ph_lst_style(ly3_phs[2])
    _style_footer_placeholders(ly3, profile, fonts)

    # [4] Comparaison
    ly4 = layouts[4]
    ly4._element.find(f"{{{P_NS}}}cSld").set("name", "Comparaison")
    ly4._element.set("showMasterSp", "1")
    ly4_phs = {ph.placeholder_format.idx: ph for ph in ly4.placeholders}
    if 0 in ly4_phs:
        _set_ph_box(ly4_phs[0], MARGIN_X, HEADER_TITLE_Y, HEADER_TITLE_W, HEADER_TITLE_H, MSO_ANCHOR.MIDDLE, (0.02, 0.01, 0.04, 0.01))
        _style_ph_lst_style(ly4_phs[0], fonts["display"], 22.0, True, "#111827", "l", True)
    if 1 in ly4_phs:
        _set_ph_box(ly4_phs[1], MARGIN_X, CONTENT_TOP, 6.12, 0.38, MSO_ANCHOR.MIDDLE, (0.04, 0.01, 0.04, 0.01))
        _style_ph_lst_style(ly4_phs[1], fonts["display"], 16.0, True, profile["primary"], "l", True)
    if 2 in ly4_phs:
        _set_ph_box(ly4_phs[2], MARGIN_X, 1.30, 6.12, 5.78, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
        _clear_ph_lst_style(ly4_phs[2])
    if 3 in ly4_phs:
        _set_ph_box(ly4_phs[3], 6.81, CONTENT_TOP, 6.12, 0.38, MSO_ANCHOR.MIDDLE, (0.04, 0.01, 0.04, 0.01))
        _style_ph_lst_style(ly4_phs[3], fonts["display"], 16.0, True, profile["secondary"], "l", True)
    if 4 in ly4_phs:
        _set_ph_box(ly4_phs[4], 6.81, 1.30, 6.12, 5.78, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
        _clear_ph_lst_style(ly4_phs[4])
    _style_footer_placeholders(ly4, profile, fonts)

    # [5] Titre seul
    ly5 = layouts[5]
    ly5._element.find(f"{{{P_NS}}}cSld").set("name", "Titre seul")
    ly5._element.set("showMasterSp", "1")
    ly5_phs = {ph.placeholder_format.idx: ph for ph in ly5.placeholders}
    if 0 in ly5_phs:
        _set_ph_box(ly5_phs[0], MARGIN_X, HEADER_TITLE_Y, HEADER_TITLE_W, HEADER_TITLE_H, MSO_ANCHOR.MIDDLE, (0.02, 0.01, 0.04, 0.01))
        _style_ph_lst_style(ly5_phs[0], fonts["display"], 22.0, True, "#111827", "l", True)
    _style_footer_placeholders(ly5, profile, fonts)

    # [6] Vide
    ly6 = layouts[6]
    ly6._element.find(f"{{{P_NS}}}cSld").set("name", "Vide")
    ly6._element.set("showMasterSp", "1")
    _style_footer_placeholders(ly6, profile, fonts)

    # [7] Contenu et légende
    ly7 = layouts[7]
    ly7._element.find(f"{{{P_NS}}}cSld").set("name", "Contenu et légende")
    ly7._element.set("showMasterSp", "1")
    ly7_phs = {ph.placeholder_format.idx: ph for ph in ly7.placeholders}
    if 0 in ly7_phs:
        _set_ph_box(ly7_phs[0], MARGIN_X, HEADER_TITLE_Y, HEADER_TITLE_W, HEADER_TITLE_H, MSO_ANCHOR.MIDDLE, (0.02, 0.01, 0.04, 0.01))
        _style_ph_lst_style(ly7_phs[0], fonts["display"], 22.0, True, "#111827", "l", True)
    if 2 in ly7_phs:
        _set_ph_box(ly7_phs[2], MARGIN_X, CONTENT_TOP, 3.85, CONTENT_H, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
        _style_ph_lst_style(ly7_phs[2], fonts["body"], 13.5, False, "#374151", "l", True)
    if 1 in ly7_phs:
        _set_ph_box(ly7_phs[1], 4.48, CONTENT_TOP, 8.45, CONTENT_H, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
        _clear_ph_lst_style(ly7_phs[1])
    _style_footer_placeholders(ly7, profile, fonts)

    # [8] Image et légende
    ly8 = layouts[8]
    ly8._element.find(f"{{{P_NS}}}cSld").set("name", "Image et légende")
    ly8._element.set("showMasterSp", "1")
    ly8_phs = {ph.placeholder_format.idx: ph for ph in ly8.placeholders}
    if 0 in ly8_phs:
        _set_ph_box(ly8_phs[0], MARGIN_X, HEADER_TITLE_Y, HEADER_TITLE_W, HEADER_TITLE_H, MSO_ANCHOR.MIDDLE, (0.02, 0.01, 0.04, 0.01))
        _style_ph_lst_style(ly8_phs[0], fonts["display"], 22.0, True, "#111827", "l", True)
    if 1 in ly8_phs:
        _set_ph_box(ly8_phs[1], MARGIN_X, CONTENT_TOP, 6.10, CONTENT_H, MSO_ANCHOR.MIDDLE)
        _clear_ph_lst_style(ly8_phs[1])
    if 2 in ly8_phs:
        _set_ph_box(ly8_phs[2], 6.75, CONTENT_TOP, 6.18, CONTENT_H, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
        _clear_ph_lst_style(ly8_phs[2])
    _style_footer_placeholders(ly8, profile, fonts)

    # [9] & [10] Dispositions verticales : mise à l'échelle 16:9 propre sans coordonnées 4:3 résiduelles
    for idx_v, name_v in ((9, "Titre et texte vertical"), (10, "Titre et objet vertical")):
        if idx_v < len(layouts):
            ly_v = layouts[idx_v]
            ly_v._element.find(f"{{{P_NS}}}cSld").set("name", name_v)
            ly_v._element.set("showMasterSp", "1")
            _style_footer_placeholders(ly_v, profile, fonts)

    normalize_shape_ids(sm)
    for ly in layouts:
        normalize_shape_ids(ly)


def set_compact_header(slide, title: str, kicker: str | None, profile: dict[str, Any], fonts: dict[str, str]) -> None:
    """Remplit le placeholder titre natif en géométrie compacte (avec micro-kicker optionnel au-dessus)."""
    title_ph = slide.shapes.title
    if kicker:
        add_textbox(
            slide, MARGIN_X, 0.05, HEADER_TITLE_W, 0.18,
            kicker.upper(), font_name=fonts["display"], size_pt=8.5, bold=True, color_hex=profile["primary"],
        )
        top_t, h_t, sz_t = 0.21, 0.47, 20.5
    else:
        top_t, h_t, sz_t = HEADER_TITLE_Y, HEADER_TITLE_H, 22.0

    if title_ph is not None:
        _set_ph_box(title_ph, MARGIN_X, top_t, HEADER_TITLE_W, h_t, MSO_ANCHOR.MIDDLE, (0.02, 0.0, 0.04, 0.0))
        tf = title_ph.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        clear_bullet(p)
        r = p.add_run()
        r.text = title
        r.font.name = fonts["display"]
        r.font.size = Pt(sz_t)
        r.font.bold = True
        r.font.color.rgb = rgb("#111827")
    else:
        add_textbox(
            slide, MARGIN_X, top_t, HEADER_TITLE_W, h_t,
            title, font_name=fonts["display"], size_pt=sz_t, bold=True, color_hex="#111827", anchor=MSO_ANCHOR.MIDDLE,
        )


def add_compact_slide_counter(slide, profile: dict[str, Any], fonts: dict[str, str], idx: int, total: int) -> None:
    add_textbox(
        slide, 11.75, FOOTER_TEXT_Y, 1.18, FOOTER_TEXT_H,
        f"{idx} / {total}", font_name=fonts["display"], size_pt=9.0, bold=True,
        color_hex=profile["primary"], align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
    )


def render_slide(prs: Presentation, spec: dict[str, Any], profile: dict[str, Any],
                 identity_id: str, fonts: dict[str, str], idx: int, total: int,
                 force_dark_cover: bool = False) -> None:
    ltype = spec.get("layout", "content")
    is_dark = (ltype == "title_dark") or (ltype == "title" and force_dark_cover)

    # Cas 1 : Couverture claire (utilise la disposition native [0] Couverture)
    if ltype == "title" and not is_dark:
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        if spec.get("kicker"):
            add_textbox(
                slide, 0.65, 1.85, 11.80, 0.35, spec["kicker"].upper(),
                font_name=fonts["display"], size_pt=13, bold=True, color_hex=profile["primary"],
            )
        t_ph = slide.shapes.title
        if t_ph is not None:
            tf = t_ph.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            clear_bullet(p)
            r = p.add_run()
            r.text = spec.get("title", "Présentation")
            r.font.name = fonts["display"]
            r.font.size = Pt(40)
            r.font.bold = True
            r.font.color.rgb = rgb("#111827")

        sub_ph = slide.placeholders[1] if len(slide.placeholders) > 1 else None
        if sub_ph is not None:
            tf = sub_ph.text_frame
            tf.clear()
            if spec.get("subtitle"):
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT
                clear_bullet(p)
                r = p.add_run()
                r.text = spec["subtitle"]
                r.font.name = fonts["display"]
                r.font.size = Pt(19)
                r.font.color.rgb = rgb(profile["primary"])

        add_textbox(
            slide, 0.65, 6.42, 8.20, 0.36, spec.get("date", profile["city"]),
            font_name=fonts["body"], size_pt=11.5, color_hex="#5E5E5E",
        )
        add_textbox(
            slide, 11.45, 6.96, 1.23, 0.25, f"{idx} / {total}",
            font_name=fonts["display"], size_pt=9.5, bold=True, color_hex=profile["primary"], align=PP_ALIGN.RIGHT,
        )
        return

    # Cas 2 : Couverture sombre dédiée (--dark-cover ou layout="title_dark")
    if is_dark:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide._element.set("showMasterSp", "0")
        set_bg_color(slide, "#000000")
        add_accent_decorations(slide, profile, identity_id, dark=True, subtle=False)
        add_cover_logos(slide, profile, dark=True)

        if spec.get("kicker"):
            add_textbox(
                slide, 0.65, 1.85, 11.80, 0.35, spec["kicker"].upper(),
                font_name=fonts["display"], size_pt=13, bold=True, color_hex=profile["primary"],
            )
        add_textbox(
            slide, 0.65, 2.30, 12.00, 1.75, spec.get("title", "Présentation"),
            font_name=fonts["display"], size_pt=40, bold=True, color_hex="#FFFFFF", anchor=MSO_ANCHOR.BOTTOM,
        )
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(4.22), Inches(2.40), Inches(0.022))
        bar.line.fill.background()
        bar.fill.solid()
        bar.fill.fore_color.rgb = rgb(profile["primary"])

        if spec.get("subtitle"):
            add_textbox(
                slide, 0.65, 4.38, 11.80, 0.85, spec["subtitle"],
                font_name=fonts["display"], size_pt=19, bold=False, color_hex=profile["secondary"],
            )
        add_textbox(
            slide, 0.65, 6.42, 8.20, 0.36, spec.get("date", profile["city"]),
            font_name=fonts["body"], size_pt=11.5, color_hex="#D1D5DB",
        )
        add_textbox(
            slide, 0.65, 6.96, 10.80, 0.25, profile["footer_line"],
            font_name=fonts["body"], size_pt=9.0, color_hex="#9CA3AF",
        )
        add_textbox(
            slide, 11.45, 6.96, 1.23, 0.25, f"{idx} / {total}",
            font_name=fonts["display"], size_pt=9.5, bold=True, color_hex=profile["primary"], align=PP_ALIGN.RIGHT,
        )
        return

    # Diapositives intérieures : héritent du Masque compact (logo haut-droit + filet + pied de page)
    if ltype == "section":
        slide = prs.slides.add_slide(prs.slide_layouts[2])
        phs = {ph.placeholder_format.idx: ph for ph in slide.placeholders}
        if 1 in phs:
            tf = phs[1].text_frame
            tf.clear()
            p = tf.paragraphs[0]
            clear_bullet(p)
            r = p.add_run()
            r.text = spec.get("number", "01")
            r.font.name = fonts["display"]
            r.font.size = Pt(54)
            r.font.bold = True
            r.font.color.rgb = rgb(profile["primary"])
        if 0 in phs:
            tf = phs[0].text_frame
            tf.clear()
            p = tf.paragraphs[0]
            clear_bullet(p)
            r = p.add_run()
            r.text = spec.get("title", "Section")
            r.font.name = fonts["display"]
            r.font.size = Pt(34)
            r.font.bold = True
            r.font.color.rgb = rgb("#111827")
        if spec.get("subtitle"):
            add_textbox(
                slide, 0.65, 4.52, 11.50, 0.75, spec["subtitle"],
                font_name=fonts["body"], size_pt=16, color_hex="#4B5563",
            )
        add_compact_slide_counter(slide, profile, fonts, idx, total)

    elif ltype == "content":
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        set_compact_header(slide, spec.get("title", ""), spec.get("kicker"), profile, fonts)
        body_ph = slide.placeholders[1]
        _set_ph_box(body_ph, MARGIN_X, CONTENT_TOP, CONTENT_W, CONTENT_H, MSO_ANCHOR.TOP, (0.04, 0.03, 0.04, 0.03))
        tf = body_ph.text_frame
        tf.clear()
        bullets = spec.get("bullets", [])
        n_b = len(bullets)
        font_sz = 15.0 if n_b <= 7 else (13.5 if n_b <= 10 else 12.0)
        space_pt = 8 if n_b <= 7 else (5 if n_b <= 10 else 3.5)
        for b_idx, item in enumerate(bullets):
            p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT
            p.space_after = Pt(space_pt)
            clear_bullet(p)
            r_dot = p.add_run()
            r_dot.text = "▸  "
            r_dot.font.name = fonts["body"]
            r_dot.font.size = Pt(font_sz + 0.5)
            r_dot.font.bold = True
            r_dot.font.color.rgb = rgb(profile["primary"])
            r_txt = p.add_run()
            r_txt.text = item
            r_txt.font.name = fonts["body"]
            r_txt.font.size = Pt(font_sz)
            r_txt.font.color.rgb = rgb("#1F2937")
        add_compact_slide_counter(slide, profile, fonts, idx, total)

    elif ltype == "two_columns":
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        set_compact_header(slide, spec.get("title", ""), spec.get("kicker"), profile, fonts)
        cols = spec.get("columns", [{}, {}])[:2]
        max_items = max((len(c.get("items", [])) for c in cols), default=0)
        item_sz = 14.0 if max_items <= 6 else (12.5 if max_items <= 9 else 11.5)
        item_spc = 7 if max_items <= 6 else (5 if max_items <= 9 else 3.5)
        for c_idx, col in enumerate(cols):
            x = [MARGIN_X, 6.81][c_idx]
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(0.90), Inches(6.12), Inches(6.16))
            card.adjustments[0] = 0.015
            card.fill.solid()
            card.fill.fore_color.rgb = rgb(profile["light_tint"] if c_idx == 0 else "#F8FAFC")
            card.line.color.rgb = rgb("#E5E7EB")
            card.line.width = Pt(1)
            disable_shadow(card)

            add_textbox(
                slide, x + 0.22, 1.04, 5.68, 0.42, col.get("title", ""),
                font_name=fonts["display"], size_pt=18, bold=True, color_hex="#111827",
            )
            rule_c = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x + 0.22), Inches(1.48), Inches(5.68), Inches(0.010))
            rule_c.line.fill.background()
            rule_c.fill.solid()
            rule_c.fill.fore_color.rgb = rgb(profile["primary"] if c_idx == 0 else profile["secondary"])
            disable_shadow(rule_c)

            tb = add_textbox(slide, x + 0.22, 1.60, 5.68, 5.32)
            tf = tb.text_frame
            for i_idx, item in enumerate(col.get("items", [])):
                p = tf.paragraphs[0] if i_idx == 0 else tf.add_paragraph()
                p.space_after = Pt(item_spc)
                r1 = p.add_run()
                r1.text = "• "
                r1.font.name = fonts["body"]
                r1.font.size = Pt(item_sz)
                r1.font.bold = True
                r1.font.color.rgb = rgb(profile["primary"] if c_idx == 0 else profile["secondary"])
                r2 = p.add_run()
                r2.text = item
                r2.font.name = fonts["body"]
                r2.font.size = Pt(item_sz)
                r2.font.color.rgb = rgb("#1F2937")
        add_compact_slide_counter(slide, profile, fonts, idx, total)

    elif ltype == "table_kpis":
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        set_compact_header(slide, spec.get("title", ""), spec.get("kicker"), profile, fonts)
        kpis = spec.get("kpis", [])[:4]
        if kpis:
            gap = 0.22
            card_w = (CONTENT_W - gap * (len(kpis) - 1)) / len(kpis)
            for k_idx, kpi in enumerate(kpis):
                kx = MARGIN_X + k_idx * (card_w + gap)
                kc = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(kx), Inches(0.90), Inches(card_w), Inches(1.00))
                kc.adjustments[0] = 0.025
                kc.fill.solid()
                kc.fill.fore_color.rgb = rgb(profile["light_tint"])
                kc.line.color.rgb = rgb(profile["primary"])
                kc.line.width = Pt(1.0)
                disable_shadow(kc)
                add_textbox(
                    slide, kx + 0.12, 0.96, card_w - 0.24, 0.50, str(kpi.get("value", "")),
                    font_name=fonts["display"], size_pt=25, bold=True, color_hex=profile["primary"],
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                )
                add_textbox(
                    slide, kx + 0.12, 1.48, card_w - 0.24, 0.34, str(kpi.get("label", "")),
                    font_name=fonts["body"], size_pt=10.5, bold=True, color_hex="#374151",
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                )

        tbl_spec = spec.get("table", {})
        headers = tbl_spec.get("headers", [])
        rows = tbl_spec.get("rows", [])
        if headers:
            tbl_top = 2.04 if kpis else 0.90
            tbl_h = 5.02 if kpis else 6.16
            table = slide.shapes.add_table(
                len(rows) + 1, len(headers),
                Inches(MARGIN_X), Inches(tbl_top), Inches(CONTENT_W), Inches(tbl_h),
            ).table
            row_sz = 11.5 if len(rows) <= 6 else 10.5
            for c_idx, h_txt in enumerate(headers):
                cell = table.cell(0, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(profile["table_header_bg"])
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                r = cell.text_frame.paragraphs[0].add_run()
                r.text = str(h_txt)
                r.font.name = fonts["body"]
                r.font.size = Pt(11.5)
                r.font.bold = True
                r.font.color.rgb = rgb(profile["table_header_fg"])
            for r_idx, r_data in enumerate(rows):
                bg_row = "#F9FAFB" if r_idx % 2 == 1 else "#FFFFFF"
                for c_idx, val in enumerate(r_data):
                    cell = table.cell(r_idx + 1, c_idx)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb(bg_row)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    r = cell.text_frame.paragraphs[0].add_run()
                    r.text = str(val)
                    r.font.name = fonts["body"]
                    r.font.size = Pt(row_sz)
                    r.font.bold = (c_idx == 0)
                    r.font.color.rgb = rgb("#1F2937")
        add_compact_slide_counter(slide, profile, fonts, idx, total)

    elif ltype == "media_split":
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        set_compact_header(slide, spec.get("title", ""), spec.get("kicker"), profile, fonts)
        frame = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(MARGIN_X), Inches(0.90), Inches(5.55), Inches(6.16))
        frame.adjustments[0] = 0.015
        frame.fill.solid()
        frame.fill.fore_color.rgb = rgb(profile["light_tint"])
        frame.line.color.rgb = rgb(profile["primary"])
        frame.line.width = Pt(1.25)
        disable_shadow(frame)

        img_p = resolve_file(spec["image"]) if spec.get("image") else None
        if img_p:
            with Image.open(img_p) as im:
                iw, ih = im.size
            max_w, max_h = 5.05, 5.56
            w_in = max_w
            h_in = w_in / (iw / ih)
            if h_in > max_h:
                h_in = max_h
                w_in = h_in * (iw / ih)
            px = MARGIN_X + (5.55 - w_in) / 2.0
            py = 0.90 + (6.16 - h_in) / 2.0
            slide.shapes.add_picture(str(img_p), Inches(px), Inches(py), width=Inches(w_in), height=Inches(h_in))
        else:
            logo_p = resolve_file(profile["logos"]["light_primary"])
            if logo_p:
                with Image.open(logo_p) as im:
                    iw, ih = im.size
                max_w, max_h = 4.20, 3.20
                w_in = max_w
                h_in = w_in / (iw / ih)
                if h_in > max_h:
                    h_in = max_h
                    w_in = h_in * (iw / ih)
                px = MARGIN_X + (5.55 - w_in) / 2.0
                py = 0.90 + (6.16 - h_in) / 2.0
                slide.shapes.add_picture(str(logo_p), Inches(px), Inches(py), width=Inches(w_in), height=Inches(h_in))

        add_textbox(
            slide, 6.20, 0.92, 6.73, 0.48, spec.get("media_title", "À retenir"),
            font_name=fonts["display"], size_pt=20, bold=True, color_hex="#111827",
        )
        tb = add_textbox(slide, 6.20, 1.48, 6.73, 5.58)
        tf = tb.text_frame
        for b_idx, item in enumerate(spec.get("bullets", [])):
            p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
            p.space_after = Pt(9)
            r1 = p.add_run()
            r1.text = "▸  "
            r1.font.name = fonts["body"]
            r1.font.size = Pt(14.5)
            r1.font.bold = True
            r1.font.color.rgb = rgb(profile["primary"])
            r2 = p.add_run()
            r2.text = item
            r2.font.name = fonts["body"]
            r2.font.size = Pt(14.5)
            r2.font.color.rgb = rgb("#1F2937")
        add_compact_slide_counter(slide, profile, fonts, idx, total)

    elif ltype == "closing":
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_textbox(
            slide, 0.65, 1.55, 12.00, 0.36, (spec.get("kicker") or "MERCI & CONTACTS").upper(),
            font_name=fonts["display"], size_pt=13, bold=True, color_hex=profile["primary"],
        )
        add_textbox(
            slide, 0.65, 1.98, 12.00, 1.05, spec.get("title", "Ensemble sur les terrains"),
            font_name=fonts["display"], size_pt=36, bold=True, color_hex="#111827",
        )

        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(3.25), Inches(12.00), Inches(2.75))
        box.adjustments[0] = 0.02
        box.fill.solid()
        box.fill.fore_color.rgb = rgb(profile["light_tint"])
        box.line.color.rgb = rgb(profile["primary"])
        box.line.width = Pt(1.25)
        disable_shadow(box)

        c = profile["contact"]
        lines = [
            f"Site web : {c['website']}",
            f"Email : {c['email']}",
            f"Instagram : {c['instagram']}",
            f"Salles : {' · '.join(profile['venues'])}",
        ]
        tb = add_textbox(slide, 0.95, 3.50, 11.40, 2.25)
        tf = tb.text_frame
        for l_idx, line_txt in enumerate(lines):
            p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
            p.space_after = Pt(9)
            r = p.add_run()
            r.text = line_txt
            r.font.name = fonts["body"]
            r.font.size = Pt(15.5)
            r.font.bold = (l_idx == 0)
            r.font.color.rgb = rgb("#111827")
        add_compact_slide_counter(slide, profile, fonts, idx, total)

    else:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_compact_slide_counter(slide, profile, fonts, idx, total)


def render_pptx(spec: dict[str, Any], output_path: Path, dark_cover: bool = False) -> Path:
    tokens = load_tokens()
    identity_id = spec.get("identity", "alliance")
    if identity_id not in tokens["identities"]:
        raise ValueError(f"Identité inconnue: {identity_id}")

    profile = tokens["identities"][identity_id]
    fonts = tokens["typography"]["office"]

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    apply_club_theme(prs, profile, identity_id, fonts)

    slides = spec.get("slides", [])
    total = len(slides)
    for idx, s_spec in enumerate(slides, start=1):
        render_slide(prs, s_spec, profile, identity_id, fonts, idx, total, force_dark_cover=dark_cover)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return output_path


def main():
    parser = argparse.ArgumentParser(description="Générateur PowerPoint (.pptx) universel Portes de l'Erdre Handball")
    parser.add_argument("--identity", default="alliance",
                        choices=["chapelaine", "porterie", "alliance", "alliance-chapelaine", "alliance-porterie", "alliance-gesvres"])
    parser.add_argument("--input", type=Path, help="Fichier JSON de spécification du deck")
    parser.add_argument("--output", type=Path, help="Chemin du fichier .pptx de sortie")
    parser.add_argument("--dark-cover", action="store_true", help="Utilise la couverture noire pour la slide 1")
    args = parser.parse_args()

    if args.input:
        spec = json.loads(args.input.read_text(encoding="utf-8"))
        if args.identity and "identity" not in spec:
            spec["identity"] = args.identity
    else:
        tokens = load_tokens()
        p = tokens["identities"][args.identity]
        spec = {
            "identity": args.identity,
            "slides": [
                {"layout": "title", "kicker": "PRÉSENTATION OFFICIELLE", "title": p["name"], "subtitle": p["parent_brand"], "date": p["city"]},
                {"layout": "closing", "kicker": "CONTACTS", "title": p["short_name"]},
            ],
        }

    out = args.output or (Path.cwd() / "output" / f"presentation-{spec['identity']}.pptx")
    render_pptx(spec, out, dark_cover=args.dark_cover)
    print("Generated:", out)


if __name__ == "__main__":
    main()
