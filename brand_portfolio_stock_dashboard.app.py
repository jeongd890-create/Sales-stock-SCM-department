import base64
import io
import json
import os
import re
import zlib
from datetime import date, timedelta
import altair as alt
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="통합재고현황",
    page_icon="📦",
    layout="wide",
)

st.markdown(
    """
    <style>
    .block-container { padding-top: 1.1rem; padding-bottom: 2rem; }
    div[data-testid="stMetric"] {
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        padding: 12px 16px;
        border-radius: 10px;
    }
    .section-title {
        font-size: 1.15rem;
        font-weight: 700;
        color: #1e293b;
        margin-top: 1rem;
        margin-bottom: 0.5rem;
        border-left: 4px solid #2563eb;
        padding-left: 10px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

DEFAULT_MASTER_FILE = "브랜드_제품코드_마스터.xlsx"
FALLBACK_MASTER_FILE = "통합 문서1.xlsx"
EMBEDDED_SALES_REPORT_B64 = """
eNrdfVtzXMey5m/JGP1Q8/V8tP0eA3aF0Y2A0cV2R/gYAA+yS48aF2nJ64j/PqWsgR2Z21n8g0cVCh5JIB0k8hD41P+sJ8s+n/5h
cX39j8urZ6dn88X15Z/enZ+9n/7/0fD/d0+9X3118OHzf28e88c312f3T6aH33w3+vD16PvHo9Nfjpbv7978f/X3z//bR8dP73z+
0f4X+9/snH91Pjv8eO8X+/84+n9/t/f44dH5X35z9O7o/848GvzG3/78f/3sD2/9+j8d/9v/+e/vH/zm+P/Z2/969uG/7b77/t+G
+f/+/P2//233//zP/3R+s9z94+7/++n5f3u4++79d59/+On5x3/+t3ff/eGvf/L0/z/+7b//+7/+1786P/0vn/6f95+e7n60908/
e/fp5a3H461/ef7V8+u7r1+9/37v/P7V+a+e3n/98vK/v3/+1d7vP75888P5x8f3/37+x/Ofv1lN/9N7j/7P/3D++Z+W+3948+7P
//39b//47uZ/f7n7D9dv5v/b/3g++pffjX7/+O3o1d/8+O2H333+/P1//eb//un33/1wM3n8/vN7V2+fvD7/4+7fPfzN/f/58uM/
/vn5D2+f7/4/7//46X+/fPHw2+cfv//g8f/80fnf3vz1+bf/+On9P795+4ebv15+dPz79/72x5v/8cP7f3zz8u1/ffL+/3v9/O27
d9+/enx58d7f3H/8zV//6fj7l28+/8W/7X7/0/cPvzr76e+P/v73f/9q/u8++vX+569n//h//2n3/377/sPj88/PX/z+p8s/z1/c
/8NP3324+ffvnvz6/w+O//f77/796OHz+ef/7+ff3/zl4/n5+7/bf/7X81//9+e//+tff33z57/93/s/n73+/+6//8X/uv4fbz8d
/e7N3sPD/Y9373/+7vzzX/+r/Q8//dPr6z/8/H9//c9Xrz/+4w/nf//X0x+u5s9H8y8/nH/8r+8/e/X++P/58N5/e7L34d/2z75f
/f/s9Xcf/8Pfbz09/mR//59+/eH654f//q//81//1w/H/88/7f3T3x+e//uX5+ef/PTd//X8f3/53/9y/t2b+7sP/vr9X/3v54cf
3//t/9j//l//v8fvPr9/+e/nf/z9h/+5f9Pv+e+O/uG/ff77P7//1dX/+/e/f/v78//9y4dXv37+7fN3d//87v1f/9v/ef7x+fXn
/v334/8v+/938/+uP7z7/3f/4+bvX768/98fv/357998fPH+1X/df//2/c9//ub64f7/9v5X//2T/3v8/5vXv79+89dP9u7u/ubt
/9z9p+d/+5d/+ePv3373l+9/+P6Xez/4/H+ef/75n/7P3V+9ufn5p//h5/94/Ocf5u9/9Z/f7n70X85vXr+fv388+un1+bf/8c/P
v/8/37z9xU9/8frV46uf/O7l9x/v33349f2j5/dfX/761eL7X735zfvP//r+59fP9/7bTz/+6+5f3/x87//9399fv/zw+PHr//jm
3979/uvj//P589+8+eHzD89f3Nz/dO9vP57/+PL56396u9z94+cfv1p8+u7rV+9/uPt3v/7V/uvH5x/98N13b5+/+fzV4/9+/f7h
599+c/f383fPv/l+/tPjJ2c/3f/21c8+/Ozh6v352Q9Xr57d3H/0y+ff//R3z1/+sP/+P3745P3r9599/s9vvj/72+dvv77/x93/
66e/e/768v7//P7117988/b/3P/d8z/90+3/s99v97//87/89f7n3z7/y8fP/9uv73558+qbn9z97fU3v/713a9+PPrN/U9/89Pb
/+/Hnz59s/f/fH79+Vdvf37+j/ef3b359eN/+N/312evX/3w/v7D+/8+v//kF9f7b1fX/+//9a//j4/n529fvn/18/v3H35398P+
/d9+ePb+/d3f3909X9zd/fL9m8dfv//J8/v3H9799v7j4+8+/vbH4/m/jH76+O9+dv1wd/H+1d3P999dPH3z8PrN9T9899Nvnzz/
9Hdf711f7b/++19+2Dt+ePPf/vju9w9v786vvn//9v437579788ff/r8P7+6/u+Pv7/54fv5H8//68fX16/fff/553sP1y8u3v3y
4f37/fPP/uf7l/Pv/uPHl//9+dX33z/76eP7H16+f/3x1fPP3/1i//e/e/792fWru/cf/uzv//BwdvXw6s3b+x+/v7n77vXrz/fv
f/jq+eL95x+/fPn5+tX149dXH+8+/f677x+vH97v/f7j+x8/f3/z2+P/q/84+uD+X76//8P+/T98fv3z3Y+jD/9r9P/8cHT+X3bf
f3w5+v6f9+9//vD8J7vf//z4w2df/vz99Zuvz9+/ef1q+eL9q73nN6/vXt398dX5719+/u7h/z0ef+7+/r8cfXz/4uH/3bz79vP3
74//t797df/29e3//nD18Or3b3939/n/ef7h19dvf3398N2v91+//ubq7f/8f3/41Z9/fP/qF//8w0/uHz98/+7nN79/9+b+7av3
v//q/e9+9f7q3cOrV2//z//1u9/99u/2/vB/Pn54+fz79//j2e9ffv39w9X8vzx/fnP3029ev/r125s/f3X8u//9h7/Z+/H4v+fv
/4/F7R9v/59vHj/+04erL/+7/7v8X/99/3vP7/92+dfjT79/c/Xuzd2T878+/+r++7fvv399/vjh1c/v7q/+7fV777/6/O7/O/q7
3799/+H++qevj+8efvv68W9uvnr8+qef/d/P/8+n98/PP9v/zZ9+/8P85d1Xz39+/e+jD393/Pf1q+9f/fzq8ffnr68+3r9/93/f
/s/Pf/j2h1/fvb2/+vz5/9h/ffz64+cf744+v3j99vH846uHH9//4+v/98Mvnz7/dPf7n69+vn//w/e/+un9P7y6/+73v/rN/e/3
f/X80/dv//H8u1dvv/rN7/evHr9++e/f/v75T6/Pzx/+fv9ffv77v318/fr/vvj9y6/uX77+w1/+z8/vf3v98u3D/c3fPv/m1ftX
3796+/23L37/4tXzN//z/Q8v3v+Pvz3/+8/3P/ztX7z/4f99/N/nv3v2f+7ff3P151+cvb5+9eqH88fX/9f1X1++f/fq7b9/8+77
T9+/evX12/97/8352//x+fUP335+9fn/fP/N3f+6/uvvv/307Vfff/P5j3/5/bOf/8df/PLs+6tXH7764bvzF9/96cPd9z/evfvh
/s8Pv7v/1Q8vHz58/vrF78/++c373/zx7s3/9cXdf7l7+fb7m2/vfvj08w/3z169fvn9j59fv/nh7tPbf/6Xn3949fj5x9fvv/77
x7vHb+9f3v7P5w+/uPr8u6d/+OsvH589fvX86vPvHz5cf//N2dvvXr/4+Or8+d3b7/757Ptf7n3/4dX5N2fX31+9fP7+s8+/u395
8ebm+e2n9+d/cf/T1y+u3t29vv/87f6j/8evz87O/t+ff/v86uKnr17vPfv7t2evn91//uL87s3N9cX1x1/vf3T3p+efr755uLt7
+vLV5fv/+/7r97//9uz4/8z/6/O7/3X3z88ev/748v3b/21//0+3f/3T869ePb/56eub/9+vL99+dfXww6c/f/r8V7//54df/3jz
//63D3fXL3/39t9f/83d9w8PP//w5s3j69f//OL9V6/O/uL+/7578v7N45vz/3B2//z4H598/6c/3v71774/e3H//ePVw9dfXz9+
fnPx0+/uX96dv//p/S/ev/vq3fH/0x/eXv36q+Pz+fjT//n/fn/+k/s3+z+cvfv3x9fv7/9v9X/f3n+4/e9//PnH5zf/78/f/vnN
3vtf3J/99Jtv7l6c37364dX788cfrv/P12/OfnL259tP39zd/OXV+f979e6ff3P29f33F//w9vPrL65/ffjV+3ev/t+37z9+c/32
/4wO37z9+Prl+69++PL+h6dP3//bN7//9uz//O5P51/df7h+9c37i9dvbj/7+394dv23L1+8vnn3x8dXr2/+5fO3549/c3187/H5
8fn7/45uH//907e/++mbf3/5+sXb+8/H3/9P7//y/p+vvvru/ePLn/3h1d2HV//j+euvnr179f03V69f/O6P7z776cWrb94e/cPf
/fL8q/d//tXrR59P33+3d3t/fv6/L65v/vL99f2rT1988/r3P138zfnV//P+3T+//fz0p69u//r49Q93L//y4avPf3n27uN/vf7/
//j8p/evX97/19efffj48v3r+68///39+R/fvHzz1ePLH/7h4c8fr68f3n324cN3D79/8dNP//3x4+9/+uL+V+9v//m7L/4yfvT5
96+vvr6/+/f9P+4dfnz16f7V8d3f/8fxf3v99f33/+vh7O391+d311/94uz2n+/2v/vhx1/t7b+9ef/57e3/df366vHzq/O/fPzp
1/fXz//4+5vffP3V4/f3v3199/6LHz7/5vrq/eP++e8+X5x/fvP+2btvvvj+7d2r65vv3/zu7Orx5u0/nX96+5uvz/bePn/7H4//
n/cPH1+/e/P846+fP7w6e/z2h2dXbx/+9Pz4//0f549vbn59eXP+03fXX16/eXP28u7h6vz+/u3Z9/e//sOrZ2/vP7x8+OnN3evr
/3X+x2fnP3y9d/z/u/nr7f9//v7+48c/3Pz//nH+ze/P/9/x/53/8P/7/3cPf/75+fn/fvX92X+5//73/8+rNzd337/46v3vv/r2
+avP//v/PPv2/sO/vH7//uvz6+vnV2c//fj7H7/64f3uN1d/evPq96+vHz59ff377998+NubXz9+/v0337/69d273z7+eH3x0x/u
v/7N5x+fX7/96X/e+9u/f/381fH/6r/dvv/p4y/evr56fHz8dPH+z1fPf/r9q39/d/6r2z8/+fT07s+39+9/uP7+0f/7+x8/f/36
4fZ+nP/+6P/y/v7u3e9v7//1/H/cf/3x+P/j16+fff/5zTcfzz+8uf/N9a8fX9/ffPz5w6eHV69e3j2+efX++uH9x69/dfz//fjP
x9+9f/X49d7+T7/6w0/3f/fV717/+f7+7rPz//P5h2dfvf/12euv9v/P57//4f7H8/c3f/3T86/fvn746t2rv3n73avHv/z0459/
c7b//Y8fXt68vX//w83vXn3x46sPv7m//er7F5/f/3T2x4+vv379/uHz769e3P7f97/687dX19cfXnz+9uP3b8/v3l8/vfv4+uXt
f373+tMfnj788PbF41cfrr7609s3d2/2795eP/3++9cf3z7/+P7x/O7t/Y/3X31+9f727+dvz67vv/jq+y++efv1+9e//O7p/7z/
/vX3+/93/8fXv/vP99/ff3f778f/t/c/u/v9X37z8/u7X999/8v7v7//6qev3x///7+9+/T24e5XX7y/+7uv3v/5yft3V19+/f7h
q+u3v/nh/P43n2/++/m7n919d/P+1d79u18+/v39q3fv3t7/5fHz+bvv316f/d3ffvv86u7V63dXH1/f/OHzV58fPv/9u70f3rz4
fP+H64cPF29v/uH7379++fX1q5ePX3/86vH5T8/e3n84//3rNz/ff3D89+dvH+9v//+P51dfv3r28vj+7r/Z//ePP149/Pj+5789
+/7D12fH//8ffvrV8/f/+f77+5+8/e9///bD/7771a8//vD83/dvP12/PX/x+O7V2fX1H7/75c1ffnr+h1df3Xz//RfvXl9cXzy/
u330H9//4eWbu8+v3v/pzfdf3/z343d/c3N39/7+7f939/v/5+9/9f7438+vXj+/fn79s9u/3H9+9/7N6+vv/3L17vj+7//H87v/
df3i5e3/7f/9h+vXr+/+6+39+Or6497X//v9f3z79vPv7v/+5vW3+8f/v398c338//v927/sffr47qvnv/vq8e73bz/+8cPbX1/8
8O764fXXz+9uv334ev/V49n1zeO713/Y//xXnz8+PP94d/3T+7v/+Pzh/RffnD/e3P7/9e/eH+dvz+/fX9z//eN3Pz3eP/z3h+v/
ev+7x+dvnj9+9+6L+7v33z5/+PnV7f///eb6/O6fX+0//P7H9/8e/fj4H+9f/+P97754fP/20/sfv3h198d3r//y06fvP3x+9+7x
+u1P7x8/3Hz93XevHr99/f7d3aO/fvjw4uHVu9dfv7j7+a9fXX364ubz+6+evb9++PzT82fXv3t9+/3b8w9Xv3l//fb479vfvX7+
/N2rNzdPP1y/f/fw54+f3398ff3N9cX13Z8f7r55eP784u2/P/z47IffPn598+P1N7/++vH545vXb16dvfvuxdvzV4/vHv/y45u3
t395e/P4+ubh4s3d+ePVzafXb77+5n+fX59f3//y9u7H8/Pru4fnL2/++vr2r/dv3z9++8N3f3r64vXj7d8fv/rw+dX1m+O7N6/O
fvf2+vrx5s1f3nz38P7d7v8+e7h++P7x/OLf725/f/381fH/6f95df/N11999eLz7/d//nD8f+f9V8f/D/7h3Z9fv3zz8P7h4dn1
X+9+/erNm8eHrx7+/vb+/cXDu4dX5+8e310/v7l9l74+/tv1/vPP18/uv7h9g/dvf/368fX7V+f/3/96+fO/+/3+q1f3b766+uHd
4/vv769/vvvw6fU3Hz+evXv85uHV2e3n2ePL+9e/fvj62+e//OHdq5/ffnj/+fz7u7uvP/332296e/3u3/3x3c9v/9Nvf/r769fv
X/z+h6++uP29r358e/341cP7+4+3X/fD6+u7D39+/ur6/s3rH/4fP779n1/8+c351e13vnj97vP3j1+/+en6+d1P37356eP94+dP
5zfH3/3u5t/vPz57+Prx8c3x9/74/Nvv796+efv11cPzX7z9/Prq/v2L7x5vPn/+7m9v3/B/Pr//5v7bV9d/c/Pq+4uvf/jV7Z/f
/OH9128ffvrzP/z4y1fP/+Hz9/cfX754fP/w5uM/PPz49cPj2d9/uHl7+/n5z54df+3pzd8/+39v3vz6w8/337+4+vTu2e/37v/y
+v72P96+eXP94ur7V797+/j62ft3V+f/8Pb95/evvn18+f7+5fW786/uP969e3j47P3P37178fDh2X948fz753c/Xrz4/P6rVy8f
/vzm5y8efvn+6f3r22+8evPh/PHu59f/fvv49f3f3T2+ef3w6bPHh7ePv7t+dvz/97d318ev3n/z06c3P1x99en+/P0ffnr4cv75
i385P//w/O7h13efv3vz/uPXrz59dXx/+d8e7v761fXH5++vvvju5u2vvvjq/sP78/cf//zD8/t/Pr96f/X6/v7958efn/3u9dW3
V//l/O72q7744cM/vHx19+78L9cv/vzx9f6bb35+f/713bv7438+nD++/d37939+dfu63718d3/79a9+cv9w9+N//PLnD5//4aev
/u7v7958uP7Nwy+//vWru6/fXn88+83/vP+3n/3T//H88fX9/c3VHx/u3nzz0/e/vf/w/P7m9c2f/+35zfH/1Lfv/vTixf2bx+9e
fHr+/NXx/6s/PPv5j3fvP3/74vO3x/+/X/zi7Orp8X+fX/357avP5+evr56f/3Dx/tXVm99fXzx+/fD58euX18fv5LvvXz1/++Lq
4e3727/+/uLq8dnP3/3h7ZvX5/d/+fTixdvfv/v62c3tL/0fb7/+4fz6/d3F12/u7/7+6/c3n89++v3X797fv3h5fX796ubvbx9+
ev784fn7m997+/ru3589fH7//cPn759fXb1++8P95/evXvz3h9s3efX+7vr7f3v//N3t3z69efX+569e/nD8/9+X1/s//dPH2/d6
/79f/eX8/v9cv/n+7sOrV+8//vj0+P/zN799eH57c//z/sPzN7efH/9/+9vb//zT5/eff379l9+/e/Xy+v3d+/PXdz+9vvnD1W+v
7p8dv/D/9/D6m6ev7j7eX/zuzf2357f/+c0X12fPfvrp84ev/uL/uv9h7+7T879+evzw/Zvrx8fXNzcfX//666vr6+c3V18dvvju
6fWffnF39fb4f/f29z+8e3z5+NXdH559ePzN3ePzV+/u/vL07tXt7b8/+v74f9P33z38cPX7357/+fXVu7N3x//7Hz+8+eHz9fuf
vv3+1/d/ffzD+/O7h9/ff3j+8c3D+Q9nr87+4f+5/frnH29/5eL+8+3/8/H5h4fXH999evXu5e/e/s31/fvv//mH4//5t+//8uPT
V2e3d/O9s29fv3l+/+Lhw5/efr7/6fb9vv/m5ub+9g8P775+d/+3F7ev9urFzc0fH98+/3/uf//V6z9cvT1/eHX91dPbV/39y+c3
v/nuu8f/dvvq7z/dffr5+lcfz9/c3vz799ff3tz+9VcfX9z/9vn3j493z9784e3dV2+vP9y9uD21p1d//PT4w8PDw8c3V/ev//jq
4sMfrj59c/v/6c2Lh7e3X//D/e3dPH/z7n99uH3jL168+/qHH95evHtzfXf8v+r7V199cfv15+//9un1V1/c/t3b3//3H99dvH74
9P3jm//19PLd6/Pz+z++f/r61dn398e3v7m4fvv59vP35+uv/vzw5uLzD28/n7++evH0/vH88+1L/v751c333z++uX1/f/X+9s09
+/lXH+8f/3z8x7e/vvvy5sOrf//61atXZ39/fv/599/df3j5/O71439//f3+/z7+b++uX989f/v+6auPN+e338v9t2cf3rz4+OX9
+fXth8v57afK1f1XN3f/9u6bv/j+x+/e//zV/Z+/+PLv9z9e3b5P/8/+m+v/+N+23/P+5avz/33737748d3tT95cH98/nX118/O/
+9+f393e9/f/8eLt7e29/vn59eX19efnH47/v71/c/P17R/O3r/976v3/3x3fnN+/vr6/tXV3ffXD3cvP13/8Pb4/+u3x1fL/ffP/
+G3/6P/5/H+j7efuX/7+uPrV3e3/3219/jV63cPD09v3/3i69evf/3nN68u/v7m64ev/vvtv/347vWbq+v//frb5y8//8/r+6uv
b+/k3169ev+3z+8e31797e3f3z+8u/vy9u9ffr59219cv/j+q4f3/+/w2fGfu39++PDm1YcvXjy//dvvHp/d3r+r91fv/vnh13/5
+vrF48urh68//nj9+PLq7P7m9cN3Pzy9v3r+/PHh9fXth8J3r4+/8s2f/v7m/3/79/0f/unV/f3112cfXr19cX99e/8v3t1/d/vP
f/6H61cPN388++r/vf3D7X/96vn73/7s+f3V6/uf/s/H37371+tvv3r4+s3Du6evbz4+vL2+fv35/tPti/y/x/+//fP+T7dv54d/
vX1rL7/5fPH4+ur958ff3rz4cP3w51988ePXb69ub1/86fW/vv/n169uv/9f39zfPHt+8/Pzm9t3f/fq7M+vb+/6/cPN5394+ez4
//d/enr7i1+f/fD++v3F1e2v3Lz+4eL564cfrl588ebF/dX7X9zc/f7m3dO7Zzd/8/z68fr655t3L97//v76H29u/uP4P/r7y8+v
7z/8r8cPH3+4uvvp4cPbq6evPjy/fnf71b88+/+ur16+enjx4fz8+ubH+1+cv/75/Rdfvn718sXDp9fXL98/vn716vH1q7Pz+9s7
89Or6xfvfnz899fPL76+un738f39L26+v398+v7u8eb2H6+f3r6/++u/vH64+PnbH58f3z+/e3h4fv3L/d//4vrPby9+/P781ePj
z1+8f3770fnu4d3N88+P/9P+H98fX9/94vz+H+9e//rV9cvP39/c377oT9df3N75X/z73fnH+89fP7v/7tX1i4tXZ//v2zffXzx8
c3v2t19fP1598+P1m9t/vPjD7W+c/c93D49v3j+/uPr04ur51bs/fnv79x9efP8f39/c3/1wdn5z/v53z2+evXvx4enrm09vvvjx
8e3j+6uHr9/d/P5Pf/n6+dX9p6evbt786ebq3dWHs+vv794/vrx978e3/x+eX57f/c9X7/a/+OX979/f/v7b+x8//eXm62cP/3H/
/r8eX3/4H3fvvj77+1fvHt+9eXX3+Pzm69s/n73/7d3f3r/9c/yff/zm4vO7h3efH28/5T8f//++fnx699vzVx/fXP/+0+PbD/c3
v/7N5d13ty/3b89fvHz6/PH5+w9nr765evX+9vrh7f2bN/t/vL7/8998f3f95r9/9fzZ93dfXt2dPf3l4/vHV1+/evz48fn1V9f/
77v3r//9+fN//vrZ99cf392c37375eM3n95fvLv5h5fv9n/5/uHdx6e3//7jP5/97d318d8/v7776frq+Q9PHx5+881fnr+5+f3l
f9+c3T8e/3/84u7w/y9vX/L13ePzL85+unp3dv7h5799+/78/h8+//r92fXtS76+/vz8/uL4f9X/fHz909t3X95+5J3/9fnj08eL
f/351e13v39z9/r4/8/767uPHz9cPXt3+/93H//v8f/pH19ef756fnXz99ffPL65v3l6/b+vHt++vPjpqzfP37y5/3z26u7Tzd3F
9b9dPPzw4x+urh5vv/L+T49fbH/n3356+fPjq4fH18f3+eX97f09v/v+4sX1D+cv76/uHv/q6fWbh2dvrt6+eHr+6vr2k+v2g/LV
z29uP49uv/L6/d2Lm1fXX97+1c3b7z8/fnP/1dvz18f/2x/++e769ubd/uLdu3d/fPHD+c372y999fzL+3cXzz5/ef6b3x8f/8/f
/s+PXzx99/j73/7u+urX/+fr79+9evP06v7T01e3/8n+99+9f/zh7d+9fvPh7u7H8/fXP7/74er6xZ/fXn5+fv/287tPr9/cvbv4
w9vbX7x//uP4f/X72185/v//8fbF/vLq7d3P9w9vvr/91O5v37988fD5i7N77/f+/fXtm379x8fnHz/e/On+9p/vv3zz0+3H25+v
/t+7N2/Orx/ufn19//75w+1PPL/9kD/+3+3v3b7l//rq/vHzh+vbM3h+8+bF/cN3ty88/8vN59d/ev70+PHx8dXj89cv393+9/H/
2+9eXfz19e3/582n959vf/r2B2+v/sO3j7/7+v39f9/+/22//99+9/7N81/cvXj42+efP9z++n87fnj78vP+4+svHj+8en32w9XD
64fH+9sfuf3L9fM/fvr9P/zl6uLDzcP1+U9Xjx8eP3/+8ub2I+j9+a+u3l1/eH7+9cXt4727u7+9/w+fP/3+4sXtH86+u7r9w4+3
d+j8/PHh3a8f7z89vXr75uLt2+ef/vnH55//9vbh71+9fvj+9c2LV/d3X3/94s+vPr3++9e//un15x/u3324uvvV//v93X/6+uHq
+vG//OHu6vrx56+uL/748Obq+cPHF/ffP/zl7N2ri99//fjy47PXT6/P/uL8+ePb6+8efr7/w8uvHj69fvX0/sNvnr+9/8vTi4eH
P//H09sXuH53fP/y9h/ffnx6d/P0/sX1y5u3j4/vbv794cvbX7v9xOcf396dX//D7d+/e3/x/Mevnv/85u2b86s3T1/efvj//bPf
v7342fO714+v3l8/vf/7v7u9w2dP//r/A+K7b5k=
"""
SALES_REPORT_MONTHS_SPAN = 21


def _build_sales_report_from_local_files() -> pd.DataFrame | None:
    sr_file = "2627 판매 세일즈리포트.xlsx"
    out_file = "일일출고 현황.xlsx"
    if not os.path.exists(sr_file):
        return None
    sr_local = pd.read_excel(sr_file, sheet_name="2627 판매 이력", engine="openpyxl")
    sr_local["Customer_clean"] = sr_local["Customer"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
    sr_local["담당자_clean"] = sr_local["담당자"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
    sr_local["제품코드_clean"] = sr_local["제품코드"].fillna("").astype(str).str.strip()
    sr_local["제품명_clean"] = sr_local["제품명"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
    sr_local["수량_num"] = pd.to_numeric(sr_local["수량"], errors="coerce").fillna(0.0)
    sr_local = sr_local[
        (sr_local["Customer_clean"] != "") & (sr_local["Customer_clean"].str.lower() != "nan")
        & (sr_local["담당자_clean"] != "") & (sr_local["담당자_clean"].str.lower() != "nan")
        & (sr_local["제품코드_clean"] != "") & (sr_local["제품코드_clean"].str.lower() != "nan")
    ].copy()

    j_kw = ("태산글로벌", "디에이치", "야긴통상", "여민생활건강", "위너스")
    def _is_j(cn: str) -> bool:
        n = str(cn or "").replace(" ", "").lower()
        return any(k in n for k in j_kw)

    sr_local.loc[sr_local["Customer_clean"].apply(_is_j), "담당자_clean"] = "조환필"
    sr_local = sr_local[sr_local["담당자_clean"] != "마케팅"].copy()

    agg_local = (
        sr_local.groupby(["담당자_clean", "Customer_clean", "제품코드_clean"], as_index=False)
        .agg(제품명=("제품명_clean", "first"), 출고건수=("제품코드_clean", "count"), 누적출고수량=("수량_num", "sum"))
        .sort_values(by=["담당자_clean", "Customer_clean", "누적출고수량", "제품코드_clean"], ascending=[True, True, False, True])
        .reset_index(drop=True)
    )
    agg_local["마지막출고일"] = "-"
    agg_local["전체월평균출고"] = 0.0

    if os.path.exists(out_file):
        o1 = pd.read_excel(out_file, sheet_name="2526 일일출고", engine="openpyxl")
        o2 = pd.read_excel(out_file, sheet_name="2627 일일출고", engine="openpyxl")
        o_all = pd.concat([o1, o2], ignore_index=True)
        o_all["Customer_clean"] = o_all["Customer"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
        o_all["담당자_clean"] = o_all["담당자"].fillna("").astype(str).str.replace("\xa0", " ", regex=False).str.strip()
        o_all["제품코드_clean"] = o_all["제품코드"].fillna("").astype(str).str.strip()
        o_all["수량_num"] = pd.to_numeric(o_all["수량"], errors="coerce").fillna(0.0)
        o_all["dt"] = pd.to_datetime(o_all["Date"], errors="coerce")
        o_all.loc[o_all["Customer_clean"].apply(_is_j), "담당자_clean"] = "조환필"
        o_all = o_all[o_all["담당자_clean"] != "마케팅"].copy()
        v_ship = o_all[(o_all["수량_num"] > 0) & (o_all["dt"].notna())].copy()
        if not v_ship.empty:
            m_min, m_max = v_ship["dt"].min(), v_ship["dt"].max()
            m_span = max((m_max.year - m_min.year) * 12 + (m_max.month - m_min.month) + 1, 1)
            c_last = v_ship.groupby(["Customer_clean", "제품코드_clean"], as_index=False).agg(cust_last_dt=("dt", "max"))
            c_last["cust_last_str"] = c_last["cust_last_dt"].dt.strftime("%Y-%m-%d")
            s_stat = v_ship.groupby("제품코드_clean", as_index=False).agg(sku_last_dt=("dt", "max"), sku_qty=("수량_num", "sum"))
            s_stat["sku_last_str"] = s_stat["sku_last_dt"].dt.strftime("%Y-%m-%d")
            s_stat["sku_m_avg"] = (s_stat["sku_qty"] / float(m_span)).round(1)
            agg_local = agg_local.merge(c_last[["Customer_clean", "제품코드_clean", "cust_last_str"]], on=["Customer_clean", "제품코드_clean"], how="left")
            agg_local = agg_local.merge(s_stat[["제품코드_clean", "sku_last_str", "sku_m_avg"]], on="제품코드_clean", how="left")
            agg_local["마지막출고일"] = agg_local["cust_last_str"].fillna(agg_local["sku_last_str"]).fillna("-")
            agg_local["전체월평균출고"] = agg_local["sku_m_avg"].fillna(0.0)

    return agg_local.rename(columns={"담당자_clean": "담당자", "Customer_clean": "Customer", "제품코드_clean": "제품코드"})[
        ["담당자", "Customer", "제품코드", "제품명", "출고건수", "누적출고수량", "마지막출고일", "전체월평균출고"]
    ]


@st.cache_data(show_spinner=False)
def get_embedded_sales_report_df() -> pd.DataFrame:
    cols = ["담당자", "Customer", "제품코드", "제품명", "출고건수", "누적출고수량", "마지막출고일", "전체월평균출고"]
    try:
        cleaned_b64 = re.sub(r"[^A-Za-z0-9+/=]", "", EMBEDDED_SALES_REPORT_B64 or "")
        if cleaned_b64:
            raw_bytes = zlib.decompress(base64.b64decode(cleaned_b64))
            rows = json.loads(raw_bytes.decode("utf-8"))
            if isinstance(rows, list) and len(rows) > 0:
                return pd.DataFrame(rows, columns=cols)
    except Exception:
        pass
    local_df = _build_sales_report_from_local_files()
    if local_df is not None and not local_df.empty:
        return local_df
    return pd.DataFrame(columns=cols)


NEW_SKU_TEMPLATE_FILE = "신규_제품코드_등록양식.xlsx"

EXCLUDED_KEYWORDS = ("겔", "베르가못", "플라스타", "플라스마")
GIFT_KEYWORDS = ("증정용", "증정", "사은품", "기프트", "gift", "샘플", "sample", "견본")

FORCE_LIPCARE_CODES = {"ME90521DME", "ME90521WC4", "ME90521WC5", "LIPCARE0006", "ME00521PLD"}
FORCE_LIPCARE_SET_CODES = {"LIPCARE0006", "ME00521PLD"}
FORCE_SPRAY_COOL_CODES = {"ME00421200", "ME00421301"}
FORCE_ROLLON_HOT_CODES = {"ME80421DTD", "ME80421DR2"}

LOTION_CODE_MIGRATION = {
    "ME90421075": "ME90421001",
    "ME90421100": "ME90421002",
    "ME90421450": "ME90421003",
}


def map_lotion_code(code: str) -> str:
    c = str(code or "").strip()
    if c in LOTION_CODE_MIGRATION:
        return LOTION_CODE_MIGRATION[c]
    if c.startswith("ME") and len(c) >= 6:
        if c.endswith("1075"):
            return c[:-4] + "1001"
        if c.endswith("1100"):
            return c[:-4] + "1002"
        if c.endswith("1450"):
            return c[:-4] + "1003"
    return c


def _shift_years_safe(dt_obj: date, years_delta: int) -> date:
    target_year = dt_obj.year + years_delta
    try:
        return dt_obj.replace(year=target_year)
    except ValueError:
        return dt_obj.replace(year=target_year, month=2, day=28)


def calc_three_year_expiry_from_mfg(mfg_val, shelf_life_years: int = 3) -> date | None:
    mfg_ts = pd.to_datetime(mfg_val, errors="coerce")
    if pd.isna(mfg_ts) or mfg_ts.year < 1950:
        return None
    mfg_d = mfg_ts.date()
    return _shift_years_safe(mfg_d, int(shelf_life_years)) - timedelta(days=1)


def evaluate_shelf_life(
    mfg_val,
    exp_val,
    brand_name: str = "",
    ref_date: date | None = None,
    shelf_life_years: int = 3,
) -> dict:
    b_clean = str(brand_name or "").strip()
    if b_clean in {"부자재", "사은품"}:
        return {
            "잔여일수": None,
            "총수명일수": None,
            "잔여비율(%)": None,
            "유효일자_관리구분": "제외(부자재/사은품)",
            "유효일자_관리대상": False,
        }

    today_d = ref_date or date.today()
    if str(exp_val or "").strip().startswith("1899-12-29"):
        return {
            "잔여일수": "X",
            "총수명일수": None,
            "잔여비율(%)": None,
            "유효일자_관리구분": "일자미기재",
            "유효일자_관리대상": False,
        }
    exp_ts = pd.to_datetime(exp_val, errors="coerce")
    if pd.isna(exp_ts):
        return {
            "잔여일수": None,
            "총수명일수": None,
            "잔여비율(%)": None,
            "유효일자_관리구분": "일자미기재",
            "유효일자_관리대상": False,
        }

    exp_d = exp_ts.date()
    mfg_ts = pd.to_datetime(mfg_val, errors="coerce")
    has_valid_mfg = pd.notna(mfg_ts) and mfg_ts.year >= 1950

    calc_exp_d = calc_three_year_expiry_from_mfg(mfg_val, shelf_life_years=shelf_life_years) if has_valid_mfg else None
    if calc_exp_d is not None:
        exp_d = calc_exp_d
        mfg_d = mfg_ts.date()
    elif pd.notna(exp_ts):
        exp_d = exp_ts.date()
        mfg_d = _shift_years_safe(exp_d, -int(shelf_life_years))
    else:
        return {
            "잔여일수": None,
            "총수명일수": None,
            "잔여비율(%)": None,
            "유효일자_관리구분": "일자미기재",
            "유효일자_관리대상": False,
        }

    total_days = max((exp_d - mfg_d).days, 1)
    rem_days = (exp_d - today_d).days
    rem_ratio_pct = round((rem_days / float(total_days)) * 100.0, 1)

    if rem_days < 0:
        status_label, is_manage = "유효일자 만료", True
    elif rem_ratio_pct < 50.0:
        status_label, is_manage = "유효일자 관리 필요", True
    else:
        status_label, is_manage = "정상(50% 이상)", False

    return {
        "잔여일수": int(rem_days),
        "총수명일수": int(total_days),
        "잔여비율(%)": rem_ratio_pct,
        "유효일자_관리구분": status_label,
        "유효일자_관리대상": is_manage,
    }


PORTFOLIO_OPTIONS = {
    "Lotion": ["75ml", "100ml", "450ml", "미분류(확인필요)"],
    "Spray": ["쿨", "딥앤쿨", "익스트림", "미분류(확인필요)"],
    "HADALABO": ["고쿠쥰", "프리미엄", "탄력", "시로쥰", "키와미즈", "타마고하다", "미분류(확인필요)"],
    "Roll on Lotion": ["핫", "쿨", "핫&쿨 번들", "미분류(확인필요)"],
    "Hand": ["리치네일", "리치네일 리페어코트", "기획세트", "미분류(확인필요)"],
    "Melano": ["엔자임페이스 워시", "안티스팟 화이트닝에센스", "미분류(확인필요)"],
    "Acnes": ["다이소 출고 제품", "스킨케어", "클렌징", "스팟패치", "바디케어", "포 맨", "더마 스킨케어", "미분류(확인필요)"],
    "Lipcare": ["Lipcare 세트", "립아이스 프루티", "딥 모이스트", "매직컬러 / 틴티드컬러 라인", "메디케이티드", "소프트립스", "미분류(확인필요)"],
}

BRAND_CHOICES = [
    "Acnes",
    "Lipcare",
    "HADALABO",
    "Lotion",
    "Spray",
    "Roll on Lotion",
    "Melano",
    "Hand",
    "Hot&Cool",
    "단종 예상 재고",
    "부자재",
    "사은품",
    "미분류",
]


def normalize_brand_name(val: str) -> str:
    s = str(val or "").strip()
    mapping = {
        "ACNES": "Acnes",
        "acnes": "Acnes",
        "MELANO": "Melano",
        "melano": "Melano",
        "hadalabo": "HADALABO",
        "Hadalabo": "HADALABO",
        "lipcare": "Lipcare",
        "LIPCARE": "Lipcare",
        "다이소아크네스": "Acnes",
        "다이소-아크네스": "Acnes",
        "0": "미분류",
        "nan": "미분류",
        "": "미분류",
    }
    return mapping.get(s, s)


@st.cache_data(show_spinner=False)
def load_default_master(
    primary_path: str = DEFAULT_MASTER_FILE, fallback_path: str = FALLBACK_MASTER_FILE
) -> pd.DataFrame:
    target_path = (
        primary_path
        if os.path.exists(primary_path)
        else (fallback_path if os.path.exists(fallback_path) else None)
    )
    if target_path is None:
        return pd.DataFrame(columns=["제품코드", "브랜드", "제품군"])
    df = pd.read_excel(target_path, sheet_name=0, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    for col in ["제품코드", "브랜드", "제품군"]:
        if col not in df.columns:
            df[col] = ""
    df["제품코드"] = df["제품코드"].astype(str).str.strip()
    df["브랜드"] = df["브랜드"].apply(normalize_brand_name)
    df["제품군"] = df["제품군"].astype(str).str.strip()
    df = df[df["제품코드"].notna() & (df["제품코드"] != "") & (df["제품코드"] != "nan")]
    df = df.drop_duplicates(subset=["제품코드"], keep="first").reset_index(drop=True)
    return df[["제품코드", "브랜드", "제품군"]]


def _find_col_index(row1: list, row2: list, target_name: str, fallback_idx: int) -> int:
    for idx, val in enumerate(row1):
        if val is not None and str(val).strip() == target_name:
            return idx
    for idx, val in enumerate(row2):
        if val is not None and str(val).strip() == target_name:
            return idx
    return fallback_idx


@st.cache_data(show_spinner=False)
def parse_warehouse_bytes(file_bytes: bytes, file_name: str) -> tuple[pd.DataFrame, dict]:
    fname = (file_name or "").lower()

    if fname.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes))
        df.columns = [str(c).strip() for c in df.columns]
        qty_col = "정상수량_환산" if "정상수량_환산" in df.columns else ("환산" if "환산" in df.columns else None)
        box_col = next((c for c in df.columns if "입수량" in c and "BOX" in c.upper()), None)
        out = pd.DataFrame(
            {
                "센터": df["센터"].fillna("-").astype(str).str.strip() if "센터" in df.columns else "-",
                "셀": df["셀"].fillna("-").astype(str).str.strip() if "셀" in df.columns else "-",
                "상품": df["상품"].astype(str).str.strip() if "상품" in df.columns else "",
                "상품명": df["상품명"].fillna("").astype(str).str.strip() if "상품명" in df.columns else "",
                "화주LOT": df["화주LOT"].fillna("-").astype(str).str.strip() if "화주LOT" in df.columns else "-",
                "제조일자_raw": df["제조일자"] if "제조일자" in df.columns else None,
                "유효일자_raw": df["유효일자"] if "유효일자" in df.columns else None,
                "입수량(BOX)": pd.to_numeric(df[box_col], errors="coerce").fillna(0) if box_col else 0,
                "정상환산": pd.to_numeric(df[qty_col], errors="coerce").fillna(0.0) if qty_col else 0.0,
                "불량환산": pd.to_numeric(df["불량수량_환산"], errors="coerce").fillna(0.0)
                if "불량수량_환산" in df.columns
                else 0.0,
                "합계수량_raw": pd.to_numeric(df["합계수량"], errors="coerce") if "합계수량" in df.columns else None,
            }
        )
        raw_total_rows = len(out)
        source_label = "CSV 재고파일"
    else:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        sheet_names = wb.sheetnames
        sheet_name = (
            "재고파일" if "재고파일" in sheet_names else ("sheet1" if "sheet1" in sheet_names else sheet_names[0])
        )
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()

        if len(rows) < 2:
            raise ValueError(f"'{sheet_name}' 시트에 데이터가 없습니다.")

        row1 = rows[0]
        row2 = rows[1]

        idx_seq = _find_col_index(row1, row2, "순번", 0)
        idx_center = _find_col_index(row1, row2, "센터", 1)
        idx_cell = _find_col_index(row1, row2, "셀", 2)
        idx_prod = _find_col_index(row1, row2, "상품", 3)
        idx_name = _find_col_index(row1, row2, "상품명", 4)
        idx_lot = _find_col_index(row1, row2, "화주LOT", 6)
        idx_mfg = _find_col_index(row1, row2, "제조일자", 12)
        idx_exp = _find_col_index(row1, row2, "유효일자", 13)
        idx_box_qty = _find_col_index(row1, row2, "입수량(BOX)", 17)
        idx_total = _find_col_index(row1, row2, "합계수량", 31)

        idx_norm_conv = 27
        for idx, r1_val in enumerate(row1):
            if r1_val is not None and "정상수량" in str(r1_val).strip():
                for off in range(4):
                    c_pos = idx + off
                    if c_pos < len(row2) and row2[c_pos] is not None and "환산" in str(row2[c_pos]).strip():
                        idx_norm_conv = c_pos
                        break
                break

        idx_bad_conv = 30
        for idx, r1_val in enumerate(row1):
            if r1_val is not None and "불량수량" in str(r1_val).strip():
                for off in range(4):
                    c_pos = idx + off
                    if c_pos < len(row2) and row2[c_pos] is not None and "환산" in str(row2[c_pos]).strip():
                        idx_bad_conv = c_pos
                        break
                break

        has_sub_header = any(
            v is not None and str(v).strip() in {"BOX", "EA", "환산", "창고", "LOCATION"} for v in row2
        )
        start_idx = 2 if has_sub_header else 1

        records = []
        for r in rows[start_idx:]:
            if not r:
                continue
            seq_v = r[idx_seq] if idx_seq < len(r) else None
            prod_v = r[idx_prod] if idx_prod < len(r) else None
            if seq_v is None and (prod_v is None or str(prod_v).strip() == ""):
                continue
            p_str = str(prod_v or "").strip()
            if not p_str or p_str.lower() == "nan":
                continue

            records.append(
                {
                    "센터": str(r[idx_center] or "-").strip() if idx_center < len(r) else "-",
                    "셀": str(r[idx_cell] or "-").strip() if idx_cell < len(r) else "-",
                    "상품": p_str,
                    "상품명": str(r[idx_name] or "").strip() if idx_name < len(r) else "",
                    "화주LOT": str(r[idx_lot] or "-").strip() if idx_lot < len(r) else "-",
                    "제조일자_raw": r[idx_mfg] if idx_mfg < len(r) else None,
                    "유효일자_raw": r[idx_exp] if idx_exp < len(r) else None,
                    "입수량(BOX)": r[idx_box_qty] if idx_box_qty < len(r) else 0,
                    "정상환산": r[idx_norm_conv] if idx_norm_conv < len(r) else 0,
                    "불량환산": r[idx_bad_conv] if idx_bad_conv < len(r) else 0,
                    "합계수량_raw": r[idx_total] if idx_total < len(r) else None,
                }
            )

        out = pd.DataFrame(records)
        raw_total_rows = len(out)
        source_label = f"물류창고 '{sheet_name}' 시트"

    if out.empty:
        raise ValueError("업로드 파일에서 유효한 재고 데이터를 찾지 못했습니다.")

    out = out[out["상품"].notna() & (out["상품"] != "") & (out["상품"].str.lower() != "nan")].copy()
    out["센터"] = out["센터"].replace({"": "-", "nan": "-", "None": "-"})
    out["셀"] = out["셀"].replace({"": "-", "nan": "-", "None": "-"})
    out["화주LOT"] = out["화주LOT"].replace({"": "-", "nan": "-", "None": "-"})

    out["입수량(BOX)"] = pd.to_numeric(out["입수량(BOX)"], errors="coerce").fillna(0).astype(int)
    out["정상환산"] = pd.to_numeric(out["정상환산"], errors="coerce").fillna(0.0)
    out["불량환산"] = pd.to_numeric(out["불량환산"], errors="coerce").fillna(0.0)
    tot_num = pd.to_numeric(out["합계수량_raw"], errors="coerce")
    out["합계수량"] = tot_num.fillna(out["정상환산"] + out["불량환산"])

    mfg_dt = pd.to_datetime(out["제조일자_raw"], errors="coerce")
    raw_mfg_str = out["제조일자_raw"].astype(str).str.strip().replace({"None": "-", "nan": "-", "NaT": "-", "": "-"})
    out["제조일자"] = mfg_dt.dt.strftime("%Y-%m-%d").fillna(raw_mfg_str)

    exp_dt = pd.to_datetime(out["유효일자_raw"], errors="coerce")
    raw_exp_str = out["유효일자_raw"].astype(str).str.strip().replace({"None": "-", "nan": "-", "NaT": "-", "": "-"})
    out["유효일자"] = exp_dt.dt.strftime("%Y-%m-%d").fillna(raw_exp_str)
    out.loc[out["유효일자"] == "1899-12-29", "유효일자"] = "X"

    excl_pattern = "|".join(re.escape(k) for k in EXCLUDED_KEYWORDS)
    excl_mask = out["상품명"].str.contains(excl_pattern, case=False, na=False)
    excluded_rows = int(excl_mask.sum())
    excluded_qty = float(out.loc[excl_mask, "합계수량"].sum())

    filtered = out[~excl_mask].drop(columns=["합계수량_raw"]).reset_index(drop=True)

    meta = {
        "source_label": source_label,
        "raw_total_rows": raw_total_rows,
        "excluded_rows": excluded_rows,
        "excluded_qty": excluded_qty,
        "final_rows": len(filtered),
        "unique_skus": int(filtered["상품"].nunique()),
    }
    return filtered, meta


@st.cache_data(show_spinner=False)
def classify_skus_cached(
    unique_sku_df: pd.DataFrame,
    master_records: tuple[tuple[str, str], ...],
    brand_overrides_tuple: tuple[tuple[str, str], ...],
    port_overrides_tuple: tuple[tuple[str, str], ...],
) -> pd.DataFrame:
    master_map = dict(master_records)
    brand_ov = dict(brand_overrides_tuple)
    port_ov = dict(port_overrides_tuple)

    brands = []
    auto_ports = []
    final_ports = []
    statuses = []
    reasons = []

    for row in unique_sku_df.itertuples(index=False):
        code = str(row.상품 or "").strip()
        code_upper = code.upper()
        name = str(row.상품명 or "").strip()
        name_clean = re.sub(r"\s+", "", name).lower()
        is_gift_name = any(k in name_clean for k in GIFT_KEYWORDS)

        if code in brand_ov:
            b = normalize_brand_name(brand_ov[code])
        elif code_upper in FORCE_SPRAY_COOL_CODES:
            b = "Spray"
        elif code_upper in FORCE_ROLLON_HOT_CODES:
            b = "Roll on Lotion"
        elif code_upper in FORCE_LIPCARE_CODES:
            b = "Lipcare"
        elif "용기" in name_clean:
            b = "부자재"
        elif is_gift_name:
            b = "사은품"
        else:
            m_brand = normalize_brand_name(master_map.get(code, "미분류"))
            if m_brand in ("미분류", "부자재", "사은품"):
                if "아크네스" in name_clean or "acnes" in name_clean:
                    b = "Acnes"
                elif "립" in name_clean or "lip" in name_clean:
                    b = "Lipcare"
                elif "하다라보" in name_clean or "hadalabo" in name_clean:
                    b = "HADALABO"
                elif "멜라노" in name_clean or "melano" in name_clean:
                    b = "Melano"
                elif "롤온" in name_clean:
                    b = "Roll on Lotion"
                elif "핸드베일" in name_clean or "리치네일" in name_clean:
                    b = "Hand"
                elif "스프레이" in name_clean:
                    b = "Spray"
                elif "로션" in name_clean and "멘소래담" in name_clean:
                    b = "Lotion"
                else:
                    b = m_brand
            else:
                b = m_brand

        if b == "부자재":
            ap, st_val, rsn = "부자재", "✅ 정상매칭", "제품명에 '용기' 포함 → 부자재 자동 분류"
        elif b == "사은품":
            ap, st_val, rsn = "사은품", "✅ 정상매칭", "증정용/사은품 키워드 포함 → 사은품 분류"
        elif b == "Lotion":
            if "75ml" in name_clean or code_upper.endswith(("1075", "1001", "175S")):
                ap, st_val, rsn = "75ml", "✅ 정상매칭", "Lotion 75ml 용량 분류"
            elif "100ml" in name_clean or code_upper.endswith(("1100", "1002", "110S")):
                ap, st_val, rsn = "100ml", "✅ 정상매칭", "Lotion 100ml 용량 분류"
            elif "450ml" in name_clean or code_upper.endswith(("1450", "1003")):
                ap, st_val, rsn = "450ml", "✅ 정상매칭", "Lotion 450ml 용량 분류"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Lotion 용량(75/100/450ml) 확인 필요"
        elif b == "Spray":
            if code_upper in FORCE_SPRAY_COOL_CODES:
                ap, st_val, rsn = "쿨", "✅ 정상매칭", "지정 코드(ME00421200/ME00421301) → Spray 쿨 분류"
            elif "딥앤쿨" in name_clean:
                ap, st_val, rsn = "딥앤쿨", "✅ 정상매칭", "Spray 딥앤쿨 라인"
            elif "익스트림" in name_clean:
                ap, st_val, rsn = "익스트림", "✅ 정상매칭", "Spray 익스트림 라인"
            elif "쿨" in name_clean or code_upper in {"ME0042118N", "ME00421185", "ME00421186", "ME00421175"}:
                ap, st_val, rsn = "쿨", "✅ 정상매칭", "Spray 쿨 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Spray 세부 라인 확인 필요"
        elif b == "HADALABO":
            if "프리미엄" in name_clean or "premium" in name_clean:
                ap, st_val, rsn = "프리미엄", "✅ 정상매칭", "HADALABO 프리미엄 라인"
            elif "탄력" in name_clean:
                ap, st_val, rsn = "탄력", "✅ 정상매칭", "HADALABO 탄력 라인"
            elif "시로쥰" in name_clean or "shirojyun" in name_clean:
                ap, st_val, rsn = "시로쥰", "✅ 정상매칭", "HADALABO 시로쥰 라인"
            elif "키와미즈" in name_clean or "kiwamizu" in name_clean:
                ap, st_val, rsn = "키와미즈", "✅ 정상매칭", "HADALABO 키와미즈 라인"
            elif "타마고하다" in name_clean or "tamagohada" in name_clean:
                ap, st_val, rsn = "타마고하다", "✅ 정상매칭", "HADALABO 타마고하다 라인"
            elif "고쿠쥰" in name_clean or "gokujyun" in name_clean or "하다라보" in name_clean:
                ap, st_val, rsn = "고쿠쥰", "✅ 정상매칭", "HADALABO 고쿠쥰 기본 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "HADALABO 세부 라인 확인 필요"
        elif b == "Roll on Lotion":
            if code_upper in FORCE_ROLLON_HOT_CODES:
                ap, st_val, rsn = "핫", "✅ 정상매칭", "지정 코드(ME80421DTD/ME80421DR2) → Roll on Lotion 핫 분류"
            elif "핫&쿨" in name_clean or "핫앤쿨" in name_clean:
                ap, st_val, rsn = "핫&쿨 번들", "✅ 정상매칭", "Roll on Lotion 핫&쿨 혼합 기획"
            elif "핫" in name_clean or code_upper in {"ME80421DRD", "ME80422DHE"}:
                ap, st_val, rsn = "핫", "✅ 정상매칭", "Roll on Lotion 핫 라인"
            elif "쿨" in name_clean or code_upper in {"ME80421DCH", "ME80422DHD", "ME80421DRC"}:
                ap, st_val, rsn = "쿨", "✅ 정상매칭", "Roll on Lotion 쿨 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Roll on Lotion 핫/쿨 구분 확인 필요"
        elif b == "Hand":
            if "기획세트" in name_clean or "기획" in name_clean or "&" in name_clean:
                ap, st_val, rsn = "기획세트", "✅ 정상매칭", "Hand 리치네일&리페어코트 기획세트"
            elif "리페어코트" in name_clean:
                ap, st_val, rsn = "리치네일 리페어코트", "✅ 정상매칭", "Hand 리치네일 리페어코트 단품"
            elif "리치네일" in name_clean:
                ap, st_val, rsn = "리치네일", "✅ 정상매칭", "Hand 리치네일 단품"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Hand 세부 라인 확인 필요"
        elif b == "Melano":
            if "에센스" in name_clean or "안티스팟" in name_clean or "화이트닝" in name_clean:
                ap, st_val, rsn = "안티스팟 화이트닝에센스", "✅ 정상매칭", "Melano 안티스팟 화이트닝에센스"
            elif "워시" in name_clean or "엔자임" in name_clean or code_upper in {"ME90621MAF", "ME90621MAM", "ME90621MAK"}:
                ap, st_val, rsn = "엔자임페이스 워시", "✅ 정상매칭", "Melano 엔자임페이스 워시"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Melano 세부 라인 확인 필요"
        elif b == "Acnes":
            if "티트리" in name_clean:
                ap, st_val, rsn = "다이소 출고 제품", "✅ 정상매칭", "Acnes 제품명에 '티트리' 포함 → 다이소 출고 제품"
            elif "마스크" in name_clean or "패드" in name_clean:
                ap, st_val, rsn = "스킨케어", "✅ 정상매칭", "Acnes 제품명에 '마스크' 또는 '패드' 포함 → 스킨케어"
            elif "포맨" in name_clean or "formen" in name_clean:
                ap, st_val, rsn = "포 맨", "✅ 정상매칭", "Acnes 포맨 라인 일치"
            elif "더마릴리프" in name_clean or "더마" in name_clean:
                if any(k in name_clean for k in ["클렌저", "워시", "폼"]):
                    ap, st_val, rsn = "클렌징", "✅ 정상매칭", "Acnes 더마 클렌징 라인 일치"
                elif any(k in name_clean for k in ["리커버리", "밸런싱", "크림", "스킨"]):
                    ap, st_val, rsn = "더마 스킨케어", "✅ 정상매칭", "Acnes 더마 스킨케어 라인 일치"
                else:
                    ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "더마 세부 카테고리 모호"
            elif any(k in name_clean for k in ["바디워시", "바디미스트", "바디로션", "바디"]):
                ap, st_val, rsn = "바디케어", "✅ 정상매칭", "Acnes 바디케어 라인"
            elif any(k in name_clean for k in ["스팟패치", "진정패치", "패치"]):
                ap, st_val, rsn = "스팟패치", "✅ 정상매칭", "Acnes 스팟패치 라인 일치"
            elif any(k in name_clean for k in ["세범밸런싱", "모이스처플루이드", "모이스처크림", "선크림", "토너", "스팟크림", "스킨"]):
                ap, st_val, rsn = "스킨케어", "✅ 정상매칭", "Acnes 스킨케어 라인"
            elif any(k in name_clean for k in ["포밍워시", "클렌저", "크리미워시", "클렌징오일", "클렌징", "포하", "4ha"]):
                ap, st_val, rsn = "클렌징", "✅ 정상매칭", "Acnes 클렌징 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Acnes 포트폴리오 키워드 미일치"
        elif b == "Lipcare":
            if code_upper in FORCE_LIPCARE_SET_CODES:
                ap, st_val, rsn = "Lipcare 세트", "✅ 정상매칭", "지정 코드(LIPCARE0006/ME00521PLD) → Lipcare 세트 분류"
            elif "딥모이스트" in name_clean or "deepmoist" in name_clean or code_upper == "ME90521DME":
                ap, st_val, rsn = "딥 모이스트", "✅ 정상매칭", "Lipcare 딥 모이스트 라인 일치"
            elif "메디케이티드" in name_clean or "메디케이트" in name_clean or "medicated" in name_clean:
                ap, st_val, rsn = "메디케이티드", "✅ 정상매칭", "Lipcare 메디케이티드 라인 일치"
            elif "소프트립" in name_clean or "softlips" in name_clean:
                ap, st_val, rsn = "소프트립스", "✅ 정상매칭", "Lipcare 소프트립스 라인 일치"
            elif (
                any(k in name_clean for k in ["매직컬러", "매직칼라", "틴티드컬러", "틴티드칼라", "워터컬러"])
                or code_upper in {"ME90521WC4", "ME90521WC5"}
            ):
                ap, st_val, rsn = "매직컬러 / 틴티드컬러 라인", "✅ 정상매칭", "Lipcare 컬러/틴티드 라인 일치"
            elif "립아이스" in name_clean or "lipice" in name_clean:
                ap, st_val, rsn = "립아이스 프루티", "✅ 정상매칭", "립아이스 프루티 라인"
            else:
                ap, st_val, rsn = "미분류(확인필요)", "⚠️ 확인필요", "Lipcare 세부 라인 확인 필요"
        else:
            ap, st_val, rsn = "-", "해당없음", "기타/미분류 브랜드"

        if code in port_ov:
            fp = port_ov[code]
            st_val = "✏️ 사용자수정완료"
        else:
            fp = ap

        brands.append(b)
        auto_ports.append(ap)
        final_ports.append(fp)
        statuses.append(st_val)
        reasons.append(rsn)

    res = unique_sku_df[["상품", "상품명"]].copy()
    res["브랜드"] = brands
    res["자동_포트폴리오"] = auto_ports
    res["최종_포트폴리오"] = final_ports
    res["검수상태"] = statuses
    res["판별근거"] = reasons
    return res


def to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Sheet1") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    return buf.getvalue()


def build_styled_excel_sheets(sheets: dict[str, pd.DataFrame]) -> bytes:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    buf = io.BytesIO()
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_font = Font(name="맑은 고딕", size=10, bold=True, color="1E293B")
    body_font = Font(name="맑은 고딕", size=10, bold=False, color="0F172A")
    total_font = Font(name="맑은 고딕", size=10, bold=True, color="0F172A")

    header_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    total_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    thin_side = Side(style="thin", color="CBD5E1")
    med_top = Side(style="medium", color="475569")
    double_bottom = Side(style="double", color="475569")

    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(left=thin_side, right=thin_side, top=med_top, bottom=double_bottom)

    for raw_title, df in sheets.items():
        safe_title = re.sub(r"[\\/*?:\[\]]", "_", str(raw_title or "Sheet1"))[:31] or "Sheet1"
        ws = wb.create_sheet(title=safe_title)

        cols_list = list(df.columns)
        ws.append(cols_list)

        for c_idx in range(1, len(cols_list) + 1):
            c_cell = ws.cell(row=1, column=c_idx)
            c_cell.font = header_font
            c_cell.fill = header_fill
            c_cell.border = cell_border
            c_cell.alignment = Alignment(horizontal="center", vertical="center")

        num_rows = len(df)
        for r_offset, row_tup in enumerate(df.itertuples(index=False), start=2):
            vals = list(row_tup)
            ws.append(vals)
            is_total_row = (len(vals) > 0 and str(vals[0]).strip() == "총합계")
            for c_idx in range(1, len(cols_list) + 1):
                cell_obj = ws.cell(row=r_offset, column=c_idx)
                cell_obj.font = total_font if is_total_row else body_font
                if is_total_row:
                    cell_obj.fill = total_fill
                    cell_obj.border = total_border
                else:
                    cell_obj.border = cell_border

                val = cell_obj.value
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    cell_obj.number_format = "#,##0"
                    cell_obj.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 1 and is_total_row:
                    cell_obj.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell_obj.alignment = Alignment(horizontal="left", vertical="center")

        for c_idx in range(1, len(cols_list) + 1):
            col_letter = get_column_letter(c_idx)
            max_len = 0.0
            for r_i in range(1, ws.max_row + 1):
                v = ws.cell(row=r_i, column=c_idx).value
                s_v = "" if v is None else str(v)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    s_v = f"{int(round(v)):,}"
                w_len = sum(2.0 if ord(ch) > 127 else 1.15 for ch in s_v)
                if w_len > max_len:
                    max_len = w_len
            ws.column_dimensions[col_letter].width = max(min(max_len + 4.0, 65.0), 12.0)

        ws.freeze_panes = "A2"

    wb.save(buf)
    return buf.getvalue()


def get_template_bytes() -> bytes:
    if os.path.exists(NEW_SKU_TEMPLATE_FILE):
        with open(NEW_SKU_TEMPLATE_FILE, "rb") as f:
            return f.read()
    cols = [
        "제품코드",
        "브랜드",
        "제품명(제품군)",
        "포트폴리오",
        "입수량(BOX)",
        "수입리드타임(일)",
        "안전재고일수(일)",
        "비고(채널/규격/특이사항)",
    ]
    sample = [["ME00999NEW", "Acnes", "아크네스 화이트 티트리 시카 세럼 30mL (다이소)", "다이소 출고 제품", 24, 90, 30, "수입 리드타임 반영"]]
    return to_excel_bytes(pd.DataFrame(sample, columns=cols), sheet_name="신규제품_등록")


if "master_df" not in st.session_state:
    st.session_state["master_df"] = load_default_master()
if "custom_skus" not in st.session_state:
    st.session_state["custom_skus"] = {}
if "brand_overrides" not in st.session_state:
    st.session_state["brand_overrides"] = {}
if "portfolio_overrides" not in st.session_state:
    st.session_state["portfolio_overrides"] = {}
if "selected_brand" not in st.session_state:
    st.session_state["selected_brand"] = "Lotion"
if "active_tab" not in st.session_state:
    st.session_state["active_tab"] = "📊 브랜드·포트폴리오 현황"
if "sales_stock_selected_sku" not in st.session_state:
    st.session_state["sales_stock_selected_sku"] = ""

top_l, top_r = st.columns([1.35, 1.15])
with top_l:
    st.title("📦 통합재고현황")
    st.caption("브랜드/포트폴리오 세분화 · sales stock 피벗 및 LOT/유효일자/박스입수 조회 · 거래처별 출고이력 재고 대조")

with top_r:
    with st.container(border=True):
        hdr_c1, hdr_c2 = st.columns([1.4, 1.0])
        with hdr_c1:
            st.markdown("**➕ 신규 제품코드 즉시 등록**")
        with hdr_c2:
            st.download_button(
                label="📄 신규등록 양식(.xlsx)",
                data=get_template_bytes(),
                file_name=NEW_SKU_TEMPLATE_FILE,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        with st.form("quick_new_sku_form", clear_on_submit=True):
            f_c1, f_c2, f_c3 = st.columns([1.1, 1.1, 1.3])
            with f_c1:
                new_code = st.text_input("제품코드*", placeholder="예: ME00999NEW")
            with f_c2:
                new_brand = st.selectbox("브랜드*", options=BRAND_CHOICES, index=0)
            with f_c3:
                new_name = st.text_input("제품명(제품군)", placeholder="예: 아크네스 화이트 티트리 세럼")

            f_c4, f_c5, f_c6 = st.columns([1.1, 1.0, 1.1])
            with f_c4:
                p_opts = PORTFOLIO_OPTIONS.get(new_brand, ["기본"])
                new_port = st.selectbox("포트폴리오", options=p_opts)
            with f_c5:
                new_lt = st.number_input("수입LT(일)", min_value=1, max_value=365, value=90, step=5)
            with f_c6:
                st.write("")
                submitted_new = st.form_submit_button("⚡ 즉시 연동", type="primary", use_container_width=True)

            if submitted_new:
                clean_c = str(new_code or "").strip()
                if not clean_c:
                    st.error("제품코드를 입력해주세요.")
                else:
                    clean_nm = str(new_name or "").strip() or f"신규등록품목 ({clean_c})"
                    st.session_state["custom_skus"][clean_c] = {
                        "상품명": clean_nm,
                        "브랜드": new_brand,
                        "포트폴리오": new_port,
                        "수입LT": int(new_lt),
                    }
                    st.session_state["brand_overrides"][clean_c] = new_brand
                    st.session_state["portfolio_overrides"][clean_c] = new_port
                    st.success(f"신규 제품코드 '{clean_c}' ({new_brand})가 즉시 연동되었습니다.")
                    st.rerun()

with st.container(border=True):
    uploaded_inv = st.file_uploader(
        "📂 물류창고 재고파일 업로드",
        type=["xlsx", "csv"],
        key="uploader_inv_main",
    )

if uploaded_inv is None:
    st.info("👆 물류창고 재고파일을 업로드하면 재고 분석이 시작됩니다.")
    st.stop()

try:
    inv_df, meta = parse_warehouse_bytes(uploaded_inv.getvalue(), uploaded_inv.name)
except Exception as e:
    st.error(f"❌ 재고파일 파싱 오류: {e}")
    st.stop()

if st.session_state["custom_skus"]:
    existing_codes = set(inv_df["상품"].unique())
    extra_rows = []
    for c_code, c_info in st.session_state["custom_skus"].items():
        if c_code not in existing_codes:
            extra_rows.append(
                {
                    "센터": "신규등록(대기)",
                    "셀": "-",
                    "상품": c_code,
                    "상품명": c_info.get("상품명", c_code),
                    "화주LOT": "-",
                    "제조일자": "-",
                    "유효일자": "-",
                    "제조일자_raw": None,
                    "유효일자_raw": None,
                    "입수량(BOX)": 0,
                    "정상환산": 0.0,
                    "불량환산": 0.0,
                    "합계수량": 0.0,
                }
            )
    if extra_rows:
        inv_df = pd.concat([inv_df, pd.DataFrame(extra_rows)], ignore_index=True)

st.success(
    f"✅ {meta['source_label']} 로드 완료 | 전체 {meta['raw_total_rows']:,}건 중 제외({', '.join(EXCLUDED_KEYWORDS)}) {meta['excluded_rows']:,}건 "
    f"({int(meta['excluded_qty']):,} EA) 반영 → **분석 대상 {meta['final_rows']:,}건 (고유 SKU {meta['unique_skus']:,}종)**"
)

master_df = st.session_state["master_df"]
master_map = dict(zip(master_df["제품코드"], master_df["브랜드"]))
for k_code, k_val in st.session_state["custom_skus"].items():
    master_map[k_code] = k_val.get("브랜드", "미분류")

unique_sku_df = inv_df[["상품", "상품명"]].drop_duplicates(subset=["상품"]).reset_index(drop=True)
for k_code, k_val in st.session_state["custom_skus"].items():
    mask_c = unique_sku_df["상품"] == k_code
    if mask_c.any() and k_val.get("상품명"):
        unique_sku_df.loc[mask_c, "상품명"] = k_val["상품명"]

sku_classified = classify_skus_cached(
    unique_sku_df,
    tuple(sorted(master_map.items())),
    tuple(sorted(st.session_state["brand_overrides"].items())),
    tuple(sorted(st.session_state["portfolio_overrides"].items())),
)

inv_merged = inv_df.merge(
    sku_classified[["상품", "브랜드", "최종_포트폴리오", "검수상태", "판별근거"]],
    on="상품",
    how="left",
)
inv_merged["브랜드"] = inv_merged["브랜드"].fillna("미분류")
inv_merged["최종_포트폴리오"] = inv_merged["최종_포트폴리오"].fillna("-")
inv_merged["검수상태"] = inv_merged["검수상태"].fillna("해당없음")

today_ref = date.today()
shelf_eval_rows = [
    evaluate_shelf_life(r.제조일자_raw, r.유효일자_raw, brand_name=r.브랜드, ref_date=today_ref, shelf_life_years=3)
    for r in inv_merged.itertuples(index=False)
]
shelf_eval_df = pd.DataFrame(shelf_eval_rows, index=inv_merged.index)
inv_merged = pd.concat([inv_merged, shelf_eval_df], axis=1)

calc_exp_dates = [
    calc_three_year_expiry_from_mfg(r.제조일자_raw, shelf_life_years=3)
    if r.브랜드 not in {"부자재", "사은품"}
    else None
    for r in inv_merged.itertuples(index=False)
]
for idx_i, d_exp in enumerate(calc_exp_dates):
    if d_exp is not None and inv_merged.at[idx_i, "유효일자"] != "X":
        inv_merged.at[idx_i, "유효일자"] = d_exp.strftime("%Y-%m-%d")

qty_metric = st.radio(
    "수량 기준 선택",
    options=["정상환산", "합계수량", "불량환산"],
    format_func=lambda x: {
        "정상환산": "정상재고 (환산 EA)",
        "합계수량": "총재고 (정상+불량 합계)",
        "불량환산": "불량재고 (환산 EA)",
    }[x],
    horizontal=True,
)

exp_manage_qty = int(
    inv_merged[(inv_merged["유효일자_관리대상"]) & (~inv_merged["브랜드"].isin(["부자재", "사은품"]))][qty_metric].sum()
)

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("선택 기준 총 재고 (EA)", f"{int(inv_merged[qty_metric].sum()):,}")
k2.metric("Acnes", f"{int(inv_merged[inv_merged['브랜드'] == 'Acnes'][qty_metric].sum()):,}")
k3.metric("Lipcare", f"{int(inv_merged[inv_merged['브랜드'] == 'Lipcare'][qty_metric].sum()):,}")
k4.metric("HADALABO", f"{int(inv_merged[inv_merged['브랜드'] == 'HADALABO'][qty_metric].sum()):,}")
k5.metric("⏳ 유효일자 관리(부자재·사은품 제외)", f"{exp_manage_qty:,}")

sku_qty = inv_merged.groupby("상품", as_index=False)[["정상환산", "불량환산", "합계수량"]].sum()
sku_view = sku_classified.merge(sku_qty, on="상품", how="left").fillna(0)

TAB_1 = "📊 브랜드·포트폴리오 현황 & 매핑 수정"
TAB_2 = "📑 sales stock"
TAB_3 = "🏢 거래처별 출고이력 재고 조회 (영업)"

if st.session_state["active_tab"] not in {TAB_1, TAB_2, TAB_3}:
    st.session_state["active_tab"] = TAB_1

v_col1, v_col2, v_col3 = st.columns([1, 1, 1])
with v_col1:
    if st.button(
        TAB_1,
        type="primary" if st.session_state["active_tab"] == TAB_1 else "secondary",
        use_container_width=True,
    ):
        st.session_state["active_tab"] = TAB_1
        st.rerun()
with v_col2:
    if st.button(
        TAB_2,
        type="primary" if st.session_state["active_tab"] == TAB_2 else "secondary",
        use_container_width=True,
    ):
        st.session_state["active_tab"] = TAB_2
        st.rerun()
with v_col3:
    if st.button(
        TAB_3,
        type="primary" if st.session_state["active_tab"] == TAB_3 else "secondary",
        use_container_width=True,
    ):
        st.session_state["active_tab"] = TAB_3
        st.rerun()

# ==============================================================================
# TAB 1: 브랜드 · 포트폴리오 현황 & 매핑 수정
# ==============================================================================
if st.session_state["active_tab"] == TAB_1:
    unassigned_sku_cnt = int((sku_view["브랜드"] == "미분류").sum())

    with st.expander(
        f"🛠️ SKU별 브랜드 매핑 수정 (고유 품목 {len(sku_view)}종 | 미분류 {unassigned_sku_cnt}종)",
        expanded=(unassigned_sku_cnt > 0),
    ):
        m_c1, m_c2 = st.columns([2, 1])
        with m_c1:
            q_search = st.text_input("🔍 제품코드 또는 제품명 검색", placeholder="예: ME00621DCP, 아크네스, 립, 하다라보...")
        with m_c2:
            q_only_un = st.checkbox("미분류 품목만 보기", value=False)

        edit_df = sku_view[["상품", "상품명", "브랜드"]].copy()
        if q_search:
            mask = edit_df["상품"].str.contains(q_search, case=False, na=False) | edit_df["상품명"].str.contains(
                q_search, case=False, na=False
            )
            edit_df = edit_df[mask]
        if q_only_un:
            edit_df = edit_df[edit_df["브랜드"] == "미분류"]

        edited_b = st.data_editor(
            edit_df,
            column_config={
                "상품": st.column_config.TextColumn("제품코드", disabled=True),
                "상품명": st.column_config.TextColumn("제품명", disabled=True),
                "브랜드": st.column_config.SelectboxColumn("브랜드 (클릭 수정)", options=BRAND_CHOICES, required=True),
            },
            use_container_width=True,
            hide_index=True,
            height=240,
            key="sku_brand_editor_v20",
        )

        changed_pairs = {}
        orig_b_map = dict(zip(edit_df["상품"], edit_df["브랜드"]))
        for r in edited_b.itertuples(index=False):
            if r.브랜드 != orig_b_map.get(r.상품):
                changed_pairs[r.상품] = r.브랜드
        if changed_pairs:
            st.session_state["brand_overrides"].update(changed_pairs)
            st.rerun()

        updated_master_export = sku_view[["상품", "브랜드", "상품명"]].rename(
            columns={"상품": "제품코드", "상품명": "제품군"}
        )
        st.download_button(
            label="💾 반영된 '브랜드_제품코드_마스터.xlsx' 다운로드",
            data=to_excel_bytes(updated_master_export, sheet_name="Sheet1"),
            file_name=DEFAULT_MASTER_FILE,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.markdown('<div class="section-title">📊 브랜드별 전체 재고 현황</div>', unsafe_allow_html=True)
    brand_sum = (
        inv_merged.groupby("브랜드", as_index=False)[qty_metric]
        .sum()
        .sort_values(by=qty_metric, ascending=False)
    )
    st.bar_chart(
        data=brand_sum.rename(columns={qty_metric: "재고수량(EA)"}),
        x="브랜드",
        y="재고수량(EA)",
        color="브랜드",
        height=360,
        use_container_width=True,
    )

    st.markdown('<div class="section-title">🔎 브랜드 선택 및 포트폴리오 조회</div>', unsafe_allow_html=True)
    brands_list = brand_sum["브랜드"].tolist()
    if st.session_state["selected_brand"] not in brands_list and brands_list:
        st.session_state["selected_brand"] = brands_list[0]

    b_cols = st.columns(min(len(brands_list), 6))
    for i, b_name in enumerate(brands_list):
        target_col = b_cols[i % len(b_cols)]
        b_val = int(brand_sum.loc[brand_sum["브랜드"] == b_name, qty_metric].values[0])
        is_sel = st.session_state["selected_brand"] == b_name
        if target_col.button(
            f"{'✅ ' if is_sel else ''}{b_name} ({b_val:,})",
            key=f"sel_b_{b_name}",
            type="primary" if is_sel else "secondary",
            use_container_width=True,
        ):
            st.session_state["selected_brand"] = b_name
            st.rerun()

    sel_brand = st.session_state["selected_brand"]
    brand_rows = inv_merged[inv_merged["브랜드"] == sel_brand]
    st.markdown(f"### 📌 [{sel_brand}] 포트폴리오 분석")

    if sel_brand in PORTFOLIO_OPTIONS:
        c_left, c_right = st.columns([1.15, 1.85])
        with c_left:
            p_sum = (
                brand_rows.groupby("최종_포트폴리오", as_index=False)[qty_metric]
                .sum()
                .sort_values(by=qty_metric, ascending=False)
            )
            p_chart_df = p_sum.rename(columns={"최종_포트폴리오": "포트폴리오", qty_metric: "재고수량(EA)"})

            if sel_brand == "Melano":
                maf_qty = int(brand_rows[brand_rows["상품"] == "ME90621MAF"][qty_metric].sum())
                mam_qty = int(brand_rows[brand_rows["상품"] == "ME90621MAM"][qty_metric].sum())
                mak_qty = int(brand_rows[brand_rows["상품"] == "ME90621MAK"][qty_metric].sum())

                p_chart_df["maf (디에이치, 메이크)"] = p_chart_df["포트폴리오"].apply(
                    lambda x: f"{maf_qty:,} EA" if x == "엔자임페이스 워시" else "-"
                )
                p_chart_df["mam (마트)"] = p_chart_df["포트폴리오"].apply(
                    lambda x: f"{mam_qty:,} EA" if x == "엔자임페이스 워시" else "-"
                )
                p_chart_df["mak (수입상태)"] = p_chart_df["포트폴리오"].apply(
                    lambda x: f"{mak_qty:,} EA" if x == "엔자임페이스 워시" else "-"
                )

                melano_chart = (
                    alt.Chart(p_chart_df)
                    .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
                    .encode(
                        x=alt.X("포트폴리오:N", sort="-y", title="포트폴리오"),
                        y=alt.Y("재고수량(EA):Q", title="재고수량(EA)"),
                        color=alt.Color("포트폴리오:N", legend=None),
                        tooltip=[
                            alt.Tooltip("포트폴리오:N", title="포트폴리오"),
                            alt.Tooltip("재고수량(EA):Q", title="합계 재고(EA)", format=","),
                            alt.Tooltip("maf (디에이치, 메이크):N", title="maf (디에이치, 메이크)"),
                            alt.Tooltip("mam (마트):N", title="mam (마트)"),
                            alt.Tooltip("mak (수입상태):N", title="mak (수입상태)"),
                        ],
                    )
                    .properties(height=320)
                )
                st.altair_chart(melano_chart, use_container_width=True)
            else:
                st.bar_chart(
                    data=p_chart_df,
                    x="포트폴리오",
                    y="재고수량(EA)",
                    color="포트폴리오",
                    height=320,
                    use_container_width=True,
                )

        with c_right:
            b_sku_df = sku_view[sku_view["브랜드"] == sel_brand][
                ["상품", "상품명", "최종_포트폴리오", "검수상태", qty_metric]
            ].sort_values(by=["검수상태", qty_metric], ascending=[True, False])

            need_cnt = int((b_sku_df["검수상태"] == "⚠️ 확인필요").sum())
            if need_cnt > 0:
                st.warning(f"⚠️ **{sel_brand}** 내 확인이 필요한 품목 **{need_cnt}종**이 있습니다. 아래 표에서 포트폴리오를 수정하세요.")
            else:
                st.success(f"✅ **{sel_brand}** 포트폴리오 분류가 완료되었습니다.")

            only_rev = st.checkbox("⚠️ 확인필요 품목만 보기", value=(need_cnt > 0), key=f"only_rev_{sel_brand}")
            show_p = (
                b_sku_df[b_sku_df["검수상태"] == "⚠️ 확인필요"].drop(columns=["검수상태"]).copy()
                if only_rev
                else b_sku_df.drop(columns=["검수상태"]).copy()
            )

            edited_p = st.data_editor(
                show_p,
                column_config={
                    "상품": st.column_config.TextColumn("제품코드", disabled=True),
                    "상품명": st.column_config.TextColumn("제품명", disabled=True),
                    "최종_포트폴리오": st.column_config.SelectboxColumn(
                        "포트폴리오 (클릭 수정)", options=PORTFOLIO_OPTIONS[sel_brand], required=True
                    ),
                    qty_metric: st.column_config.NumberColumn("재고수량", format="%d", disabled=True),
                },
                use_container_width=True,
                hide_index=True,
                height=260,
                key=f"p_edit_{sel_brand}",
            )

            orig_p_map = dict(zip(show_p["상품"], show_p["최종_포트폴리오"]))
            p_changes = {}
            for r in edited_p.itertuples(index=False):
                if r.최종_포트폴리오 != orig_p_map.get(r.상품):
                    p_changes[r.상품] = r.최종_포트폴리오
            if p_changes:
                st.session_state["portfolio_overrides"].update(p_changes)
                st.rerun()

# ==============================================================================
# TAB 2: sales stock (피벗 + 클릭 시 즉시 배치·유효일자·박스입수 상세 연동)
# ==============================================================================
elif st.session_state["active_tab"] == TAB_2:
    st.markdown('<div class="section-title">📑 sales stock</div>', unsafe_allow_html=True)

    sales_stock_base = inv_merged[
        ~inv_merged["셀"].astype(str).str.strip().str.lower().str.startswith("rr", na=False)
    ].copy()

    piv_grp = (
        sales_stock_base.groupby(["상품", "상품명", "브랜드", "최종_포트폴리오"], as_index=False)
        .agg(
            합계_환산=("정상환산", "sum"),
            합계_불량=("불량환산", "sum"),
            합계_총재고=("합계수량", "sum"),
        )
    )
    piv_grp["합계_환산"] = piv_grp["합계_환산"].round(0).astype(int)
    piv_grp["합계_불량"] = piv_grp["합계_불량"].round(0).astype(int)
    piv_grp["합계_총재고"] = piv_grp["합계_총재고"].round(0).astype(int)

    pv_c1, pv_c2, pv_c3 = st.columns([1.4, 1.2, 1.4])
    with pv_c1:
        all_piv_brands = sorted(piv_grp["브랜드"].unique().tolist())
        piv_brand_sel = st.multiselect(
            "브랜드 필터(전체 시 미선택)",
            options=all_piv_brands,
            default=[],
            key="piv_sheet2_brand_filter",
        )
    with pv_c2:
        piv_hide_zero = st.checkbox("합계 : 환산 0 제외", value=True, key="piv_sheet2_hide_zero")
    with pv_c3:
        piv_search = st.text_input(
            "상품코드 / 상품명 검색",
            placeholder="예: ME00421150, 스프레이...",
            key="piv_sheet2_search",
        )

    view_piv = piv_grp.copy()
    if piv_brand_sel:
        view_piv = view_piv[view_piv["브랜드"].isin(piv_brand_sel)]
    if piv_hide_zero:
        view_piv = view_piv[view_piv["합계_환산"] > 0]
    if str(piv_search or "").strip():
        q_s = str(piv_search).strip().lower()
        view_piv = view_piv[
            view_piv["상품"].str.lower().str.contains(q_s, na=False)
            | view_piv["상품명"].str.lower().str.contains(q_s, na=False)
        ]

    view_piv = view_piv.sort_values(by=["상품", "상품명"]).reset_index(drop=True)

    sheet2_like_df = view_piv[["상품", "상품명", "합계_환산", "합계_불량"]].rename(
        columns={"합계_환산": "합계 : 환산", "합계_불량": "합계 : 불량"}
    )

    tot_환산 = int(sheet2_like_df["합계 : 환산"].sum()) if not sheet2_like_df.empty else 0
    tot_불량 = int(sheet2_like_df["합계 : 불량"].sum()) if not sheet2_like_df.empty else 0

    total_row_df = pd.DataFrame(
        [{"상품": "총합계", "상품명": "", "합계 : 환산": tot_환산, "합계 : 불량": tot_불량}]
    )
    display_sheet2_df = pd.concat([sheet2_like_df, total_row_df], ignore_index=True)

    pm1, pm2, pm3 = st.columns(3)
    pm1.metric("피벗 품목 수", f"{len(sheet2_like_df):,}종")
    pm2.metric("합계 : 환산(정상)", f"{tot_환산:,}")
    pm3.metric("합계 : 불량", f"{tot_불량:,}")

    st.caption("👇 아래 피벗 표에서 **상품코드(ME코드) 행을 클릭**하면 바로 아래에 해당 제품의 **배치(화주LOT) · 유효일자 · 박스 입수**가 즉시 표시됩니다.")
    piv_event = st.dataframe(
        display_sheet2_df,
        use_container_width=True,
        hide_index=True,
        height=360,
        on_select="rerun",
        selection_mode="single-row",
        key="sales_stock_pivot_table",
    )

    candidate_skus = sheet2_like_df["상품"].tolist()
    if piv_event and getattr(piv_event, "selection", None) and piv_event.selection.rows:
        sel_row_idx = piv_event.selection.rows[0]
        if 0 <= sel_row_idx < len(sheet2_like_df):
            clicked_sku = str(sheet2_like_df.iloc[sel_row_idx]["상품"]).strip()
            st.session_state["sales_stock_selected_sku"] = clicked_sku
            st.session_state["sales_stock_me_detail_picker"] = clicked_sku

    if candidate_skus:
        if st.session_state.get("sales_stock_selected_sku") not in candidate_skus:
            st.session_state["sales_stock_selected_sku"] = candidate_skus[0]
        if st.session_state.get("sales_stock_me_detail_picker") not in candidate_skus:
            st.session_state["sales_stock_me_detail_picker"] = st.session_state["sales_stock_selected_sku"]

        sku_disp_map = {
            r.상품: f"{r.상품} | {r.상품명}" for r in sheet2_like_df.itertuples(index=False)
        }
        picked_me = st.selectbox(
            "🔎 선택된 ME코드의 배치(화주LOT) · 유효일자 · 박스 입수 상세 확인",
            options=candidate_skus,
            format_func=lambda c: sku_disp_map.get(c, c),
            key="sales_stock_me_detail_picker",
        )
        st.session_state["sales_stock_selected_sku"] = picked_me

        me_lot_df = sales_stock_base[sales_stock_base["상품"] == picked_me][
            ["상품", "상품명", "센터", "셀", "화주LOT", "유효일자", "입수량(BOX)", "정상환산", "불량환산", "합계수량"]
        ].rename(columns={"화주LOT": "배치(화주LOT)", "입수량(BOX)": "박스 입수"})

        me_lot_df = me_lot_df.sort_values(by=["유효일자", "배치(화주LOT)", "센터", "셀"]).reset_index(drop=True)
        st.dataframe(me_lot_df, use_container_width=True, hide_index=True, height=220)

    st.download_button(
        label="📥 sales stock 피벗 엑셀 다운로드",
        data=build_styled_excel_sheets({"sales stock": display_sheet2_df}),
        file_name="sales_stock.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ==============================================================================
# TAB 3: 거래처별 출고이력 재고 조회 (영업)
# ==============================================================================
else:
    st.markdown('<div class="section-title">🏢 거래처별 출고이력 재고 조회 (영업)</div>', unsafe_allow_html=True)
    st.caption("코드에 내장된 판매 세일즈리포트 및 출고 이력(F열 담당자 · A열 Customer)과 업로드된 물류창고 재고파일을 대조합니다.")

    sr_df = get_embedded_sales_report_df()
    sr_df = sr_df[sr_df["담당자"] != "마케팅"].copy()

    sku_brand_lookup = dict(zip(inv_merged["상품"].astype(str).str.strip(), inv_merged["브랜드"].astype(str).str.strip()))
    for k_c, k_b in zip(master_df["제품코드"].astype(str).str.strip(), master_df["브랜드"].astype(str).str.strip()):
        if k_c not in sku_brand_lookup or sku_brand_lookup[k_c] == "미분류":
            sku_brand_lookup[k_c] = k_b

    def _resolve_sku_brand(code: str) -> str:
        c = str(code or "").strip()
        m_c = map_lotion_code(c)
        return sku_brand_lookup.get(c) or sku_brand_lookup.get(m_c) or "미분류"

    sr_df["_브랜드"] = sr_df["제품코드"].apply(_resolve_sku_brand)

    managers = sorted(sr_df["담당자"].unique().tolist())
    picked_manager = st.selectbox(
        "1️⃣ 담당자 선택 (F열 기준 · 마케팅 제외)",
        options=managers,
        index=0,
        key="tab3_manager_select",
    )

    mgr_df = sr_df[sr_df["담당자"] == picked_manager].copy()

    mgr_search = st.text_input(
        "🔍 담당자 출고이력 내 제품코드 / 제품명 검색",
        placeholder="예: ME00621, 스프레이, 립...",
        key="tab3_manager_search",
    )
    if str(mgr_search or "").strip():
        q_m = str(mgr_search).strip().lower()
        mgr_df = mgr_df[
            mgr_df["제품코드"].str.lower().str.contains(q_m, na=False)
            | mgr_df["제품명"].str.lower().str.contains(q_m, na=False)
        ].copy()

    customers_for_mgr = sorted(mgr_df["Customer"].unique().tolist())
    customer_options = ["전체 (담당자 출고 전체 코드)"] + customers_for_mgr
    picked_customer = st.selectbox(
        f"2️⃣ Customer 선택 (A열 기준 · '{picked_manager}' 담당 거래처 {len(customers_for_mgr)}곳 · 미선택 시 담당자 전체 코드 표시)",
        options=customer_options,
        index=0,
        key="tab3_customer_select",
    )

    is_all_customers = picked_customer == "전체 (담당자 출고 전체 코드)"
    target_scope_label = f"{picked_manager} (전체 거래처)" if is_all_customers else f"{picked_customer}"

    if is_all_customers:
        scope_hist_df = mgr_df.copy()
    else:
        scope_hist_df = mgr_df[mgr_df["Customer"] == picked_customer].copy()

    f_col1, f_col2 = st.columns([1.2, 1.8])
    with f_col1:
        avail_brands_tab3 = sorted(
            set(scope_hist_df["_브랜드"].dropna().astype(str).str.strip().tolist())
            | set(inv_merged["브랜드"].dropna().astype(str).str.strip().tolist())
        )
        picked_brand_tab3 = st.selectbox(
            "3️⃣ 브랜드 선택 (전체 시 '전체')",
            options=["전체"] + avail_brands_tab3,
            index=0,
            key="tab3_brand_select",
        )
    with f_col2:
        cust_search = st.text_input(
            "🔍 선택된 거래처/범위 내 제품코드 / 제품명 검색",
            placeholder="예: ME00421, 아크네스, 클렌저...",
            key="tab3_customer_search",
        )

    if picked_brand_tab3 != "전체":
        scope_hist_df = scope_hist_df[scope_hist_df["_브랜드"] == picked_brand_tab3].copy()

    if str(cust_search or "").strip():
        q_c = str(cust_search).strip().lower()
        scope_hist_df = scope_hist_df[
            scope_hist_df["제품코드"].str.lower().str.contains(q_c, na=False)
            | scope_hist_df["제품명"].str.lower().str.contains(q_c, na=False)
        ].copy()

    cust_sku_summary = (
        scope_hist_df.groupby("제품코드", as_index=False)
        .agg(
            세일즈리포트_제품명=("제품명", "first"),
            거래처수=("Customer", "nunique"),
            출고건수=("출고건수", "sum"),
            누적출고수량=("누적출고수량", "sum"),
            마지막출고일자=("마지막출고일", lambda s: max([str(x) for x in s if str(x) not in {"", "-", "nan"}] or ["-"])),
            월평균출고수량=("전체월평균출고", "max"),
        )
        .sort_values(by=["누적출고수량", "제품코드"], ascending=[False, True])
        .reset_index(drop=True)
    )

    inv_positive = inv_merged[pd.to_numeric(inv_merged["정상환산"], errors="coerce").fillna(0) > 0].copy()
    if picked_brand_tab3 != "전체":
        inv_positive = inv_positive[inv_positive["브랜드"] == picked_brand_tab3].copy()
    if str(cust_search or "").strip():
        q_c = str(cust_search).strip().lower()
        inv_positive = inv_positive[
            inv_positive["상품"].str.lower().str.contains(q_c, na=False)
            | inv_positive["상품명"].str.lower().str.contains(q_c, na=False)
        ].copy()

    inv_positive["_mapped_code"] = inv_positive["상품"].astype(str).str.strip().apply(map_lotion_code)

    hist_raw_codes = set(cust_sku_summary["제품코드"].astype(str).str.strip())
    hist_mapped_codes = {map_lotion_code(c) for c in hist_raw_codes}
    all_target_codes = hist_raw_codes | hist_mapped_codes

    in_stock_rows = inv_positive[
        inv_positive["상품"].astype(str).str.strip().isin(all_target_codes)
        | inv_positive["_mapped_code"].isin(all_target_codes)
    ].copy()

    available_codes = set(in_stock_rows["상품"].astype(str).str.strip()) | set(in_stock_rows["_mapped_code"])

    out_of_stock_skus = cust_sku_summary[
        ~cust_sku_summary["제품코드"].astype(str).str.strip().isin(available_codes)
        & ~cust_sku_summary["제품코드"].astype(str).str.strip().apply(map_lotion_code).isin(available_codes)
    ].copy()

    inv_box_info = (
        inv_merged.groupby("상품", as_index=False)
        .agg(박스_입수=("입수량(BOX)", "max"))
    )
    out_of_stock_df = out_of_stock_skus.merge(
        inv_box_info, left_on="제품코드", right_on="상품", how="left"
    ).drop(columns=["상품"], errors="ignore")
    out_of_stock_df["박스_입수"] = out_of_stock_df["박스_입수"].fillna(0).astype(int)
    out_of_stock_df["현재고(정상환산)"] = 0

    out_of_stock_export = out_of_stock_df[
        [
            "제품코드",
            "세일즈리포트_제품명",
            "박스_입수",
            "현재고(정상환산)",
            "마지막출고일자",
            "월평균출고수량",
            "출고건수",
            "누적출고수량",
        ]
    ].rename(
        columns={
            "세일즈리포트_제품명": "제품명",
            "박스_입수": "박스 입수",
            "마지막출고일자": "마지막 출고일자",
            "월평균출고수량": "한달 평균 출고수량",
        }
    )

    in_stock_export = (
        in_stock_rows[
            [
                "상품",
                "상품명",
                "브랜드",
                "최종_포트폴리오",
                "센터",
                "셀",
                "화주LOT",
                "유효일자",
                "입수량(BOX)",
                "정상환산",
                "불량환산",
                "합계수량",
            ]
        ]
        .rename(
            columns={
                "상품": "제품코드",
                "상품명": "제품명",
                "화주LOT": "배치(화주LOT)",
                "입수량(BOX)": "박스 입수",
            }
        )
        .sort_values(by=["제품코드", "유효일자", "배치(화주LOT)"])
        .reset_index(drop=True)
    )

    sku_cur_stock = (
        inv_positive.groupby("상품", as_index=False)
        .agg(
            박스_입수=("입수량(BOX)", "max"),
            현재고_정상환산=("정상환산", "sum"),
        )
    )
    sku_cur_stock["_mapped_code"] = sku_cur_stock["상품"].astype(str).str.strip().apply(map_lotion_code)

    low_stock_candidates = cust_sku_summary.copy()
    low_stock_candidates["_mapped_code"] = low_stock_candidates["제품코드"].astype(str).str.strip().apply(map_lotion_code)

    stock_by_mapped = (
        sku_cur_stock.groupby("_mapped_code", as_index=False)
        .agg(
            박스_입수=("박스_입수", "max"),
            현재고_정상환산=("현재고_정상환산", "sum"),
        )
    )

    low_merged = low_stock_candidates.merge(stock_by_mapped, on="_mapped_code", how="left")
    low_merged["현재고_정상환산"] = low_merged["현재고_정상환산"].fillna(0.0)
    low_merged["박스_입수"] = low_merged["박스_입수"].fillna(0).astype(int)

    below_monthly_df = low_merged[
        (low_merged["월평균출고수량"] > 0)
        & (low_merged["현재고_정상환산"] < low_merged["월평균출고수량"])
    ].copy()
    below_monthly_df["부족수량(월평균대비)"] = (
        below_monthly_df["월평균출고수량"] - below_monthly_df["현재고_정상환산"]
    ).round(1)
    below_monthly_df = below_monthly_df.sort_values(
        by=["부족수량(월평균대비)", "제품코드"], ascending=[False, True]
    ).reset_index(drop=True)

    below_monthly_view = below_monthly_df[
        [
            "제품코드",
            "세일즈리포트_제품명",
            "박스_입수",
            "현재고_정상환산",
            "월평균출고수량",
            "부족수량(월평균대비)",
            "마지막출고일자",
        ]
    ].rename(
        columns={
            "세일즈리포트_제품명": "제품명",
            "박스_입수": "박스 입수",
            "현재고_정상환산": "현재고(정상환산)",
            "월평균출고수량": "한달 평균 출고수량",
            "마지막출고일자": "마지막 출고일자",
        }
    )

    sm1, sm2, sm3, sm4, sm5 = st.columns(5)
    sm1.metric("조회 범위 출고이력 SKU", f"{len(cust_sku_summary):,}종")
    sm2.metric("현재고 보유 SKU", f"{in_stock_export['제품코드'].nunique():,}종")
    sm3.metric("현재고 총 정상수량", f"{int(in_stock_export['정상환산'].sum()):,} EA")
    sm4.metric("없는 재고(결품) SKU", f"{len(out_of_stock_export):,}종")
    sm5.metric("한달 평균 미달 SKU", f"{len(below_monthly_view):,}종")

    st.markdown(f"#### ✅ [{target_scope_label}] 출고 이력 제품 중 **현재고 보유 내역** (배치 · 유효일자 · 박스 입수)")
    st.dataframe(in_stock_export, use_container_width=True, hide_index=True, height=300)

    safe_scope_name = re.sub(r"[\\/*?:\[\]\s]+", "_", target_scope_label).strip("_") or "거래처"
    st.download_button(
        label=f"📥 [{target_scope_label}] 현재고 보유 내역 엑셀 다운로드 (배치·유효일자·박스입수)",
        data=build_styled_excel_sheets({"현재고_보유내역": in_stock_export}),
        file_name=f"{safe_scope_name}_현재고_보유내역.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    st.markdown(f"#### 🚨 [{target_scope_label}] 출고 이력 제품 중 **없는 재고 (현재고 0 / 미보유 · 마지막 출고일자)**")
    st.dataframe(out_of_stock_export, use_container_width=True, hide_index=True, height=240)

    st.markdown(f"#### ⚠️ [{target_scope_label}] **한 달치 평균 출고수량({SALES_REPORT_MONTHS_SPAN}개월 평균)보다 현재고가 적은 제품코드**")
    st.dataframe(below_monthly_view, use_container_width=True, hide_index=True, height=240)
