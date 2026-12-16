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
x7vHb+
