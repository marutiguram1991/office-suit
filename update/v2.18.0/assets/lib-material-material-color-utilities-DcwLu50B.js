/**
 * @license
 * Copyright 2021 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */function S(t){return t<0?-1:t===0?0:1}function v(t,e,r){return(1-r)*t+r*e}function wt(t,e,r){return r<t?t:r>e?e:r}function ot(t,e,r){return r<t?t:r>e?e:r}function tt(t){return t=t%360,t<0&&(t=t+360),t}function lt(t,e){const r=t[0]*e[0][0]+t[1]*e[0][1]+t[2]*e[0][2],n=t[0]*e[1][0]+t[1]*e[1][1]+t[2]*e[1][2],o=t[0]*e[2][0]+t[1]*e[2][1]+t[2]*e[2][2];return[r,n,o]}/**
 * @license
 * Copyright 2021 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */const It=[[.41233895,.35762064,.18051042],[.2126,.7152,.0722],[.01932141,.11916382,.95034478]],xt=[[3.2413774792388685,-1.5376652402851851,-.49885366846268053],[-.9691452513005321,1.8758853451067872,.04156585616912061],[.05562093689691305,-.20395524564742123,1.0571799111220335]],Bt=[95.047,100,108.883];function ft(t,e,r){return(255<<24|(t&255)<<16|(e&255)<<8|r&255)>>>0}function yt(t){const e=W(t[0]),r=W(t[1]),n=W(t[2]);return ft(e,r,n)}function Pt(t){return t>>16&255}function kt(t){return t>>8&255}function Mt(t){return t&255}function Rt(t,e,r){const n=xt,o=n[0][0]*t+n[0][1]*e+n[0][2]*r,i=n[1][0]*t+n[1][1]*e+n[1][2]*r,s=n[2][0]*t+n[2][1]*e+n[2][2]*r,c=W(o),l=W(i),f=W(s);return ft(c,l,f)}function Lt(t){const e=Z(Pt(t)),r=Z(kt(t)),n=Z(Mt(t));return lt([e,r,n],It)}function Ot(t){const e=j(t),r=W(e);return ft(r,r,r)}function pt(t){const e=Lt(t)[1];return 116*At(e/100)-16}function j(t){return 100*Et((t+16)/116)}function ht(t){return At(t/100)*116-16}function Z(t){const e=t/255;return e<=.040449936?e/12.92*100:Math.pow((e+.055)/1.055,2.4)*100}function W(t){const e=t/100;let r=0;return e<=.0031308?r=e*12.92:r=1.055*Math.pow(e,1/2.4)-.055,wt(0,255,Math.round(r*255))}function St(){return Bt}function At(t){const e=.008856451679035631,r=24389/27;return t>e?Math.pow(t,1/3):(r*t+16)/116}function Et(t){const e=.008856451679035631,r=24389/27,n=t*t*t;return n>e?n:(116*t-16)/r}/**
 * @license
 * Copyright 2021 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class q{static make(e=St(),r=200/Math.PI*j(50)/100,n=50,o=2,i=!1){const s=e,c=s[0]*.401288+s[1]*.650173+s[2]*-.051461,l=s[0]*-.250268+s[1]*1.204414+s[2]*.045854,f=s[0]*-.002079+s[1]*.048952+s[2]*.953127,h=.8+o/10,m=h>=.9?v(.59,.69,(h-.9)*10):v(.525,.59,(h-.8)*10);let b=i?1:h*(1-1/3.6*Math.exp((-r-42)/92));b=b>1?1:b<0?0:b;const M=h,P=[b*(100/c)+1-b,b*(100/l)+1-b,b*(100/f)+1-b],y=1/(5*r+1),A=y*y*y*y,w=1-A,C=A*r+.1*w*w*Math.cbrt(5*r),k=j(n)/e[1],O=1.48+Math.sqrt(k),p=.725/Math.pow(k,.2),B=p,D=[Math.pow(C*P[0]*c/100,.42),Math.pow(C*P[1]*l/100,.42),Math.pow(C*P[2]*f/100,.42)],I=[400*D[0]/(D[0]+27.13),400*D[1]/(D[1]+27.13),400*D[2]/(D[2]+27.13)],L=(2*I[0]+I[1]+.05*I[2])*p;return new q(k,L,p,B,m,M,P,C,Math.pow(C,.25),O)}constructor(e,r,n,o,i,s,c,l,f,h){this.n=e,this.aw=r,this.nbb=n,this.ncb=o,this.c=i,this.nc=s,this.rgbD=c,this.fl=l,this.fLRoot=f,this.z=h}}q.DEFAULT=q.make();/**
 * @license
 * Copyright 2021 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class V{constructor(e,r,n,o,i,s,c,l,f){this.hue=e,this.chroma=r,this.j=n,this.q=o,this.m=i,this.s=s,this.jstar=c,this.astar=l,this.bstar=f}distance(e){const r=this.jstar-e.jstar,n=this.astar-e.astar,o=this.bstar-e.bstar,i=Math.sqrt(r*r+n*n+o*o);return 1.41*Math.pow(i,.63)}static fromInt(e){return V.fromIntInViewingConditions(e,q.DEFAULT)}static fromIntInViewingConditions(e,r){const n=(e&16711680)>>16,o=(e&65280)>>8,i=e&255,s=Z(n),c=Z(o),l=Z(i),f=.41233895*s+.35762064*c+.18051042*l,h=.2126*s+.7152*c+.0722*l,m=.01932141*s+.11916382*c+.95034478*l,b=.401288*f+.650173*h-.051461*m,M=-.250268*f+1.204414*h+.045854*m,P=-.002079*f+.048952*h+.953127*m,y=r.rgbD[0]*b,A=r.rgbD[1]*M,w=r.rgbD[2]*P,C=Math.pow(r.fl*Math.abs(y)/100,.42),k=Math.pow(r.fl*Math.abs(A)/100,.42),O=Math.pow(r.fl*Math.abs(w)/100,.42),p=S(y)*400*C/(C+27.13),B=S(A)*400*k/(k+27.13),D=S(w)*400*O/(O+27.13),I=(11*p+-12*B+D)/11,L=(p+B-2*D)/9,T=(20*p+20*B+21*D)/20,U=(40*p+20*B+D)/20,_=Math.atan2(L,I)*180/Math.PI,z=_<0?_+360:_>=360?_-360:_,et=z*Math.PI/180,rt=U*r.nbb,K=100*Math.pow(rt/r.aw,r.c*r.z),at=4/r.c*Math.sqrt(K/100)*(r.aw+4)*r.fLRoot,st=z<20.14?z+360:z,it=.25*(Math.cos(st*Math.PI/180+2)+3.8),ut=5e4/13*it*r.nc*r.ncb*Math.sqrt(I*I+L*L)/(T+.305),nt=Math.pow(ut,.9)*Math.pow(1.64-Math.pow(.29,r.n),.73),dt=nt*Math.sqrt(K/100),mt=dt*r.fLRoot,Dt=50*Math.sqrt(nt*r.c/(r.aw+4)),Ct=(1+100*.007)*K/(1+.007*K),bt=1/.0228*Math.log(1+.0228*mt),Ft=bt*Math.cos(et),Tt=bt*Math.sin(et);return new V(z,dt,K,at,mt,Dt,Ct,Ft,Tt)}static fromJch(e,r,n){return V.fromJchInViewingConditions(e,r,n,q.DEFAULT)}static fromJchInViewingConditions(e,r,n,o){const i=4/o.c*Math.sqrt(e/100)*(o.aw+4)*o.fLRoot,s=r*o.fLRoot,c=r/Math.sqrt(e/100),l=50*Math.sqrt(c*o.c/(o.aw+4)),f=n*Math.PI/180,h=(1+100*.007)*e/(1+.007*e),m=1/.0228*Math.log(1+.0228*s),b=m*Math.cos(f),M=m*Math.sin(f);return new V(n,r,e,i,s,l,h,b,M)}static fromUcs(e,r,n){return V.fromUcsInViewingConditions(e,r,n,q.DEFAULT)}static fromUcsInViewingConditions(e,r,n,o){const i=r,s=n,c=Math.sqrt(i*i+s*s),f=(Math.exp(c*.0228)-1)/.0228/o.fLRoot;let h=Math.atan2(s,i)*(180/Math.PI);h<0&&(h+=360);const m=e/(1-(e-100)*.007);return V.fromJchInViewingConditions(m,f,h,o)}toInt(){return this.viewed(q.DEFAULT)}viewed(e){const r=this.chroma===0||this.j===0?0:this.chroma/Math.sqrt(this.j/100),n=Math.pow(r/Math.pow(1.64-Math.pow(.29,e.n),.73),1/.9),o=this.hue*Math.PI/180,i=.25*(Math.cos(o+2)+3.8),s=e.aw*Math.pow(this.j/100,1/e.c/e.z),c=i*(5e4/13)*e.nc*e.ncb,l=s/e.nbb,f=Math.sin(o),h=Math.cos(o),m=23*(l+.305)*n/(23*c+11*n*h+108*n*f),b=m*h,M=m*f,P=(460*l+451*b+288*M)/1403,y=(460*l-891*b-261*M)/1403,A=(460*l-220*b-6300*M)/1403,w=Math.max(0,27.13*Math.abs(P)/(400-Math.abs(P))),C=S(P)*(100/e.fl)*Math.pow(w,1/.42),k=Math.max(0,27.13*Math.abs(y)/(400-Math.abs(y))),O=S(y)*(100/e.fl)*Math.pow(k,1/.42),p=Math.max(0,27.13*Math.abs(A)/(400-Math.abs(A))),B=S(A)*(100/e.fl)*Math.pow(p,1/.42),D=C/e.rgbD[0],I=O/e.rgbD[1],L=B/e.rgbD[2],T=1.86206786*D-1.01125463*I+.14918677*L,U=.38752654*D+.62144744*I-.00897398*L,G=-.0158415*D-.03412294*I+1.04996444*L;return Rt(T,U,G)}static fromXyzInViewingConditions(e,r,n,o){const i=.401288*e+.650173*r-.051461*n,s=-.250268*e+1.204414*r+.045854*n,c=-.002079*e+.048952*r+.953127*n,l=o.rgbD[0]*i,f=o.rgbD[1]*s,h=o.rgbD[2]*c,m=Math.pow(o.fl*Math.abs(l)/100,.42),b=Math.pow(o.fl*Math.abs(f)/100,.42),M=Math.pow(o.fl*Math.abs(h)/100,.42),P=S(l)*400*m/(m+27.13),y=S(f)*400*b/(b+27.13),A=S(h)*400*M/(M+27.13),w=(11*P+-12*y+A)/11,C=(P+y-2*A)/9,k=(20*P+20*y+21*A)/20,O=(40*P+20*y+A)/20,B=Math.atan2(C,w)*180/Math.PI,D=B<0?B+360:B>=360?B-360:B,I=D*Math.PI/180,L=O*o.nbb,T=100*Math.pow(L/o.aw,o.c*o.z),U=4/o.c*Math.sqrt(T/100)*(o.aw+4)*o.fLRoot,G=D<20.14?D+360:D,_=1/4*(Math.cos(G*Math.PI/180+2)+3.8),et=5e4/13*_*o.nc*o.ncb*Math.sqrt(w*w+C*C)/(k+.305),rt=Math.pow(et,.9)*Math.pow(1.64-Math.pow(.29,o.n),.73),K=rt*Math.sqrt(T/100),at=K*o.fLRoot,st=50*Math.sqrt(rt*o.c/(o.aw+4)),it=(1+100*.007)*T/(1+.007*T),ct=Math.log(1+.0228*at)/.0228,ut=ct*Math.cos(I),nt=ct*Math.sin(I);return new V(D,K,T,U,at,st,it,ut,nt)}xyzInViewingConditions(e){const r=this.chroma===0||this.j===0?0:this.chroma/Math.sqrt(this.j/100),n=Math.pow(r/Math.pow(1.64-Math.pow(.29,e.n),.73),1/.9),o=this.hue*Math.PI/180,i=.25*(Math.cos(o+2)+3.8),s=e.aw*Math.pow(this.j/100,1/e.c/e.z),c=i*(5e4/13)*e.nc*e.ncb,l=s/e.nbb,f=Math.sin(o),h=Math.cos(o),m=23*(l+.305)*n/(23*c+11*n*h+108*n*f),b=m*h,M=m*f,P=(460*l+451*b+288*M)/1403,y=(460*l-891*b-261*M)/1403,A=(460*l-220*b-6300*M)/1403,w=Math.max(0,27.13*Math.abs(P)/(400-Math.abs(P))),C=S(P)*(100/e.fl)*Math.pow(w,1/.42),k=Math.max(0,27.13*Math.abs(y)/(400-Math.abs(y))),O=S(y)*(100/e.fl)*Math.pow(k,1/.42),p=Math.max(0,27.13*Math.abs(A)/(400-Math.abs(A))),B=S(A)*(100/e.fl)*Math.pow(p,1/.42),D=C/e.rgbD[0],I=O/e.rgbD[1],L=B/e.rgbD[2],T=1.86206786*D-1.01125463*I+.14918677*L,U=.38752654*D+.62144744*I-.00897398*L,G=-.0158415*D-.03412294*I+1.04996444*L;return[T,U,G]}}/**
 * @license
 * Copyright 2021 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class g{static sanitizeRadians(e){return(e+Math.PI*8)%(Math.PI*2)}static trueDelinearized(e){const r=e/100;let n=0;return r<=.0031308?n=r*12.92:n=1.055*Math.pow(r,1/2.4)-.055,n*255}static chromaticAdaptation(e){const r=Math.pow(Math.abs(e),.42);return S(e)*400*r/(r+27.13)}static hueOf(e){const r=lt(e,g.SCALED_DISCOUNT_FROM_LINRGB),n=g.chromaticAdaptation(r[0]),o=g.chromaticAdaptation(r[1]),i=g.chromaticAdaptation(r[2]),s=(11*n+-12*o+i)/11,c=(n+o-2*i)/9;return Math.atan2(c,s)}static areInCyclicOrder(e,r,n){const o=g.sanitizeRadians(r-e),i=g.sanitizeRadians(n-e);return o<i}static intercept(e,r,n){return(r-e)/(n-e)}static lerpPoint(e,r,n){return[e[0]+(n[0]-e[0])*r,e[1]+(n[1]-e[1])*r,e[2]+(n[2]-e[2])*r]}static setCoordinate(e,r,n,o){const i=g.intercept(e[o],r,n[o]);return g.lerpPoint(e,i,n)}static isBounded(e){return 0<=e&&e<=100}static nthVertex(e,r){const n=g.Y_FROM_LINRGB[0],o=g.Y_FROM_LINRGB[1],i=g.Y_FROM_LINRGB[2],s=r%4<=1?0:100,c=r%2===0?0:100;if(r<4){const l=s,f=c,h=(e-l*o-f*i)/n;return g.isBounded(h)?[h,l,f]:[-1,-1,-1]}else if(r<8){const l=s,f=c,h=(e-f*n-l*i)/o;return g.isBounded(h)?[f,h,l]:[-1,-1,-1]}else{const l=s,f=c,h=(e-l*n-f*o)/i;return g.isBounded(h)?[l,f,h]:[-1,-1,-1]}}static bisectToSegment(e,r){let n=[-1,-1,-1],o=n,i=0,s=0,c=!1,l=!0;for(let f=0;f<12;f++){const h=g.nthVertex(e,f);if(h[0]<0)continue;const m=g.hueOf(h);if(!c){n=h,o=h,i=m,s=m,c=!0;continue}(l||g.areInCyclicOrder(i,m,s))&&(l=!1,g.areInCyclicOrder(i,r,m)?(o=h,s=m):(n=h,i=m))}return[n,o]}static midpoint(e,r){return[(e[0]+r[0])/2,(e[1]+r[1])/2,(e[2]+r[2])/2]}static criticalPlaneBelow(e){return Math.floor(e-.5)}static criticalPlaneAbove(e){return Math.ceil(e-.5)}static bisectToLimit(e,r){const n=g.bisectToSegment(e,r);let o=n[0],i=g.hueOf(o),s=n[1];for(let c=0;c<3;c++)if(o[c]!==s[c]){let l=-1,f=255;o[c]<s[c]?(l=g.criticalPlaneBelow(g.trueDelinearized(o[c])),f=g.criticalPlaneAbove(g.trueDelinearized(s[c]))):(l=g.criticalPlaneAbove(g.trueDelinearized(o[c])),f=g.criticalPlaneBelow(g.trueDelinearized(s[c])));for(let h=0;h<8&&!(Math.abs(f-l)<=1);h++){const m=Math.floor((l+f)/2),b=g.CRITICAL_PLANES[m],M=g.setCoordinate(o,b,s,c),P=g.hueOf(M);g.areInCyclicOrder(i,r,P)?(s=M,f=m):(o=M,i=P,l=m)}}return g.midpoint(o,s)}static inverseChromaticAdaptation(e){const r=Math.abs(e),n=Math.max(0,27.13*r/(400-r));return S(e)*Math.pow(n,1/.42)}static findResultByJ(e,r,n){let o=Math.sqrt(n)*11;const i=q.DEFAULT,s=1/Math.pow(1.64-Math.pow(.29,i.n),.73),l=.25*(Math.cos(e+2)+3.8)*(5e4/13)*i.nc*i.ncb,f=Math.sin(e),h=Math.cos(e);for(let m=0;m<5;m++){const b=o/100,M=r===0||o===0?0:r/Math.sqrt(b),P=Math.pow(M*s,1/.9),A=i.aw*Math.pow(b,1/i.c/i.z)/i.nbb,w=23*(A+.305)*P/(23*l+11*P*h+108*P*f),C=w*h,k=w*f,O=(460*A+451*C+288*k)/1403,p=(460*A-891*C-261*k)/1403,B=(460*A-220*C-6300*k)/1403,D=g.inverseChromaticAdaptation(O),I=g.inverseChromaticAdaptation(p),L=g.inverseChromaticAdaptation(B),T=lt([D,I,L],g.LINRGB_FROM_SCALED_DISCOUNT);if(T[0]<0||T[1]<0||T[2]<0)return 0;const U=g.Y_FROM_LINRGB[0],G=g.Y_FROM_LINRGB[1],_=g.Y_FROM_LINRGB[2],z=U*T[0]+G*T[1]+_*T[2];if(z<=0)return 0;if(m===4||Math.abs(z-n)<.002)return T[0]>100.01||T[1]>100.01||T[2]>100.01?0:yt(T);o=o-(z-n)*o/(2*z)}return 0}static solveToInt(e,r,n){if(r<1e-4||n<1e-4||n>99.9999)return Ot(n);e=tt(e);const o=e/180*Math.PI,i=j(n),s=g.findResultByJ(o,r,i);if(s!==0)return s;const c=g.bisectToLimit(i,o);return yt(c)}static solveToCam(e,r,n){return V.fromInt(g.solveToInt(e,r,n))}}g.SCALED_DISCOUNT_FROM_LINRGB=[[.001200833568784504,.002389694492170889,.0002795742885861124],[.0005891086651375999,.0029785502573438758,.0003270666104008398],[.00010146692491640572,.0005364214359186694,.0032979401770712076]];g.LINRGB_FROM_SCALED_DISCOUNT=[[1373.2198709594231,-1100.4251190754821,-7.278681089101213],[-271.815969077903,559.6580465940733,-32.46047482791194],[1.9622899599665666,-57.173814538844006,308.7233197812385]];g.Y_FROM_LINRGB=[.2126,.7152,.0722];g.CRITICAL_PLANES=[.015176349177441876,.045529047532325624,.07588174588720938,.10623444424209313,.13658714259697685,.16693984095186062,.19729253930674434,.2276452376616281,.2579979360165119,.28835063437139563,.3188300904430532,.350925934958123,.3848314933096426,.42057480301049466,.458183274052838,.4976837250274023,.5391024159806381,.5824650784040898,.6277969426914107,.6751227633498623,.7244668422128921,.775853049866786,.829304845476233,.8848452951698498,.942497089126609,1.0022825574869039,1.0642236851973577,1.1283421258858297,1.1946592148522128,1.2631959812511864,1.3339731595349034,1.407011200216447,1.4823302800086415,1.5599503113873272,1.6398909516233677,1.7221716113234105,1.8068114625156377,1.8938294463134073,1.9832442801866852,2.075074464868551,2.1693382909216234,2.2660538449872063,2.36523901573795,2.4669114995532007,2.5710888059345764,2.6777882626779785,2.7870270208169257,2.898822059350997,3.0131901897720907,3.1301480604002863,3.2497121605402226,3.3718988244681087,3.4967242352587946,3.624204428461639,3.754355295633311,3.887192587735158,4.022731918402185,4.160988767090289,4.301978482107941,4.445716283538092,4.592217266055746,4.741496401646282,4.893568542229298,5.048448422192488,5.20615066083972,5.3666897647573375,5.5300801301023865,5.696336044816294,5.865471690767354,6.037501145825082,6.212438385869475,6.390297286737924,6.571091626112461,6.7548350853498045,6.941541251256611,7.131223617812143,7.323895587840543,7.5195704746346665,7.7182615035334345,7.919981813454504,8.124744458384042,8.332562408825165,8.543448553206703,8.757415699253682,8.974476575321063,9.194643831691977,9.417930041841839,9.644347703669503,9.873909240696694,10.106627003236781,10.342513269534024,10.58158024687427,10.8238400726681,11.069304815507364,11.317986476196008,11.569896988756009,11.825048221409341,12.083451977536606,12.345119996613247,12.610063955123938,12.878295467455942,13.149826086772048,13.42466730586372,13.702830557985108,13.984327217668513,14.269168601521828,14.55736596900856,14.848930523210871,15.143873411576273,15.44220572664832,15.743938506781891,16.04908273684337,16.35764934889634,16.66964922287304,16.985093187232053,17.30399201960269,17.62635644741625,17.95219714852476,18.281524751807332,18.614349837764564,18.95068293910138,19.290534541298456,19.633915083172692,19.98083495742689,20.331304511189067,20.685334046541502,21.042933821039977,21.404114048223256,21.76888489811322,22.137256497705877,22.50923893145328,22.884842241736916,23.264076429332462,23.6469514538663,24.033477234264016,24.42366364919083,24.817520537484558,25.21505769858089,25.61628489293138,26.021211842414342,26.429848230738664,26.842203703840827,27.258287870275353,27.678110301598522,28.10168053274597,28.529008062403893,28.96010235337422,29.39497283293396,29.83362889318845,30.276079891419332,30.722335150426627,31.172403958865512,31.62629557157785,32.08401920991837,32.54558406207592,33.010999283389665,33.4802739966603,33.953417292456834,34.430438229418264,34.911345834551085,35.39614910352207,35.88485700094671,36.37747846067349,36.87402238606382,37.37449765026789,37.87891309649659,38.38727753828926,38.89959975977785,39.41588851594697,39.93615253289054,40.460400508064545,40.98864111053629,41.520882981230194,42.05713473317016,42.597404951718396,43.141702194811224,43.6900349931913,44.24241185063697,44.798841244188324,45.35933162437017,45.92389141541209,46.49252901546552,47.065252796817916,47.64207110610409,48.22299226451468,48.808024568002054,49.3971762874833,49.9904556690408,50.587870934119984,51.189430279724725,51.79514187861014,52.40501387947288,53.0190544071392,53.637271562750364,54.259673423945976,54.88626804504493,55.517063457223934,56.15206766869424,56.79128866487574,57.43473440856916,58.08241284012621,58.734331877617365,59.39049941699807,60.05092333227251,60.715611475655585,61.38457167773311,62.057811747619894,62.7353394731159,63.417162620860914,64.10328893648692,64.79372614476921,65.48848194977529,66.18756403501224,66.89098006357258,67.59873767827808,68.31084450182222,69.02730813691093,69.74813616640164,70.47333615344107,71.20291564160104,71.93688215501312,72.67524319850172,73.41800625771542,74.16517879925733,74.9167682708136,75.67278210128072,76.43322770089146,77.1981124613393,77.96744375590167,78.74122893956174,79.51947534912904,80.30219030335869,81.08938110306934,81.88105503125999,82.67721935322541,83.4778813166706,84.28304815182372,85.09272707154808,85.90692527145302,86.72564993000343,87.54890820862819,88.3767072518277,89.2090541872801,90.04595612594655,90.88742016217518,91.73345337380438,92.58406282226491,93.43925555268066,94.29903859396902,95.16341895893969,96.03240364439274,96.9059996312159,97.78421388448044,98.6670533535366,99.55452497210776];/**
 * @license
 * Copyright 2021 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class E{static from(e,r,n){return new E(g.solveToInt(e,r,n))}static fromInt(e){return new E(e)}toInt(){return this.argb}get hue(){return this.internalHue}set hue(e){this.setInternalState(g.solveToInt(e,this.internalChroma,this.internalTone))}get chroma(){return this.internalChroma}set chroma(e){this.setInternalState(g.solveToInt(this.internalHue,e,this.internalTone))}get tone(){return this.internalTone}set tone(e){this.setInternalState(g.solveToInt(this.internalHue,this.internalChroma,e))}constructor(e){this.argb=e;const r=V.fromInt(e);this.internalHue=r.hue,this.internalChroma=r.chroma,this.internalTone=pt(e),this.argb=e}setInternalState(e){const r=V.fromInt(e);this.internalHue=r.hue,this.internalChroma=r.chroma,this.internalTone=pt(e),this.argb=e}inViewingConditions(e){const n=V.fromInt(this.toInt()).xyzInViewingConditions(e),o=V.fromXyzInViewingConditions(n[0],n[1],n[2],q.make());return E.from(o.hue,o.chroma,ht(n[1]))}}/**
 * @license
 * Copyright 2022 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class R{static ratioOfTones(e,r){return e=ot(0,100,e),r=ot(0,100,r),R.ratioOfYs(j(e),j(r))}static ratioOfYs(e,r){const n=e>r?e:r,o=n===r?e:r;return(n+5)/(o+5)}static lighter(e,r){if(e<0||e>100)return-1;const n=j(e),o=r*(n+5)-5,i=R.ratioOfYs(o,n),s=Math.abs(i-r);if(i<r&&s>.04)return-1;const c=ht(o)+.4;return c<0||c>100?-1:c}static darker(e,r){if(e<0||e>100)return-1;const n=j(e),o=(n+5)/r-5,i=R.ratioOfYs(n,o),s=Math.abs(i-r);if(i<r&&s>.04)return-1;const c=ht(o)-.4;return c<0||c>100?-1:c}static lighterUnsafe(e,r){const n=R.lighter(e,r);return n<0?100:n}static darkerUnsafe(e,r){const n=R.darker(e,r);return n<0?0:n}}/**
 * @license
 * Copyright 2023 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class gt{static isDisliked(e){const r=Math.round(e.hue)>=90&&Math.round(e.hue)<=111,n=Math.round(e.chroma)>16,o=Math.round(e.tone)<65;return r&&n&&o}static fixIfDisliked(e){return gt.isDisliked(e)?E.from(e.hue,e.chroma,70):e}}/**
 * @license
 * Copyright 2022 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class u{static fromPalette(e){return new u(e.name??"",e.palette,e.tone,e.isBackground??!1,e.background,e.secondBackground,e.contrastCurve,e.toneDeltaPair)}constructor(e,r,n,o,i,s,c,l){if(this.name=e,this.palette=r,this.tone=n,this.isBackground=o,this.background=i,this.secondBackground=s,this.contrastCurve=c,this.toneDeltaPair=l,this.hctCache=new Map,!i&&s)throw new Error(`Color ${e} has secondBackgrounddefined, but background is not defined.`);if(!i&&c)throw new Error(`Color ${e} has contrastCurvedefined, but background is not defined.`);if(i&&!c)throw new Error(`Color ${e} has backgrounddefined, but contrastCurve is not defined.`)}getArgb(e){return this.getHct(e).toInt()}getHct(e){const r=this.hctCache.get(e);if(r!=null)return r;const n=this.getTone(e),o=this.palette(e).getHct(n);return this.hctCache.size>4&&this.hctCache.clear(),this.hctCache.set(e,o),o}getTone(e){const r=e.contrastLevel<0;if(this.toneDeltaPair){const n=this.toneDeltaPair(e),o=n.roleA,i=n.roleB,s=n.delta,c=n.polarity,l=n.stayTogether,h=this.background(e).getTone(e),m=c==="nearer"||c==="lighter"&&!e.isDark||c==="darker"&&e.isDark,b=m?o:i,M=m?i:o,P=this.name===b.name,y=e.isDark?1:-1,A=b.contrastCurve.get(e.contrastLevel),w=M.contrastCurve.get(e.contrastLevel),C=b.tone(e);let k=R.ratioOfTones(h,C)>=A?C:u.foregroundTone(h,A);const O=M.tone(e);let p=R.ratioOfTones(h,O)>=w?O:u.foregroundTone(h,w);return r&&(k=u.foregroundTone(h,A),p=u.foregroundTone(h,w)),(p-k)*y>=s||(p=ot(0,100,k+s*y),(p-k)*y>=s||(k=ot(0,100,p-s*y))),50<=k&&k<60?y>0?(k=60,p=Math.max(p,k+s*y)):(k=49,p=Math.min(p,k+s*y)):50<=p&&p<60&&(l?y>0?(k=60,p=Math.max(p,k+s*y)):(k=49,p=Math.min(p,k+s*y)):y>0?p=60:p=49),P?k:p}else{let n=this.tone(e);if(this.background==null)return n;const o=this.background(e).getTone(e),i=this.contrastCurve.get(e.contrastLevel);if(R.ratioOfTones(o,n)>=i||(n=u.foregroundTone(o,i)),r&&(n=u.foregroundTone(o,i)),this.isBackground&&50<=n&&n<60&&(R.ratioOfTones(49,o)>=i?n=49:n=60),this.secondBackground){const[s,c]=[this.background,this.secondBackground],[l,f]=[s(e).getTone(e),c(e).getTone(e)],[h,m]=[Math.max(l,f),Math.min(l,f)];if(R.ratioOfTones(h,n)>=i&&R.ratioOfTones(m,n)>=i)return n;const b=R.lighter(h,i),M=R.darker(m,i),P=[];return b!==-1&&P.push(b),M!==-1&&P.push(M),u.tonePrefersLightForeground(l)||u.tonePrefersLightForeground(f)?b<0?100:b:P.length===1?P[0]:M<0?0:M}return n}}static foregroundTone(e,r){const n=R.lighterUnsafe(e,r),o=R.darkerUnsafe(e,r),i=R.ratioOfTones(n,e),s=R.ratioOfTones(o,e);if(u.tonePrefersLightForeground(e)){const l=Math.abs(i-s)<.1&&i<r&&s<r;return i>=r||i>=s||l?n:o}else return s>=r||s>=i?o:n}static tonePrefersLightForeground(e){return Math.round(e)<60}static toneAllowsLightForeground(e){return Math.round(e)<=49}static enableLightForeground(e){return u.tonePrefersLightForeground(e)&&!u.toneAllowsLightForeground(e)?49:e}}/**
 * @license
 * Copyright 2021 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class x{static fromInt(e){const r=E.fromInt(e);return x.fromHct(r)}static fromHct(e){return new x(e.hue,e.chroma,e)}static fromHueAndChroma(e,r){const n=new Nt(e,r).create();return new x(e,r,n)}constructor(e,r,n){this.hue=e,this.chroma=r,this.keyColor=n,this.cache=new Map}tone(e){let r=this.cache.get(e);return r===void 0&&(r=E.from(this.hue,this.chroma,e).toInt(),this.cache.set(e,r)),r}getHct(e){return E.fromInt(this.tone(e))}}class Nt{constructor(e,r){this.hue=e,this.requestedChroma=r,this.chromaCache=new Map,this.maxChromaValue=200}create(){let o=0,i=100;for(;o<i;){const s=Math.floor((o+i)/2),c=this.maxChroma(s)<this.maxChroma(s+1);if(this.maxChroma(s)>=this.requestedChroma-.01)if(Math.abs(o-50)<Math.abs(i-50))i=s;else{if(o===s)return E.from(this.hue,this.requestedChroma,o);o=s}else c?o=s+1:i=s}return E.from(this.hue,this.requestedChroma,o)}maxChroma(e){if(this.chromaCache.has(e))return this.chromaCache.get(e);const r=E.from(this.hue,this.maxChromaValue,e).chroma;return this.chromaCache.set(e,r),r}}/**
 * @license
 * Copyright 2023 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class d{constructor(e,r,n,o){this.low=e,this.normal=r,this.medium=n,this.high=o}get(e){return e<=-1?this.low:e<0?v(this.low,this.normal,(e- -1)/1):e<.5?v(this.normal,this.medium,(e-0)/.5):e<1?v(this.medium,this.high,(e-.5)/.5):this.high}}/**
 * @license
 * Copyright 2023 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class N{constructor(e,r,n,o,i){this.roleA=e,this.roleB=r,this.delta=n,this.polarity=o,this.stayTogether=i}}/**
 * @license
 * Copyright 2022 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */var X;(function(t){t[t.MONOCHROME=0]="MONOCHROME",t[t.NEUTRAL=1]="NEUTRAL",t[t.TONAL_SPOT=2]="TONAL_SPOT",t[t.VIBRANT=3]="VIBRANT",t[t.EXPRESSIVE=4]="EXPRESSIVE",t[t.FIDELITY=5]="FIDELITY",t[t.CONTENT=6]="CONTENT",t[t.RAINBOW=7]="RAINBOW",t[t.FRUIT_SALAD=8]="FRUIT_SALAD"})(X||(X={}));/**
 * @license
 * Copyright 2022 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */function Q(t){return t.variant===X.FIDELITY||t.variant===X.CONTENT}function F(t){return t.variant===X.MONOCHROME}function Vt(t,e,r,n){let o=r,i=E.from(t,e,r);if(i.chroma<e){let s=i.chroma;for(;i.chroma<e;){o+=n?-1:1;const c=E.from(t,e,o);if(s>c.chroma||Math.abs(c.chroma-e)<.4)break;const l=Math.abs(c.chroma-e),f=Math.abs(i.chroma-e);l<f&&(i=c),s=Math.max(s,c.chroma)}}return o}class a{static highestSurface(e){return e.isDark?a.surfaceBright:a.surfaceDim}}a.contentAccentToneDelta=15;a.primaryPaletteKeyColor=u.fromPalette({name:"primary_palette_key_color",palette:t=>t.primaryPalette,tone:t=>t.primaryPalette.keyColor.tone});a.secondaryPaletteKeyColor=u.fromPalette({name:"secondary_palette_key_color",palette:t=>t.secondaryPalette,tone:t=>t.secondaryPalette.keyColor.tone});a.tertiaryPaletteKeyColor=u.fromPalette({name:"tertiary_palette_key_color",palette:t=>t.tertiaryPalette,tone:t=>t.tertiaryPalette.keyColor.tone});a.neutralPaletteKeyColor=u.fromPalette({name:"neutral_palette_key_color",palette:t=>t.neutralPalette,tone:t=>t.neutralPalette.keyColor.tone});a.neutralVariantPaletteKeyColor=u.fromPalette({name:"neutral_variant_palette_key_color",palette:t=>t.neutralVariantPalette,tone:t=>t.neutralVariantPalette.keyColor.tone});a.background=u.fromPalette({name:"background",palette:t=>t.neutralPalette,tone:t=>t.isDark?6:98,isBackground:!0});a.onBackground=u.fromPalette({name:"on_background",palette:t=>t.neutralPalette,tone:t=>t.isDark?90:10,background:t=>a.background,contrastCurve:new d(3,3,4.5,7)});a.surface=u.fromPalette({name:"surface",palette:t=>t.neutralPalette,tone:t=>t.isDark?6:98,isBackground:!0});a.surfaceDim=u.fromPalette({name:"surface_dim",palette:t=>t.neutralPalette,tone:t=>t.isDark?6:new d(87,87,80,75).get(t.contrastLevel),isBackground:!0});a.surfaceBright=u.fromPalette({name:"surface_bright",palette:t=>t.neutralPalette,tone:t=>t.isDark?new d(24,24,29,34).get(t.contrastLevel):98,isBackground:!0});a.surfaceContainerLowest=u.fromPalette({name:"surface_container_lowest",palette:t=>t.neutralPalette,tone:t=>t.isDark?new d(4,4,2,0).get(t.contrastLevel):100,isBackground:!0});a.surfaceContainerLow=u.fromPalette({name:"surface_container_low",palette:t=>t.neutralPalette,tone:t=>t.isDark?new d(10,10,11,12).get(t.contrastLevel):new d(96,96,96,95).get(t.contrastLevel),isBackground:!0});a.surfaceContainer=u.fromPalette({name:"surface_container",palette:t=>t.neutralPalette,tone:t=>t.isDark?new d(12,12,16,20).get(t.contrastLevel):new d(94,94,92,90).get(t.contrastLevel),isBackground:!0});a.surfaceContainerHigh=u.fromPalette({name:"surface_container_high",palette:t=>t.neutralPalette,tone:t=>t.isDark?new d(17,17,21,25).get(t.contrastLevel):new d(92,92,88,85).get(t.contrastLevel),isBackground:!0});a.surfaceContainerHighest=u.fromPalette({name:"surface_container_highest",palette:t=>t.neutralPalette,tone:t=>t.isDark?new d(22,22,26,30).get(t.contrastLevel):new d(90,90,84,80).get(t.contrastLevel),isBackground:!0});a.onSurface=u.fromPalette({name:"on_surface",palette:t=>t.neutralPalette,tone:t=>t.isDark?90:10,background:t=>a.highestSurface(t),contrastCurve:new d(4.5,7,11,21)});a.surfaceVariant=u.fromPalette({name:"surface_variant",palette:t=>t.neutralVariantPalette,tone:t=>t.isDark?30:90,isBackground:!0});a.onSurfaceVariant=u.fromPalette({name:"on_surface_variant",palette:t=>t.neutralVariantPalette,tone:t=>t.isDark?80:30,background:t=>a.highestSurface(t),contrastCurve:new d(3,4.5,7,11)});a.inverseSurface=u.fromPalette({name:"inverse_surface",palette:t=>t.neutralPalette,tone:t=>t.isDark?90:20});a.inverseOnSurface=u.fromPalette({name:"inverse_on_surface",palette:t=>t.neutralPalette,tone:t=>t.isDark?20:95,background:t=>a.inverseSurface,contrastCurve:new d(4.5,7,11,21)});a.outline=u.fromPalette({name:"outline",palette:t=>t.neutralVariantPalette,tone:t=>t.isDark?60:50,background:t=>a.highestSurface(t),contrastCurve:new d(1.5,3,4.5,7)});a.outlineVariant=u.fromPalette({name:"outline_variant",palette:t=>t.neutralVariantPalette,tone:t=>t.isDark?30:80,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5)});a.shadow=u.fromPalette({name:"shadow",palette:t=>t.neutralPalette,tone:t=>0});a.scrim=u.fromPalette({name:"scrim",palette:t=>t.neutralPalette,tone:t=>0});a.surfaceTint=u.fromPalette({name:"surface_tint",palette:t=>t.primaryPalette,tone:t=>t.isDark?80:40,isBackground:!0});a.primary=u.fromPalette({name:"primary",palette:t=>t.primaryPalette,tone:t=>F(t)?t.isDark?100:0:t.isDark?80:40,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(3,4.5,7,7),toneDeltaPair:t=>new N(a.primaryContainer,a.primary,10,"nearer",!1)});a.onPrimary=u.fromPalette({name:"on_primary",palette:t=>t.primaryPalette,tone:t=>F(t)?t.isDark?10:90:t.isDark?20:100,background:t=>a.primary,contrastCurve:new d(4.5,7,11,21)});a.primaryContainer=u.fromPalette({name:"primary_container",palette:t=>t.primaryPalette,tone:t=>Q(t)?t.sourceColorHct.tone:F(t)?t.isDark?85:25:t.isDark?30:90,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.primaryContainer,a.primary,10,"nearer",!1)});a.onPrimaryContainer=u.fromPalette({name:"on_primary_container",palette:t=>t.primaryPalette,tone:t=>Q(t)?u.foregroundTone(a.primaryContainer.tone(t),4.5):F(t)?t.isDark?0:100:t.isDark?90:30,background:t=>a.primaryContainer,contrastCurve:new d(3,4.5,7,11)});a.inversePrimary=u.fromPalette({name:"inverse_primary",palette:t=>t.primaryPalette,tone:t=>t.isDark?40:80,background:t=>a.inverseSurface,contrastCurve:new d(3,4.5,7,7)});a.secondary=u.fromPalette({name:"secondary",palette:t=>t.secondaryPalette,tone:t=>t.isDark?80:40,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(3,4.5,7,7),toneDeltaPair:t=>new N(a.secondaryContainer,a.secondary,10,"nearer",!1)});a.onSecondary=u.fromPalette({name:"on_secondary",palette:t=>t.secondaryPalette,tone:t=>F(t)?t.isDark?10:100:t.isDark?20:100,background:t=>a.secondary,contrastCurve:new d(4.5,7,11,21)});a.secondaryContainer=u.fromPalette({name:"secondary_container",palette:t=>t.secondaryPalette,tone:t=>{const e=t.isDark?30:90;return F(t)?t.isDark?30:85:Q(t)?Vt(t.secondaryPalette.hue,t.secondaryPalette.chroma,e,!t.isDark):e},isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.secondaryContainer,a.secondary,10,"nearer",!1)});a.onSecondaryContainer=u.fromPalette({name:"on_secondary_container",palette:t=>t.secondaryPalette,tone:t=>F(t)?t.isDark?90:10:Q(t)?u.foregroundTone(a.secondaryContainer.tone(t),4.5):t.isDark?90:30,background:t=>a.secondaryContainer,contrastCurve:new d(3,4.5,7,11)});a.tertiary=u.fromPalette({name:"tertiary",palette:t=>t.tertiaryPalette,tone:t=>F(t)?t.isDark?90:25:t.isDark?80:40,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(3,4.5,7,7),toneDeltaPair:t=>new N(a.tertiaryContainer,a.tertiary,10,"nearer",!1)});a.onTertiary=u.fromPalette({name:"on_tertiary",palette:t=>t.tertiaryPalette,tone:t=>F(t)?t.isDark?10:90:t.isDark?20:100,background:t=>a.tertiary,contrastCurve:new d(4.5,7,11,21)});a.tertiaryContainer=u.fromPalette({name:"tertiary_container",palette:t=>t.tertiaryPalette,tone:t=>{if(F(t))return t.isDark?60:49;if(!Q(t))return t.isDark?30:90;const e=t.tertiaryPalette.getHct(t.sourceColorHct.tone);return gt.fixIfDisliked(e).tone},isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.tertiaryContainer,a.tertiary,10,"nearer",!1)});a.onTertiaryContainer=u.fromPalette({name:"on_tertiary_container",palette:t=>t.tertiaryPalette,tone:t=>F(t)?t.isDark?0:100:Q(t)?u.foregroundTone(a.tertiaryContainer.tone(t),4.5):t.isDark?90:30,background:t=>a.tertiaryContainer,contrastCurve:new d(3,4.5,7,11)});a.error=u.fromPalette({name:"error",palette:t=>t.errorPalette,tone:t=>t.isDark?80:40,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(3,4.5,7,7),toneDeltaPair:t=>new N(a.errorContainer,a.error,10,"nearer",!1)});a.onError=u.fromPalette({name:"on_error",palette:t=>t.errorPalette,tone:t=>t.isDark?20:100,background:t=>a.error,contrastCurve:new d(4.5,7,11,21)});a.errorContainer=u.fromPalette({name:"error_container",palette:t=>t.errorPalette,tone:t=>t.isDark?30:90,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.errorContainer,a.error,10,"nearer",!1)});a.onErrorContainer=u.fromPalette({name:"on_error_container",palette:t=>t.errorPalette,tone:t=>F(t)?t.isDark?90:10:t.isDark?90:30,background:t=>a.errorContainer,contrastCurve:new d(3,4.5,7,11)});a.primaryFixed=u.fromPalette({name:"primary_fixed",palette:t=>t.primaryPalette,tone:t=>F(t)?40:90,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.primaryFixed,a.primaryFixedDim,10,"lighter",!0)});a.primaryFixedDim=u.fromPalette({name:"primary_fixed_dim",palette:t=>t.primaryPalette,tone:t=>F(t)?30:80,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.primaryFixed,a.primaryFixedDim,10,"lighter",!0)});a.onPrimaryFixed=u.fromPalette({name:"on_primary_fixed",palette:t=>t.primaryPalette,tone:t=>F(t)?100:10,background:t=>a.primaryFixedDim,secondBackground:t=>a.primaryFixed,contrastCurve:new d(4.5,7,11,21)});a.onPrimaryFixedVariant=u.fromPalette({name:"on_primary_fixed_variant",palette:t=>t.primaryPalette,tone:t=>F(t)?90:30,background:t=>a.primaryFixedDim,secondBackground:t=>a.primaryFixed,contrastCurve:new d(3,4.5,7,11)});a.secondaryFixed=u.fromPalette({name:"secondary_fixed",palette:t=>t.secondaryPalette,tone:t=>F(t)?80:90,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.secondaryFixed,a.secondaryFixedDim,10,"lighter",!0)});a.secondaryFixedDim=u.fromPalette({name:"secondary_fixed_dim",palette:t=>t.secondaryPalette,tone:t=>F(t)?70:80,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.secondaryFixed,a.secondaryFixedDim,10,"lighter",!0)});a.onSecondaryFixed=u.fromPalette({name:"on_secondary_fixed",palette:t=>t.secondaryPalette,tone:t=>10,background:t=>a.secondaryFixedDim,secondBackground:t=>a.secondaryFixed,contrastCurve:new d(4.5,7,11,21)});a.onSecondaryFixedVariant=u.fromPalette({name:"on_secondary_fixed_variant",palette:t=>t.secondaryPalette,tone:t=>F(t)?25:30,background:t=>a.secondaryFixedDim,secondBackground:t=>a.secondaryFixed,contrastCurve:new d(3,4.5,7,11)});a.tertiaryFixed=u.fromPalette({name:"tertiary_fixed",palette:t=>t.tertiaryPalette,tone:t=>F(t)?40:90,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.tertiaryFixed,a.tertiaryFixedDim,10,"lighter",!0)});a.tertiaryFixedDim=u.fromPalette({name:"tertiary_fixed_dim",palette:t=>t.tertiaryPalette,tone:t=>F(t)?30:80,isBackground:!0,background:t=>a.highestSurface(t),contrastCurve:new d(1,1,3,4.5),toneDeltaPair:t=>new N(a.tertiaryFixed,a.tertiaryFixedDim,10,"lighter",!0)});a.onTertiaryFixed=u.fromPalette({name:"on_tertiary_fixed",palette:t=>t.tertiaryPalette,tone:t=>F(t)?100:10,background:t=>a.tertiaryFixedDim,secondBackground:t=>a.tertiaryFixed,contrastCurve:new d(4.5,7,11,21)});a.onTertiaryFixedVariant=u.fromPalette({name:"on_tertiary_fixed_variant",palette:t=>t.tertiaryPalette,tone:t=>F(t)?90:30,background:t=>a.tertiaryFixedDim,secondBackground:t=>a.tertiaryFixed,contrastCurve:new d(3,4.5,7,11)});/**
 * @license
 * Copyright 2022 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class ${constructor(e){this.sourceColorArgb=e.sourceColorArgb,this.variant=e.variant,this.contrastLevel=e.contrastLevel,this.isDark=e.isDark,this.sourceColorHct=E.fromInt(e.sourceColorArgb),this.primaryPalette=e.primaryPalette,this.secondaryPalette=e.secondaryPalette,this.tertiaryPalette=e.tertiaryPalette,this.neutralPalette=e.neutralPalette,this.neutralVariantPalette=e.neutralVariantPalette,this.errorPalette=x.fromHueAndChroma(25,84)}static getRotatedHue(e,r,n){const o=e.hue;if(r.length!==n.length)throw new Error(`mismatch between hue length ${r.length} & rotations ${n.length}`);if(n.length===1)return tt(e.hue+n[0]);const i=r.length;for(let s=0;s<=i-2;s++){const c=r[s],l=r[s+1];if(c<o&&o<l)return tt(o+n[s])}return o}getArgb(e){return e.getArgb(this)}getHct(e){return e.getHct(this)}get primaryPaletteKeyColor(){return this.getArgb(a.primaryPaletteKeyColor)}get secondaryPaletteKeyColor(){return this.getArgb(a.secondaryPaletteKeyColor)}get tertiaryPaletteKeyColor(){return this.getArgb(a.tertiaryPaletteKeyColor)}get neutralPaletteKeyColor(){return this.getArgb(a.neutralPaletteKeyColor)}get neutralVariantPaletteKeyColor(){return this.getArgb(a.neutralVariantPaletteKeyColor)}get background(){return this.getArgb(a.background)}get onBackground(){return this.getArgb(a.onBackground)}get surface(){return this.getArgb(a.surface)}get surfaceDim(){return this.getArgb(a.surfaceDim)}get surfaceBright(){return this.getArgb(a.surfaceBright)}get surfaceContainerLowest(){return this.getArgb(a.surfaceContainerLowest)}get surfaceContainerLow(){return this.getArgb(a.surfaceContainerLow)}get surfaceContainer(){return this.getArgb(a.surfaceContainer)}get surfaceContainerHigh(){return this.getArgb(a.surfaceContainerHigh)}get surfaceContainerHighest(){return this.getArgb(a.surfaceContainerHighest)}get onSurface(){return this.getArgb(a.onSurface)}get surfaceVariant(){return this.getArgb(a.surfaceVariant)}get onSurfaceVariant(){return this.getArgb(a.onSurfaceVariant)}get inverseSurface(){return this.getArgb(a.inverseSurface)}get inverseOnSurface(){return this.getArgb(a.inverseOnSurface)}get outline(){return this.getArgb(a.outline)}get outlineVariant(){return this.getArgb(a.outlineVariant)}get shadow(){return this.getArgb(a.shadow)}get scrim(){return this.getArgb(a.scrim)}get surfaceTint(){return this.getArgb(a.surfaceTint)}get primary(){return this.getArgb(a.primary)}get onPrimary(){return this.getArgb(a.onPrimary)}get primaryContainer(){return this.getArgb(a.primaryContainer)}get onPrimaryContainer(){return this.getArgb(a.onPrimaryContainer)}get inversePrimary(){return this.getArgb(a.inversePrimary)}get secondary(){return this.getArgb(a.secondary)}get onSecondary(){return this.getArgb(a.onSecondary)}get secondaryContainer(){return this.getArgb(a.secondaryContainer)}get onSecondaryContainer(){return this.getArgb(a.onSecondaryContainer)}get tertiary(){return this.getArgb(a.tertiary)}get onTertiary(){return this.getArgb(a.onTertiary)}get tertiaryContainer(){return this.getArgb(a.tertiaryContainer)}get onTertiaryContainer(){return this.getArgb(a.onTertiaryContainer)}get error(){return this.getArgb(a.error)}get onError(){return this.getArgb(a.onError)}get errorContainer(){return this.getArgb(a.errorContainer)}get onErrorContainer(){return this.getArgb(a.onErrorContainer)}get primaryFixed(){return this.getArgb(a.primaryFixed)}get primaryFixedDim(){return this.getArgb(a.primaryFixedDim)}get onPrimaryFixed(){return this.getArgb(a.onPrimaryFixed)}get onPrimaryFixedVariant(){return this.getArgb(a.onPrimaryFixedVariant)}get secondaryFixed(){return this.getArgb(a.secondaryFixed)}get secondaryFixedDim(){return this.getArgb(a.secondaryFixedDim)}get onSecondaryFixed(){return this.getArgb(a.onSecondaryFixed)}get onSecondaryFixedVariant(){return this.getArgb(a.onSecondaryFixedVariant)}get tertiaryFixed(){return this.getArgb(a.tertiaryFixed)}get tertiaryFixedDim(){return this.getArgb(a.tertiaryFixedDim)}get onTertiaryFixed(){return this.getArgb(a.onTertiaryFixed)}get onTertiaryFixedVariant(){return this.getArgb(a.onTertiaryFixedVariant)}}/**
 * @license
 * Copyright 2022 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class H extends ${constructor(e,r,n){super({sourceColorArgb:e.toInt(),variant:X.EXPRESSIVE,contrastLevel:n,isDark:r,primaryPalette:x.fromHueAndChroma(tt(e.hue+240),40),secondaryPalette:x.fromHueAndChroma($.getRotatedHue(e,H.hues,H.secondaryRotations),24),tertiaryPalette:x.fromHueAndChroma($.getRotatedHue(e,H.hues,H.tertiaryRotations),32),neutralPalette:x.fromHueAndChroma(e.hue+15,8),neutralVariantPalette:x.fromHueAndChroma(e.hue+15,12)})}}H.hues=[0,21,51,121,151,191,271,321,360];H.secondaryRotations=[45,95,45,20,45,90,45,45,45];H.tertiaryRotations=[120,120,20,45,20,15,20,120,120];/**
 * @license
 * Copyright 2022 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class zt extends ${constructor(e,r,n){super({sourceColorArgb:e.toInt(),variant:X.TONAL_SPOT,contrastLevel:n,isDark:r,primaryPalette:x.fromHueAndChroma(e.hue,36),secondaryPalette:x.fromHueAndChroma(e.hue,16),tertiaryPalette:x.fromHueAndChroma(tt(e.hue+60),24),neutralPalette:x.fromHueAndChroma(e.hue,6),neutralVariantPalette:x.fromHueAndChroma(e.hue,8)})}}/**
 * @license
 * Copyright 2022 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */class J extends ${constructor(e,r,n){super({sourceColorArgb:e.toInt(),variant:X.VIBRANT,contrastLevel:n,isDark:r,primaryPalette:x.fromHueAndChroma(e.hue,200),secondaryPalette:x.fromHueAndChroma($.getRotatedHue(e,J.hues,J.secondaryRotations),24),tertiaryPalette:x.fromHueAndChroma($.getRotatedHue(e,J.hues,J.tertiaryRotations),32),neutralPalette:x.fromHueAndChroma(e.hue,10),neutralVariantPalette:x.fromHueAndChroma(e.hue,12)})}}J.hues=[0,41,61,101,131,181,251,301,360];J.secondaryRotations=[18,15,10,12,15,18,15,12,12];J.tertiaryRotations=[35,30,20,25,30,35,30,25,25];/**
 * @license
 * Copyright 2021 Google LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */function _t(t){const e=Pt(t),r=kt(t),n=Mt(t),o=[e.toString(16),r.toString(16),n.toString(16)];for(const[i,s]of o.entries())s.length===1&&(o[i]="0"+s);return"#"+o.join("")}function qt(t){t=t.replace("#","");const e=t.length===3,r=t.length===6,n=t.length===8;if(!e&&!r&&!n)throw new Error("unexpected hex "+t);let o=0,i=0,s=0;return e?(o=Y(t.slice(0,1).repeat(2)),i=Y(t.slice(1,2).repeat(2)),s=Y(t.slice(2,3).repeat(2))):r?(o=Y(t.slice(0,2)),i=Y(t.slice(2,4)),s=Y(t.slice(4,6))):n&&(o=Y(t.slice(2,4)),i=Y(t.slice(4,6)),s=Y(t.slice(6,8))),(255<<24|(o&255)<<16|(i&255)<<8|s&255)>>>0}function Y(t){return parseInt(t,16)}export{E as H,a as M,zt as S,qt as a,_t as h};
