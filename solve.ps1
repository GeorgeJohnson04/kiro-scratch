param(
  [string]$Model = 'C:\Users\johnsong\AppData\Local\KiroBuild\models\MTWY_W.txt'
)
$ErrorActionPreference='Stop'

$cs = @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

public class MCF
{
    // Min-cost max-flow via successive shortest paths (Dijkstra + potentials).
    int n;
    List<int>[] g;
    List<int> to = new List<int>();
    List<double> cap = new List<double>();
    List<double> cost = new List<double>();
    public MCF(int n){ this.n=n; g=new List<int>[n]; for(int i=0;i<n;i++) g[i]=new List<int>(); }
    public void AddArc(int u,int v,double c,double w){
        g[u].Add(to.Count); to.Add(v); cap.Add(c); cost.Add(w);
        g[v].Add(to.Count); to.Add(u); cap.Add(0); cost.Add(-w);
    }
    public double totalFlow;
    public long augments;
    int[] hn; double[] hk; int hsz;
    void hpush(double key,int node){ int i=hsz++; hk[i]=key; hn[i]=node; while(i>0){ int p=(i-1)>>1; if(hk[p]<=hk[i]) break; double tk=hk[p];hk[p]=hk[i];hk[i]=tk; int tn=hn[p];hn[p]=hn[i];hn[i]=tn; i=p; } }
    int hpop(){ int top=hn[0]; hsz--; if(hsz>0){ hk[0]=hk[hsz]; hn[0]=hn[hsz]; int i=0; while(true){ int l=2*i+1,r=2*i+2,m=i; if(l<hsz&&hk[l]<hk[m])m=l; if(r<hsz&&hk[r]<hk[m])m=r; if(m==i)break; double tk=hk[m];hk[m]=hk[i];hk[i]=tk; int tn=hn[m];hn[m]=hn[i];hn[i]=tn; i=m; } } return top; }
    public double Solve(int s,int t){
        double totalCost=0; totalFlow=0; augments=0;
        double[] h=new double[n];
        double[] dist=new double[n];
        int[] pe=new int[n];
        bool[] done=new bool[n];
        int arcCount=to.Count;
        hn=new int[arcCount+8]; hk=new double[arcCount+8];
        while(true){
            for(int i=0;i<n;i++){ dist[i]=double.PositiveInfinity; done[i]=false; }
            dist[s]=0; hsz=0; hpush(0,s);
            while(hsz>0){
                int u=hpop();
                if(done[u]) continue; done[u]=true;
                double d=dist[u];
                foreach(int id in g[u]){
                    if(cap[id]>1e-12){
                        int v=to[id];
                        double nd=d+cost[id]+h[u]-h[v];
                        if(nd<dist[v]-1e-12){ dist[v]=nd; pe[v]=id; hpush(nd,v); }
                    }
                }
            }
            if(double.IsPositiveInfinity(dist[t])) break;
            for(int i=0;i<n;i++) if(!double.IsPositiveInfinity(dist[i])) h[i]+=dist[i];
            double f=double.PositiveInfinity;
            for(int v=t; v!=s; ){ int id=pe[v]; if(cap[id]<f) f=cap[id]; v=to[id^1]; }
            for(int v=t; v!=s; ){ int id=pe[v]; cap[id]-=f; cap[id^1]+=f; totalCost+=f*cost[id]; v=to[id^1]; }
            totalFlow+=f; augments++;
        }
        return totalCost;
    }
}

public static class Runner
{
    static Dictionary<string,double[]> D = new Dictionary<string,double[]>();
    static int N,M,P;
    static double[] G(string k){ return D[k]; }

    public static string Run(string modelPath){
        var inv=CultureInfo.InvariantCulture;
        foreach(var line in File.ReadAllLines(modelPath)){
            var sp=line.Split(new[]{' '},StringSplitOptions.RemoveEmptyEntries);
            if(sp.Length==0) continue;
            string tag=sp[0];
            if(tag=="N"){ N=int.Parse(sp[1]); continue; }
            if(tag=="M"){ M=int.Parse(sp[1]); continue; }
            if(tag=="P"){ P=int.Parse(sp[1]); continue; }
            var arr=new double[sp.Length-1];
            for(int i=1;i<sp.Length;i++) arr[i-1]=double.Parse(sp[i],inv);
            D[tag]=arr;
        }
        var demand=G("DEMAND"); var initS=G("INITS"); var initD=G("INITD");
        var contract=G("CONTRACT"); var price=G("PRICE");
        var percMin=G("PERCMIN"); var percMax=G("PERCMAX");
        var supMin=G("SUPINVMIN"); var supCap=G("SUPINVCAP");
        var demMin=G("DEMINVMIN"); var demCap=G("DEMINVCAP");
        var trans=G("TRANS"); var shipMin=G("SHIPMIN"); var shipMax=G("SHIPMAX");

        int PN=P*N, PM=P*M;
        // node ids
        int baseS=0, baseD=PN, baseSI=PN+PM, baseDI=PN+PM+PN, R=2*PN+2*PM, SS=R+1, TT=R+2, NN=R+3;
        Func<int,int,int> Sid=(p,i)=>baseS+p*N+i;
        Func<int,int,int> Did=(p,j)=>baseD+p*M+j;
        Func<int,int,int> SIid=(p,i)=>baseSI+p*N+i;
        Func<int,int,int> DIid=(p,j)=>baseDI+p*M+j;

        double BIG=1e11;
        double[] b=new double[NN];
        double offset=0;
        var mcf=new MCF(NN);
        var issues=new List<string>();

        Action<int,int,double,double,double> addLB=(u,v,lo,hi,c)=>{
            if(hi<lo-1e-9){ issues.Add("bound lo>hi ("+lo.ToString("F3")+">"+hi.ToString("F3")+")"); double tmp=hi; hi=lo; lo=tmp; }
            double capv=hi-lo; if(capv<0) capv=0;
            if(capv>0) mcf.AddArc(u,v,capv,c);
            b[u]-=lo; b[v]+=lo; offset+=lo*c;
        };

        for(int p=0;p<P;p++) for(int i=0;i<N;i++){
            int k=p*N+i;
            double c=contract[k];
            double lo=c*percMin[k], hi=c*percMax[k];
            if(c<=0){ lo=0; hi=0; }
            addLB(R, Sid(p,i), lo, hi, price[k]);              // purchase
            mcf.AddArc(Sid(p,i), SIid(p,i), BIG, 0);           // s_inj
            mcf.AddArc(SIid(p,i), Sid(p,i), BIG, 0);           // s_wd
            int nxt = (p<P-1)? SIid(p+1,i) : R;
            addLB(SIid(p,i), nxt, supMin[k], supCap[k], 0);    // supply inventory carry
        }
        for(int p=0;p<P;p++) for(int j=0;j<M;j++){
            int k=p*M+j;
            mcf.AddArc(Did(p,j), DIid(p,j), BIG, 0);           // d_inj
            mcf.AddArc(DIid(p,j), Did(p,j), BIG, 0);           // d_wd
            int nxt = (p<P-1)? DIid(p+1,j) : R;
            addLB(DIid(p,j), nxt, demMin[k], demCap[k], 0);    // demand inventory carry
            b[Did(p,j)] += -demand[k];                         // demand sink
        }
        for(int p=0;p<P;p++) for(int i=0;i<N;i++) for(int j=0;j<M;j++){
            int k=(p*N+i)*M+j;
            double lo=shipMin[k], hi=shipMax[k];
            if(hi<=0 && lo<=0) continue;
            addLB(Sid(p,i), Did(p,j), lo, hi, trans[k]);
        }
        // base node supplies: initial inventory enters at period-1 inventory nodes; R sources net (demand - init)
        double sInitS=0, sInitD=0, sDem=0;
        for(int i=0;i<N;i++){ b[SIid(0,i)] += initS[i]; sInitS+=initS[i]; }
        for(int j=0;j<M;j++){ b[DIid(0,j)] += initD[j]; sInitD+=initD[j]; }
        for(int k=0;k<PM;k++) sDem+=demand[k];
        b[R] += (sDem - sInitS - sInitD);

        // super source/sink
        double need=0;
        for(int v=0; v<=R; v++){
            if(b[v]>1e-9){ mcf.AddArc(SS, v, b[v], 0); need+=b[v]; }
            else if(b[v]<-1e-9){ mcf.AddArc(v, TT, -b[v], 0); }
        }
        double fcost=mcf.Solve(SS,TT);
        double flow=mcf.totalFlow;
        bool feasible = Math.Abs(flow-need) < 1e-4*(1+need);
        double obj=offset+fcost;
        double tSupCap=0,tDemCap=0,tSupMin=0,tDemMin=0,tPercMin=0,tPercMax=0,tContract=0,minPrice=1e18,maxPrice=-1e18,minTrans=1e18,maxTrans=-1e18;
        for(int k=0;k<PN;k++){ tSupCap+=supCap[k]; tSupMin+=supMin[k]; }
        for(int k=0;k<PM;k++){ tDemCap+=demCap[k]; tDemMin+=demMin[k]; }
        for(int k=0;k<PN;k++){ tPercMin+=percMin[k]; tPercMax+=percMax[k]; tContract+=contract[k]; if(price[k]<minPrice)minPrice=price[k]; if(price[k]>maxPrice)maxPrice=price[k]; }
        for(int k=0;k<PN*M;k++){ if(trans[k]<minTrans)minTrans=trans[k]; if(trans[k]>maxTrans)maxTrans=trans[k]; }
        string res = "N="+N+" M="+M+" P="+P+" nodes="+NN+"\n";
        res += "need="+need.ToString("F4",inv)+" flow="+flow.ToString("F4",inv)+" feasible="+feasible+"\n";
        res += "offset="+offset.ToString("F4",inv)+" flowCost="+fcost.ToString("F4",inv)+"\n";
        res += "OBJECTIVE="+obj.ToString("F2",inv)+"\n";
        res += "DIAG tSupCap="+tSupCap.ToString("F1",inv)+" tDemCap="+tDemCap.ToString("F1",inv)+" tSupMin="+tSupMin.ToString("F1",inv)+" tDemMin="+tDemMin.ToString("F1",inv)+"\n";
        res += "DIAG tContract="+tContract.ToString("F1",inv)+" tPercMin="+tPercMin.ToString("F3",inv)+" tPercMax="+tPercMax.ToString("F3",inv)+" price=["+minPrice.ToString("F2",inv)+","+maxPrice.ToString("F2",inv)+"] trans=["+minTrans.ToString("F2",inv)+","+maxTrans.ToString("F2",inv)+"]\n";
        res += "DIAG b[R]="+b[R].ToString("F4",inv)+" augments="+mcf.augments+"\n";
        if(issues.Count>0) res += "ISSUES: "+string.Join("; ", issues.ToArray())+"\n";
        return res;
    }
}
'@
Add-Type -TypeDefinition $cs -Language CSharp
$sw=[System.Diagnostics.Stopwatch]::StartNew()
$out=[Runner]::Run($Model)
$sw.Stop()
$out += "elapsed ms = " + $sw.ElapsedMilliseconds + "`n"
$resPath = [System.IO.Path]::ChangeExtension($Model, '.result.txt')
[System.IO.File]::WriteAllText($resPath, $out)
Write-Host $out
Write-Host ("RESULT written to " + $resPath)
