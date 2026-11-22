import csv,math,numpy as np,openpyxl,os,statistics,sys,threading,time
from fractions import Fraction
from openpyxl.chart import Reference,ScatterChart,Series
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.layout import Layout,ManualLayout
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker,TwoCellAnchor
from openpyxl.drawing.text import CharacterProperties,Font as DrawingFont,Paragraph,ParagraphProperties,RegularTextRun
from openpyxl.styles import Alignment,Border,Font,PatternFill,Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension
from openpyxl.worksheet.formula import ArrayFormula
GreenAnsi="\033[38;2;48;209;88m"
BlueAnsi="\033[38;2;56;189;248m"
DimAnsi="\033[38;2;110;110;115m"
BoldAnsi="\033[1m"
ResetAnsi="\033[0m"
SheetOrder=["Task0.Q4","Task0.Q5","Task0.Q6","Task1.Q1","Task1.Q2"]
Seed=int(os.environ.get("NH_SEED",2026))
Rng=np.random.default_rng(Seed)
ChunkArrows=5000000
ChunkCells=4000000
def SeedRng(StepId):
    global Rng
    Rng=np.random.default_rng([Seed,StepId])
def SetupConsole():
    os.system("")
    if hasattr(sys.stdout,"reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
class EphemeralMemeLoader:
    def __init__(self,TrialsCount):
        self.TrialsCount=TrialsCount
        self.StopEvent=threading.Event()
        self.Thread=threading.Thread(target=self._Animate,daemon=True)
        Enc=(getattr(sys.stdout,"encoding",None) or "").lower()
        self.UseUnicode="utf" in Enc
    def _Animate(self):
        if os.name=="nt":
            os.system("")
        if self.UseUnicode:
            TL,TR,BL,BR,H,V="╭","╮","╰","╯","─","│"
            SpinnerFrames=("⠋","⠙","⠹","⠸","⠼","⠴","⠦","⠧","⠇","⠏")
            Branch="└─"
        else:
            TL,TR,BL,BR,H,V="+","+","+","+","-","|"
            SpinnerFrames=("|","/","-","\\")
            Branch="`-"
        Quips=[
            f"Hold on bro, running {self.TrialsCount:,} MC trials per group size :)",
            "Borrowing more RAM from Sam Altman..."
        ]
        BoxWidth=66
        WaveWidth=54
        WaveRows=5
        QuipWidth=BoxWidth-9
        TotalLines=WaveRows+3
        DotW=WaveWidth*2
        DotH=WaveRows*4
        AxisX=0
        AxisY=DotH-1
        PlotW=DotW-1-AxisX
        PlotH=AxisY-1
        BrailleBits=((0x01,0x08),(0x02,0x10),(0x04,0x20),(0x40,0x80))
        BorderBlue="\033[38;2;32;112;214m"
        TitleBlue="\033[1;38;2;56;189;248m"
        SpinGreen="\033[1;38;2;0;245;135m"
        TimeGreen="\033[38;2;48;209;88m"
        QuipBlue="\033[38;2;125;190;250m"
        TierColors=(
            "",
            "\033[38;2;38;92;156m",
            "\033[38;2;0;175;255m",
            "\033[38;2;0;245;135m",
            "\033[1;38;2;0;255;215m"
        )
        StartTime=time.time()
        Tick=0
        FirstDraw=True
        sys.stdout.write("\033[?25l")
        sys.stdout.flush()
        try:
            while not self.StopEvent.is_set():
                Elapsed=time.time()-StartTime
                Spin=SpinnerFrames[Tick%len(SpinnerFrames)]
                TimeTag=f"[{Elapsed:4.1f}s]"
                FillLen=max(1,BoxWidth-37-len(TimeTag))
                Line1=f"{BorderBlue}{TL}{H}{ResetAnsi}{SpinGreen}{Spin}{ResetAnsi} {TitleBlue}Monte Carlo Collision Sweeep{ResetAnsi} {BorderBlue}{H*FillLen}{ResetAnsi} {TimeGreen}{TimeTag}{ResetAnsi} {BorderBlue}{H}{TR}{ResetAnsi}"
                MaskGrid=[[0]*WaveWidth for _ in range(WaveRows)]
                TierGrid=[[0]*WaveWidth for _ in range(WaveRows)]
                for Py in range(DotH):
                    CellR=Py>>2
                    MaskGrid[CellR][0]|=BrailleBits[Py&3][AxisX&1]
                    TierGrid[CellR][0]=1
                AxisRow=AxisY>>2
                AxisBit=AxisY&3
                for Px in range(AxisX,DotW):
                    CellC=Px>>1
                    MaskGrid[AxisRow][CellC]|=BrailleBits[AxisBit][Px&1]
                    TierGrid[AxisRow][CellC]=1
                TierGrid[AxisRow][0]=4
                Phase=0.24*Tick
                StepsX=PlotW*3
                for SIdx in range(StepsX):
                    u=SIdx/(StepsX-1)
                    Px=AxisX+1+min(PlotW-1,int(round(u*(PlotW-1))))
                    RawOsc=0.5+0.34*math.sin(4.0*math.pi*u-Phase)+0.16*math.cos(7.5*math.pi*u+0.65*Phase)
                    Env=0.35+0.65*(0.5+0.5*math.sin(2.0*math.pi*u-0.45*Phase))
                    YNorm=max(0.03,min(1.0,Env*RawOsc))
                    Py=max(0,min(PlotH,int(round(PlotH*(1.0-YNorm)))))
                    CellR=Py>>2
                    CellC=Px>>1
                    MaskGrid[CellR][CellC]|=BrailleBits[Py&3][Px&1]
                    Tier=4 if YNorm>0.78 else (3 if YNorm>0.45 else 2)
                    if Tier>TierGrid[CellR][CellC]:
                        TierGrid[CellR][CellC]=Tier
                WaveLines=[]
                for RowIdx in range(WaveRows):
                    RowBuf=[]
                    LastAnsi=""
                    RowMasks=MaskGrid[RowIdx]
                    RowTiers=TierGrid[RowIdx]
                    for ColIdx in range(WaveWidth):
                        Mask=RowMasks[ColIdx]
                        if Mask==0:
                            if LastAnsi:
                                RowBuf.append(ResetAnsi)
                                LastAnsi=""
                            RowBuf.append(" ")
                        else:
                            CurAnsi=TierColors[RowTiers[ColIdx]]
                            if CurAnsi!=LastAnsi:
                                RowBuf.append(CurAnsi)
                                LastAnsi=CurAnsi
                            if self.UseUnicode:
                                RowBuf.append(chr(0x2800|Mask))
                            else:
                                if ColIdx==0 and RowIdx==WaveRows-1:
                                    RowBuf.append("+")
                                elif ColIdx==0:
                                    RowBuf.append("|")
                                elif RowIdx==WaveRows-1:
                                    RowBuf.append("-")
                                else:
                                    RowBuf.append("*")
                    if LastAnsi:
                        RowBuf.append(ResetAnsi)
                    WaveLines.append(f"{BorderBlue}{V}{ResetAnsi}     {''.join(RowBuf)}     {BorderBlue}{V}{ResetAnsi}")
                Quip=Quips[(Tick//55)%len(Quips)]
                TrimmedQuip=Quip if len(Quip)<=QuipWidth else Quip[:QuipWidth-3]+"..."
                LineQuip=f"{BorderBlue}{V}{ResetAnsi}  {TimeGreen}{Branch}{ResetAnsi} {QuipBlue}{TrimmedQuip.ljust(QuipWidth)}{ResetAnsi}  {BorderBlue}{V}{ResetAnsi}"
                LineBottom=f"{BorderBlue}{BL}{H*(BoxWidth-2)}{BR}{ResetAnsi}"
                Block="\n".join([Line1]+WaveLines+[LineQuip,LineBottom])
                if not FirstDraw:
                    sys.stdout.write(f"\033[{TotalLines-1}A\r")
                sys.stdout.write(f"\033[J{Block}")
                sys.stdout.flush()
                FirstDraw=False
                Tick+=1
                time.sleep(0.055)
        finally:
            if not FirstDraw:
                sys.stdout.write(f"\033[{TotalLines-1}A\r\033[J")
            sys.stdout.write("\033[?25h")
            sys.stdout.flush()
    def __enter__(self):
        self.Thread.start()
        return self
    def __exit__(self,ExcType,ExcVal,ExcTb):
        self.StopEvent.set()
        self.Thread.join()
def ArcherySimulation(ArrowTally,SideLen,r,CenterX=0.0,CenterY=0.0):
    if ArrowTally<=0 or SideLen<=0 or r<=0:
        raise ValueError("Bro, sorry to say, but arrow counts, side length & a radius are always (+)ve in our universe :)")
    HalfSide=SideLen/2.0
    if abs(CenterX)+r>HalfSide or abs(CenterY)+r>HalfSide:
        raise ValueError("Yoo, your target circle just escaped the backboard. Are we playing archery or inventing a whole new sport :D")
    Hits=0
    rsq=r**2
    Remaining=ArrowTally
    while Remaining>0:
        Batch=min(Remaining,ChunkArrows)
        x=Rng.uniform(-HalfSide,HalfSide,Batch)
        y=Rng.uniform(-HalfSide,HalfSide,Batch)
        Hits+=int(np.count_nonzero((x-CenterX)**2+(y-CenterY)**2<=rsq))
        Remaining-=Batch
    return Hits,ArrowTally-Hits
def HitProbability(Hits,ArrowTally,SideLen,r):
    if ArrowTally<=0 or SideLen<=0 or r<=0 or Hits<0 or Hits>ArrowTally:
        raise ValueError("Hold up bro, those stats don't add up in our geometry! Check your hits, arrow tally & dimensions :)")
    EmpProb=Hits/ArrowTally
    TheoProb=(math.pi*(r**2))/(SideLen**2)
    return EmpProb,TheoProb
def EstimatePi(Hits,ArrowTally,SideLen,r):
    if ArrowTally<=0 or SideLen<=0 or r<=0 or Hits<0 or Hits>ArrowTally:
        raise ValueError("Actually, I can't estimate Pi from impossible shot counts or non-(+)ve values :)")
    if r>(SideLen/2.0):
        raise ValueError("Yo, that target circle is bigger than the backboard itself! Keep r<=SideLen/2 :)")
    PiHat=(Hits/ArrowTally)*((SideLen**2)/(r**2))
    AbsError=abs(PiHat-math.pi)
    return PiHat,AbsError
def TheoPiSE(ArrowTally,SideLen,r):
    if ArrowTally<=0 or SideLen<=0 or r<=0 or r>(SideLen/2.0):
        raise ValueError("Buddy, I can't compute a standard error from impossible arrow counts or geometry :)")
    HitProb=(math.pi*(r**2))/(SideLen**2)
    return ((SideLen**2)/(r**2))*math.sqrt(HitProb*(1.0-HitProb)/ArrowTally)
def CountUniqueBirthdays(GroupSize=23,DaysInYear=365):
    if GroupSize>DaysInYear:
        return 0
    return math.perm(DaysInYear,GroupSize)
def CountTotalBirthdays(GroupSize=23,DaysInYear=365):
    return DaysInYear**GroupSize
def ExactBirthdayProb(GroupSize=23,DaysInYear=365):
    UniqueWays=CountUniqueBirthdays(GroupSize,DaysInYear)
    TotalWays=CountTotalBirthdays(GroupSize,DaysInYear)
    NoMatchFrac=Fraction(UniqueWays,TotalWays)
    ProbNoMatch=float(NoMatchFrac)
    ProbAtLeastOne=float(1-NoMatchFrac)
    return {"GroupSize":GroupSize,"DaysInYear":DaysInYear,"UniqueWays":UniqueWays,"TotalWays":TotalWays,"ProbNoMatch":ProbNoMatch,"ProbAtLeastOne":ProbAtLeastOne}
def SimulateBirthdayTrials(GroupSize=23,Trials=500,DaysInYear=365,KeepLogs=True):
    if GroupSize<=0 or Trials<=0 or DaysInYear<=0:
        raise ValueError("Bro, group size & trials are always (+)ve in our universe :)")
    BatchTrials=max(1,ChunkCells//GroupSize)
    MatchFlags=np.zeros(Trials,dtype=np.int8)
    for Start in range(0,Trials,BatchTrials):
        Stop=min(Start+BatchTrials,Trials)
        Bdays=np.sort(Rng.integers(1,DaysInYear+1,size=(Stop-Start,GroupSize)),axis=1)
        MatchFlags[Start:Stop]=(Bdays[:,1:]==Bdays[:,:-1]).any(axis=1)
    CumMatches=np.cumsum(MatchFlags)
    MatchCount=int(CumMatches[-1])
    TrialLogs=[{"TrialNum":TrialIdx,"HasMatch":int(MatchFlags[TrialIdx]),"CumMatches":int(CumMatches[TrialIdx]),"RunningProb":int(CumMatches[TrialIdx])/(TrialIdx+1)} for TrialIdx in range(Trials)] if KeepLogs else []
    EmpProb=MatchCount/Trials
    StdErr=math.sqrt((EmpProb*(1.0-EmpProb))/Trials)
    ZVal=1.96
    WilsonDen=1.0+(ZVal**2)/Trials
    WilsonMid=(EmpProb+(ZVal**2)/(2.0*Trials))/WilsonDen
    WilsonHalf=ZVal*math.sqrt((EmpProb*(1.0-EmpProb))/Trials+(ZVal**2)/(4.0*Trials**2))/WilsonDen
    CiLow=max(0.0,WilsonMid-WilsonHalf)
    CiHigh=min(1.0,WilsonMid+WilsonHalf)
    return {"GroupSize":GroupSize,"Trials":Trials,"DaysInYear":DaysInYear,"MatchCount":MatchCount,"UniqueCount":Trials-MatchCount,"EmpProb":EmpProb,"StdErr":StdErr,"CiLow":CiLow,"CiHigh":CiHigh,"TrialLogs":TrialLogs}
def FindThresholdAndSweep(Trials=100000,TargetProb=0.5,DaysInYear=365):
    if Trials<=0 or DaysInYear<=0 or not (0.0<TargetProb<1.0):
        raise ValueError("Trials & days must be (+)ve, and target probability must sit between 0 & 1 :)")
    ExactMinGroup=None
    SimMinGroup=None
    SimResolved=False
    PrevCiHigh=None
    SweepLogs=[]
    CurGroup=1
    SweepLimit=None
    while True:
        ExactInfo=ExactBirthdayProb(CurGroup,DaysInYear)
        SimInfo=SimulateBirthdayTrials(CurGroup,Trials,DaysInYear,False)
        ExactProb=ExactInfo["ProbAtLeastOne"]
        EmpProb=SimInfo["EmpProb"]
        if ExactMinGroup is None and ExactProb>TargetProb:
            ExactMinGroup=CurGroup
        if SimMinGroup is None and SimInfo["CiLow"]>TargetProb:
            SimMinGroup=CurGroup
            SimResolved=PrevCiHigh is not None and PrevCiHigh<=TargetProb
        PrevCiHigh=SimInfo["CiHigh"]
        SweepLogs.append({"GroupSize":CurGroup,"MatchCount":SimInfo["MatchCount"],"Trials":Trials,"EmpProb":EmpProb,"ExactProb":ExactProb,"AbsError":abs(EmpProb-ExactProb),"StdErr":SimInfo["StdErr"],"CiLow":SimInfo["CiLow"],"CiHigh":SimInfo["CiHigh"],"ExceedsTarget":1 if ExactProb>TargetProb else 0})
        if ExactMinGroup is not None and SimMinGroup is not None and SweepLimit is None:
            SweepLimit=max(ExactMinGroup,SimMinGroup)*2
        if (SweepLimit is not None and CurGroup>=SweepLimit) or CurGroup>=DaysInYear:
            break
        CurGroup+=1
    return {"MaxGroupSize":CurGroup,"Trials":Trials,"TargetProb":TargetProb,"DaysInYear":DaysInYear,"ExactMinGroup":ExactMinGroup,"SimMinGroup":SimMinGroup,"SimResolved":SimResolved,"SweepLogs":SweepLogs}
def FormatShortN(n):
    if n%1000000==0:
        return f"{n//1000000}M"
    if n%1000==0:
        return f"{n//1000}K"
    return str(n)
def ParseSingleCount(RawStr):
    Clean=RawStr.strip().upper()
    if not Clean or "," in Clean:
        raise ValueError("Single count required")
    Mult=1000 if Clean.endswith("K") else (1000000 if Clean.endswith("M") else 1)
    NumPart=Clean[:-1] if Mult>1 else Clean
    return int(NumPart)*Mult
def RecordResultsCsv(TrialData,FileName="T0.Q3.csv",ResetFile=False):
    if not TrialData:
        raise ValueError("Buddy, there's 0 simulation data to record here ah! Let's run a simulation first :)")
    Mode="w" if ResetFile else "a"
    WriteHeader=ResetFile or not os.path.exists(FileName) or os.path.getsize(FileName)==0
    with open(FileName,Mode,newline="",encoding="utf-8") as CsvFile:
        Writer=csv.writer(CsvFile)
        if WriteHeader:
            Writer.writerow(["TrialsLabel","TrialsN","Hits","Failures","EmpProb","TheoProb","EstPi","AbsError","Seed"])
        Writer.writerow([FormatShortN(TrialData["Trials"]),TrialData["Trials"],TrialData["Hits"],TrialData["Failures"],f"{TrialData['EmpProb']:.6f}",f"{TrialData['TheoProb']:.6f}",f"{TrialData['EstPi']:.6f}",f"{TrialData['AbsError']:.6f}",Seed])
    return FileName
def LoadSdByN(CsvFile):
    Grouped={}
    with open(CsvFile,"r",newline="",encoding="utf-8") as FileObj:
        for RowItem in csv.DictReader(FileObj):
            Grouped.setdefault(int(RowItem["TrialsN"]),[]).append(float(RowItem["EstPi"]))
    return {n:statistics.stdev(Vals) for n,Vals in Grouped.items() if len(Vals)>1}
def RunRepeatedBatch(TrialCounts=(1000,10000,100000,1000000),Repeats=10,SideLen=2.0,r=1.0,Ox=0.0,Oy=0.0,CsvFile="T0.Q5.csv",ShowProb=False):
    if Repeats<=0:
        raise ValueError("Bro, repetition count has to be at least 1 :)")
    BatchRecords=[]
    SdList=[]
    NList=[]
    for n in TrialCounts:
        Label=FormatShortN(n)
        PiRuns=[]
        ProbRuns=[]
        for RunIdx in range(Repeats):
            Hits,Failures=ArcherySimulation(n,SideLen,r,Ox,Oy)
            EmpProb,TheoProb=HitProbability(Hits,n,SideLen,r)
            PiHat,AbsError=EstimatePi(Hits,n,SideLen,r)
            PiRuns.append(PiHat)
            ProbRuns.append(EmpProb)
            BatchRecords.append({"TrialsLabel":Label,"TrialsN":n,"RunNumber":RunIdx,"Hits":Hits,"Failures":Failures,"EmpProb":EmpProb,"EstPi":PiHat})
        MeanVal=statistics.mean(PiRuns)
        MedianVal=statistics.median(PiRuns)
        MeanProb=statistics.mean(ProbRuns)
        SdVal=statistics.stdev(PiRuns) if len(PiRuns)>1 else 0.0
        TheoSe=TheoPiSE(n,SideLen,r)
        SdList.append(SdVal)
        NList.append(n)
        ModesList=statistics.multimode(PiRuns)
        if len(ModesList)<len(PiRuns):
            ModeText=" / ".join(f"{ModeItem:.6f}" for ModeItem in ModesList[:3])+(f" (+{len(ModesList)-3} more)" if len(ModesList)>3 else "")+f" (x{PiRuns.count(ModesList[0])}{' each' if len(ModesList)>1 else ''})"
        else:
            ModeText="No Repeat"
        StatText=f"Mean Pi: {MeanVal:.6f} | Median Pi: {MedianVal:.6f} | Mode Pi: {ModeText} | SD: {SdVal:.6f} | Theo. SE: {TheoSe:.6f}"
        if ShowProb:
            print(f"{Label} arrows in {Repeats} runs -> {StatText} | EmpProb: {MeanProb:.6f} ({MeanProb*100:.2f}%) | TheoProb: {TheoProb:.6f} ({TheoProb*100:.2f}%)")
        else:
            print(f"{Label} arrows in {Repeats} runs -> {StatText}")
    if Repeats>1 and len(NList)>1 and all(SdItem>0 for SdItem in SdList):
        Slope=float(np.polyfit(np.log10(NList),np.log10(SdList),1)[0])
    with open(CsvFile,"w",newline="",encoding="utf-8") as FileObj:
        Writer=csv.writer(FileObj)
        Writer.writerow(["TrialsLabel","TrialsN","RunNumber","Hits","Failures","EmpProb","EstPi","Seed"])
        for Item in BatchRecords:
            Writer.writerow([Item["TrialsLabel"],Item["TrialsN"],Item["RunNumber"],Item["Hits"],Item["Failures"],f"{Item['EmpProb']:.6f}",f"{Item['EstPi']:.6f}",Seed])
    return CsvFile
def RecordQ1Csv(SimData,ExactProb,FileName="T1.Q1.csv"):
    if not SimData or not SimData.get("TrialLogs"):
        raise ValueError("Bro, there's 0 simulation data to record here! Let's run Q1 first :)")
    with open(FileName,"w",newline="",encoding="utf-8") as CsvFile:
        Writer=csv.writer(CsvFile)
        Writer.writerow(["TrialIndex","GroupSize","HasMatch","CumMatches","RunningEmpProb","ExactTheoProb","AbsError","Seed"])
        for Item in SimData["TrialLogs"]:
            Writer.writerow([Item["TrialNum"],SimData["GroupSize"],Item["HasMatch"],Item["CumMatches"],f"{Item['RunningProb']:.6f}",f"{ExactProb:.6f}",f"{abs(Item['RunningProb']-ExactProb):.6f}",Seed])
    return FileName
def RecordQ2Csv(SweepData,FileName="T1.Q2.csv"):
    if not SweepData or not SweepData.get("SweepLogs"):
        raise ValueError("Bro, there's 0 sweep data to record here! Run Q2 first :)")
    with open(FileName,"w",newline="",encoding="utf-8") as CsvFile:
        Writer=csv.writer(CsvFile)
        Writer.writerow(["GroupSize","SharedMatches","Trials","EmpiricalProb","ExactTheoProb","AbsError","StdErr","Ci95Low","Ci95High","TargetThreshold","Seed"])
        for Item in SweepData["SweepLogs"]:
            Writer.writerow([Item["GroupSize"],Item["MatchCount"],Item["Trials"],f"{Item['EmpProb']:.6f}",f"{Item['ExactProb']:.6f}",f"{Item['AbsError']:.6f}",f"{Item['StdErr']:.6f}",f"{Item['CiLow']:.6f}",f"{Item['CiHigh']:.6f}",f"{SweepData['TargetProb']:.2f}",Seed])
    return FileName
def MakeChartTextStyle(HexColor="CBD5E1",SizePt=9.5,IsBold=False):
    CharProps=CharacterProperties(sz=int(SizePt*100),b=IsBold,solidFill=HexColor,latin=DrawingFont(typeface="Segoe UI"))
    ParaProps=ParagraphProperties(defRPr=CharProps)
    return RichText(p=[Paragraph(pPr=ParaProps,endParaRPr=CharProps)])
def SetChartTitleStyle(TitleObj,TextStr,HexColor="F5F5F7",SizePt=11.5,IsBold=True):
    CharProps=CharacterProperties(sz=int(SizePt*100),b=IsBold,solidFill=HexColor,latin=DrawingFont(typeface="Segoe UI"))
    ParaProps=ParagraphProperties(defRPr=CharProps)
    Run=RegularTextRun(t=TextStr,rPr=CharProps)
    TitleObj.tx.rich=RichText(p=[Paragraph(pPr=ParaProps,r=[Run],endParaRPr=CharProps)])
def LoadOrInitWorkbook(ExcelFile,SheetName):
    if os.path.exists(ExcelFile):
        Wb=openpyxl.load_workbook(ExcelFile)
        if SheetName in Wb.sheetnames:
            del Wb[SheetName]
        for ExistingWs in Wb.worksheets:
            for ExistingChart in ExistingWs._charts:
                ExistingChart.plot_area.graphicalProperties=GraphicalProperties(noFill=True,ln=LineProperties(noFill=True))
        Ws=Wb.create_sheet(title=SheetName)
    else:
        Wb=openpyxl.Workbook()
        Ws=Wb.active
        Ws.title=SheetName
    return Wb,Ws
def SaveWorkbookOrdered(Wb,ExcelFile):
    Wb._sheets.sort(key=lambda Ws:SheetOrder.index(Ws.title) if Ws.title in SheetOrder else len(SheetOrder))
    while True:
        try:
            Wb.save(ExcelFile)
            return ExcelFile
        except PermissionError:
            input(f"Buddy, close '{ExcelFile}' in Excel first, then press [Enter] to retry :D ")
def BuildQ4Sheet(Wb,CsvFile="T0.Q3.csv",SheetName="Task0.Q4"):
    if not os.path.exists(CsvFile) or os.path.getsize(CsvFile)==0:
        raise ValueError(f"Bro, {CsvFile} is missing or empty! Let's record Q3 trials before exporting to Excel :)")
    with open(CsvFile,"r",newline="",encoding="utf-8") as FileObj:
        RowsData=list(csv.DictReader(FileObj))
    if not RowsData:
        raise ValueError(f"Bro, there's 0 trial rows inside {CsvFile} to plot in Excel :)")
    if SheetName in Wb.sheetnames:
        del Wb[SheetName]
    Ws=Wb.create_sheet(title=SheetName)
    Ws.views.sheetView[0].showGridLines=False
    Ws.sheet_properties.tabColor="30D158"
    Ws.page_setup.orientation=Ws.ORIENTATION_LANDSCAPE
    Ws.page_setup.paperSize=Ws.PAPERSIZE_A4
    Ws.sheet_properties.pageSetUpPr.fitToPage=True
    Ws.page_setup.fitToWidth=1
    Ws.page_setup.fitToHeight=1
    CanvasHex="000000"
    CardHex="1C1C1E"
    LineHex="2C2C2E"
    RuleHex="3A3A3C"
    AccentHex="30D158"
    BlueHex="38BDF8"
    TextHex="F5F5F7"
    SoftHex="AEAEB2"
    MutedHex="8E8E93"
    DarkCanvas=PatternFill(start_color=CanvasHex,end_color=CanvasHex,fill_type="solid")
    CardFill=PatternFill(start_color=CardHex,end_color=CardHex,fill_type="solid")
    HeaderRow=6
    FirstData=HeaderRow+1
    MaxRow=HeaderRow+len(RowsData)
    ChartTop=MaxRow+2
    ChartRows=18
    LastRow=ChartTop+ChartRows+1
    for RIdx in range(1,LastRow+2):
        for CIdx in range(1,8):
            Ws.cell(row=RIdx,column=CIdx).fill=DarkCanvas
    ColWidths=[4,16,18,18,18,18,4]
    for Offset,Width in enumerate(ColWidths):
        ColLetter=get_column_letter(Offset+1)
        Ws.column_dimensions[ColLetter].width=Width
        Ws.column_dimensions[ColLetter].fill=DarkCanvas
    RestDim=ColumnDimension(Ws,index="H",min=8,max=16384,width=9)
    RestDim.fill=DarkCanvas
    Ws.column_dimensions["H"]=RestDim
    for RIdx,Height in {1:14,2:18,3:34,4:20,5:14}.items():
        Ws.row_dimensions[RIdx].height=Height
    Ws["B2"]="Q4  \u00b7  Convergence Analysis"
    Ws["B2"].font=Font(name="Segoe UI",size=9,bold=True,color=AccentHex)
    Ws["B3"]="PUSL2018 Term Project: Task 0"
    Ws["B3"].font=Font(name="Segoe UI",size=22,bold=True,color=TextHex)
    Ws["B4"]=f"2 m \u00d7 2 m square backboard   \u00b7   Target radius = 1 m   \u00b7   Center (0, 0)   \u00b7   Exact \u03c0 = {math.pi:.6f}   \u00b7   Seed = {Seed}"
    Ws["B4"].font=Font(name="Segoe UI",size=10,color=MutedHex)
    for RIdx in (2,3,4):
        Ws.merge_cells(start_row=RIdx,start_column=2,end_row=RIdx,end_column=6)
        Ws.cell(row=RIdx,column=2).alignment=Alignment(horizontal="left",vertical="center")
    Headers=["Label","Trials (N)","Estimated \u03c0","Exact \u03c0","Abs. Error"]
    HeaderFont=Font(name="Segoe UI",size=9.5,bold=True,color=MutedHex)
    DataFont=Font(name="Segoe UI",size=10.5,color=TextHex)
    AccentDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=AccentHex)
    BlueDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=BlueHex)
    SubtleLine=Side(border_style="thin",color=LineHex)
    HeaderLine=Side(border_style="thin",color=RuleHex)
    EndLine=Side(border_style="thin",color=CardHex)
    Ws.row_dimensions[HeaderRow].height=30
    for Offset,Title in enumerate(Headers):
        ColIdx=Offset+2
        Cell=Ws.cell(row=HeaderRow,column=ColIdx,value=Title)
        Cell.fill=CardFill
        Cell.font=HeaderFont
        Cell.border=Border(bottom=HeaderLine)
        Cell.alignment=Alignment(horizontal="left" if Offset==0 else "right",vertical="center",indent=1)
    for Idx,RowItem in enumerate(RowsData,start=FirstData):
        TrialsN=int(RowItem["TrialsN"])
        EstVal=float(RowItem["EstPi"])
        RowVals=[RowItem["TrialsLabel"],TrialsN,EstVal,"=PI()",f"=ABS(D{Idx}-E{Idx})"]
        Ws.row_dimensions[Idx].height=30
        IsLast=(Idx==MaxRow)
        for Offset,Val in enumerate(RowVals):
            ColIdx=Offset+2
            Cell=Ws.cell(row=Idx,column=ColIdx,value=Val)
            Cell.fill=CardFill
            Cell.border=Border(bottom=EndLine if IsLast else SubtleLine)
            if Offset in (0,2):
                Cell.font=AccentDataFont
            elif Offset==3:
                Cell.font=BlueDataFont
            else:
                Cell.font=DataFont
            if Offset==0:
                Cell.alignment=Alignment(horizontal="left",vertical="center",indent=1)
            elif Offset==1:
                Cell.number_format="#,##0"
                Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
            else:
                Cell.number_format="0.000000"
                Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    Ws.row_dimensions[MaxRow+1].height=16
    for RIdx in range(ChartTop,LastRow):
        Ws.row_dimensions[RIdx].height=20
    Ws.row_dimensions[LastRow].height=14
    Ws.print_area=f"A1:G{LastRow}"
    NValues=[int(Item["TrialsN"]) for Item in RowsData]
    PiValues=[float(Item["EstPi"]) for Item in RowsData]+[math.pi]
    XMin=10**(math.floor(math.log10(min(NValues))))
    XMax=10**(math.ceil(math.log10(max(NValues))))
    if XMax<=XMin:
        XMax=XMin*10
    YLow=min(PiValues)
    YHigh=max(PiValues)
    YSpan=YHigh-YLow
    YStep=next((S for S in (0.0001,0.0002,0.0005,0.001,0.002,0.005,0.01,0.02,0.05,0.1,0.2,0.5,1.0) if YSpan/S<=6),2.0)
    YMin=round(math.floor((YLow-YStep/2)/YStep)*YStep,6)
    YMax=round(math.ceil((YHigh+YStep/2)/YStep)*YStep,6)
    YDecimals=max(3,len(f"{YStep:.6f}".rstrip("0").split(".")[1]))
    Chart=ScatterChart()
    Chart.style=2
    Chart.scatterStyle="lineMarker"
    Chart.roundedCorners=True
    Chart.title="Convergence of Estimated \u03c0 Vs. N (Q4)"
    SetChartTitleStyle(Chart.title,"Convergence of Estimated \u03c0 Vs. N (Q4)",TextHex,12,True)
    Chart.title.overlay=False
    Chart.legend.position="t"
    Chart.legend.overlay=False
    Chart.legend.txPr=MakeChartTextStyle(SoftHex,9.5,False)
    Chart.x_axis.title="Trials (N)  \u00b7  log\u2081\u2080 scale"
    SetChartTitleStyle(Chart.x_axis.title,"Trials (N)  \u00b7  log\u2081\u2080 scale",MutedHex,9.5,False)
    Chart.y_axis.title="Estimated \u03c0"
    SetChartTitleStyle(Chart.y_axis.title,"Estimated \u03c0",MutedHex,9.5,False)
    Chart.x_axis.title.overlay=False
    Chart.y_axis.title.overlay=False
    Chart.x_axis.txPr=MakeChartTextStyle(MutedHex,9.0,False)
    Chart.y_axis.txPr=MakeChartTextStyle(MutedHex,9.0,False)
    Chart.x_axis.scaling.logBase=10
    Chart.x_axis.scaling.min=XMin
    Chart.x_axis.scaling.max=XMax
    Chart.y_axis.scaling.min=YMin
    Chart.y_axis.scaling.max=YMax
    Chart.y_axis.majorUnit=YStep
    Chart.x_axis.number_format="#,##0"
    Chart.y_axis.number_format="0."+"0"*YDecimals
    Chart.x_axis.delete=False
    Chart.y_axis.delete=False
    Chart.x_axis.tickLblPos="low"
    Chart.y_axis.tickLblPos="nextTo"
    Chart.x_axis.majorTickMark="none"
    Chart.y_axis.majorTickMark="none"
    Chart.x_axis.minorTickMark="none"
    Chart.y_axis.minorTickMark="none"
    Chart.graphical_properties=GraphicalProperties(solidFill=CardHex,ln=LineProperties(noFill=True))
    Chart.plot_area.graphicalProperties=GraphicalProperties(noFill=True,ln=LineProperties(noFill=True))
    Chart.layout=Layout(manualLayout=ManualLayout(layoutTarget="inner",xMode="edge",yMode="edge",x=0.11,y=0.22,w=0.82,h=0.57))
    Chart.x_axis.majorGridlines=None
    Chart.y_axis.majorGridlines=ChartLines()
    Chart.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill=LineHex,w=6350))
    Chart.x_axis.spPr=GraphicalProperties(ln=LineProperties(solidFill=RuleHex,w=9525))
    Chart.y_axis.spPr=GraphicalProperties(ln=LineProperties(noFill=True))
    XValues=Reference(Ws,min_col=3,min_row=FirstData,max_row=MaxRow)
    EstPiValues=Reference(Ws,min_col=4,min_row=HeaderRow,max_row=MaxRow)
    ExactPiValues=Reference(Ws,min_col=5,min_row=HeaderRow,max_row=MaxRow)
    EstSeries=Series(EstPiValues,XValues,title_from_data=True)
    EstSeries.smooth=False
    EstSeries.marker.symbol="circle"
    EstSeries.marker.size=9
    EstSeries.marker.graphicalProperties=GraphicalProperties(solidFill=AccentHex,ln=LineProperties(solidFill=CardHex,w=19050))
    EstSeries.graphicalProperties.line.solidFill=AccentHex
    EstSeries.graphicalProperties.line.width=28575
    ExactSeries=Series(ExactPiValues,XValues,title_from_data=True)
    ExactSeries.smooth=False
    ExactSeries.marker.symbol="none"
    ExactSeries.graphicalProperties.line.solidFill=BlueHex
    ExactSeries.graphicalProperties.line.dashStyle="dash"
    ExactSeries.graphicalProperties.line.width=19050
    Chart.series.append(EstSeries)
    Chart.series.append(ExactSeries)
    Chart.anchor=TwoCellAnchor(editAs="oneCell",_from=AnchorMarker(col=1,row=ChartTop-1),to=AnchorMarker(col=6,row=ChartTop-1+ChartRows))
    Ws.add_chart(Chart)
def BuildRepeatedBatchSheet(Wb,CsvFile="T0.Q5.csv",SheetName="Task0.Q5",KickerText="Q5  \u00b7  Repeated Trials Analysis",RadiusLabel="1 m",ChartTitleText="Mean Estimated \u03c0 Across 10 Runs Vs. N (Q5)",RadiusM=1.0):
    if not os.path.exists(CsvFile) or os.path.getsize(CsvFile)==0:
        raise ValueError(f"Buddy, {CsvFile} is missing or empty! Run the repeated batch first before exporting to Excel :)")
    with open(CsvFile,"r",newline="",encoding="utf-8") as FileObj:
        RowsData=list(csv.DictReader(FileObj))
    if not RowsData:
        raise ValueError(f"Bro, there's zero trial rows inside {CsvFile} to plot in Excel ah :)")
    Grouped={}
    OrderedN=[]
    for RowItem in RowsData:
        TrialsN=int(RowItem["TrialsN"])
        if TrialsN not in Grouped:
            Grouped[TrialsN]=[]
            OrderedN.append(TrialsN)
        Grouped[TrialsN].append(float(RowItem["EstPi"]))
    OrderedN.sort()
    MaxRuns=max(len(Grouped[n]) for n in OrderedN)
    if SheetName in Wb.sheetnames:
        del Wb[SheetName]
    Ws=Wb.create_sheet(title=SheetName)
    Ws.views.sheetView[0].showGridLines=False
    Ws.sheet_properties.tabColor="30D158"
    Ws.page_setup.orientation=Ws.ORIENTATION_LANDSCAPE
    Ws.page_setup.paperSize=Ws.PAPERSIZE_A4
    Ws.sheet_properties.pageSetUpPr.fitToPage=True
    Ws.page_setup.fitToWidth=1
    Ws.page_setup.fitToHeight=1
    CanvasHex="000000"
    CardHex="1C1C1E"
    LineHex="2C2C2E"
    RuleHex="3A3A3C"
    AccentHex="30D158"
    BlueHex="38BDF8"
    TextHex="F5F5F7"
    SoftHex="AEAEB2"
    MutedHex="8E8E93"
    DarkCanvas=PatternFill(start_color=CanvasHex,end_color=CanvasHex,fill_type="solid")
    CardFill=PatternFill(start_color=CardHex,end_color=CardHex,fill_type="solid")
    HeaderRow=6
    TrialsRow=7
    FirstData=8
    LastRunRow=FirstData+MaxRuns-1
    MeanRow=LastRunRow+1
    MedianRow=LastRunRow+2
    ModeRow=LastRunRow+3
    ModeFreqRow=LastRunRow+4
    ExactRow=LastRunRow+5
    ErrRow=LastRunRow+6
    SdRow=LastRunRow+7
    SeRow=LastRunRow+8
    RatioRow=LastRunRow+9
    SeRefRow=LastRunRow+10
    SlopeRow=LastRunRow+11
    NoteRow=LastRunRow+12
    ChartTop=NoteRow+2
    ChartRows=16
    LastRow=ChartTop+ChartRows+1
    TotalCols=len(OrderedN)+2
    for RIdx in range(1,LastRow+2):
        for CIdx in range(1,TotalCols+2):
            Ws.cell(row=RIdx,column=CIdx).fill=DarkCanvas
    ColWidths=[4,26]+[18]*len(OrderedN)+[4]
    for Offset,Width in enumerate(ColWidths):
        ColLetter=get_column_letter(Offset+1)
        Ws.column_dimensions[ColLetter].width=Width
        Ws.column_dimensions[ColLetter].fill=DarkCanvas
    RestLetter=get_column_letter(TotalCols+2)
    RestDim=ColumnDimension(Ws,index=RestLetter,min=TotalCols+2,max=16384,width=9)
    RestDim.fill=DarkCanvas
    Ws.column_dimensions[RestLetter]=RestDim
    for RIdx,Height in {1:14,2:18,3:34,4:20,5:14}.items():
        Ws.row_dimensions[RIdx].height=Height
    Ws["B2"]=KickerText
    Ws["B2"].font=Font(name="Segoe UI",size=9,bold=True,color=AccentHex)
    Ws["B3"]="PUSL2018 Term Project: Task 0"
    Ws["B3"].font=Font(name="Segoe UI",size=22,bold=True,color=TextHex)
    Ws["B4"]=f"2 m \u00d7 2 m square backboard   \u00b7   Radius = {RadiusLabel}   \u00b7   Exact \u03c0 = {math.pi:.6f}   \u00b7   Seed = {Seed}"
    Ws["B4"].font=Font(name="Segoe UI",size=10,color=MutedHex)
    for RIdx in (2,3,4):
        Ws.merge_cells(start_row=RIdx,start_column=2,end_row=RIdx,end_column=TotalCols)
        Ws.cell(row=RIdx,column=2).alignment=Alignment(horizontal="left",vertical="center")
    HeaderFont=Font(name="Segoe UI",size=9.5,bold=True,color=MutedHex)
    DataFont=Font(name="Segoe UI",size=10.5,color=TextHex)
    RunLabelFont=Font(name="Segoe UI",size=10.5,color=SoftHex)
    AccentDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=AccentHex)
    BlueDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=BlueHex)
    MutedDataFont=Font(name="Segoe UI",size=10.5,color=MutedHex)
    SubtleLine=Side(border_style="thin",color=LineHex)
    RuleLine=Side(border_style="thin",color=RuleHex)
    EndLine=Side(border_style="thin",color=CardHex)
    Ws.row_dimensions[HeaderRow].height=28
    Headers=["Experiment"]+[f"N = {FormatShortN(n)}" for n in OrderedN]
    for Offset,Title in enumerate(Headers):
        ColIdx=Offset+2
        Cell=Ws.cell(row=HeaderRow,column=ColIdx,value=Title)
        Cell.fill=CardFill
        Cell.font=HeaderFont
        Cell.border=Border(bottom=SubtleLine)
        Cell.alignment=Alignment(horizontal="left" if Offset==0 else "right",vertical="center",indent=1)
    Ws.row_dimensions[TrialsRow].height=26
    TrialTitleCell=Ws.cell(row=TrialsRow,column=2,value="Trials (N)")
    TrialTitleCell.fill=CardFill
    TrialTitleCell.font=HeaderFont
    TrialTitleCell.border=Border(bottom=RuleLine)
    TrialTitleCell.alignment=Alignment(horizontal="left",vertical="center",indent=1)
    for ColOffset,n in enumerate(OrderedN):
        ColIdx=ColOffset+3
        Cell=Ws.cell(row=TrialsRow,column=ColIdx,value=n)
        Cell.fill=CardFill
        Cell.font=AccentDataFont
        Cell.number_format="#,##0"
        Cell.border=Border(bottom=RuleLine)
        Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    for RunIdx in range(MaxRuns):
        RowNum=FirstData+RunIdx
        Ws.row_dimensions[RowNum].height=24
        LabelCell=Ws.cell(row=RowNum,column=2,value=f"Run {RunIdx}")
        LabelCell.fill=CardFill
        LabelCell.font=RunLabelFont
        LabelCell.border=Border(bottom=RuleLine if RunIdx==MaxRuns-1 else SubtleLine)
        LabelCell.alignment=Alignment(horizontal="left",vertical="center",indent=1)
        for ColOffset,n in enumerate(OrderedN):
            ColIdx=ColOffset+3
            Val=Grouped[n][RunIdx] if RunIdx<len(Grouped[n]) else None
            Cell=Ws.cell(row=RowNum,column=ColIdx,value=Val)
            Cell.fill=CardFill
            Cell.font=DataFont
            Cell.number_format="0.000000"
            Cell.border=Border(bottom=RuleLine if RunIdx==MaxRuns-1 else SubtleLine)
            Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    SeRatio=TheoPiSE(1,2.0,RadiusM)/TheoPiSE(1,2.0,1.0)
    GridStep=4.0/(RadiusM**2)
    FirstLet=get_column_letter(3)
    LastLet=get_column_letter(2+len(OrderedN))
    StatRows=[
        (MeanRow,"Mean \u03c0",AccentDataFont,SubtleLine,"AVERAGE","0.000000"),
        (MedianRow,"Median \u03c0",AccentDataFont,SubtleLine,"MEDIAN","0.000000"),
        (ModeRow,"Mode \u03c0",BlueDataFont,SubtleLine,"MODE","0.000000"),
        (ModeFreqRow,"Mode Frequency (runs)",MutedDataFont,SubtleLine,"MODEFREQ","0"),
        (ExactRow,"Exact \u03c0",MutedDataFont,SubtleLine,"PI","0.000000"),
        (ErrRow,"Abs. Error of Mean",DataFont,SubtleLine,"ERR","0.000000"),
        (SdRow,"Sample SD (runs)",DataFont,SubtleLine,"SD","0.000000"),
        (SeRow,"Theoretical SE",MutedDataFont,SubtleLine,"SE","0.000000"),
        (RatioRow,"SD \u00f7 Theoretical SE",DataFont,SubtleLine,"RATIO","0.00"),
        (SeRefRow,"Theo. SE vs r = 1 m (\u00d7)",BlueDataFont,SubtleLine,"SEREF","0.00"),
        (SlopeRow,"Log-Log Slope of SD vs N",BlueDataFont,EndLine,"SLOPE","0.000")
    ]
    for RowNum,RowTitle,ValFont,BotBorder,FormulaType,NumFmt in StatRows:
        Ws.row_dimensions[RowNum].height=26
        TitleCell=Ws.cell(row=RowNum,column=2,value=RowTitle)
        TitleCell.fill=CardFill
        TitleCell.font=AccentDataFont if FormulaType in ("AVERAGE","MEDIAN") else (BlueDataFont if FormulaType in ("MODE","SEREF","SLOPE") else HeaderFont)
        TitleCell.border=Border(bottom=BotBorder)
        TitleCell.alignment=Alignment(horizontal="left",vertical="center",indent=1)
        for ColOffset in range(len(OrderedN)):
            ColIdx=ColOffset+3
            ColLet=get_column_letter(ColIdx)
            DataRng=f"{ColLet}{FirstData}:{ColLet}{LastRunRow}"
            if FormulaType=="AVERAGE":
                Expr=f"=AVERAGE({DataRng})"
            elif FormulaType=="MEDIAN":
                Expr=f"=MEDIAN({DataRng})"
            elif FormulaType=="MODE":
                Expr=f'=IFERROR(MODE({DataRng}),"No Repeat")'
            elif FormulaType=="MODEFREQ":
                Expr=f"=IFERROR(COUNTIF({DataRng},MODE({DataRng})),1)"
            elif FormulaType=="PI":
                Expr="=PI()"
            elif FormulaType=="ERR":
                Expr=f"=ABS({ColLet}{MeanRow}-{ColLet}{ExactRow})"
            elif FormulaType=="SD":
                Expr=f'=IFERROR(STDEV({DataRng}),"n/a")'
            elif FormulaType=="SE":
                Expr=f"=(4/{RadiusM}^2)*SQRT((PI()*{RadiusM}^2/4)*(1-PI()*{RadiusM}^2/4)/{ColLet}{TrialsRow})"
            elif FormulaType=="RATIO":
                Expr=f'=IFERROR({ColLet}{SdRow}/{ColLet}{SeRow},"n/a")'
            elif FormulaType=="SEREF":
                Expr=f"={ColLet}{SeRow}/(4*SQRT((PI()/4)*(1-PI()/4)/{ColLet}{TrialsRow}))"
            else:
                Expr=ArrayFormula(f"{ColLet}{RowNum}",f'=IFERROR(SLOPE(LN({FirstLet}{SdRow}:{LastLet}{SdRow}),LN({FirstLet}{TrialsRow}:{LastLet}{TrialsRow})),"n/a")') if ColOffset==0 else None
            Cell=Ws.cell(row=RowNum,column=ColIdx,value=Expr)
            Cell.fill=CardFill
            Cell.font=ValFont
            Cell.number_format=NumFmt
            Cell.border=Border(bottom=BotBorder)
            Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    NoteText=f"Yoo here, \u03c0-hat = {GridStep:g} \u00d7 Hits / N only takes discrete values (grid step {GridStep:g}/N), so repeated values are likely just for small N. That means, 'No Repeat' at large N is expected, hence the Median is reported too. Excel MODE returns only the first tied mode & Mode Frequency shows how often it occurred. Actually the theory is SE = (4/r\u00b2)\u00b7\u221a(p(1\u2212p)/N) with p = \u03c0r\u00b2/4, so SD should shrink like 1/\u221aN (log-log slope = \u22120.5)."
    if abs(RadiusM-1.0)>1e-9:
        NoteText+=f" Hey, for r = {RadiusM:g} m the theoretical SE is {SeRatio:.2f}\u00d7 that of r = 1 m (\u2248{SeRatio**2:.1f}\u00d7 more arrows needed for equal precision)."
    for ColIdx in range(2,TotalCols+1):
        Ws.cell(row=NoteRow,column=ColIdx).fill=CardFill
    Ws.merge_cells(start_row=NoteRow,start_column=2,end_row=NoteRow,end_column=TotalCols)
    Ws.cell(row=NoteRow,column=2,value=NoteText)
    Ws.cell(row=NoteRow,column=2).font=Font(name="Segoe UI",size=9,italic=True,color=MutedHex)
    Ws.cell(row=NoteRow,column=2).alignment=Alignment(horizontal="left",vertical="top",wrap_text=True,indent=1)
    Ws.row_dimensions[NoteRow].height=96
    Ws.row_dimensions[NoteRow+1].height=16
    for RIdx in range(ChartTop,LastRow):
        Ws.row_dimensions[RIdx].height=20
    Ws.row_dimensions[LastRow].height=14
    Ws.print_area=f"A1:{get_column_letter(TotalCols+1)}{LastRow}"
    MeanValues=[statistics.mean(Grouped[n]) for n in OrderedN]+[math.pi]
    XMin=10**(math.floor(math.log10(min(OrderedN))))
    XMax=10**(math.ceil(math.log10(max(OrderedN))))
    if XMax<=XMin:
        XMax=XMin*10
    YLow=min(MeanValues)
    YHigh=max(MeanValues)
    YSpan=YHigh-YLow
    YStep=next((S for S in (0.0001,0.0002,0.0005,0.001,0.002,0.005,0.01,0.02,0.05,0.1,0.2,0.5,1.0) if YSpan/S<=6),2.0)
    YMin=round(math.floor((YLow-YStep/2)/YStep)*YStep,6)
    YMax=round(math.ceil((YHigh+YStep/2)/YStep)*YStep,6)
    YDecimals=max(3,len(f"{YStep:.6f}".rstrip("0").split(".")[1]))
    Chart=ScatterChart()
    Chart.style=2
    Chart.scatterStyle="lineMarker"
    Chart.roundedCorners=True
    Chart.title=ChartTitleText
    SetChartTitleStyle(Chart.title,ChartTitleText,TextHex,12,True)
    Chart.title.overlay=False
    Chart.legend.position="t"
    Chart.legend.overlay=False
    Chart.legend.txPr=MakeChartTextStyle(SoftHex,9.5,False)
    Chart.x_axis.title="Trials (N)  \u00b7  log\u2081\u2080 scale"
    SetChartTitleStyle(Chart.x_axis.title,"Trials (N)  \u00b7  log\u2081\u2080 scale",MutedHex,9.5,False)
    Chart.y_axis.title="Mean Estimated \u03c0"
    SetChartTitleStyle(Chart.y_axis.title,"Mean Estimated \u03c0",MutedHex,9.5,False)
    Chart.x_axis.title.overlay=False
    Chart.y_axis.title.overlay=False
    Chart.x_axis.txPr=MakeChartTextStyle(MutedHex,9.0,False)
    Chart.y_axis.txPr=MakeChartTextStyle(MutedHex,9.0,False)
    Chart.x_axis.scaling.logBase=10
    Chart.x_axis.scaling.min=XMin
    Chart.x_axis.scaling.max=XMax
    Chart.y_axis.scaling.min=YMin
    Chart.y_axis.scaling.max=YMax
    Chart.y_axis.majorUnit=YStep
    Chart.x_axis.number_format="#,##0"
    Chart.y_axis.number_format="0."+"0"*YDecimals
    Chart.x_axis.delete=False
    Chart.y_axis.delete=False
    Chart.x_axis.tickLblPos="low"
    Chart.y_axis.tickLblPos="nextTo"
    Chart.x_axis.majorTickMark="none"
    Chart.y_axis.majorTickMark="none"
    Chart.x_axis.minorTickMark="none"
    Chart.y_axis.minorTickMark="none"
    Chart.graphical_properties=GraphicalProperties(solidFill=CardHex,ln=LineProperties(noFill=True))
    Chart.plot_area.graphicalProperties=GraphicalProperties(noFill=True,ln=LineProperties(noFill=True))
    Chart.layout=Layout(manualLayout=ManualLayout(layoutTarget="inner",xMode="edge",yMode="edge",x=0.11,y=0.22,w=0.82,h=0.57))
    Chart.x_axis.majorGridlines=None
    Chart.y_axis.majorGridlines=ChartLines()
    Chart.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill=LineHex,w=6350))
    Chart.x_axis.spPr=GraphicalProperties(ln=LineProperties(solidFill=RuleHex,w=9525))
    Chart.y_axis.spPr=GraphicalProperties(ln=LineProperties(noFill=True))
    XValues=Reference(Ws,min_col=3,max_col=2+len(OrderedN),min_row=TrialsRow,max_row=TrialsRow)
    MeanPiValues=Reference(Ws,min_col=2,max_col=2+len(OrderedN),min_row=MeanRow,max_row=MeanRow)
    ExactPiValues=Reference(Ws,min_col=2,max_col=2+len(OrderedN),min_row=ExactRow,max_row=ExactRow)
    MeanSeries=Series(MeanPiValues,XValues,title_from_data=True)
    MeanSeries.smooth=False
    MeanSeries.marker.symbol="circle"
    MeanSeries.marker.size=9
    MeanSeries.marker.graphicalProperties=GraphicalProperties(solidFill=AccentHex,ln=LineProperties(solidFill=CardHex,w=19050))
    MeanSeries.graphicalProperties.line.solidFill=AccentHex
    MeanSeries.graphicalProperties.line.width=28575
    ExactSeries=Series(ExactPiValues,XValues,title_from_data=True)
    ExactSeries.smooth=False
    ExactSeries.marker.symbol="none"
    ExactSeries.graphicalProperties.line.solidFill=BlueHex
    ExactSeries.graphicalProperties.line.dashStyle="dash"
    ExactSeries.graphicalProperties.line.width=19050
    Chart.series.append(MeanSeries)
    Chart.series.append(ExactSeries)
    Chart.anchor=TwoCellAnchor(editAs="oneCell",_from=AnchorMarker(col=1,row=ChartTop-1),to=AnchorMarker(col=TotalCols,row=ChartTop-1+ChartRows))
    Ws.add_chart(Chart)
def SyncExcelWorkbook(ExcelFile="TeamZ.xlsx",IncludeQ5=False,IncludeQ6=False):
    if os.path.exists(ExcelFile):
        Wb=openpyxl.load_workbook(ExcelFile)
        for ExistingWs in Wb.worksheets:
            for ExistingChart in ExistingWs._charts:
                ExistingChart.plot_area.graphicalProperties=GraphicalProperties(noFill=True,ln=LineProperties(noFill=True))
    else:
        Wb=openpyxl.Workbook()
        Wb.remove(Wb.active)
    BuildQ4Sheet(Wb,CsvFile="T0.Q3.csv",SheetName="Task0.Q4")
    if IncludeQ5:
        BuildRepeatedBatchSheet(Wb,CsvFile="T0.Q5.csv",SheetName="Task0.Q5",KickerText="Q5  \u00b7  Repeated Trials Analysis",RadiusLabel="1 m",ChartTitleText="Mean Estimated \u03c0 Across 10 Runs Vs. N (Q5)",RadiusM=1.0)
    if IncludeQ6:
        BuildRepeatedBatchSheet(Wb,CsvFile="T0.Q6.csv",SheetName="Task0.Q6",KickerText="Q6  \u00b7  Small Bullseye Analysis (r = 0.5 m)",RadiusLabel="0.5 m",ChartTitleText="Mean Estimated \u03c0 Across 10 Runs Vs. N (Q6, r = 0.5 m)",RadiusM=0.5)
    return SaveWorkbookOrdered(Wb,ExcelFile)
def ExportQ1Excel(SimData,ExactData,ExcelFile="TeamZ.xlsx",SheetName="Task1.Q1"):
    Logs=SimData["TrialLogs"]
    if not Logs:
        raise ValueError("Bro, there's 0 trial logs to export to Excel :)")
    Wb,Ws=LoadOrInitWorkbook(ExcelFile,SheetName)
    Ws.views.sheetView[0].showGridLines=False
    Ws.sheet_properties.tabColor="30D158"
    Ws.page_setup.orientation=Ws.ORIENTATION_LANDSCAPE
    Ws.page_setup.paperSize=Ws.PAPERSIZE_A4
    Ws.sheet_properties.pageSetUpPr.fitToPage=True
    Ws.page_setup.fitToWidth=1
    Ws.page_setup.fitToHeight=0
    CanvasHex="000000"
    CardHex="1C1C1E"
    LineHex="2C2C2E"
    RuleHex="3A3A3C"
    AccentHex="30D158"
    BlueHex="38BDF8"
    TextHex="F5F5F7"
    SoftHex="AEAEB2"
    MutedHex="8E8E93"
    DarkCanvas=PatternFill(start_color=CanvasHex,end_color=CanvasHex,fill_type="solid")
    CardFill=PatternFill(start_color=CardHex,end_color=CardHex,fill_type="solid")
    KpiHeaderRow=6
    KpiValRow=7
    ChartTop=9
    ChartRows=17
    TableHeaderRow=ChartTop+ChartRows+1
    FirstTrialRow=TableHeaderRow+1
    LastTrialRow=TableHeaderRow+len(Logs)
    for RIdx in range(1,LastTrialRow+3):
        for CIdx in range(1,9):
            Ws.cell(row=RIdx,column=CIdx).fill=DarkCanvas
    ColWidths=[4,15,16,18,22,22,18,4]
    for Offset,Width in enumerate(ColWidths):
        ColLetter=get_column_letter(Offset+1)
        Ws.column_dimensions[ColLetter].width=Width
        Ws.column_dimensions[ColLetter].fill=DarkCanvas
    RestDim=ColumnDimension(Ws,index="I",min=9,max=16384,width=9)
    RestDim.fill=DarkCanvas
    Ws.column_dimensions["I"]=RestDim
    for RIdx,Height in {1:14,2:18,3:34,4:20,5:14,8:14}.items():
        Ws.row_dimensions[RIdx].height=Height
    Ws["B2"]="Q1  \u00b7  Empirical Frequency Simulation"
    Ws["B2"].font=Font(name="Segoe UI",size=9,bold=True,color=AccentHex)
    Ws["B3"]="PUSL2018 Term Project: Task 1"
    Ws["B3"].font=Font(name="Segoe UI",size=22,bold=True,color=TextHex)
    Ws["B4"]=f"Group Size k = {SimData['GroupSize']}   \u00b7   Trials N = {SimData['Trials']:,}   \u00b7   365 Uniform Days   \u00b7   Exact P = {ExactData['ProbAtLeastOne']:.6f}   \u00b7   Seed = {Seed}"
    Ws["B4"].font=Font(name="Segoe UI",size=10,color=MutedHex)
    for RIdx in (2,3,4):
        Ws.merge_cells(start_row=RIdx,start_column=2,end_row=RIdx,end_column=7)
        Ws.cell(row=RIdx,column=2).alignment=Alignment(horizontal="left",vertical="center")
    HeaderFont=Font(name="Segoe UI",size=9.5,bold=True,color=MutedHex)
    DataFont=Font(name="Segoe UI",size=10.5,color=TextHex)
    AccentDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=AccentHex)
    BlueDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=BlueHex)
    SubtleLine=Side(border_style="thin",color=LineHex)
    HeaderLine=Side(border_style="thin",color=RuleHex)
    EndLine=Side(border_style="thin",color=CardHex)
    KpiHeaders=["Group Size (k)","Trials (N)","Shared Matches","Empirical Prob.","Exact Prob.","Abs. Error"]
    Ws.row_dimensions[KpiHeaderRow].height=26
    Ws.row_dimensions[KpiValRow].height=30
    for Offset,Title in enumerate(KpiHeaders):
        ColIdx=Offset+2
        HCell=Ws.cell(row=KpiHeaderRow,column=ColIdx,value=Title)
        HCell.fill=CardFill
        HCell.font=HeaderFont
        HCell.border=Border(bottom=HeaderLine)
        HCell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    KpiVals=[SimData["GroupSize"],SimData["Trials"],f"=D{LastTrialRow}",f"=E{LastTrialRow}",ExactData["ProbAtLeastOne"],f"=ABS(E{KpiValRow}-F{KpiValRow})"]
    for Offset,Val in enumerate(KpiVals):
        ColIdx=Offset+2
        VCell=Ws.cell(row=KpiValRow,column=ColIdx,value=Val)
        VCell.fill=CardFill
        VCell.border=Border(bottom=EndLine)
        VCell.font=AccentDataFont if Offset in (2,3) else (BlueDataFont if Offset==4 else DataFont)
        VCell.number_format="#,##0" if Offset<3 else "0.000000"
        VCell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    for RIdx in range(ChartTop,TableHeaderRow):
        Ws.row_dimensions[RIdx].height=20
    Ws.row_dimensions[TableHeaderRow].height=28
    LogHeaders=["Trial #","Match (1/0)","Cumulative Matches","Running Empirical Prob","Exact Theoretical Prob","Running Abs. Error"]
    for Offset,Title in enumerate(LogHeaders):
        ColIdx=Offset+2
        Cell=Ws.cell(row=TableHeaderRow,column=ColIdx,value=Title)
        Cell.fill=CardFill
        Cell.font=HeaderFont
        Cell.border=Border(bottom=HeaderLine)
        Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    for Idx,Item in enumerate(Logs,start=FirstTrialRow):
        Ws.row_dimensions[Idx].height=22
        IsLast=(Idx==LastTrialRow)
        RowVals=[Item["TrialNum"],Item["HasMatch"],Item["CumMatches"],f"=D{Idx}/(B{Idx}+1)",f"=$F${KpiValRow}",f"=ABS(E{Idx}-F{Idx})"]
        for Offset,Val in enumerate(RowVals):
            ColIdx=Offset+2
            Cell=Ws.cell(row=Idx,column=ColIdx,value=Val)
            Cell.fill=CardFill
            Cell.border=Border(bottom=EndLine if IsLast else SubtleLine)
            Cell.font=AccentDataFont if Offset==3 else (BlueDataFont if Offset==4 else DataFont)
            Cell.number_format='"#"#,##0' if Offset==0 else ("#,##0" if Offset<3 else "0.000000")
            Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    Chart=ScatterChart()
    Chart.style=2
    Chart.scatterStyle="line"
    Chart.roundedCorners=True
    Chart.title=f"Running Empirical Probability Converjence (k = {SimData['GroupSize']}, N = {SimData['Trials']:,})"
    SetChartTitleStyle(Chart.title,f"Running Empirical Probability Convergence (k = {SimData['GroupSize']}, N = {SimData['Trials']:,})",TextHex,12,True)
    Chart.title.overlay=False
    Chart.legend.position="t"
    Chart.legend.overlay=False
    Chart.legend.txPr=MakeChartTextStyle(SoftHex,9.5,False)
    Chart.x_axis.title="Trial Index"
    SetChartTitleStyle(Chart.x_axis.title,"Trial Index",MutedHex,9.5,False)
    Chart.y_axis.title="Probability of Shared Birthday"
    SetChartTitleStyle(Chart.y_axis.title,"Probability of Shared Birthday",MutedHex,9.5,False)
    Chart.x_axis.title.overlay=False
    Chart.y_axis.title.overlay=False
    Chart.x_axis.txPr=MakeChartTextStyle(MutedHex,9.0,False)
    Chart.y_axis.txPr=MakeChartTextStyle(MutedHex,9.0,False)
    Chart.x_axis.scaling.min=0
    Chart.x_axis.scaling.max=SimData["Trials"]-1
    Chart.y_axis.scaling.min=0.0
    Chart.y_axis.scaling.max=1.0
    Chart.y_axis.majorUnit=0.2
    Chart.x_axis.number_format='"#"#,##0'
    Chart.y_axis.number_format="0.00"
    Chart.x_axis.delete=False
    Chart.y_axis.delete=False
    Chart.x_axis.tickLblPos="low"
    Chart.y_axis.tickLblPos="nextTo"
    Chart.x_axis.majorTickMark="none"
    Chart.y_axis.majorTickMark="none"
    Chart.x_axis.minorTickMark="none"
    Chart.y_axis.minorTickMark="none"
    Chart.graphical_properties=GraphicalProperties(solidFill=CardHex,ln=LineProperties(noFill=True))
    Chart.plot_area.graphicalProperties=GraphicalProperties(noFill=True,ln=LineProperties(noFill=True))
    Chart.layout=Layout(manualLayout=ManualLayout(layoutTarget="inner",xMode="edge",yMode="edge",x=0.10,y=0.22,w=0.84,h=0.57))
    Chart.x_axis.majorGridlines=None
    Chart.y_axis.majorGridlines=ChartLines()
    Chart.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill=LineHex,w=6350))
    Chart.x_axis.spPr=GraphicalProperties(ln=LineProperties(solidFill=RuleHex,w=9525))
    Chart.y_axis.spPr=GraphicalProperties(ln=LineProperties(noFill=True))
    XValues=Reference(Ws,min_col=2,min_row=FirstTrialRow,max_row=LastTrialRow)
    EmpSeriesVals=Reference(Ws,min_col=5,min_row=TableHeaderRow,max_row=LastTrialRow)
    ExactSeriesVals=Reference(Ws,min_col=6,min_row=TableHeaderRow,max_row=LastTrialRow)
    EmpSeries=Series(EmpSeriesVals,XValues,title_from_data=True)
    EmpSeries.smooth=False
    EmpSeries.marker.symbol="none"
    EmpSeries.graphicalProperties.line.solidFill=AccentHex
    EmpSeries.graphicalProperties.line.width=25400
    ExactSeries=Series(ExactSeriesVals,XValues,title_from_data=True)
    ExactSeries.smooth=False
    ExactSeries.marker.symbol="none"
    ExactSeries.graphicalProperties.line.solidFill=BlueHex
    ExactSeries.graphicalProperties.line.dashStyle="dash"
    ExactSeries.graphicalProperties.line.width=19050
    Chart.series.append(EmpSeries)
    Chart.series.append(ExactSeries)
    Chart.anchor=TwoCellAnchor(editAs="oneCell",_from=AnchorMarker(col=1,row=ChartTop-1),to=AnchorMarker(col=7,row=ChartTop-1+ChartRows))
    Ws.add_chart(Chart)
    return SaveWorkbookOrdered(Wb,ExcelFile)
def ExportQ2Excel(SweepData,ExcelFile="TeamZ.xlsx",SheetName="Task1.Q2"):
    Logs=SweepData["SweepLogs"]
    if not Logs:
        raise ValueError("Yooo, there's 0 threshold logs to export to Excel :)")
    Wb,Ws=LoadOrInitWorkbook(ExcelFile,SheetName)
    Ws.views.sheetView[0].showGridLines=False
    Ws.sheet_properties.tabColor="30D158"
    Ws.page_setup.orientation=Ws.ORIENTATION_LANDSCAPE
    Ws.page_setup.paperSize=Ws.PAPERSIZE_A4
    Ws.sheet_properties.pageSetUpPr.fitToPage=True
    Ws.page_setup.fitToWidth=1
    Ws.page_setup.fitToHeight=0
    CanvasHex="000000"
    CardHex="1C1C1E"
    LineHex="2C2C2E"
    RuleHex="3A3A3C"
    AccentHex="30D158"
    BlueHex="38BDF8"
    WarnHex="FF9F0A"
    TextHex="F5F5F7"
    SoftHex="AEAEB2"
    MutedHex="8E8E93"
    DarkCanvas=PatternFill(start_color=CanvasHex,end_color=CanvasHex,fill_type="solid")
    CardFill=PatternFill(start_color=CardHex,end_color=CardHex,fill_type="solid")
    KpiHeaderRow=6
    KpiValRow=7
    ChartTop=9
    ChartRows=17
    TableHeaderRow=ChartTop+ChartRows+1
    FirstDataRow=TableHeaderRow+1
    LastDataRow=TableHeaderRow+len(Logs)
    for RIdx in range(1,LastDataRow+3):
        for CIdx in range(1,9):
            Ws.cell(row=RIdx,column=CIdx).fill=DarkCanvas
    ColWidths=[4,16,18,22,22,18,18,4]
    for Offset,Width in enumerate(ColWidths):
        ColLetter=get_column_letter(Offset+1)
        Ws.column_dimensions[ColLetter].width=Width
        Ws.column_dimensions[ColLetter].fill=DarkCanvas
    RestDim=ColumnDimension(Ws,index="I",min=9,max=16384,width=9)
    RestDim.fill=DarkCanvas
    Ws.column_dimensions["I"]=RestDim
    for RIdx,Height in {1:14,2:18,3:34,4:20,5:14,8:14}.items():
        Ws.row_dimensions[RIdx].height=Height
    ExactK=SweepData["ExactMinGroup"] if SweepData["ExactMinGroup"] is not None else 0
    SimK=SweepData["SimMinGroup"] if SweepData["SimMinGroup"] is not None else 0
    Ws["B2"]="Q2  \u00b7  50% Thresholdd Iscovery & Monte Carlo Sweep"
    Ws["B2"].font=Font(name="Segoe UI",size=9,bold=True,color=AccentHex)
    Ws["B3"]="PUSL2018 Term Project: Task 1"
    Ws["B3"].font=Font(name="Segoe UI",size=22,bold=True,color=TextHex)
    Ws["B4"]=f"Exact Threshold k* = {ExactK}   \u00b7   Simulated k* = {SimK}   \u00b7   Trials / Group N = {SweepData['Trials']:,}   \u00b7   Target P > {SweepData['TargetProb']:.2f}   \u00b7   Seed = {Seed}"
    Ws["B4"].font=Font(name="Segoe UI",size=10,color=MutedHex)
    for RIdx in (2,3,4):
        Ws.merge_cells(start_row=RIdx,start_column=2,end_row=RIdx,end_column=7)
        Ws.cell(row=RIdx,column=2).alignment=Alignment(horizontal="left",vertical="center")
    HeaderFont=Font(name="Segoe UI",size=9.5,bold=True,color=MutedHex)
    DataFont=Font(name="Segoe UI",size=10.5,color=TextHex)
    AccentDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=AccentHex)
    BlueDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=BlueHex)
    WarnDataFont=Font(name="Segoe UI",size=10.5,bold=True,color=WarnHex)
    SubtleLine=Side(border_style="thin",color=LineHex)
    HeaderLine=Side(border_style="thin",color=RuleHex)
    EndLine=Side(border_style="thin",color=CardHex)
    KpiHeaders=["Target Prob.","Exact Min. k*","Sim. Min. k*","Trials / Group","Exact P at k*","Empirical P at k*"]
    Ws.row_dimensions[KpiHeaderRow].height=26
    Ws.row_dimensions[KpiValRow].height=30
    for Offset,Title in enumerate(KpiHeaders):
        ColIdx=Offset+2
        HCell=Ws.cell(row=KpiHeaderRow,column=ColIdx,value=Title)
        HCell.fill=CardFill
        HCell.font=HeaderFont
        HCell.border=Border(bottom=HeaderLine)
        HCell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    KpiVals=[SweepData["TargetProb"],ExactK,SimK,SweepData["Trials"],f"=INDEX(E{FirstDataRow}:E{LastDataRow},C{KpiValRow})" if ExactK>0 else 0.0,f"=INDEX(D{FirstDataRow}:D{LastDataRow},C{KpiValRow})" if ExactK>0 else 0.0]
    for Offset,Val in enumerate(KpiVals):
        ColIdx=Offset+2
        VCell=Ws.cell(row=KpiValRow,column=ColIdx,value=Val)
        VCell.fill=CardFill
        VCell.border=Border(bottom=EndLine)
        VCell.font=WarnDataFont if Offset==0 else (BlueDataFont if Offset in (1,4) else (AccentDataFont if Offset in (2,5) else DataFont))
        VCell.number_format="#,##0" if Offset in (1,2,3) else "0.000000"
        VCell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    for RIdx in range(ChartTop,TableHeaderRow):
        Ws.row_dimensions[RIdx].height=20
    Ws.row_dimensions[TableHeaderRow].height=28
    LogHeaders=["Group Size (k)","Shared Matches","Empirical Simulated Prob","Exact Theoretical Prob","Absolute Error","50% Threshold"]
    for Offset,Title in enumerate(LogHeaders):
        ColIdx=Offset+2
        Cell=Ws.cell(row=TableHeaderRow,column=ColIdx,value=Title)
        Cell.fill=CardFill
        Cell.font=HeaderFont
        Cell.border=Border(bottom=HeaderLine)
        Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    for Idx,Item in enumerate(Logs,start=FirstDataRow):
        Ws.row_dimensions[Idx].height=22
        IsLast=(Idx==LastDataRow)
        RowVals=[Item["GroupSize"],Item["MatchCount"],f"=C{Idx}/$E${KpiValRow}",Item["ExactProb"],f"=ABS(D{Idx}-E{Idx})",f"=$B${KpiValRow}"]
        for Offset,Val in enumerate(RowVals):
            ColIdx=Offset+2
            Cell=Ws.cell(row=Idx,column=ColIdx,value=Val)
            Cell.fill=CardFill
            Cell.border=Border(bottom=EndLine if IsLast else SubtleLine)
            Cell.font=AccentDataFont if Offset==2 else (BlueDataFont if Offset==3 else (WarnDataFont if Offset==5 else DataFont))
            Cell.number_format="#,##0" if Offset<2 else "0.000000"
            Cell.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    Chart=ScatterChart()
    Chart.style=2
    Chart.scatterStyle="line"
    Chart.roundedCorners=True
    Chart.title=f"Probability Curve & 50% Threshold (k = 1 to {SweepData['MaxGroupSize']})"
    SetChartTitleStyle(Chart.title,f"Probability Curve & 50% Threshold (k = 1 to {SweepData['MaxGroupSize']})",TextHex,12,True)
    Chart.title.overlay=False
    Chart.legend.position="t"
    Chart.legend.overlay=False
    Chart.legend.txPr=MakeChartTextStyle(SoftHex,9.5,False)
    Chart.x_axis.title="Group Size (k People)"
    SetChartTitleStyle(Chart.x_axis.title,"Group Size (k People)",MutedHex,9.5,False)
    Chart.y_axis.title="Probability of Shared Birthday"
    SetChartTitleStyle(Chart.y_axis.title,"Probability of Shared Birthday",MutedHex,9.5,False)
    Chart.x_axis.title.overlay=False
    Chart.y_axis.title.overlay=False
    Chart.x_axis.txPr=MakeChartTextStyle(MutedHex,9.0,False)
    Chart.y_axis.txPr=MakeChartTextStyle(MutedHex,9.0,False)
    Chart.x_axis.scaling.min=1
    Chart.x_axis.scaling.max=SweepData["MaxGroupSize"]
    Chart.y_axis.scaling.min=0.0
    Chart.y_axis.scaling.max=1.0
    Chart.y_axis.majorUnit=0.2
    Chart.x_axis.number_format="#,##0"
    Chart.y_axis.number_format="0.00"
    Chart.x_axis.delete=False
    Chart.y_axis.delete=False
    Chart.x_axis.tickLblPos="low"
    Chart.y_axis.tickLblPos="nextTo"
    Chart.x_axis.majorTickMark="none"
    Chart.y_axis.majorTickMark="none"
    Chart.x_axis.minorTickMark="none"
    Chart.y_axis.minorTickMark="none"
    Chart.graphical_properties=GraphicalProperties(solidFill=CardHex,ln=LineProperties(noFill=True))
    Chart.plot_area.graphicalProperties=GraphicalProperties(noFill=True,ln=LineProperties(noFill=True))
    Chart.layout=Layout(manualLayout=ManualLayout(layoutTarget="inner",xMode="edge",yMode="edge",x=0.10,y=0.22,w=0.84,h=0.57))
    Chart.x_axis.majorGridlines=None
    Chart.y_axis.majorGridlines=ChartLines()
    Chart.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill=LineHex,w=6350))
    Chart.x_axis.spPr=GraphicalProperties(ln=LineProperties(solidFill=RuleHex,w=9525))
    Chart.y_axis.spPr=GraphicalProperties(ln=LineProperties(noFill=True))
    XValues=Reference(Ws,min_col=2,min_row=FirstDataRow,max_row=LastDataRow)
    EmpSeriesVals=Reference(Ws,min_col=4,min_row=TableHeaderRow,max_row=LastDataRow)
    ExactSeriesVals=Reference(Ws,min_col=5,min_row=TableHeaderRow,max_row=LastDataRow)
    ThreshSeriesVals=Reference(Ws,min_col=7,min_row=TableHeaderRow,max_row=LastDataRow)
    EmpSeries=Series(EmpSeriesVals,XValues,title_from_data=True)
    EmpSeries.smooth=False
    EmpSeries.marker.symbol="none"
    EmpSeries.graphicalProperties.line.solidFill=AccentHex
    EmpSeries.graphicalProperties.line.width=25400
    ExactSeries=Series(ExactSeriesVals,XValues,title_from_data=True)
    ExactSeries.smooth=False
    ExactSeries.marker.symbol="none"
    ExactSeries.graphicalProperties.line.solidFill=BlueHex
    ExactSeries.graphicalProperties.line.width=19050
    ThreshSeries=Series(ThreshSeriesVals,XValues,title_from_data=True)
    ThreshSeries.smooth=False
    ThreshSeries.marker.symbol="none"
    ThreshSeries.graphicalProperties.line.solidFill=WarnHex
    ThreshSeries.graphicalProperties.line.dashStyle="dash"
    ThreshSeries.graphicalProperties.line.width=19050
    Chart.series.append(EmpSeries)
    Chart.series.append(ExactSeries)
    Chart.series.append(ThreshSeries)
    Chart.anchor=TwoCellAnchor(editAs="oneCell",_from=AnchorMarker(col=1,row=ChartTop-1),to=AnchorMarker(col=7,row=ChartTop-1+ChartRows))
    Ws.add_chart(Chart)
    return SaveWorkbookOrdered(Wb,ExcelFile)
def PromptInput(PromptText,CastFunc,CheckFunc,FailMsg,DefaultVal=None):
    while True:
        Raw=input(PromptText).strip()
        if Raw=="" and DefaultVal is not None:
            Val=DefaultVal
        else:
            try:
                Val=CastFunc(Raw)
            except ValueError:
                print("Not a valid number, buddy. Drop an actual number there!")
                continue
        if isinstance(Val,float) and not math.isfinite(Val):
            print("Whoa, infinity or NaN isn't gonna fly here. Give me a real finite number pal!")
            continue
        if CheckFunc(Val):
            return Val
        print(FailMsg)
def PromptIntInput(PromptText,CheckFunc,FailMsg,DefaultVal=None):
    while True:
        Raw=input(PromptText).strip()
        if Raw=="" and DefaultVal is not None:
            Val=DefaultVal
        else:
            try:
                Val=ParseSingleCount(Raw)
            except ValueError:
                print("Not a valid integer bro. Drop an actual whole number there!")
                continue
        if CheckFunc(Val):
            return Val
        print(FailMsg)
def BuildDotNav(StepIdx,TotalSteps=10,SplitIdx=7):
    Dots=[]
    for Idx in range(TotalSteps):
        if Idx==SplitIdx:
            Dots.append(f"{DimAnsi}\u00b7{ResetAnsi}")
        if Idx<StepIdx:
            Dots.append(f"{GreenAnsi}\u25cf{ResetAnsi}")
        elif Idx==StepIdx:
            Dots.append(f"{BlueAnsi}{BoldAnsi}\u25c9{ResetAnsi}")
        else:
            Dots.append(f"{DimAnsi}\u25cb{ResetAnsi}")
    return "  ".join(Dots)
def PrintStepHeader(StepIdx,TaskLabel,StepCode,QuestionText):
    print()
    DotTrack=BuildDotNav(StepIdx)
    print(f"{DotTrack}    {GreenAnsi}{BoldAnsi}{TaskLabel}{ResetAnsi} {DimAnsi}\u00b7{ResetAnsi} {GreenAnsi}{BoldAnsi}{StepCode}{ResetAnsi}")
    print(f'{BlueAnsi}"{QuestionText}"{ResetAnsi}')
def PauseNext(NextLabel):
    input(f"\n{BlueAnsi}Press [Enter] to continue to {NextLabel}...{ResetAnsi}")
def PromptTask0SignOff():
    print()
    DotTrack=BuildDotNav(7)
    print(f"{DotTrack}    {GreenAnsi}{BoldAnsi}Task 0 Complete{ResetAnsi} {DimAnsi}\u00b7{ResetAnsi} {BlueAnsi}{BoldAnsi}Archery Target Simulation{ResetAnsi}")
    print("All 7 questions in Task 0 (Q0 -> Q6) are completed & synced to 'TeamZ.xlsx' :)")
    while True:
        Choice=input(f"\n{BlueAnsi}[Enter]{ResetAnsi} Step into {GreenAnsi}{BoldAnsi}Task 1 (Q0 -> Q2){ResetAnsi}  {DimAnsi}|{ResetAnsi}  {BlueAnsi}[R]{ResetAnsi} Retry Task 0 (Q0 -> Q6): ").strip().upper()
        if Choice in ("","1","C","CONTINUE","NEXT","T1","TASK1"):
            return False
        if Choice in ("R","0","RETRY","T0","TASK0"):
            print(f"\n{GreenAnsi}Reloading Task 0 from Q0... Let's run it back :){ResetAnsi}")
            return True
        print("Drop [Enter] to step into Task 1, or type 'R' to retry Task 0, bro :)")
def RunT0Q0():
    PrintStepHeader(0,"Task 0","Q0","Write a Python program to simulate archers shooting arrows that either hit or miss the circular target.")
    SeedRng(0)
    n=PromptInput("No. of arrows to shoot: ",ParseSingleCount,lambda v:v>0,"Bro, you can't have 0 or (-)ve counts for this. Pick a (+)ve integer if you're in our universe :)")
    SideLen=PromptInput("Side length of the backboard (m): ",float,lambda v:v>0,"Brooo, I told you once to have (+)ve dimensions for a length in our math!")
    HalfSide=SideLen/2.0
    r=PromptInput("Radius of the target circle (m): ",float,lambda v:0<v<=HalfSide,f"Buddy, keep it inside the board! r has to be between 0 & {HalfSide}m.")
    MaxOffset=HalfSide-r
    MinOffset=0.0 if MaxOffset==0 else -MaxOffset
    Ox=PromptInput("Target center X coordinate (m): ",float,lambda v:abs(v)<=MaxOffset,f"Target escaped horizontally :( Keep Center X between {MinOffset} & {MaxOffset}m.")
    Oy=PromptInput("Target center Y coordinate (m): ",float,lambda v:abs(v)<=MaxOffset,f"Tar Target escaped vertically :( Keep Center Y between {MinOffset} & {MaxOffset}m.")
    SigmaHits,SigmaFailures=ArcherySimulation(n,SideLen,r,Ox,Oy)
    print(f"\nResults for {n:,} arrows -> Hits: {SigmaHits:,} | Misses: {SigmaFailures:,}")
def RunT0Q1():
    PrintStepHeader(1,"Task 0","Q1","Compute the probability that an arrow hits the target, assuming the target has radius = 1 m, centre = (0, 0), and the backboard is the square \u22121 \u2264 x \u2264 1, \u22121 \u2264 y \u2264 1.")
    SeedRng(1)
    n=PromptInput("No. of arrows to shoot: ",ParseSingleCount,lambda v:v>0,"Bro, you can't have 0 or (-)ve counts for this. Pick a (+)ve integer :)")
    SideLen=2.0
    r=1.0
    Ox=0.0
    Oy=0.0
    SigmaHits,SigmaFailures=ArcherySimulation(n,SideLen,r,Ox,Oy)
    print(f"\nResults for {n:,} arrows -> Hits: {SigmaHits:,} | Misses: {SigmaFailures:,}")
    EmpProb,TheoProb=HitProbability(SigmaHits,n,SideLen,r)
    print(f"Hit Probability -> Empirical: {EmpProb:.6f} ({EmpProb*100:.2f}%) | Theoretical: {TheoProb:.6f} ({TheoProb*100:.2f}%)")
def RunT0Q2():
    PrintStepHeader(2,"Task 0","Q2","\u03c0 estimation.")
    SeedRng(2)
    n=PromptInput("No. of arrows to shoot: ",ParseSingleCount,lambda v:v>0,"Bro, you can't have 0 or (-)ve counts for this. Pick a (+)ve integer :)")
    SideLen=PromptInput("Side length of the backboard [default = 2m]: ",float,lambda v:v>0,"I told you once to have (+)ve dimensions for a length in our universe bro!",2.0)
    HalfSide=SideLen/2.0
    r=PromptInput("Radius of the target circle [default = 1m]: ",float,lambda v:0<v<=HalfSide,f"Buddy, keep it inside the board! r has to be between 0 & {HalfSide}m.",1.0)
    MaxOffset=HalfSide-r
    MinOffset=0.0 if MaxOffset==0 else -MaxOffset
    Ox=PromptInput("Target center X coordinate [default = 0m]: ",float,lambda v:abs(v)<=MaxOffset,f"Target escaped horizontally :( Keep Center X between {MinOffset} & {MaxOffset}m.",0.0)
    Oy=PromptInput("Target center Y coordinate [default = 0m]: ",float,lambda v:abs(v)<=MaxOffset,f"Target escaped vertically :( Keep Center Y between {MinOffset} & {MaxOffset}m.",0.0)
    SigmaHits,SigmaFailures=ArcherySimulation(n,SideLen,r,Ox,Oy)
    print(f"\nResults for {n:,} arrows -> Hits: {SigmaHits:,} | Misses: {SigmaFailures:,}")
    EmpProb,TheoProb=HitProbability(SigmaHits,n,SideLen,r)
    print(f"Hit Probability -> Empirical: {EmpProb:.6f} ({EmpProb*100:.2f}%) | Theoretical: {TheoProb:.6f} ({TheoProb*100:.2f}%)")
    PiHat,AbsError=EstimatePi(SigmaHits,n,SideLen,r)
    print(f"Estimated Pi -> {PiHat:.6f} | Absolute Error: {AbsError:.6f}")
def RunT0Q3():
    PrintStepHeader(3,"Task 0","Q3","Run simulations for N = 1K, 10K, 100K, and 1000K trials. Record the estimated value of \u03c0 for each N.")
    SeedRng(3)
    TrialCounts=(1000,10000,100000,1000000)
    SideLen=2.0
    r=1.0
    for Idx,n in enumerate(TrialCounts):
        SigmaHits,SigmaFailures=ArcherySimulation(n,SideLen,r,0.0,0.0)
        EmpProb,TheoProb=HitProbability(SigmaHits,n,SideLen,r)
        PiHat,AbsError=EstimatePi(SigmaHits,n,SideLen,r)
        TrialRecord={"Trials":n,"Hits":SigmaHits,"Failures":SigmaFailures,"EmpProb":EmpProb,"TheoProb":TheoProb,"EstPi":PiHat,"AbsError":AbsError}
        SavedFile=RecordResultsCsv(TrialRecord,FileName="T0.Q3.csv",ResetFile=(Idx==0))
        print(f"Arrow tally = {FormatShortN(n):<4} -> Hits: {SigmaHits:>7,} | Emp. Prob: {EmpProb:.6f} | Theo. Prob: {TheoProb:.6f} | Estimated Pi: {PiHat:.6f} | Abs. Error: {AbsError:.6f}")
    print(f"\nRecorded -> All 4 trial rows saved to '{SavedFile}'")
def RunT0Q4():
    PrintStepHeader(4,"Task 0","Q4","Plot the estimated values of \u03c0 against N in an Excel sheet, showing convergence towards the exact value.")
    ExcelSaved=SyncExcelWorkbook(IncludeQ5=False,IncludeQ6=False)
    print(f"Excel Exported -> Convergence table & log-scale chart saved to 'Task0.Q4' in '{ExcelSaved}' :)")
def RunT0Q5():
    PrintStepHeader(5,"Task 0","Q5","Repeat each experiment 10 times, log the results, and compute the mean and mode. All values and computations must be recorded in the same Excel file.")
    SeedRng(5)
    Q5Csv=RunRepeatedBatch(TrialCounts=(1000,10000,100000,1000000),Repeats=10,SideLen=2.0,r=1.0,CsvFile="T0.Q5.csv",ShowProb=True)
    print(f"\nRecorded -> 40 repeated trial runs saved to '{Q5Csv}'")
    ExcelSaved=SyncExcelWorkbook(IncludeQ5=True,IncludeQ6=False)
    print(f"Excel Exported -> 10x runs, Mean & Mode saved to 'Task0.Q5' in '{ExcelSaved}' :)")
def RunT0Q6():
    PrintStepHeader(6,"Task 0","Q6","Modify the program for a smaller bullseye of radius 0.5 m inside the same backboard. State the new probability of a hit and the formula that now gives \u03c0.")
    SeedRng(6)
    r=0.5
    Q6Csv=RunRepeatedBatch(TrialCounts=(1000,10000,100000,1000000),Repeats=10,SideLen=2.0,r=r,CsvFile="T0.Q6.csv",ShowProb=True)
    SeRatio=TheoPiSE(1,2.0,r)/TheoPiSE(1,2.0,1.0)
    print(f"Precision cost is at equal N the theoretical SE of pi-hat is {SeRatio:.2f}x larger than r = 1 m (~{SeRatio**2:.1f}x more arrows needed for equal precision) as fewer arrows land inside the smaller bullseye")
    try:
        SdQ5=LoadSdByN("T0.Q5.csv")
        SdQ6=LoadSdByN(Q6Csv)
        RatioParts=[f"{FormatShortN(n)}: {SdQ6[n]/SdQ5[n]:.2f}x" for n in sorted(SdQ6) if n in SdQ5 and SdQ5[n]>0]
        if RatioParts:
            print("Empirical SD Ratio (Q6 / Q5) -> "+" | ".join(RatioParts)+" (only 10 runs each, so expect noise around the theoretical ratio)")
    except (OSError,KeyError,ValueError):
        pass
    print(f"\nRecorded -> 40 repeated trial runs (r={r}m) saved to '{Q6Csv}'")
    ExcelSaved=SyncExcelWorkbook(IncludeQ5=True,IncludeQ6=True)
    print(f"Excel Exported -> Small bullseye (r={r}m) 10x runs, Mean & Mode saved to 'Task0.Q6' in '{ExcelSaved}' :)")
def RunT1Q0():
    PrintStepHeader(7,"Task 1","Q0","Calculate this probability exactly by counting the number of ways in which all 23 birthdays are different.")
    Res=ExactBirthdayProb()
    print(f"Ways All {Res['GroupSize']} Birthdays Are Different: {Res['UniqueWays']}")
    print(f"Total Possible Birthday Combos: {Res['TotalWays']}")
    print(f"P(All {Res['GroupSize']} Birthdays Unique): {Res['ProbNoMatch']:.8f}*100 = {Res['ProbNoMatch']*100:.4f}%")
    print(f"P(At Least 2 Share a Birthday): {Res['ProbAtLeastOne']:.8f}*100 = {Res['ProbAtLeastOne']*100:.4f}%")
def RunT1Q1():
    PrintStepHeader(8,"Task 1","Q1","Simulate groups of 23 people for 500 trials. Count how many groups contain at least one shared birthday and estimate the probability by frequency.")
    SeedRng(8)
    GroupSize=PromptIntInput("No. of people in group [default 23]: ",lambda v:v>0,"Bro, you need at least 1 person in the room :)",23)
    Trials=PromptIntInput("No. of simulation rounds [default 500]: ",lambda v:v>0,"Bro, simulation rounds must be at least 1 :)",500)
    ExactRes=ExactBirthdayProb(GroupSize)
    SimRes=SimulateBirthdayTrials(GroupSize,Trials)
    print(f"\nShared Birthday Groups: {SimRes['MatchCount']} | All-Unique Groups: {SimRes['UniqueCount']}")
    print(f"Empirical Frequency Prob: {SimRes['EmpProb']:.8f}*100 = {SimRes['EmpProb']*100:.4f}%")
    print(f"Exact Theoretical Prob: {ExactRes['ProbAtLeastOne']:.8f}*100 = {ExactRes['ProbAtLeastOne']*100:.4f}%")
    print(f"Uncertainty -> Std. Error: {SimRes['StdErr']:.6f} | 95% Wilson CI: [{SimRes['CiLow']:.6f}, {SimRes['CiHigh']:.6f}]")
    PrevExact=ExactBirthdayProb(GroupSize-1)["ProbAtLeastOne"] if GroupSize>1 else None
    StraddlesHalf=SimRes["CiLow"]<=0.5<=SimRes["CiHigh"]
    CantSplitPrev=PrevExact is not None and SimRes["CiLow"]<=PrevExact<=SimRes["CiHigh"]
    if StraddlesHalf or CantSplitPrev:
        print(f"Btw, with only {Trials:,} trials (SE ~ {SimRes['StdErr']:.4f}) this single run can't statistically separate k = {GroupSize} (exact {ExactRes['ProbAtLeastOne']:.4f}) from k = {GroupSize-1} (exact {PrevExact if PrevExact is not None else 0.0:.4f}) or confirm which side of 0.50 it sits on. Use the high-N sweep in Q2 as the real confirmation :)")
    else:
        print(f"Actually, this run's CI excludes both 0.50 & the k = {GroupSize-1} exact probability, so it is statistically separable at this trial count.")
    CsvPath=RecordQ1Csv(SimRes,ExactRes["ProbAtLeastOne"],FileName="T1.Q1.csv")
    print(f"Recorded -> Trial by trial log saved to '{CsvPath}':)")
    ExcelPath=ExportQ1Excel(SimRes,ExactRes)
    print(f"Excel Exported -> Summary & convergence chart saved to Task1.Q1 in '{ExcelPath}':D")
def RunT1Q2():
    PrintStepHeader(9,"Task 1","Q2","Find the smallest group size for which the exact probability exceeds 0.5, and confirm it by simulation.")
    SeedRng(9)
    print("Yooooo, I personally recommend 100K MC trials as it drops SE to ~0.00158 & cleanly separates k=22 & k=23 across 0.50 :)")
    TrialsPerGroup=PromptIntInput("No. of MC trials per group size [default 100K]: ",lambda v:v>0,"Bro, simulation trials must be at least 1 :)",100000)
    with EphemeralMemeLoader(TrialsPerGroup):
        SweepRes=FindThresholdAndSweep(TrialsPerGroup)
    print(f"Exact Smallest Group Size (P > 0.50): k = {SweepRes['ExactMinGroup']}")
    if SweepRes["SimMinGroup"] is not None:
        print(f"Simulated Smallest Group Size (95% Wilson CI lower bound > 0.50): k = {SweepRes['SimMinGroup']}")
        if SweepRes["SimResolved"]:
            print(f"Resolution Check -> the k = {SweepRes['SimMinGroup']-1} CI upper bound sits at or below 0.50, so the crossing is statistically bracketed between k = {SweepRes['SimMinGroup']-1} & k = {SweepRes['SimMinGroup']}")
        else:
            print(f"Resolution Check -> the k = {SweepRes['SimMinGroup']-1} CI still touches 0.50, so this trial count can't fully bracket the crossing. Try more MC trials :)")
    else:
        print("Simulated Smallest Group Size: not resolved at this trial count (no CI lower bound cleared 0.50). Try more MC trials :)")
    print("\nBoundary Zoom Around 50% Inflection Point (with 95% CIs):")
    for Row in SweepRes["SweepLogs"]:
        if 20<=Row["GroupSize"]<=25:
            Marker=" <-- CROSSES 0.50" if Row["GroupSize"]==SweepRes["ExactMinGroup"] else ""
            if Row["GroupSize"]==SweepRes["SimMinGroup"]:
                Marker+=" <-- CI CLEARS 0.50"
            print(f"k = {Row['GroupSize']:2d} | Exact: {Row['ExactProb']:.6f} | Sim: {Row['EmpProb']:.6f} | SE: {Row['StdErr']:.6f} | 95% CI: [{Row['CiLow']:.6f}, {Row['CiHigh']:.6f}]{Marker}")
    CsvPath=RecordQ2Csv(SweepRes,FileName="T1.Q2.csv")
    print(f"\nRecorded -> Group size sweep log saved to '{CsvPath}':)")
    ExcelPath=ExportQ2Excel(SweepRes)
    print(f"Excel Exported -> Curve saved to Task1.Q2 sheet in the '{ExcelPath}':D")
def Main():
    SetupConsole()
    print(f"{GreenAnsi}{BoldAnsi}PUSL2018 Term Project{ResetAnsi}  {DimAnsi}\u00b7{ResetAnsi}  {BlueAnsi}{BoldAnsi}Task 0 & Task 1{ResetAnsi}  {DimAnsi}\u00b7{ResetAnsi}  {GreenAnsi}{BoldAnsi} Powered by Team Z{ResetAnsi}")
    print(f"{DimAnsi}Here, Master Seed = {Seed} (override with env NH) | every step re-seeds its own stream, so reruns reproduce identical numbers{ResetAnsi}")
    print("Monte Carlo Simulation Suite: Archery Target (Task 0: Q0 -> Q6) & Birthday Redundancy (Task 1: Q0 -> Q2)")
    Task0Steps=[
        (RunT0Q0,"Task 0 \u00b7 Q1"),
        (RunT0Q1,"Task 0 \u00b7 Q2"),
        (RunT0Q2,"Task 0 \u00b7 Q3"),
        (RunT0Q3,"Task 0 \u00b7 Q4"),
        (RunT0Q4,"Task 0 \u00b7 Q5"),
        (RunT0Q5,"Task 0 \u00b7 Q6"),
        (RunT0Q6,None)
    ]
    Task1Steps=[
        (RunT1Q0,"Task 1 \u00b7 Q1"),
        (RunT1Q1,"Task 1 \u00b7 Q2"),
        (RunT1Q2,None)
    ]
    while True:
        for StepFunc,NextLabel in Task0Steps:
            StepFunc()
            if NextLabel is not None:
                PauseNext(NextLabel)
        if not PromptTask0SignOff():
            break
    for StepFunc,NextLabel in Task1Steps:
        StepFunc()
        if NextLabel is not None:
            PauseNext(NextLabel)
    print()
    print(f"{GreenAnsi}All questions across Task 0 (Q0 -> Q6) & Task 1 (Q0 -> Q2) are completed & synced to 'TeamZ.xlsx'. For further reference, all CSV files are available too :){ResetAnsi}")
if __name__=="__main__":
    try:
        Main()
    except (KeyboardInterrupt,EOFError):
        print("\nSimulation aborted on your request.")
    except ValueError as Err:
        print(Err)