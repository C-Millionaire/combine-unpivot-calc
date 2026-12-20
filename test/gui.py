"""Drive the installed extension through its real menu and dialogs on the virtual screen. Usage: gui.py <pipe>  (DISPLAY set)"""
import sys, subprocess as sp, threading, time, os
import uno
H=os.path.dirname(os.path.abspath(__file__)); O=sys.argv[2]+'/../'
l=uno.getComponentContext(); r=l.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',l)
for _ in range(300):
    try: ctx=r.resolve(f'uno:pipe,name={sys.argv[1]};urp;StarOffice.ComponentContext'); break
    except Exception: time.sleep(.1)
sm=ctx.ServiceManager
desk=sm.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
def x(*a): return sp.run(['xdotool',*a],capture_output=True,text=True).stdout.split()
def until(f,what,t=20):
    end=time.time()+t
    while time.time()<end:
        v=f()
        if v: return v
        time.sleep(.1)
    shot('timeout'); sys.exit('timed out: '+what)
def shot(n): sp.run(['import','-window','root',O+n+'.png'])
def focused(w):
    """Give a window the keyboard and wait until it has it."""
    def has():
        x('windowfocus',w); return x('getwindowfocus')==[w]
    until(has,'keyboard focus')
def dialogs(): return x('search','--onlyvisible','--name','^Combine & Unpivot$')
d=desk.loadComponentFromURL('private:factory/scalc','_blank',0,()); S=d.Sheets
import random; random.seed(4)
for i,n in enumerate(('January','February','March')):
    if i: S.insertNewByName(n,i)
    else: S.getByIndex(0).Name=n
    rows=[('Client','Project','Hours','Amount')]+[(random.choice(('Aker Bakery','Lund Books','North Cafe')),random.choice(('Website','Logo','Newsletter')),float(h:=random.randint(2,20)),h*65.0) for _ in range(7)]
    s=S.getByName(n); s.getCellRangeByPosition(0,0,3,7).setDataArray(tuple(rows)); s.getCellRangeByPosition(0,0,3,0).CharWeight=150.0; s.Columns.OptimalWidth=True
c=d.CurrentController; c.Frame.ContainerWindow.setPosSize(0,0,1280,860,15); c.Frame.activate()
def focus(w): focused(w)
def menu(cmd,pic=None):
    """Tools > Add-Ons > Combine & Unpivot > item, with the keyboard. (Dispatching over the bridge would run on the
    wrong thread: GTK's file picker then crashes LibreOffice even without this extension.)"""
    main=until(lambda:x('search','--onlyvisible','--name','LibreOffice Calc'),'main window')[-1]; x('windowactivate','--sync',main); time.sleep(.3)
    for k in ['alt+t','Up','Right','Right']+['Down']*['sheets','files','unpivot'].index(cmd): x('key',k); time.sleep(.25)
    if pic: shot(pic)
    x('key','Return')
def command(cmd,name,keys):
    menu(cmd,name+'-menu')
    w1=until(dialogs,name+' dialog')[-1]; focused(w1); time.sleep(.5); shot(name+'-dialog')
    for k in keys: x('key','--clearmodifiers',k)
    if 'Escape' in keys: until(lambda:not dialogs(),name+' closing'); return
    w2=until(lambda:[q for q in dialogs() if q!=w1] ,name+' message')[-1]; time.sleep(.5); shot(name+'-message'); focused(w2); x('key','Return'); until(lambda:not dialogs(),name+' closing')
    print(name,S.ElementNames); time.sleep(.3); shot(name+'-result')
fails=0
def ok(n,v,i=''):
    global fails; fails+=not v; print('ok  ' if v else 'FAIL',n,'' if v else i)
def rows(n):
    k=S.getByName(n).createCursor(); k.gotoEndOfUsedArea(False); a=k.RangeAddress; return S.getByName(n).getCellRangeByPosition(0,0,a.EndColumn,a.EndRow).DataArray
command('sheets','cancel',['Escape']); ok('cancel changes nothing',len(S.ElementNames)==3,S.ElementNames)
command('sheets','combine',['Return']); ok('combine',len(rows('Combined'))==22,len(rows('Combined')))
command('sheets','again',['Return']); ok('earlier result left out the second time',len(rows('Combined 2'))==22,len(rows('Combined 2')))
S.removeByName('Combined 2')
S.insertNewByName('Wide',S.Count); w=S.getByName('Wide')
w.getCellRangeByPosition(0,0,4,3).setDataArray((('Region','2023','2024','2025','2026'),('EU',1.,2.,3.,4.),('US',5.,6.,'',8.),('Asia',9.,10.,11.,12.)))

c.setActiveSheet(w); c.select(w.getCellByPosition(1,1))
command('unpivot','unpivot',['Return']); ok('unpivot',len(rows('Unpivoted'))==12)
# an empty cell far from any table gives a message, not a crash
c.setActiveSheet(w); c.select(w.getCellByPosition(20,40))
menu('unpivot')
e=until(dialogs,'error message')[-1]; time.sleep(.5); shot('error-message'); focused(e); x('key','Return'); until(lambda:not dialogs(),'error closing'); ok('error message closes',True)
# files, through the real file picker
W=O+'pick/'; os.makedirs(W,exist_ok=True)
for n,v in (('north.csv','Shop,Sales\nNorth,5\n'),('south.csv','Sales,Shop\n7,South\n')): open(W+n,'w').write(v)
menu('files')
f=until(lambda:x('search','--onlyvisible','--name','Choose the files'),'file picker')[-1]; focused(f); time.sleep(1)
x('key','ctrl+l'); x('type','--delay','15',W); time.sleep(1); shot('picker'); x('key','Return'); time.sleep(1.5)
shot('picker2')
if x('search','--onlyvisible','--name','Choose the files'):
    x('key','ctrl+a'); time.sleep(.5); shot('picker3'); x('key','Return')
w1=until(dialogs,'files dialog',12)[-1]; time.sleep(.5); shot('files-dialog'); focused(w1)
x('key','Return')
w2=until(lambda:[q for q in dialogs() if q!=w1],'files message')[-1]; time.sleep(.5); shot('files-message'); focused(w2); x('key','Return'); until(lambda:not dialogs(),'files closing')
print(S.ElementNames); n=[q for q in S.ElementNames if q.startswith('Combined')][-1]; print(rows(n))
ok('files',rows(n)==(('Source','Shop','Sales'),('north.csv','North',5.0),('south.csv','South',7.0)),rows(n))
print(fails,'failed'); d.close(True); sys.exit(bool(fails))
