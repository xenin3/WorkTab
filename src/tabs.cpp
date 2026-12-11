#include "tabs.h"
#include "layout.h"
#include "window-layout.h"
#include "tab-color.h"
#include <windowsx.h>

HRESULT Tabs::QueryInterface(REFIID i,void** p){
    if(!p)return E_POINTER;*p=nullptr;
    if(i==IID_IUnknown||i==IID_IDispatch)*p=static_cast<IDispatch*>(this);
    else if(i==IID_IOleObject)*p=static_cast<IOleObject*>(this);
    else if(i==IID_IOleWindow||i==IID_IOleInPlaceObject)*p=static_cast<IOleInPlaceObject*>(this);
    else if(i==IID_IOleInPlaceActiveObject)*p=static_cast<IOleInPlaceActiveObject*>(this);
    else if(i==IID_IOleControl)*p=static_cast<IOleControl*>(this);
    else if(i==IID_IViewObject||i==IID_IViewObject2)*p=static_cast<IViewObject2*>(this);
    else if(i==IID_IPersist||i==IID_IPersistStream||i==IID_IPersistStreamInit)*p=static_cast<IPersistStreamInit*>(this);
    else if(i==__uuidof(ITabBinding))*p=static_cast<ITabBinding*>(this);
    if(!*p)return E_NOINTERFACE;AddRef();return S_OK;
}
void Tabs::destroy(){
    session=nullptr;
    // Destruction can start at refcount zero. Detach window callbacks before
    // DestroyWindow dispatches WM_NCDESTROY; proc must not AddRef/Release an
    // already destructing control and delete it a second time.
    if(hwnd&&IsWindow(hwnd))SetWindowLongPtrW(hwnd,GWLP_USERDATA,0);
    if(oleHwnd&&IsWindow(oleHwnd))SetWindowLongPtrW(oleHwnd,GWLP_USERDATA,0);
    if(seamWindow&&IsWindow(seamWindow))SetWindowLongPtrW(seamWindow,GWLP_USERDATA,0);
    Unmount();if(oleHwnd&&IsWindow(oleHwnd))DestroyWindow(oleHwnd);oleHwnd=nullptr;tooltip=nullptr;
}
bool Tabs::Mount(HWND frame){
    if(!frame){compactFrame=nullptr;if(hwnd)ShowWindow(hwnd,SW_HIDE);if(seamWindow)ShowWindow(seamWindow,SW_HIDE);return true;}
    if(!windowlayout::reserveFrame(frame,oleHwnd,hostWindow,frame==compactFrame))return false;
    RECT reserved{};if(!GetWindowRect(frame,&reserved)||reserved.right<=reserved.left||reserved.bottom<=reserved.top)return false;
    if(compactFrame==frame){layout();return true;}
    // Keep rendering independent of Office's replaceable OLE/pane containers.
    // The root child survives a pane rebuild; CTP continues to reserve space.
    if(!hwnd){
        auto context=SetThreadDpiAwarenessContext(GetWindowDpiAwarenessContext(hostWindow));
        hwnd=CreateWindowExW(0,L"openOfficetab.Tabs",i18n::text(session?session->language():0,L"文档标签"),WS_CHILD|WS_CLIPSIBLINGS|WS_TABSTOP,0,0,1,1,hostWindow,nullptr,module,this);
        if(context)SetThreadDpiAwarenessContext(context);
        if(!hwnd){log(L"chrome.displayCreate.failed",HRESULT_FROM_WIN32(GetLastError()));return false;}
        if(tooltip)DestroyWindow(tooltip);
        tooltip=CreateWindowExW(WS_EX_TOPMOST,TOOLTIPS_CLASSW,nullptr,WS_POPUP|TTS_ALWAYSTIP|TTS_NOPREFIX,CW_USEDEFAULT,CW_USEDEFAULT,CW_USEDEFAULT,CW_USEDEFAULT,hwnd,nullptr,module,nullptr);
        TOOLINFOW t{sizeof(t)};t.uFlags=TTF_IDISHWND|TTF_SUBCLASS;t.hwnd=hwnd;t.uId=(UINT_PTR)hwnd;t.lpszText=LPSTR_TEXTCALLBACKW;SendMessageW(tooltip,TTM_ADDTOOLW,0,(LPARAM)&t);SendMessageW(tooltip,TTM_SETMAXTIPWIDTH,0,700);
    }
    compactFrame=frame;ShowWindow(oleHwnd,SW_HIDE);
    layout();ShowWindow(hwnd,session&&session->showTabs(hostWindow)?SW_SHOWNOACTIVATE:SW_HIDE);return true;
}
void Tabs::Unmount(){
    if(windowlayout::reserveFrame(compactFrame,oleHwnd,hostWindow,true))ShowWindow(compactFrame,SW_SHOWNOACTIVATE);
    compactFrame=nullptr;
    if(seamWindow&&IsWindow(seamWindow)){SetWindowLongPtrW(seamWindow,GWLP_USERDATA,0);DestroyWindow(seamWindow);}seamWindow=nullptr;
    if(tooltip)DestroyWindow(tooltip);tooltip=nullptr;if(hwnd&&IsWindow(hwnd))DestroyWindow(hwnd);hwnd=nullptr;
}
void Tabs::layout(){if(hwnd&&compactFrame&&IsWindow(compactFrame)&&!layingOut){
    if(!windowlayout::reserveFrame(compactFrame,oleHwnd,hostWindow,true)){if(seamWindow)ShowWindow(seamWindow,SW_HIDE);ShowWindow(hwnd,SW_HIDE);return;}
    layingOut=true;
    auto context=SetThreadDpiAwarenessContext(GetWindowDpiAwarenessContext(hostWindow));RECT r{},current{};GetWindowRect(compactFrame,&r);MapWindowPoints(nullptr,hostWindow,(POINT*)&r,2);GetWindowRect(hwnd,&current);MapWindowPoints(nullptr,hostWindow,(POINT*)&current,2);
    if(!EqualRect(&r,&current))SetWindowPos(hwnd,HWND_TOP,r.left,r.top,r.right-r.left,r.bottom-r.top,SWP_NOACTIVATE);
    else if(::GetWindow(hostWindow,GW_CHILD)!=hwnd&&::GetWindow(hostWindow,GW_CHILD)!=seamWindow)SetWindowPos(hwnd,HWND_TOP,0,0,0,0,SWP_NOMOVE|SWP_NOSIZE|SWP_NOACTIVATE);
    if(windowlayout::reserveFrame(compactFrame,oleHwnd,hostWindow,true)&&(GetWindowLongPtrW(compactFrame,GWL_STYLE)&WS_VISIBLE))ShowWindow(compactFrame,SW_HIDE);
    layoutSeam();
    if(context)SetThreadDpiAwarenessContext(context);
    layingOut=false;
}}
void Tabs::layoutSeam(){
    RECT r{};HIGHCONTRASTW contrast{sizeof(contrast)};SystemParametersInfoW(SPI_GETHIGHCONTRAST,sizeof(contrast),&contrast,0);
    bool show=session&&session->settings.barStyle==1&&session->settings.position==1&&session->showTabs(hostWindow)&&!(contrast.dwFlags&HCF_HIGHCONTRASTON)&&windowlayout::seamRect(compactFrame,oleHwnd,hostWindow,r);
    if(!show){if(seamWindow)ShowWindow(seamWindow,SW_HIDE);return;}
    if(!seamWindow){WNDCLASSEXW c{sizeof(c)};c.hInstance=module;c.lpszClassName=L"openOfficetab.Seam";c.lpfnWndProc=seamProc;RegisterClassExW(&c);
        seamWindow=CreateWindowExW(WS_EX_TRANSPARENT|WS_EX_NOACTIVATE,c.lpszClassName,L"",WS_CHILD|WS_CLIPSIBLINGS,r.left,r.top,r.right-r.left,r.bottom-r.top,hostWindow,nullptr,module,this);}
    if(seamWindow){RECT current{};GetWindowRect(seamWindow,&current);MapWindowPoints(nullptr,hostWindow,(POINT*)&current,2);
        if(!EqualRect(&r,&current))SetWindowPos(seamWindow,HWND_TOP,r.left,r.top,r.right-r.left,r.bottom-r.top,SWP_NOACTIVATE);
        else{HWND first=::GetWindow(hostWindow,GW_CHILD);if(first!=seamWindow&&!(first==hwnd&&::GetWindow(hwnd,GW_HWNDNEXT)==seamWindow))SetWindowPos(seamWindow,HWND_TOP,0,0,0,0,SWP_NOMOVE|SWP_NOSIZE|SWP_NOACTIVATE);}
        ShowWindow(seamWindow,SW_SHOWNOACTIVATE);InvalidateRect(seamWindow,nullptr,FALSE);}
}
LRESULT CALLBACK Tabs::seamProc(HWND w,UINT message,WPARAM wp,LPARAM lp){
    auto self=(Tabs*)GetWindowLongPtrW(w,GWLP_USERDATA);if(message==WM_NCCREATE){self=(Tabs*)((CREATESTRUCTW*)lp)->lpCreateParams;SetWindowLongPtrW(w,GWLP_USERDATA,(LONG_PTR)self);}
    if(message==WM_NCHITTEST)return HTTRANSPARENT;if(message==WM_MOUSEACTIVATE)return MA_NOACTIVATE;if(message==WM_ERASEBKGND)return 1;
    if(message==WM_PAINT){PAINTSTRUCT ps;HDC dc=BeginPaint(w,&ps);RECT rect{};GetClientRect(w,&rect);COLORREF background=self&&self->session?self->session->surroundColor():tabcolor::surround(false);HBRUSH brush=CreateSolidBrush(background);FillRect(dc,&rect,brush);DeleteObject(brush);EndPaint(w,&ps);return 0;}
    if(message==WM_NCDESTROY){if(self&&self->seamWindow==w)self->seamWindow=nullptr;SetWindowLongPtrW(w,GWLP_USERDATA,0);}
    return DefWindowProcW(w,message,wp,lp);
}
HRESULT Tabs::activate(HWND parent,LPCRECT supplied,bool focus){
    if(!site)return E_FAIL;
    if(!inPlace)inPlace=site.as<IOleInPlaceSite>();
    if(!inPlace)return E_NOINTERFACE;
    RECT pos=supplied?*supplied:RECT{0,0,700,40},clip=pos;
    if(!activated){HRESULT hr=inPlace->CanInPlaceActivate();if(FAILED(hr))return hr;inPlace->OnInPlaceActivate();activated=true;}
    Ptr<IOleInPlaceFrame> frame;Ptr<IOleInPlaceUIWindow> doc;
    OLEINPLACEFRAMEINFO fi{sizeof(fi)};
    inPlace->GetWindowContext(frame.out(),doc.out(),&pos,&clip,&fi);
    if(!parent)inPlace->GetWindow(&parent);
    if(!oleHwnd){
        WNDCLASSEXW c{sizeof(c)};c.lpfnWndProc=proc;c.hInstance=module;c.hCursor=LoadCursorW(nullptr,IDC_ARROW);c.lpszClassName=L"openOfficetab.Tabs";c.style=CS_DBLCLKS;RegisterClassExW(&c);
        oleHwnd=CreateWindowExW(0,c.lpszClassName,i18n::text(session?session->language():0,L"文档标签"),WS_CHILD|WS_VISIBLE|WS_CLIPSIBLINGS|WS_TABSTOP,pos.left,pos.top,pos.right-pos.left,pos.bottom-pos.top,parent,nullptr,module,this);
        if(!oleHwnd)return HRESULT_FROM_WIN32(GetLastError());
    }else{if(!compactFrame)SetParent(oleHwnd,parent);SetObjectRects(&pos,&clip);if(!hwnd)ShowWindow(oleHwnd,SW_SHOW);}
    site->ShowObject();
    // The OLE window only reserves space. Requesting UI activation asks Office
    // to remove its document menus/tools, although this control has none to
    // replace them with. Keyboard focus belongs to our separate native child.
    // Office may deliver UIACTIVATE to an inactive pane after native layout
    // has settled. SetFocus on that child also activates its SDI document,
    // silently undoing the user's selection. An OLE callback is not a request
    // to switch documents or interrupt a native move/formula input session.
    if(focus&&hwnd){
        HWND root=GetAncestor(hwnd,GA_ROOT);
        if(root&&GetAncestor(GetActiveWindow(),GA_ROOT)==root&&GetAncestor(GetForegroundWindow(),GA_ROOT)==root&&
            IsWindowVisible(hwnd)&&IsWindowEnabled(hwnd)&&(!session||(!session->windowFrameBusy()&&!session->excelEditing())))SetFocus(hwnd);
    }
    // Office may activate the OLE window after Visible/Add has returned. Do not
    // leave the first layout waiting for the 750 ms recovery timer.
    if(session)session->defer();
    return S_OK;
}
HRESULT Tabs::DoVerb(LONG v,LPMSG,IOleClientSite* s,LONG,HWND p,LPCRECT r){
    if(s)SetClientSite(s);
    if(v==OLEIVERB_HIDE){if(oleHwnd)ShowWindow(oleHwnd,SW_HIDE);UIDeactivate();return S_OK;}
    if(v==OLEIVERB_SHOW||v==OLEIVERB_INPLACEACTIVATE||v==OLEIVERB_PRIMARY||v==OLEIVERB_UIACTIVATE)return activate(p,r,v==OLEIVERB_UIACTIVATE);
    return OLEOBJ_E_NOVERBS;
}
HRESULT Tabs::InPlaceDeactivate(){UIDeactivate();if(oleHwnd)ShowWindow(oleHwnd,SW_HIDE);if(activated&&inPlace)inPlace->OnInPlaceDeactivate();activated=false;inPlace.reset();return S_OK;}
HRESULT Tabs::TranslateAccelerator(LPMSG m){
    if(!m||!session||m->message!=WM_KEYDOWN)return S_FALSE;
    if(m->wParam==VK_LEFT||m->wParam==VK_RIGHT){auto v=session->tabViews(hostWindow);if(v.empty())return S_FALSE;size_t idx=0;for(size_t i=0;i<v.size();i++)if(v[i]->id==session->displayedTabId(hostWindow))idx=i;idx=m->wParam==VK_RIGHT?(idx+1)%v.size():(idx+v.size()-1)%v.size();session->activate(v[idx]->id,hostWindow);return S_OK;}
    if(m->wParam==VK_DELETE){session->close(session->displayedTabId(hostWindow));return S_OK;}
    if(m->wParam==VK_ESCAPE){finishResize(true);pressed=0;dragging=false;if(GetCapture()==hwnd)ReleaseCapture();auto v=session->find(session->activeId);if(v)SetFocus(v->hwnd);return S_OK;}
    return S_FALSE;
}
unsigned long long Tabs::at(POINT p)const{for(auto& x:hit)if(PtInRect(&x.second,p))return x.first;return 0;}
std::wstring Tabs::hintAt(POINT p)const{
    auto view=session?session->find(at(p)):nullptr;
    if(view)return view->path.empty()?view->title:view->path;
    if(PtInRect(&addRect,p))return L"Dokumen baru";
    return L"";
}
static bool showsClose(const RECT& r,int scale){return r.right-r.left>=MulDiv(tablayout::closeMinWidth,scale,96);}
static RECT closeButtonRect(const RECT& r,int scale){
    int slant=MulDiv(6,scale,96);
    int size=MulDiv(14,scale,96);
    int right=r.right-slant-MulDiv(2,scale,96);
    int cy=(r.top+r.bottom)/2;
    return RECT{right-size,cy-size/2,right,cy-size/2+size};
}
bool Tabs::closeAt(POINT p)const{
    int scale=dpi(hwnd);
    for(auto& x:hit){
        if(PtInRect(&x.second,p)){
            if(!showsClose(x.second,scale))return false;
            RECT cr=closeButtonRect(x.second,scale);
            InflateRect(&cr,MulDiv(3,scale,96),MulDiv(3,scale,96));
            return PtInRect(&cr,p)!=0;
        }
    }
    return false;
}
unsigned long long Tabs::edgeAt(POINT p)const{
    int grip=std::max(3,MulDiv(4,dpi(hwnd),96));
    for(auto& x:hit){RECT r{x.second.right-grip,x.second.top,x.second.right+grip,x.second.bottom};if(PtInRect(&r,p))return x.first;}
    return 0;
}
void Tabs::finishResize(bool cancel){
    auto id=resizing;resizing=0;
    if(cancel&&session){auto v=session->find(id);if(v){if(v->mixedGroup&&session->mixed)session->mixed->setWidth(*session,id,resizeOriginalWidth);else v->manualTabWidth=resizeOriginalWidth;session->redraw();}}
    if(id&&!cancel&&session){auto view=session->find(id);if(view)session->persistView(*view);}
    if(id&&hwnd&&GetCapture()==hwnd)ReleaseCapture();
    if(id&&hwnd&&GetFocus()==hwnd&&IsWindow(resizePreviousFocus))SetFocus(resizePreviousFocus);
    if(id)resizePreviousFocus=nullptr;
}
static void fill(HDC d,RECT r,COLORREF c){HBRUSH b=CreateSolidBrush(c);FillRect(d,&r,b);DeleteObject(b);}
static void text(HDC d,std::wstring s,RECT r,COLORREF c,UINT flags=DT_SINGLELINE|DT_VCENTER|DT_END_ELLIPSIS|DT_NOPREFIX){SetTextColor(d,c);DrawTextW(d,s.c_str(),(int)s.size(),&r,flags);}
static Gdiplus::Color color(COLORREF c,BYTE alpha=255){return Gdiplus::Color(alpha,GetRValue(c),GetGValue(c),GetBValue(c));}
static void rounded(HDC d,RECT r,int diameter,COLORREF bg,COLORREF border,bool outline=false){
    using namespace Gdiplus;
    if(r.right<=r.left||r.bottom<=r.top)return;
    Graphics g(d);g.SetSmoothingMode(SmoothingModeAntiAlias);GraphicsPath path;
    REAL x=(REAL)r.left+.5f,y=(REAL)r.top+.5f,w=(REAL)(r.right-r.left)-1.f,h=(REAL)(r.bottom-r.top)-1.f,a=(REAL)std::min<LONG>(diameter,std::min(r.right-r.left-1,r.bottom-r.top-1));
    if(a<=0){fill(d,r,bg);return;}
    path.AddArc(x,y,a,a,180,90);path.AddArc(x+w-a,y,a,a,270,90);path.AddArc(x+w-a,y+h-a,a,a,0,90);path.AddArc(x,y+h-a,a,a,90,90);path.CloseFigure();
    SolidBrush brush(color(bg));g.FillPath(&brush,&path);if(outline){Pen pen(color(border),1.f);g.DrawPath(&pen,&path);}
}
// Office Tab v19 style slanted trapezoid tab with smooth rounded top corners and optional top accent.
static void trapezoidTab(HDC d,RECT r,int slant,int topRadius,COLORREF bg,COLORREF border,bool openBottom,bool towardTop,bool drawAccent,COLORREF accentCol,int scale){
    using namespace Gdiplus;
    if(r.right<=r.left||r.bottom<=r.top)return;
    Graphics g(d);g.SetSmoothingMode(SmoothingModeAntiAlias);
    if(towardTop){g.TranslateTransform(0.f,(REAL)(r.top+r.bottom));g.ScaleTransform(1.f,-1.f);}
    REAL x=(REAL)r.left+.5f,y=(REAL)r.top+.5f;
    REAL w=(REAL)(r.right-r.left)-1.f,h=(REAL)(r.bottom-r.top);
    REAL s=std::min((REAL)slant,w*0.26f);
    REAL rad=std::min((REAL)topRadius,std::min(h*0.35f,(w-2.f*s)*0.35f));
    if(rad<2.f)rad=2.f;
    REAL botY=openBottom?(y+h):(y+h-1.f);
    REAL foot=std::min(4.f,s*0.45f);

    GraphicsPath fillPath;
    fillPath.AddLine(x-foot,botY,x+s-rad*0.25f,y+rad*0.85f);
    fillPath.AddBezier(x+s-rad*0.25f,y+rad*0.85f,x+s+rad*0.1f,y,x+s+rad*0.5f,y,x+s+rad,y);
    fillPath.AddLine(x+s+rad,y,x+w-s-rad,y);
    fillPath.AddBezier(x+w-s-rad,y,x+w-s-rad*0.5f,y,x+w-s-rad*0.1f,y,x+w-s+rad*0.25f,y+rad*0.85f);
    fillPath.AddLine(x+w-s+rad*0.25f,y+rad*0.85f,x+w+foot,botY);
    fillPath.CloseFigure();

    SolidBrush brush(color(bg));
    g.FillPath(&brush,&fillPath);

    GraphicsPath strokePath;
    strokePath.AddLine(x-foot,botY,x+s-rad*0.25f,y+rad*0.85f);
    strokePath.AddBezier(x+s-rad*0.25f,y+rad*0.85f,x+s+rad*0.1f,y,x+s+rad*0.5f,y,x+s+rad,y);
    strokePath.AddLine(x+s+rad,y,x+w-s-rad,y);
    strokePath.AddBezier(x+w-s-rad,y,x+w-s-rad*0.5f,y,x+w-s-rad*0.1f,y,x+w-s+rad*0.25f,y+rad*0.85f);
    strokePath.AddLine(x+w-s+rad*0.25f,y+rad*0.85f,x+w+foot,botY);
    if(!openBottom)strokePath.CloseFigure();

    Pen pen(color(border),1.f);
    pen.SetLineJoin(LineJoinRound);
    g.DrawPath(&pen,&strokePath);

    if(drawAccent){
        REAL thick=std::max(2.f,(REAL)scale/96.f*2.f);
        REAL ax1=x+s+rad*0.65f,ax2=x+w-s-rad*0.65f;
        if(ax2>ax1+4.f){
            Pen accentPen(color(accentCol),thick);
            accentPen.SetStartCap(LineCapRound);accentPen.SetEndCap(LineCapRound);
            g.DrawLine(&accentPen,ax1,y+thick*0.5f,ax2,y+thick*0.5f);
        }
    }
}
// Slanted parallelogram "+" button matching the trapezoid tab angle.
static void drawParallelogramAdd(HDC d,RECT r,int scale,COLORREF fillCol,COLORREF borderCol,COLORREF plusCol){
    using namespace Gdiplus;
    if(r.right<=r.left||r.bottom<=r.top)return;
    Graphics g(d);g.SetSmoothingMode(SmoothingModeAntiAlias);
    REAL x=(REAL)r.left+.5f,y=(REAL)r.top+.5f;
    REAL w=(REAL)(r.right-r.left)-1.f,h=(REAL)(r.bottom-r.top)-1.f;
    REAL slant=(REAL)MulDiv(6,scale,96);
    PointF pts[4]={
        {x,y},
        {x+w-slant,y},
        {x+w,y+h},
        {x+slant,y+h}
    };
    GraphicsPath path;
    path.AddPolygon(pts,4);
    SolidBrush brush(color(fillCol));
    g.FillPath(&brush,&path);
    Pen borderPen(color(borderCol),1.f);
    borderPen.SetLineJoin(LineJoinRound);
    g.DrawPath(&borderPen,&path);

    REAL cx=x+w*0.5f,cy=y+h*0.5f;
    REAL arm=(REAL)MulDiv(4,scale,96);
    REAL stroke=std::max(1.2f,(REAL)scale/96.f*1.3f);
    Pen plusPen(color(plusCol),stroke);
    plusPen.SetStartCap(LineCapRound);plusPen.SetEndCap(LineCapRound);
    g.DrawLine(&plusPen,cx-arm,cy,cx+arm,cy);
    g.DrawLine(&plusPen,cx,cy-arm,cx,cy+arm);
}
static void drawCloseGlyph(HDC d,RECT r,int scale,COLORREF fg,bool hovered,bool dark){
    using namespace Gdiplus;
    Graphics g(d);g.SetSmoothingMode(SmoothingModeAntiAlias);
    REAL cx=(REAL)(r.left+r.right)*0.5f,cy=(REAL)(r.top+r.bottom)*0.5f;
    if(hovered){
        REAL dia=(REAL)MulDiv(14,scale,96);
        SolidBrush hb(color(dark?RGB(82,82,82):RGB(224,226,228)));
        g.FillEllipse(&hb,cx-dia*0.5f,cy-dia*0.5f,dia,dia);
    }
    REAL arm=(REAL)MulDiv(3,scale,96);
    REAL stroke=std::max(1.0f,(REAL)scale/96.f*1.1f);
    Pen pen(color(fg),stroke);
    pen.SetStartCap(LineCapRound);pen.SetEndCap(LineCapRound);
    g.DrawLine(&pen,cx-arm,cy-arm,cx+arm,cy+arm);
    g.DrawLine(&pen,cx+arm,cy-arm,cx-arm,cy+arm);
}
static int textWidthPx(HDC d,const std::wstring& s){
    if(s.empty())return 0;
    SIZE sz{};GetTextExtentPoint32W(d,s.c_str(),(int)s.size(),&sz);
    return (int)sz.cx;
}
static void drawTabTitle(HDC d,const std::wstring& title,RECT label,COLORREF fg){
    if(label.right<=label.left||label.bottom<=label.top||title.empty())return;
    SetTextColor(d,fg);
    int availW=label.right-label.left;
    TEXTMETRICW tm{};GetTextMetricsW(d,&tm);
    int lineH=std::max(1,(int)tm.tmHeight-1);
    bool allowTwoLines=(label.bottom-label.top)>=lineH*2;
    if(!allowTwoLines||textWidthPx(d,title)<=availW){
        DrawTextW(d,title.c_str(),(int)title.size(),&label,DT_SINGLELINE|DT_CENTER|DT_VCENTER|DT_END_ELLIPSIS|DT_NOPREFIX);
        return;
    }
    // Split cleanly into up to 2 centered lines with natural separator breaks and ellipsis on line 2.
    size_t fit=1;
    while(fit<title.size()&&textWidthPx(d,title.substr(0,fit+1))<=availW)fit++;
    size_t split=fit;
    size_t minBreak=fit/2;
    for(size_t i=fit;i>minBreak;i--){
        wchar_t ch=title[i-1];
        if(ch==L' '||ch==L'-'||ch==L'_'||ch==L'.'){split=i;break;}
    }
    std::wstring line1=title.substr(0,split);
    while(!line1.empty()&&line1.back()==L' ')line1.pop_back();
    size_t restStart=split;
    while(restStart<title.size()&&title[restStart]==L' ')restStart++;
    std::wstring line2=restStart<title.size()?title.substr(restStart):L"";
    if(!line2.empty()&&textWidthPx(d,line2)>availW){
        const std::wstring ell=L"\u2026";
        while(!line2.empty()&&textWidthPx(d,line2+ell)>availW)line2.pop_back();
        while(!line2.empty()&&line2.back()==L' ')line2.pop_back();
        line2+=ell;
    }
    if(line2.empty()){
        DrawTextW(d,line1.c_str(),(int)line1.size(),&label,DT_SINGLELINE|DT_CENTER|DT_VCENTER|DT_END_ELLIPSIS|DT_NOPREFIX);
        return;
    }
    int totalH=lineH*2;
    int top=label.top+std::max(0,((int)(label.bottom-label.top)-totalH)/2);
    RECT r1{label.left,top,label.right,top+lineH};
    RECT r2{label.left,top+lineH,label.right,top+totalH};
    DrawTextW(d,line1.c_str(),(int)line1.size(),&r1,DT_SINGLELINE|DT_CENTER|DT_VCENTER|DT_NOPREFIX);
    DrawTextW(d,line2.c_str(),(int)line2.size(),&r2,DT_SINGLELINE|DT_CENTER|DT_VCENTER|DT_NOPREFIX);
}
static HFONT tabFont(int scale,bool bold=false){
    LOGFONTW lf{};
    lf.lfHeight=-MulDiv(21,scale,192);
    lf.lfWeight=bold?FW_BOLD:FW_NORMAL;
    lf.lfQuality=CLEARTYPE_QUALITY;
    wcscpy_s(lf.lfFaceName,L"Segoe UI");
    return CreateFontIndirectW(&lf);
}
static std::vector<int> preferredWidths(const Session& session,HWND root,HDC dc,int scale,int available){
    auto views=session.tabViews(root);std::vector<int> widths;
    for(auto& view:views){SIZE size{};GetTextExtentPoint32W(dc,view->title.c_str(),(int)view->title.size(),&size);
        int preferred=view->manualTabWidth?view->manualTabWidth:tablayout::preferred(session.settings.tabWidth,session.settings.widthMode==2?0:session.settings.widthMode,MulDiv(size.cx,96,scale),MulDiv(available,96,scale),(int)views.size());
        widths.push_back(MulDiv(preferred,scale,96));}
    return widths;
}
int Session::tabRows(HWND root,int width)const{
    if(!settings.wrapTabs||width<=0)return 1;
    int scale=dpi(root);
    int addReserve=MulDiv(36,scale,96);
    int available=std::max(0,width-MulDiv(12,scale,96)-addReserve);
    HDC dc=GetDC(nullptr);HFONT font=tabFont(scale,true);auto old=SelectObject(dc,font);
    auto widths=preferredWidths(*this,root,dc,scale,available);SelectObject(dc,old);DeleteObject(font);ReleaseDC(nullptr,dc);
    std::vector<bool> manual;for(auto& view:tabViews(root))manual.push_back(view->manualTabWidth!=0);
    bool shrink=settings.widthMode==2;return tablayout::rowCount(widths,available,MulDiv(shrink?tablayout::compactMinWidth:tablayout::minWidth,scale,96),shrink,true,manual,settings.maxTabRows,addReserve);
}
void Tabs::paint(HDC target,RECT rc){
    if(hwnd&&compactFrame&&!layingOut)layoutSeam();
    if(seamWindow)InvalidateRect(seamWindow,nullptr,FALSE);
    int width=rc.right-rc.left,height=rc.bottom-rc.top;if(width<=0||height<=0)return;
    HDC d=CreateCompatibleDC(target);HBITMAP bmp=CreateCompatibleBitmap(target,width,height);auto oldBmp=SelectObject(d,bmp);
    bool dark=session&&session->darkMode();bool contrast=false;HIGHCONTRASTW hc{sizeof(hc)};if(SystemParametersInfoW(SPI_GETHIGHCONTRAST,sizeof(hc),&hc,0))contrast=(hc.dwFlags&HCF_HIGHCONTRASTON)!=0;
    bool towardTop=session&&session->settings.position==3;

    COLORREF accent=dark?RGB(112,166,242):RGB(35,91,180);
    if(session&&session->host==Host::Excel)accent=dark?RGB(91,190,137):RGB(16,124,65);
    if(session&&session->host==Host::PowerPoint)accent=dark?RGB(240,141,107):RGB(196,59,28);

    COLORREF barBg=dark?RGB(34,34,34):RGB(238,238,238);
    if(session&&session->settings.customBarColor&&!dark)barBg=session->settings.barColor;
    COLORREF inactiveBg=dark?RGB(44,44,44):RGB(244,245,246);
    COLORREF hoverBg=dark?RGB(52,52,52):RGB(250,250,251);
    COLORREF activeBg=dark?RGB(60,60,60):RGB(255,255,255);
    COLORREF borderCol=dark?RGB(74,74,74):RGB(210,212,214);
    COLORREF activeBorder=dark?RGB(98,98,98):RGB(192,196,200);
    COLORREF fgInactive=dark?RGB(205,205,205):RGB(78,78,78);
    COLORREF fgActive=dark?RGB(252,252,252):RGB(24,24,24);
    COLORREF closeCol=dark?RGB(160,160,160):RGB(132,132,132);
    COLORREF closeHoverCol=dark?RGB(245,245,245):RGB(36,36,36);

    if(contrast){
        barBg=GetSysColor(COLOR_WINDOW);inactiveBg=barBg;hoverBg=barBg;activeBg=GetSysColor(COLOR_HIGHLIGHT);
        borderCol=GetSysColor(COLOR_WINDOWTEXT);activeBorder=GetSysColor(COLOR_HIGHLIGHTTEXT);
        fgInactive=GetSysColor(COLOR_WINDOWTEXT);fgActive=GetSysColor(COLOR_HIGHLIGHTTEXT);
        closeCol=fgInactive;closeHoverCol=fgActive;
    }

    int scale=dpi(hwnd);
    int slant=MulDiv(7,scale,96),topRadius=MulDiv(6,scale,96);
    int overlap=MulDiv(3,scale,96);
    int addW=MulDiv(30,scale,96),addReserve=MulDiv(38,scale,96);
    int leftInset=MulDiv(6,scale,96);

    RECT local{0,0,width,height};
    fill(d,local,barBg);
    SetBkMode(d,TRANSPARENT);

    HFONT font=tabFont(scale,false);auto oldFont=SelectObject(d,font);
    HFONT boldFont=tabFont(scale,true);
    int configuredRowDip=session?session->settings.tabHeight:tablayout::rowHeight;
    int targetRowPx=std::max(MulDiv(24,scale,96),MulDiv(configuredRowDip,scale,96));
    int rows=1,rowH=std::min(height,targetRowPx);
    int stripTop=towardTop?0:std::max(0,height-rowH);
    hit.clear();hasOverflow=false;
    int nextButton=leftInset;
    int contentLeft=leftInset,contentRight=std::max<int>(contentLeft,width-MulDiv(6,scale,96)-addReserve);
    int available=contentRight-contentLeft;

    POINT cursor{};GetCursorPos(&cursor);if(hwnd)ScreenToClient(hwnd,&cursor);

    if(session){
        auto views=session->tabViews(hostWindow);auto selectedId=session->displayedTabId(hostWindow);
        int paintedActive=0,paintedHover=0;
        bool shrink=session->settings.widthMode==2;
        SelectObject(d,boldFont);
        auto widths=preferredWidths(*session,hostWindow,d,scale,available);
        SelectObject(d,font);
        std::vector<bool> manual;for(auto& view:views)manual.push_back(view->manualTabWidth!=0);
        int minimum=MulDiv(shrink?tablayout::compactMinWidth:tablayout::minWidth,scale,96);
        int wantedRows=tablayout::rowCount(widths,available,minimum,shrink,session->settings.wrapTabs,manual,session->settings.maxTabRows,addReserve);
        rows=std::min(wantedRows,std::max(1,height/targetRowPx));
        if(rows==1){
            rowH=std::min(height,targetRowPx);
            stripTop=towardTop?0:std::max(0,height-rowH);
        }else{
            rowH=height/rows;
            stripTop=0;
        }
        auto all=tablayout::arrange(widths,available,minimum,shrink,rows,0,addReserve,manual);hasOverflow=all.size()<views.size();if(!hasOverflow)offset=0;
        offset=std::clamp(offset,0,std::max(0,(int)views.size()-1));
        if(lastSelected!=selectedId){lastSelected=selectedId;for(int i=0;i<(int)views.size();i++)if(views[i]->id==selectedId){if(i<offset)offset=i;while(offset<i&&offset+(int)tablayout::arrange(widths,available,minimum,shrink,rows,offset,addReserve,manual).size()<=i)offset++;break;}}
        auto slots=tablayout::arrange(widths,available,minimum,shrink,rows,offset,addReserve,manual);

        // Draw row baselines first; the active tab will cleanly paint over the baseline at its base.
        for(int row=0;row<rows;row++){
            int rowTop=stripTop+row*rowH,rowBottom=(rows==1)?(stripTop+rowH):(row==rows-1?height:rowTop+rowH);
            RECT baseline{0,towardTop?rowTop:rowBottom-1,width,towardTop?rowTop+1:rowBottom};
            fill(d,baseline,borderCol);
        }

        struct TabDrawItem{
            int slotIndex;
            RECT rect;
            bool active;
        };
        std::vector<TabDrawItem> items;
        items.reserve(slots.size());
        int x=contentLeft,previousRow=0;
        for(int slot=0;slot<(int)slots.size();slot++){
            auto placement=slots[slot];if(placement.row!=previousRow){x=contentLeft;previousRow=placement.row;}
            int tabW=placement.width,rowTop=stripTop+placement.row*rowH,rowBottom=(rows==1)?(stripTop+rowH):(placement.row==rows-1?height:rowTop+rowH);
            int rowRight=contentRight+(placement.row<rows-1?addReserve:0);
            auto& v=views[offset+slot];
            int topPad=MulDiv(3,scale,96);
            RECT r{x,towardTop?rowTop:rowTop+topPad,std::min(rowRight,x+tabW),towardTop?rowBottom-topPad:rowBottom};
            bool active=v->id==selectedId;
            if(active)++paintedActive;else if(v->id==hover)++paintedHover;
            hit.push_back({v->id,r});
            items.push_back({slot,r,active});
            x=std::min(rowRight,x+tabW);
        }

        auto renderOne=[&](const TabDrawItem& item){
            auto& v=views[offset+item.slotIndex];
            const RECT& r=item.rect;
            bool active=item.active;
            bool isHover=(!active&&v->id==hover&&!contrast);
            COLORREF bgCol=active?activeBg:(isHover?hoverBg:inactiveBg);
            COLORREF bCol=active?activeBorder:borderCol;
            RECT drawR{item.slotIndex==0?r.left:r.left-overlap,r.top,r.right+overlap,r.bottom};
            trapezoidTab(d,drawR,slant,topRadius,bgCol,bCol,active,towardTop,active,accent,scale);

            bool showClose=showsClose(r,scale),iconOnly=v->mixedGroup&&r.right-r.left<MulDiv(56,scale,96);
            RECT closeR=closeButtonRect(r,scale);
            int labelLeft=r.left+slant+MulDiv(2,scale,96);
            int labelRight=showClose?(closeR.left-MulDiv(1,scale,96)):(r.right-slant-MulDiv(2,scale,96));
            RECT label{labelLeft,r.top+MulDiv(3,scale,96),std::max(labelLeft,labelRight),r.bottom-MulDiv(2,scale,96)};
            std::wstring title=std::wstring(v->locked?L"● ":L"")+(v->saved?L"":L"* ")+v->title;

            if(v->mixedGroup){
                int box=MulDiv(18,scale,96),edge=MulDiv(14,scale,96),cy=(label.top+label.bottom)/2,left=iconOnly?(r.left+r.right-box)/2:label.left;
                RECT app{left,cy-box/2,left+box,cy-box/2+box};
                COLORREF brand=v->tabHost==0?RGB(24,90,189):v->tabHost==1?RGB(16,124,65):RGB(196,62,28);
                rounded(d,app,MulDiv(4,scale,96),contrast?barBg:(dark?RGB(56,56,56):RGB(232,236,241)),contrast?fgInactive:bgCol,false);
                HICON image=session->mixed?session->mixed->icon((unsigned)v->tabHost):nullptr;
                if(image)DrawIconEx(d,app.left+(box-edge)/2,app.top+(box-edge)/2,image,edge,edge,0,nullptr,DI_NORMAL);
                else text(d,v->tabHost==0?L"W":v->tabHost==1?L"X":L"P",app,contrast?fgInactive:brand,DT_CENTER|DT_VCENTER|DT_SINGLELINE);
                label.left=app.right+MulDiv(4,scale,96);
            }

            COLORREF fgCol=active?fgActive:fgInactive;
            if(!iconOnly){
                SelectObject(d,active?boldFont:font);
                drawTabTitle(d,title,label,fgCol);
                SelectObject(d,font);
            }else if(v->locked||!v->saved){
                RECT mark{r.right-slant-MulDiv(8,scale,96),r.top+MulDiv(2,scale,96),r.right-slant,r.top+MulDiv(14,scale,96)};
                text(d,v->locked?L"●":L"*",mark,fgCol,DT_CENTER|DT_SINGLELINE|DT_NOPREFIX);
            }

            if(showClose){
                if(v->locked){
                    text(d,L"●",closeR,closeCol,DT_CENTER|DT_VCENTER|DT_SINGLELINE);
                }else{
                    bool closeHovered=PtInRect(&closeR,cursor)!=0;
                    drawCloseGlyph(d,closeR,scale,closeHovered?closeHoverCol:closeCol,closeHovered,dark);
                }
            }

            // Show subtle resize indicator only while actively dragging, never on passive hover.
            if(v->id==resizing){
                RECT grip{r.right-std::max(1,MulDiv(1,scale,96)),r.top+MulDiv(6,scale,96),r.right+std::max(1,MulDiv(1,scale,96)),r.bottom-MulDiv(6,scale,96)};
                fill(d,grip,accent);
            }
        };

        // Paint inactive tabs first, then active tab on top so its slanted edges overlap cleanly.
        for(const auto& item:items)if(!item.active)renderOne(item);
        for(const auto& item:items)if(item.active)renderOne(item);

        auto grouped=session->activeTabId(hostWindow);
        bool selectionChanged=diagnosticSelected!=selectedId||diagnosticGroup!=grouped||diagnosticHover!=hover;
        if((selectionChanged||session->windowFrameBusy()||paintedActive>1)&&paintDiagnosticGate.take(GetTickCount64(),250)){
            diagnostic::Scope cause(diagnostic::Paint);
            logEvent(L"tabs.paint.sample",{{"hwnd",diagnostic::window(hostWindow)},{"barHwnd",diagnostic::window(hwnd)},{"selectedId",(long long)selectedId},{"groupSelectedId",(long long)grouped},{"hoverId",(long long)hover},{"activePainted",paintedActive},{"hoverPainted",paintedHover},{"foregroundHwnd",diagnostic::window(GetForegroundWindow())},{"viewCount",(long long)views.size()},{"dpi",scale},{"width",width},{"height",rc.bottom-rc.top},{"suppressed",paintDiagnosticGate.drain()}});
            diagnosticSelected=selectedId;diagnosticGroup=grouped;diagnosticHover=hover;
            if(paintedActive>1||(diagnostic::window(GetForegroundWindow())==diagnostic::window(hostWindow)&&selectedId!=grouped))session->diagnosticSnapshot(3);
        }
        nextButton=x;
    }

    // Only the slanted "+" button is shown (document list "v" and settings "..." are removed).
    int addLeft=std::min(nextButton+MulDiv(5,scale,96),std::max(0,width-addW-MulDiv(6,scale,96)));
    int lastRowTop=stripTop+(rows-1)*rowH;
    int addH=std::min(rowH-MulDiv(6,scale,96),MulDiv(20,scale,96));
    if(addH<MulDiv(14,scale,96))addH=MulDiv(14,scale,96);
    int addTop=lastRowTop+std::max(MulDiv(3,scale,96),rowH-addH-MulDiv(4,scale,96));
    addRect={addLeft,addTop,addLeft+addW,addTop+addH};
    listRect={0,0,0,0};
    settingsRect={0,0,0,0};

    bool addHovered=PtInRect(&addRect,cursor)!=0;
    COLORREF addFill=addHovered?(dark?RGB(64,64,64):RGB(255,255,255)):(dark?RGB(46,46,46):RGB(246,247,248));
    COLORREF addBorder=addHovered?(dark?RGB(120,120,120):activeBorder):borderCol;
    COLORREF addPlus=addHovered?fgActive:closeCol;
    drawParallelogramAdd(d,addRect,scale,addFill,addBorder,addPlus);

    if(dragging){int top=std::clamp<int>(down.y/rowH,0,rows-1)*rowH;RECT marker{down.x-1,top+3,down.x+2,top+rowH-3};fill(d,marker,accent);}
    SelectObject(d,oldFont);DeleteObject(boldFont);DeleteObject(font);
    BitBlt(target,rc.left,rc.top,width,height,d,0,0,SRCCOPY);SelectObject(d,oldBmp);DeleteObject(bmp);DeleteDC(d);
}
void Tabs::click(UINT msg,WPARAM,LPARAM lp){
    if(!session)return;
    auto s=session->shared_from_this();HWND display=hwnd;
    POINT p{GET_X_LPARAM(lp),GET_Y_LPARAM(lp)};auto id=at(p);
    if(s->excelEditing()){
        // Capturing/focusing the tab control or ordinary Window.Activate can
        // interrupt Excel's in-progress cross-workbook reference selection.
        if(msg==WM_LBUTTONDOWN){pressed=closeAt(p)?0:id;pressedClose=false;dragging=false;return;}
        if(msg==WM_LBUTTONUP){auto was=pressed;pressed=0;if(id&&id==was)s->activate(id,hostWindow);return;}
        return;
    }
    if(msg==WM_MOUSEMOVE&&resizing){
        auto v=s->find(resizing);if(v){int width=tablayout::resized(resizeStartWidth,p.x-down.x,dpi(hwnd));if(v->mixedGroup&&s->mixed)s->mixed->setWidth(*s,resizing,width);else v->manualTabWidth=width;s->redraw();}else finishResize(false);
        SetCursor(LoadCursorW(nullptr,IDC_SIZEWE));return;
    }
    if(msg==WM_LBUTTONDOWN){auto edge=edgeAt(p);if(edge){auto v=s->find(edge);if(v){resizing=edge;resizeOriginalWidth=v->manualTabWidth;for(auto& x:hit)if(x.first==edge)resizeStartWidth=std::max(1,MulDiv(x.second.right-x.second.left+MulDiv(3,dpi(hwnd),96),96,dpi(hwnd)));down=p;pressed=0;dragging=false;resizePreviousFocus=GetFocus();if(hwnd)SetFocus(hwnd);SetCapture(hwnd);SetCursor(LoadCursorW(nullptr,IDC_SIZEWE));}return;}}
    if(msg==WM_LBUTTONUP&&resizing){finishResize(false);if(IsWindow(display))InvalidateRect(display,nullptr,FALSE);return;}
    if(msg==WM_MOUSEMOVE){int button=PtInRect(&addRect,p)?1:(id&&closeAt(p)?4:0);if(hover!=id||hoverButton!=button){hover=id;hoverButton=button;if(tooltip)SendMessageW(tooltip,TTM_UPDATE,0,0);InvalidateRect(hwnd,nullptr,FALSE);}
        if(pressed&&GetCapture()==hwnd&&(abs(p.x-down.x)>GetSystemMetrics(SM_CXDRAG)||abs(p.y-down.y)>GetSystemMetrics(SM_CYDRAG))&&!pressedClose){dragging=true;down=p;InvalidateRect(hwnd,nullptr,FALSE);}return;}
    if(msg==WM_LBUTTONDOWN){pressed=id;down=p;pressedClose=closeAt(p);if(id)SetCapture(hwnd);return;}
    if(msg==WM_LBUTTONUP){auto was=pressed;bool moved=dragging,closeHit=pressedClose;pressed=0;dragging=false;if(GetCapture()==hwnd)ReleaseCapture();
        if(moved&&was){if(id){if(id!=was)s->reorder(was,id);}else{RECT client{};GetClientRect(display,&client);if(!PtInRect(&client,p)){POINT screen=p;ClientToScreen(display,&screen);s->drop(was,screen);}}}
        else if(id&&id==was){if(closeHit)s->close(id);else s->activate(id,hostWindow);}
        else if(!was&&PtInRect(&addRect,p))s->create(false,hostWindow);
        else if(!was&&PtInRect(&settingsRect,p)){ClientToScreen(display,&p);s->options(display,p);}
        else if(!was&&PtInRect(&listRect,p)){HMENU m=CreatePopupMenu();UINT n=1;std::vector<unsigned long long> ids;for(auto& v:s->tabViews(hostWindow)){AppendMenuW(m,MF_STRING|(v->id==s->displayedTabId(hostWindow)?MF_CHECKED:0),n++,(v->title+(v->saved?L"":L" *")).c_str());ids.push_back(v->id);}ClientToScreen(display,&p);UINT choice=TrackPopupMenu(m,TPM_RETURNCMD|TPM_NONOTIFY,p.x,p.y,0,display,nullptr);DestroyMenu(m);if(choice&&choice<=ids.size())s->activate(ids[choice-1],hostWindow);}if(IsWindow(display))InvalidateRect(display,nullptr,FALSE);return;}
    if(msg==WM_MBUTTONUP&&id){s->close(id);return;}
    if(msg==WM_LBUTTONDBLCLK){if(edgeAt(p))return;if(id&&s->settings.doubleClose)s->close(id);else if(!id&&!PtInRect(&addRect,p)&&!PtInRect(&listRect,p)&&!PtInRect(&settingsRect,p))s->create(false,hostWindow);return;}
    if(msg==WM_RBUTTONUP){ClientToScreen(display,&p);if(id)s->menu(display,id,p);else s->options(display,p);}
}
LRESULT CALLBACK Tabs::proc(HWND w,UINT m,WPARAM a,LPARAM b){
    auto self=(Tabs*)GetWindowLongPtrW(w,GWLP_USERDATA);
    if(m==WM_NCCREATE){self=(Tabs*)((CREATESTRUCTW*)b)->lpCreateParams;SetWindowLongPtrW(w,GWLP_USERDATA,(LONG_PTR)self);}
    if(!self)return DefWindowProcW(w,m,a,b);
    Ptr<Tabs> alive(self);
    try{
        if(m==WM_PAINT){PAINTSTRUCT ps;HDC d=BeginPaint(w,&ps);if(!self->hwnd||w==self->hwnd){RECT rc;GetClientRect(w,&rc);self->paint(d,rc);}EndPaint(w,&ps);return 0;}
        if(m==WM_ERASEBKGND)return 1;
        if(m==WM_MOUSEACTIVATE&&self->session&&self->session->excelEditing())return MA_NOACTIVATE;
        if(m==WM_SIZE||m==WM_DPICHANGED_AFTERPARENT){self->lastSelected=0;if(self->session)self->session->defer();InvalidateRect(w,nullptr,FALSE);return 0;}
        if(m==WM_MOUSEWHEEL){self->offset=std::max(0,self->offset+(GET_WHEEL_DELTA_WPARAM(a)>0?-1:1));InvalidateRect(w,nullptr,FALSE);return 0;}
        if(m==WM_MOUSEMOVE||m==WM_LBUTTONDOWN||m==WM_LBUTTONUP||m==WM_MBUTTONUP||m==WM_RBUTTONUP||m==WM_LBUTTONDBLCLK){self->click(m,a,b);return 0;}
        if(m==WM_KEYDOWN){MSG msg{w,m,a,b};if(self->TranslateAccelerator(&msg)==S_OK)return 0;}
        if(m==WM_SETCURSOR&&LOWORD(b)==HTCLIENT){POINT p{};GetCursorPos(&p);ScreenToClient(w,&p);if(self->resizing||self->edgeAt(p)){SetCursor(LoadCursorW(nullptr,IDC_SIZEWE));return TRUE;}}
        if(m==WM_CAPTURECHANGED){self->finishResize(true);self->pressed=0;self->dragging=false;}
        if(m==WM_CANCELMODE){self->finishResize(true);self->pressed=0;self->dragging=false;if(GetCapture()==w)ReleaseCapture();return 0;}
        if(m==WM_NOTIFY&&((NMHDR*)b)->code==TTN_GETDISPINFOW){auto info=(NMTTDISPINFOW*)b;POINT p;GetCursorPos(&p);ScreenToClient(w,&p);self->hint=self->hintAt(p);info->lpszText=self->hint.data();return 0;}
        if(m==WM_NCDESTROY){if(self->hwnd==w)self->hwnd=nullptr;if(self->oleHwnd==w)self->oleHwnd=nullptr;SetWindowLongPtrW(w,GWLP_USERDATA,0);}
    }catch(const ComError& e){if(self->session)self->session->report(e);}catch(...){log(L"control.exception",E_FAIL);}
    return DefWindowProcW(w,m,a,b);
}
