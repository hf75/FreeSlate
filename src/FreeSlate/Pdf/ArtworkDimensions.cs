using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Dimension geometry lives in world space. Arrowheads, text and radial
    // extensions are sized in points after projection, independently of zoom.
    sealed class ArtworkDimension(Interpreter canvas,State state,Dict resources,PdfArtworkSession view,PdfArtworkMeasurement item)
    {
        readonly IReadOnlyDictionary<string,PdfPoint3> vectors=item.Geometry;
        readonly uint ink=canvas.Color("DeviceRGB",[item.Color.X,item.Color.Y,item.Color.Z]);
        readonly PdfPoint3 anchor=item.Anchor,position=item.TextPosition;
        readonly PdfMatrix3 inverse=view.Camera.Inverse();

        void Shape(string path,bool fill)
        {
            if (++canvas.operations>8_000_000) throw new InvalidDataException("PDF measurement drawing limit.");
            canvas.Emit(state,new VectorPath(new(path,state.Ctm),fill?ink:null,
                fill?null:new VectorPen(ink,.7,1,1,10,[],0)));
        }

        void Mark(PdfProjected p)
        {
            if (p.Visible) Shape(Oval(p.X-1.6,p.Y-1.6,3.2,3.2),true);
        }

        void Arrow(PdfProjected p,PdfProjected q,double size)
        {
            if (!p.Visible || !q.Visible) return;
            double dx=q.X-p.X,dy=q.Y-p.Y,len=Math.Sqrt(dx*dx+dy*dy);
            if (len<1e-6) return;
            dx*=size/len;
            dy*=size/len;
            Shape(FormattableString.Invariant($"M{p.X:R} {p.Y:R}L{p.X+dx-.4*dy:R} {p.Y+dy+.4*dx:R}L{p.X+dx+.4*dy:R} {p.Y+dy-.4*dx:R}Z"),true);
        }

        void Line(PdfProjected p,PdfProjected q,bool first=false,bool last=false)
        {
            if (!p.Visible || !q.Visible) return;
            Shape(FormattableString.Invariant($"M{p.X:R} {p.Y:R}L{q.X:R} {q.Y:R}"),false);
            if (!first && !last) return;
            double dx=q.X-p.X,dy=q.Y-p.Y;
            double size=Math.Min(4,Math.Sqrt(dx*dx+dy*dy)/3);
            if (first) Arrow(p,q,size);
            if (last) Arrow(q,p,size);
        }

        void Arc(PdfPoint3 center,PdfPoint3 x,PdfPoint3 y,double extent,bool arrows=false)
        {
            int steps=(int)Math.Clamp(Math.Ceiling(16*Math.Abs(extent)),8,104);
            var prev=view.Project(center+x);
            for (int i=1;i<=steps;i++)
            {
                double angle=extent*i/steps;
                var next=view.Project(center+x*Math.Cos(angle)+y*Math.Sin(angle));
                Line(prev,next);
                if (arrows && i==1) Arrow(prev,next,3);
                if (arrows && i==steps) Arrow(next,prev,3);
                prev=next;
            }
        }

        // Derivative of the camera projection at TP. A direction has no
        // translation. Projecting it as a position fails for a moving camera.
        PdfPoint3 Direction(PdfPoint3 vector)
        {
            var axis=inverse.Vector(vector);
            if (view.Projection.Perspective)
            {
                var point=inverse.Point(position);
                if (point.Z>0) axis+=point*(-axis.Z/point.Z);
            }
            return new PdfPoint3(axis.X,axis.Y,0).Normal;
        }

        void Radial(PdfPoint3 point,PdfPoint3 plane,PdfProjected text)
        {
            var radius=point-anchor;
            var reach=(position-anchor).Normal;
            if (reach==default || radius.Length==0) return;
            var tip=reach*radius.Length;
            Line(view.Project(anchor+tip),text,true);
            if (!vectors.TryGetValue("A3",out var start) || !vectors.TryGetValue("A4",out var end))
            {
                if (item.ShowArc) Arc(anchor,radius,plane.Cross(radius).Normal*radius.Length,Math.Tau);
                return;
            }
            var x=start-anchor;
            var y=plane.Cross(x).Normal*x.Length;
            double Angle(PdfPoint3 v)
            {
                double angle=Math.Atan2(v.Dot(y),v.Dot(x));
                return angle<0 ? angle+Math.Tau : angle;
            }
            double sweep=Angle(end-anchor),toTip=Angle(tip);
            if (sweep==0) sweep=Math.Tau;
            if (item.ShowArc) Arc(anchor,x,y,sweep);
            // If the arrow falls outside the measured arc, extend the nearer
            // endpoint just far enough to connect it to the arrow.
            if (toTip<=sweep) return;
            if (Math.Tau-toTip<toTip-sweep) Arc(anchor,x,y,toTip-Math.Tau);
            else Arc(anchor,x*Math.Cos(sweep)+y*Math.Sin(sweep),
                y*Math.Cos(sweep)-x*Math.Sin(sweep),toTip-sweep);
        }

        void Angular(PdfPoint3 point,PdfPoint3 first,PdfPoint3 second)
        {
            var n=first.Cross(second);
            if (n.Dot(n)<1e-14) return;
            var center=anchor+first*((point-anchor).Cross(second).Dot(n)/n.Dot(n));
            double r=(position-center).Length;
            if (!(r>0)) return;
            var x=first.Normal*((anchor-center).Dot(first)<0 ? -r:r);
            var end=second.Normal*((point-center).Dot(second)<0 ? -r:r);
            var y=x.Cross(end).Normal.Cross(x);
            Line(view.Project(anchor),view.Project(center+x));
            Line(view.Project(point),view.Project(center+end));
            Arc(center,x,y,Math.Acos(Math.Clamp(x.Dot(end)/(r*r),-1,1)),true);
        }

        PdfPoint3 Distance(PdfPoint3 point,PdfPoint3 plane,PdfProjected text)
        {
            var between=point-anchor;
            var leader=(item.Subtype=="PD3" ? vectors.GetValueOrDefault("D1") : plane.Cross(between)).Normal;
            var left=anchor+leader*(position-anchor).Dot(leader);
            var right=point+leader*(position-point).Dot(leader);
            var p=view.Project(left);
            var q=view.Project(right);
            Line(view.Project(anchor),p);
            Line(view.Project(point),q);
            Line(p,q,true,true);
            var axis=right-left;
            double at=(position-left).Dot(axis);
            if (at<0) Line(p,text);
            else if (at>axis.Dot(axis)) Line(q,text);
            return axis.Normal;
        }

        public void Paint()
        {
            var a=view.Project(anchor);
            var t=view.Project(position);
            if (!a.Visible || !t.Visible) return;
            bool comment=item.Subtype=="3DC";
            var x=PdfPoint3.Right;
            var y=PdfPoint3.Up;
            if (comment)
            {
                Line(a,t);
                Mark(a);
            }
            else
            {
                if (!vectors.TryGetValue("A2",out var other) || !view.Project(other).Visible) return;
                var plane=vectors.GetValueOrDefault("AP",PdfPoint3.Forward).Normal;
                if (plane==default) plane=PdfPoint3.Forward;
                var axis=vectors.GetValueOrDefault("TX",PdfPoint3.Right).Normal;
                switch (item.Subtype)
                {
                    case "RD3": Radial(other,plane,t); break;
                    case "AD3": Angular(other,vectors.GetValueOrDefault("D1"),vectors.GetValueOrDefault("D2")); break;
                    default: axis=Distance(other,plane,t); break;
                }
                Mark(a);
                Mark(view.Project(other));
                var up=plane.Cross(axis);
                if (up.Dot(vectors.GetValueOrDefault("TY"))<0) up*=-1;
                x=Direction(axis);
                if (x==default) x=PdfPoint3.Right;
                y=Direction(up);
                if (Math.Abs(x.X*y.Y-x.Y*y.X)<1e-6) y=new(-x.Y,x.X,0);
                if (item.Subtype=="RD3")
                {
                    double length=Math.Clamp(item.Extension,-1e6,1e6);
                    var end=t with { X=t.X+x.X*length,Y=t.Y+x.Y*length };
                    Line(t,end);
                    t=end;
                }
            }

            var label=item.DisplayLabel;
            double height=Math.Clamp(item.TextSize,.1,4096);
            double w=(comment ? item.Columns ?? 32 : Math.Max(1,label.Length))*height*(comment ? .61 : 1.05);
            double h=(comment ? item.Rows ?? 3 : 1)*height*1.25;
            double left=comment && t.X<a.X ? -w : 0;
            double bottom=comment && t.Y<a.Y ? -h : item.Subtype=="RD3" ? -h/2 : 0;
            var matrix=state.Ctm.Then(new(x.X,x.Y,y.X,y.Y,t.X,t.Y));
            var style=new LabelStyle(resources,canvas.LabelFont(comment ? "Courier" : "Helvetica"),0)
                { Size=height,Color=ink };
            canvas.DrawTextBox(state with { Ctm=matrix },style,label,left,bottom,w,h,multiline:comment);
        }
    }
}
