using System.Globalization;

namespace FreeSlate.Pdf;

// ISO 32000-1, 8.8.2. A static type and name check, independent of the
// lexical candidates. No general procedure calls, arithmetic evaluation,
// host dictionaries or files. Blocks are allowed only as the immediate
// arms of an if/ifelse. Each source span is visited at most once.
sealed class PostScriptListedFonts(Func<string,string> binding,CancellationToken cancel)
{
    enum Kind { Name, Text, Number, Font, Boolean, ArrayStart, Matrix, EligibleName, OtherListedName }
    readonly record struct Value(Kind Kind,string? Text=null,int? Integer=null);

    sealed class State
    {
        internal readonly List<Value> Stack=[];
        internal readonly Dictionary<string,Value> Constants=new(StringComparer.Ordinal);
        internal readonly List<bool> Saves=[];
        internal bool Selected;

        internal State Copy()
        {
            var result=new State { Selected=Selected };
            result.Stack.AddRange(Stack);
            result.Saves.AddRange(Saves);
            foreach (var item in Constants) result.Constants.Add(item.Key,item.Value);
            return result;
        }

        internal bool Push(Value value)
        {
            if (Stack.Count==128) return false;
            Stack.Add(value);
            return true;
        }

        internal bool Take(out Value value)
        {
            if (Stack.Count==0) { value=default; return false; }
            value=Stack[^1];
            Stack.RemoveAt(Stack.Count-1);
            return true;
        }

        internal bool Pop(Kind expected) => Take(out var value) && value.Kind==expected;

        internal bool Numbers(int n)
        {
            while (n-->0)
                if (!Pop(Kind.Number)) return false;
            return true;
        }
    }

    readonly List<PostScriptToken> tokens=[];
    readonly Dictionary<int,int> ends=[];
    readonly Stack<int> braces=[];
    int work=1_000_000, lookups, conditions;
    int? offset;
    string? reason;
    bool forbidden;

    internal void Note(PostScriptToken token)
    {
        if (token.Operator=="{") braces.Push(tokens.Count);
        else if (token.Operator=="}" && braces.TryPop(out int start)) ends.Add(start,tokens.Count);
        // An immediate name can be resolved while a block is being read,
        // even when a later Boolean would otherwise skip the block.
        if (token.Operator==null && token.Literal==null) Refuse(token.Offset,"UnmodelledToken");
        tokens.Add(token);
    }

    internal PdfPostScriptFontAssessment Check()
    {
        var state=new State();
        if (reason==null && Walk(0,tokens.Count,state,0,false) &&
            (state.Saves.Count!=0 || state.Stack.Any(v=>v.Kind==Kind.ArrayStart)))
            Refuse(tokens[^1].Offset,"UnbalancedState");
        return new(reason==null ? "Checked" : forbidden ? "OtherListedFont" : "Unresolved",
            reason,offset,lookups,conditions);
    }

    bool Refuse(int at,string why)
    {
        reason ??= why;
        offset ??= at;
        return false;
    }

    bool Walk(int first,int end,State state,int depth,bool uncertain)
    {
        for (int i=first;i<end;i++)
        {
            cancel.ThrowIfCancellationRequested();
            var token=tokens[i];
            if (--work<0) return Refuse(token.Offset,"WorkLimit");
            if (token.Operator!="{")
            {
                if (!Transfer(state,token,uncertain)) return Refuse(token.Offset,"UnsupportedDataFlow");
                continue;
            }

            if (depth>=24) return Refuse(token.Offset,"DepthLimit");
            int thenEnd=ends[i], op=thenEnd+1;
            bool pair=op<end && tokens[op].Operator=="{";
            if (pair) op=ends[op]+1;
            if (op>=end || tokens[op].Operator!=(pair ? "ifelse":"if") ||
                !state.Take(out var test) || test.Kind!=Kind.Boolean)
                return Refuse(token.Offset,"UnsupportedProcedure");
            conditions++;
            // Unknown truth values need both proofs. Join exact data or
            // retain only facts true on both outgoing stacks.
            if (test.Integer==null)
            {
                if ((work-=1+state.Stack.Count+state.Constants.Count+state.Saves.Count)<0)
                    return Refuse(token.Offset,"WorkLimit");
                var other=state.Copy();
                if (!Walk(i+1,thenEnd,state,depth+1,true) ||
                    pair && !Walk(thenEnd+2,op-1,other,depth+1,true)) return false;
                if (!Merge(state,other)) return Refuse(token.Offset,"IncompatibleBranches");
            }
            else if (test.Integer==1)
            {
                if (!Walk(i+1,thenEnd,state,depth+1,uncertain)) return false;
            }
            else if (pair && !Walk(thenEnd+2,op-1,state,depth+1,uncertain)) return false;
            i=op;
        }
        return true;
    }

    string? NameBinding(Value value) => value.Kind switch
    {
        Kind.EligibleName => "AllowedBaseFont",
        Kind.OtherListedName => "OtherListedFont",
        Kind.Name => binding(value.Text!),
        _ => null
    };

    bool Merge(State a,State b)
    {
        if (a.Stack.Count!=b.Stack.Count || a.Saves.Count!=b.Saves.Count ||
            a.Constants.Count!=b.Constants.Count || a.Constants.Any(p=>
                !b.Constants.TryGetValue(p.Key,out var value) || value!=p.Value)) return false;
        a.Selected &= b.Selected;
        for (int i=0;i<a.Saves.Count;i++) a.Saves[i] &= b.Saves[i];
        for (int i=0;i<a.Stack.Count;i++)
        {
            var left=a.Stack[i];
            var right=b.Stack[i];
            if (left==right) continue;
            if (left.Kind==right.Kind && left.Kind is Kind.Number or Kind.Boolean)
                a.Stack[i]=new(left.Kind);
            else
            {
                // Preserve a class only when every possible name resolves
                // uniquely to that class. A merge itself performs no lookup.
                string? match=NameBinding(left);
                if (match is not ("AllowedBaseFont" or "OtherListedFont") || match!=NameBinding(right))
                    return false;
                a.Stack[i]=new(match=="AllowedBaseFont" ? Kind.EligibleName : Kind.OtherListedName);
            }
        }
        return true;
    }

    static bool? Compare(Value left,Value right,string op)
    {
        if (left.Kind!=right.Kind) return null;
        if (op is "eq" or "ne" && left.Kind==Kind.Name)
            return (left.Text==right.Text)==(op=="eq");
        if (left.Integer is not int a || right.Integer is not int b) return null;
        if (left.Kind==Kind.Boolean && op is "eq" or "ne") return (a==b)==(op=="eq");
        if (left.Kind!=Kind.Number) return null;
        // No real-to-integer conversion or subtraction near Int32 limits.
        return op switch
        {
            "eq"=>a==b, "ne"=>a!=b, "lt"=>a<b, "gt"=>a>b, "le"=>a<=b, "ge"=>a>=b,
            _=>null
        };
    }

    bool Transfer(State s,PostScriptToken token,bool uncertain)
    {
        if (token.Literal is { } literal)
            return s.Push(new(token.StringOperand ? Kind.Text : Kind.Name,literal));
        string? op=token.Operator;
        if (token.Numeric) return s.Push(new(Kind.Number,Integer:int.TryParse(op,
            NumberStyles.AllowLeadingSign,CultureInfo.InvariantCulture,out int n) ? n : null));
        if (op!=null && s.Constants.TryGetValue(op,out var constant)) return s.Push(constant);
        var stack=s.Stack;
        switch (op)
        {
            case "true" or "false": return s.Push(new(Kind.Boolean,Integer:op=="true" ? 1 : 0));
            case "not":
                return s.Take(out var flag) && flag.Kind==Kind.Boolean &&
                       s.Push(new(Kind.Boolean,Integer:1-flag.Integer));
            case "eq" or "ne" or "lt" or "gt" or "le" or "ge":
                if (!s.Take(out var right) || !s.Take(out var leftOperand)) return false;
                bool? result=Compare(leftOperand,right,op);
                return s.Push(new(Kind.Boolean,Integer:result==null ? null : result.Value ? 1 : 0));
            case "dup": return stack.Count>0 && s.Push(stack[^1]);
            case "exch" when stack.Count>=2:
                (stack[^2],stack[^1])=(stack[^1],stack[^2]);
                return true;
            case "pop": return s.Take(out _);
            case "clear": stack.Clear(); return true;
            case "index":
                return s.Take(out var index) && index.Kind==Kind.Number && index.Integer is int j &&
                       j>=0 && j<stack.Count && s.Push(stack[stack.Count-j-1]);
            case "copy":
                if (!s.Take(out var copies) || copies.Kind!=Kind.Number || copies.Integer is not int length ||
                    length<0 || length>stack.Count || length+stack.Count>128 || (work-=length)<0) return false;
                for (int i=0;i<length;i++) stack.Add(stack[^length]);
                return true;
            case "roll":
                if (!s.Take(out var step) || step.Kind!=Kind.Number || step.Integer is not int shift ||
                    !s.Take(out var size) || size.Kind!=Kind.Number || size.Integer is not int count ||
                    count<1 || count>stack.Count || (work-=count)<0) return false;
                int left=stack.Count-count, amount=(shift%count+count)%count;
                stack.Reverse(left,count);
                stack.Reverse(left,amount);
                stack.Reverse(left+amount,count-amount);
                return true;
            case "getinterval":
                return s.Take(out var len) && len.Kind==Kind.Number && len.Integer is int take && take>=0 &&
                       s.Take(out var start) && start.Kind==Kind.Number && start.Integer is int at && at>=0 &&
                       s.Take(out var text) && text.Kind==Kind.Text && at<=text.Text!.Length-take &&
                       (work-=take)>=0 && s.Push(new(Kind.Text,text.Text.Substring(at,take)));
            case "cvn":
                return s.Take(out var stringValue) && stringValue.Kind==Kind.Text &&
                       s.Push(new(Kind.Name,stringValue.Text));
            case "def":
                // Local data constants only. Neither procedures nor operator
                // objects can enter this map. Keep structural names fixed.
                if (!s.Take(out var value) || value.Kind is not (Kind.Name or Kind.Text or Kind.Number or Kind.Boolean) ||
                    !s.Take(out var key) || key.Kind!=Kind.Name || key.Text is null or "" or "def" or "load" or
                    "findfont" or "setfont" or "if" or "ifelse" or "[" or "]" or "true" or "false" ||
                    s.Constants.Count>=128) return false;
                s.Constants[key.Text]=value;
                return true;
            case "load":
                return s.Take(out var name) && name.Kind==Kind.Name &&
                       s.Constants.TryGetValue(name.Text!,out var stored) && s.Push(stored);
            case "[" : return s.Push(new(Kind.ArrayStart));
            case "]" : return s.Numbers(6) && s.Pop(Kind.ArrayStart) && s.Push(new(Kind.Matrix));
            case "findfont":
                if (!s.Take(out var font)) return false;
                string? match=font.Kind==Kind.Text ? binding(font.Text!) : NameBinding(font);
                if (match==null) return false;
                lookups++;
                if (match=="AllowedBaseFont") return s.Push(new(Kind.Font));
                forbidden=match=="OtherListedFont" && !uncertain;
                return Refuse(token.Offset,match);
            case "scalefont": return s.Pop(Kind.Number) && s.Pop(Kind.Font) && s.Push(new(Kind.Font));
            case "makefont": return s.Pop(Kind.Matrix) && s.Pop(Kind.Font) && s.Push(new(Kind.Font));
            case "setfont":
                s.Selected=s.Pop(Kind.Font);
                return s.Selected;
            case "currentfont": return s.Selected && s.Push(new(Kind.Font));
            case "show": return s.Selected && s.Pop(Kind.Text);
            case "stringwidth": return s.Selected && s.Pop(Kind.Text) && s.Push(new(Kind.Number)) && s.Push(new(Kind.Number));
            case "gsave" when s.Saves.Count<64: s.Saves.Add(s.Selected); return true;
            case "grestore" when s.Saves.Count>0:
                s.Selected=s.Saves[^1];
                s.Saves.RemoveAt(s.Saves.Count-1);
                return true;
            case "setgray" or "setlinewidth" or "rotate": return s.Numbers(1);
            case "moveto" or "rmoveto" or "lineto" or "rlineto" or "translate" or "scale": return s.Numbers(2);
            case "setrgbcolor": return s.Numbers(3);
            case "setcmykcolor": return s.Numbers(4);
            case "curveto" or "rcurveto": return s.Numbers(6);
            case "newpath" or "closepath" or "clip" or "eoclip" or "stroke" or "fill" or "eofill": return true;
            default: return false;
        }
    }
}
