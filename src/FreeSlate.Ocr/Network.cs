using System.Runtime.InteropServices;

namespace FreeSlate.Ocr;

/// <summary>Carries out the steps of a network. What each of them does is defined by the ONNX operators.</summary>
sealed class Network
{
    // Something that is done with the results of earlier steps. Everything is known by its place.
    sealed class Step(string kind,int[] inputs,int output)
    {
        internal readonly string Kind = kind;
        internal readonly int Output = output;
        internal int[] Inputs = inputs;
        internal Func<Tensor?[],bool,Tensor> Run = null!;
        /// <summary>What scales its result can become a part of the filter.</summary>
        internal Filter? Filter;
        /// <summary>The bend of a hard sigmoid. For a normalization the first one is the least variance.</summary>
        internal (float Alpha,float Beta) Bend;
        /// <summary>What its result is multiplied by, and what is added then.</summary>
        internal (float Times,float Plus)? Line;
        /// <summary>What nobody needs after it.</summary>
        internal int[] Last = [];
    }

    readonly List<Step> steps = [];
    readonly Dictionary<int,Tensor> learned = [];
    readonly int input, output, places;

    internal Network(ReadOnlySpan<byte> file)
    {
        var model = new OnnxFile(file);
        var names = new Dictionary<string,int>(StringComparer.Ordinal);
        foreach (var (name,value) in model.Learned) learned.Add(names[name] = places++,value);
        input = names[model.Input] = places++;
        foreach (var part in model.Steps)
        {
            if (part.Outputs.Length == 0) continue;
            var inputs = part.Inputs.Select(i => i.Length == 0 ? -1 : names.TryGetValue(i,out int at) ? at : throw new InvalidDataException("The steps of the network are in the wrong order.")).ToArray();
            if (part.Kind == "Identity")
            {
                names[part.Outputs[0]] = inputs[0];
                continue;
            }
            int result = names[part.Outputs[0]] = places++;
            if (part.Kind == "Constant")
            {
                learned.Add(result,part.Settings.GetValueOrDefault("value") as Tensor ?? throw new NotSupportedException("The network has a constant without a value."));
                continue;
            }
            var step = Made(part,model.Version,inputs,result);
            // What only depends on what has been learned is done once.
            if (inputs.All(i => i < 0 || learned.ContainsKey(i))) learned.Add(result,step.Run([.. inputs.Select(i => i < 0 ? null : learned[i])],false));
            else steps.Add(step);
        }
        output = names.TryGetValue(model.Output,out int end) ? end : throw new InvalidDataException("The network has no output.");
        Join();
        var last = new Dictionary<int,Step>();
        foreach (var step in steps)
            foreach (int i in step.Inputs)
                if (i >= 0 && i != input && !learned.ContainsKey(i)) last[i] = step;
        foreach (var group in last.Where(p => p.Key != output).GroupBy(p => p.Value,p => p.Key)) group.Key.Last = [.. group];
    }

    /// <summary>What the network says about a picture.</summary>
    /// <param name="parallel">Whether several threads work on it.</param>
    internal Tensor Run(Tensor picture,bool parallel,CancellationToken token = default)
    {
        var values = new Tensor?[places];
        foreach (var (place,value) in learned) values[place] = value;
        values[input] = picture;
        // The same numbers can be there in several shapes.
        var shared = new Dictionary<float[],int>(ReferenceEqualityComparer.Instance);
        foreach (var step in steps)
        {
            token.ThrowIfCancellationRequested();
            var result = values[step.Output] = step.Run([.. step.Inputs.Select(i => i < 0 ? null : values[i])],parallel);
            if (result.Whole == null) CollectionsMarshal.GetValueRefOrAddDefault(shared,result.Values,out _)++;
            foreach (int i in step.Last)
            {
                var gone = values[i]!;
                values[i] = null;
                if (gone.Whole != null || --CollectionsMarshal.GetValueRefOrNullRef(shared,gone.Values) != 0) continue;
                shared.Remove(gone.Values);
                gone.Return();
            }
        }
        return values[output]!;
    }

    // Steps that only scale the result of a filter are done with it.
    void Join()
    {
        var uses = new Dictionary<int,int> { [output] = 1 };
        foreach (var step in steps)
            foreach (int i in step.Inputs) uses[i] = uses.GetValueOrDefault(i)+1;
        var makers = new Dictionary<int,Step>();
        var renamed = new Dictionary<int,int>();
        foreach (var step in steps)
        {
            step.Inputs = [.. step.Inputs.Select(i => renamed.GetValueOrDefault(i,i))];
            var computed = step.Inputs.Where(i => i >= 0 && !learned.ContainsKey(i)).Select(i => makers.GetValueOrDefault(i)).ToArray();
            if (step.Kind == "Mul" && computed is [{ } one,{ } other] && (Bent(one,other) ?? Bent(other,one)) is var (bend,plain))
            {
                // A number times its hard sigmoid.
                makers.Remove(bend.Output);
                uses[plain.Output]--;
                step.Inputs = [plain.Output];
                step.Line = (1,0);
                var (alpha,beta) = bend.Bend;
                step.Run = (x,parallel) => Elements.Each(x[0]!,new Elements.HardSwish(alpha,beta,step.Line!.Value.Times,step.Line.Value.Plus),parallel);
            }
            else if (computed is [{ } maker] && uses[maker.Output] == 1 && Scaled(step,maker))
            {
                renamed[step.Output] = maker.Output;
                uses[maker.Output] = uses.GetValueOrDefault(step.Output);
                continue;
            }
            makers.Add(step.Output,step);
        }
        steps.RemoveAll(s => !makers.ContainsKey(s.Output));

        (Step Bend,Step Plain)? Bent(Step bend,Step plain) => bend.Kind == "HardSigmoid" && bend.Inputs[0] == plain.Output && uses[bend.Output] == 1 ? (bend,plain) : null;

        bool Scaled(Step step,Step maker)
        {
            var known = step.Inputs.Where(learned.ContainsKey).Select(i => learned[i]).ToArray();
            if (step.Kind == "BatchNormalization" && maker.Filter is { } filter && known is [var scale,var plus,var mean,var variance])
            {
                float times(int i) => scale.Values[i]/MathF.Sqrt(variance.Values[i]+step.Bend.Alpha);
                filter.Scale(times,i => plus.Values[i]-mean.Values[i]*times(i));
                return true;
            }
            if (step.Kind is not ("Add" or "Mul") || known is not [{ Whole:null } by]) return false;
            // The same for every number, or for every number of a layer.
            bool add = step.Kind == "Add", one = by.Count == 1;
            if (maker.Filter is { } before && (one || by.Shape is [1,int layers,1,1] && layers == before.Layers))
            {
                float number(int i) => by.Values[one ? 0 : i];
                before.Scale(add ? null : number,add ? number : null);
                return true;
            }
            if (!one || maker.Line is not var (t,p)) return false;
            maker.Line = add ? (t,p+by.Values[0]) : (t*by.Values[0],p*by.Values[0]);
            return true;
        }
    }

    Step Made(OnnxFile.Step part,long version,int[] inputs,int output)
    {
        int[] strides = Numbers("strides") ?? [1,1], pads = Numbers("pads") ?? [0,0,0,0];
        if (part.Settings.GetValueOrDefault("auto_pad") is string automatic && automatic is not ("NOTSET" or "") || Numbers("dilations") is { } wider && wider.Any(w => w != 1)) throw Unknown();
        var step = new Step(part.Kind,inputs,output);
        step.Run = Operation();
        return step;

        Func<Tensor?[],bool,Tensor> Operation()
        {
            switch (part.Kind)
            {
                case "Conv":
                    var filter = step.Filter = new Filter(Learned(1),(int)Number("group",1),strides,pads);
                    if (inputs.Length > 2 && inputs[2] >= 0) filter.Scale(null,i => Learned(2).Values[i]);
                    return (x,parallel) => filter.Run(x[0]!,parallel);
                case "ConvTranspose":
                    if (Number("group",1) != 1 || part.Settings.ContainsKey("output_shape") || Numbers("output_padding") is { } more && more.Any(m => m != 0) || inputs.Length > 2) throw Unknown();
                    var spread = new Spread(Learned(1),strides,pads);
                    return (x,parallel) => spread.Run(x[0]!,parallel);
                case "BatchNormalization":
                    float epsilon = Real("epsilon",1e-5f);
                    step.Bend = (epsilon,0);
                    return (x,_) => Shapes.Normalize(x[0]!,x[1]!,x[2]!,x[3]!,x[4]!,epsilon);
                case "HardSigmoid":
                    var (alpha,beta) = step.Bend = (Real("alpha",.2f),Real("beta",.5f));
                    return (x,parallel) => Elements.Each(x[0]!,new Elements.HardSigmoid(alpha,beta),parallel);
                case "MatMul": return (x,parallel) => Matrices.Multiply(x[0]!,x[1]!,parallel);
                case "Add": return (x,parallel) => x[0]!.Whole != null ? Shapes.Whole(x[0]!,x[1]!,(a,b) => a+b) : Elements.Both<Elements.Sum>(x[0]!,x[1]!,parallel);
                case "Sub": return (x,parallel) => x[0]!.Whole != null ? Shapes.Whole(x[0]!,x[1]!,(a,b) => a-b) : Elements.Both<Elements.Difference>(x[0]!,x[1]!,parallel);
                case "Mul": return (x,parallel) => x[0]!.Whole != null ? Shapes.Whole(x[0]!,x[1]!,(a,b) => a*b) : Elements.Both<Elements.Product>(x[0]!,x[1]!,parallel);
                case "Div": return (x,parallel) => x[0]!.Whole != null ? Shapes.Whole(x[0]!,x[1]!,(a,b) => a/b) : Elements.Both<Elements.Quotient>(x[0]!,x[1]!,parallel);
                case "Pow": return (x,parallel) => Elements.Both<Elements.Power>(x[0]!,x[1]!,parallel);
                case "Relu": return (x,parallel) => Elements.Each(x[0]!,default(Elements.Positive),parallel);
                case "Sigmoid": return (x,parallel) => Elements.Each(x[0]!,default(Elements.Sigmoid),parallel);
                case "Sqrt": return (x,parallel) => Elements.Each(x[0]!,default(Elements.Root),parallel);
                case "Softmax":
                    int axis = (int)Number("axis",version < 13 ? 1 : -1);
                    return (x,parallel) => Shapes.Softmax(x[0]!,axis,version < 13,parallel);
                case "ReduceMean":
                    if (Numbers("axes") is not [int side] || Number("keepdims",1) != 1) throw Unknown();
                    return (x,_) => Shapes.Mean(x[0]!,side);
                case "GlobalAveragePool": return (x,_) => Shapes.Average(x[0]!);
                case "AveragePool":
                    if (Numbers("kernel_shape") is not [int high,int wide] || pads.Any(p => p != 0) || Number("ceil_mode",0) != 0) throw Unknown();
                    return (x,_) => Shapes.Average(x[0]!,high,wide,strides[0],strides[1]);
                case "Resize":
                    if (Named("mode") != "nearest" || Named("coordinate_transformation_mode") != "asymmetric" || Named("nearest_mode") != "floor" || inputs.Length != 3) throw Unknown();
                    return (x,parallel) => Shapes.Enlarge(x[0]!,x[2]!,parallel);
                case "Concat":
                    int along = (int)Number("axis",0);
                    return (x,_) => Shapes.Join(x,along);
                case "Reshape": return (x,_) => Shapes.Reshape(x[0]!,x[1]!.Whole ?? throw Unknown());
                case "Transpose":
                    var order = Numbers("perm");
                    return (x,_) => Shapes.Transpose(x[0]!,order ?? [.. Enumerable.Range(0,x[0]!.Shape.Length).Reverse()]);
                case "Slice":
                    if (Numbers("starts") is not { } starts || Numbers("ends") is not { } ends) throw Unknown();
                    var axes = Numbers("axes") ?? [.. Enumerable.Range(0,starts.Length)];
                    return (x,_) => Shapes.Slice(x[0]!,axes,starts,ends);
                case "Squeeze":
                    var gone = Numbers("axes");
                    return (x,_) => x[0]!.As([.. x[0]!.Shape.Where((s,i) => gone == null ? s != 1 : !gone.Contains(i) && !gone.Contains(i-x[0]!.Shape.Length))]);
                case "Unsqueeze":
                    var added = Numbers("axes") ?? throw Unknown();
                    return (x,_) => x[0]!.As(Shapes.Longer(x[0]!.Shape,added));
                case "Shape": return (x,_) => new Tensor([x[0]!.Shape.Length],x[0]!.Shape.Select(s => (long)s).ToArray());
                default: throw Unknown();
            }
        }

        long Number(string name,long missing) => part.Settings.GetValueOrDefault(name) is long value ? value : missing;
        float Real(string name,float missing) => part.Settings.GetValueOrDefault(name) is float value ? value : missing;
        string? Named(string name) => part.Settings.GetValueOrDefault(name) as string;
        int[]? Numbers(string name) => part.Settings.GetValueOrDefault(name) is long[] values ? [.. values.Select(v => (int)Math.Clamp(v,int.MinValue,int.MaxValue))] : null;
        Tensor Learned(int i) => i < inputs.Length && learned.TryGetValue(inputs[i],out var value) ? value : throw Unknown();
        NotSupportedException Unknown() => new($"The network has a step that is not supported: {part.Kind}.");
    }
}
