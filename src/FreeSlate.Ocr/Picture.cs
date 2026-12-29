namespace FreeSlate.Ocr;

/// <summary>A rectangle in a picture that can be turned: its middle, the direction in which its text goes, and its size.</summary>
readonly record struct Strip(double X,double Y,double Right,double Down,double Long,double High,double Score = 1)
{
    /// <summary>A place in it, from its beginning along the text and from its upper edge.</summary>
    internal (double X,double Y) At(double along,double below) =>
        (X+(along-Long/2)*Right-(below-High/2)*Down,Y+(along-Long/2)*Down+(below-High/2)*Right);

    /// <summary>Whether a point lies in it.</summary>
    internal bool Holds(double x,double y) => Math.Abs((x-X)*Right+(y-Y)*Down) <= Long/2 && Math.Abs((y-Y)*Right-(x-X)*Down) <= High/2;

    /// <summary>The same area for text that stands on its head.</summary>
    internal Strip Turned() => this with { Right = -Right,Down = -Down };
}

/// <summary>The pixels of a picture: red, green and blue, row by row.</summary>
sealed class Picture(int width,int height,byte[] pixels)
{
    internal int Width => width;
    internal int Height => height;

    /// <summary>A window of the picture in another size as the numbers a network expects, with white where the picture ends.</summary>
    /// <param name="across">Which pixels of a row make each of the new ones, from <see cref="Shares"/>.</param>
    /// <param name="down">The same for the rows.</param>
    /// <param name="scale">What is subtracted from each color between 0 and 1, and what the result is divided by: for blue, green and red.</param>
    internal Tensor Scaled((int From,float Share)[][] across,(int From,float Share)[][] down,int left,int top,int width,int height,(float Mean,float Spread)[] scale)
    {
        var result = Tensor.Rent(1,3,height,width);
        for (int layer = 0; layer < 3; layer++) result.Values.AsSpan(layer*width*height,width*height).Fill((1-scale[layer].Mean)/scale[layer].Spread);
        int wide = Math.Min(width,across.Length-left), high = Math.Min(height,down.Length-top);
        Parallel.For(0,high,() => new float[wide*3],(row,_,sums) =>
        {
            Array.Clear(sums);
            foreach (var (from,share) in down[top+row])
            {
                var line = pixels.AsSpan(from*this.Width*3,this.Width*3);
                for (int x = 0; x < wide; x++)
                    foreach (var (column,part) in across[left+x])
                    {
                        float weight = share*part;
                        sums[x*3] += weight*line[column*3];
                        sums[x*3+1] += weight*line[column*3+1];
                        sums[x*3+2] += weight*line[column*3+2];
                    }
            }
            for (int layer = 0; layer < 3; layer++)
            {
                var (mean,spread) = scale[layer];
                var line = result.Values.AsSpan((layer*height+row)*width,wide);
                for (int x = 0; x < wide; x++) line[x] = (sums[x*3+2-layer]/255-mean)/spread;
            }
            return sums;
        },_ => { });
        return result;
    }

    /// <summary>Which pixels of a side make each of those of a side with another length, and with which share. Each one is the mean of
    /// those that it stands for.</summary>
    internal static (int From,float Share)[][] Shares(int old,int size)
    {
        double step = old/(double)size;
        return [.. Enumerable.Range(0,size).Select(i =>
        {
            if (step <= 1)
            {
                double at = Math.Clamp((i+.5)*step-.5,0,old-1);
                int first = (int)at, second = Math.Min(first+1,old-1);
                return new[] { (first,(float)(1-at+first)),(second,(float)(at-first)) };
            }
            double from = i*step, to = Math.Min(old,from+step);
            return [.. Enumerable.Range((int)from,(int)Math.Ceiling(to-1e-9)-(int)from).Select(k => (k,(float)((Math.Min(to,k+1)-Math.Max(from,k))/(to-from))))];
        })];
    }

    /// <summary>A part of the picture, straight and in another size: blue, green and red for each pixel. Beyond the edge it goes on
    /// with the last pixel.</summary>
    internal float[] Cut(Strip strip,int wide,int high)
    {
        var result = new float[wide*high*3];
        double stepX = strip.Long/wide, stepY = strip.High/high;
        int several = Math.Clamp((int)Math.Ceiling(Math.Max(stepX,stepY)-.2),1,8);
        float share = 1f/(several*several);
        for (int y = 0, to = 0; y < high; y++)
            for (int x = 0; x < wide; x++, to += 3)
                for (int k = 0; k < several*several; k++)
                {
                    var (px,py) = strip.At((x+(k%several+.5)/several)*stepX,(y+(k/several+.5)/several)*stepY);
                    px = Math.Clamp(px-.5,0,width-1);
                    py = Math.Clamp(py-.5,0,height-1);
                    int left = (int)px, top = (int)py, right = Math.Min(left+1,width-1), below = Math.Min(top+1,height-1);
                    float dx = (float)(px-left), dy = (float)(py-top);
                    int a = (top*width+left)*3, b = (top*width+right)*3, c = (below*width+left)*3, d = (below*width+right)*3;
                    for (int layer = 0; layer < 3; layer++)
                        result[to+2-layer] += share*((pixels[a+layer]*(1-dx)+pixels[b+layer]*dx)*(1-dy)+(pixels[c+layer]*(1-dx)+pixels[d+layer]*dx)*dy);
                }
        return result;
    }
}
