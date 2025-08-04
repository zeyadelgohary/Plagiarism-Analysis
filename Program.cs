
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Excel;
using OfficeOpenXml;


class DSU
{
    public static Dictionary<string, string> par = new();
    public static Dictionary<string, int> size = new();
    //Parent Dictionary

    //Create a new set for the given node
    public static void makeSet(string u)
    {
        if (!par.ContainsKey(u))
        {
            par.Add(u, u);
            size.Add(u, 1);
        }

    }

    //Find the parent of the given set
    public static string findSet(string u)
    {

        if (u == par[u])
            return u;
        par[u] = findSet(par[u]);
        return par[u];
    }

    //Merge 2 sets into 1 set
    public static void unionSet(string u, string v)
    {
        u = findSet(u);
        v = findSet(v);
        if (u != v)
        {
            //v el so8ayar, u el kebeer
            if (size[u] < size[v])
            {
                string temp = u;
                u = v;
                v = temp;
            }
            
            //par[el so8ayar] = el kebeer
            par[v] = u;
            size[v] += size[u];
        }
    }
};

class Edge : IComparable<Edge>
{
    public string src;
    public string dest;
    public double srcWeight;
    public double destWeight;
    public int linesMatched;
    public Edge(string src, string dest, double srcWeight, double destWeight, int linesMatched)
    {
        this.src = src;
        this.dest = dest;
        this.srcWeight = srcWeight;
        this.destWeight = destWeight;
        this.linesMatched = linesMatched;
    }

    //sorts by srcWeight, if equal sorts by lines matched
    public int CompareTo(Edge e2)
    {
        double i = e2.srcWeight - srcWeight;
        if (i > 0)
            return 1;
        if (i == 0)
            return e2.linesMatched - linesMatched;
        else
            return -1;
    }

}

class Project
{
    static double avgSim = 0;
    static int nodesCount = 0;
    static Dictionary<string, string> links = new Dictionary<string, string>();
    public static List<Tuple<string, string, double, int>> ProcessExcelFile(string file)
    {
        string projPath = "D:\\uni\\algo\\Plagiarism - Analysis\\Plagiarism - Analysis.csproj";
        List<Tuple<string, string, double, int>> ret = new List<Tuple<string, string, double, int>>();
        Tuple<string, string, double, int> rowData1;
        Tuple<string, string, double, int> rowData2;

        //Regex patterns which splits upon finding this -> (num%)
        string pattern = @"^(.+?)(?:\s*\(\s*(\d{1,3})%\))?$";
        string source1 = "c";
        string source2 = "s";
        double similarity1 = 0.0;
        double similarity2 = 0.0;

        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        using (var package = new ExcelPackage(new System.IO.FileInfo(System.IO.Path.Combine(projPath, file))))
        {

            ExcelWorksheet worksheet = package.Workbook.Worksheets[0];
            int rowCount = worksheet.Dimension.Rows;

            // Loop on all rows
            for (int i = 2; i <= rowCount; i++)
            {
                if ((worksheet.Cells[i, 1].Value) == null || worksheet.Cells[i, 2].Value == null)
                    break;
                string column1 = (worksheet.Cells[i, 1].Value).ToString();
                string column2 = (worksheet.Cells[i, 2].Value).ToString();

                int column3 = Convert.ToInt32(worksheet.Cells[i, 3].Value);// Convert string to int

                Match match1 = Regex.Match(column1, pattern);
                Match match2 = Regex.Match(column2, pattern);

                //splits the file name into file name and similarity
                // D:/source/1244 (50%) => ( D/source/1244 , 50)
                if (match1.Success)
                {
                    source1 = match1.Groups[1].Value;
                    similarity1 = double.Parse(match1.Groups[2].Value);
                }
                if (match2.Success)
                {
                    source2 = match2.Groups[1].Value;
                    similarity2 = double.Parse(match2.Groups[2].Value);
                }

                //adding in dictionary of document => link
                if (!links.ContainsKey(source1))
                {
                    if (worksheet.Cells[i,1].Hyperlink != null)
                        links.Add(source1, worksheet.Cells[i, 1].Hyperlink.ToString());
                }
                if (!links.ContainsKey(source2))
                {
                    if (worksheet.Cells[i,2].Hyperlink != null)
                        links.Add(source2, worksheet.Cells[i, 1].Hyperlink.ToString());
                }

                // add both directions: file1 => file2 and file2 => file1
                rowData1 = new Tuple<string, string, double, int>(source1, source2, similarity1, column3);
                rowData2 = new Tuple<string, string, double, int>(source2, source1, similarity2, column3);

                //add the new tuples to the list
                ret.Add(rowData1);
                ret.Add(rowData2);
            }
        }

        return ret;
    }
    static void Main()
    {
        var tot = new Stopwatch();
        tot.Start();
        var x = new Stopwatch();
        x.Start();

        //read excel file into the list
        // list contains: src, dest, src %, lines matched
        List<Tuple<string, string, double, int>> pairs = ProcessExcelFile(@"C:\Users\Dell\Desktop\Hard\2-Input.xlsx");
        Console.WriteLine("Time of reading excel: " + x.ElapsedMilliseconds);
        
        // g[src] = List( [dest, src %, dest %, lines matched] , [] ) => To be used in MST
        Dictionary<string, List<Tuple<string, double, double, int>>> g = new();
        

        // adj[src] = List( [dest, src %], [] ) => to be used in Avg similarity
        Dictionary<string, List<Tuple<string, double>>> adj = new();
        Dictionary<string, bool> vis = new();

        x = new Stopwatch();
        x.Start();
        
        //looping on all pairs coming from excel file, initializing for MST
        for (int i = 0; i < pairs.Count; i += 2)
        {
            DSU.makeSet(pairs[i].Item1);
            DSU.makeSet(pairs[i + 1].Item1);
            var row = pairs[i];
            var row2 = pairs[i + 1];
            
            if (!g.ContainsKey(row.Item1))
                g.Add(row.Item1, new List<Tuple<string, double, double, int>>());

            if (!g.ContainsKey(row2.Item1))
                g.Add(row2.Item1, new List<Tuple<string, double, double, int>>());

            if (row.Item3 >= row2.Item3) //added in g[row1] -> row2, row1 %, row2 %, lines matched
                g[row.Item1].Add(Tuple.Create(row.Item2, row.Item3, row2.Item3, row.Item4));
            else
                g[row2.Item1].Add(Tuple.Create(row2.Item2, row2.Item3, row.Item3, row2.Item4));
        }

        // initializing for avg similarity
        foreach (var i in pairs)
        {
            if (!adj.ContainsKey(i.Item1))
                adj.Add(i.Item1, new List<Tuple<string, double>>());
            if (!vis.ContainsKey(i.Item1))
                vis.Add(i.Item1, false);

            adj[i.Item1].Add(Tuple.Create(i.Item2, i.Item3));
        }


        Console.WriteLine("Time of creating Graphs: " + x.ElapsedMilliseconds);

        //3. Calculate avg similarity between each component and list node names
        List<Tuple<List<string>, double>> statList = new List<Tuple<List<string>, double>>();

        Dictionary<string, double> nodeSim = new Dictionary<string, double>();
        Dictionary<string, int> ids = new Dictionary<string, int>();


        x = new Stopwatch();
        x.Start();
        int currentID = 0;
        foreach (var i in adj)
        {
            // on each new component
            if (!vis[i.Key])
            {
                List<string> files = new();
                
                //variables to hold total sum of weights, and edges count
                avgSim = 0;
                nodesCount = 0;

                dfs(i.Key, adj, vis, files);
                double similarity = Math.Round(avgSim / nodesCount, 1);
                statList.Add(Tuple.Create(files, similarity));

                //storing id of each node in the component
                //and the average similarity of the component it belongs to
                currentID++;
                foreach (string file in files)
                {
                    ids[file] = currentID;
                    nodeSim.Add(file, similarity);
                }
            }
        }

        statList = statList.OrderByDescending(i => i.Item2).ToList();
        Console.WriteLine("Time of creating Statistics file and sorting it: " + x.ElapsedMilliseconds);
        
        //4. MST
        List<Edge> mst = new();

        x = new Stopwatch();
        x.Start();
        foreach (var i in g)
        {
            foreach (var j in i.Value)
                mst.Add(new Edge(i.Key, j.Item1, j.Item2, j.Item3, j.Item4));
        }

        //sorting the list of edges by srcWeight
        mst.Sort();
        
        // src -> tuple( list < dest, src %, dest %, lines matched> , avg sim of this node's component> )
        Dictionary<string, Tuple<List<Tuple<string, double, double, int>>, double>> mstGraph = new();

        foreach (var i in mst)
        {
            if (DSU.findSet(i.src) != DSU.findSet(i.dest))
            {
                if (!mstGraph.ContainsKey(i.src))
                    mstGraph[i.src] = new(new List<Tuple<string, double, double, int>>(), nodeSim[i.src]);

                mstGraph[i.src].Item1.Add(Tuple.Create(i.dest, i.srcWeight, i.destWeight, i.linesMatched));

                DSU.unionSet(i.src, i.dest);
            }
        }
        Console.WriteLine("Time of creating MST: " + x.ElapsedMilliseconds);

        x = new Stopwatch();
        x.Start();
        

        // list < src, src %, dest, dest %, lines matched>
        // list hyt3melaha output in excel file
        List<Tuple<string, double, string, double, int>> mstList = new List<Tuple<string, double, string, double, int>>();
       
        
        Dictionary<int, List<Tuple<string, double, string, double, int>>> idsAdj = new();

        //joining connected components from the graph by using component's ID
        foreach (var i in mstGraph)
        {
            int nxtID = ids[i.Key];
            if (!idsAdj.ContainsKey(nxtID))
            {
                idsAdj[nxtID] = new();
            }
            foreach (var j in mstGraph[i.Key].Item1)
            {
                idsAdj[nxtID].Add(Tuple.Create(i.Key, j.Item2, j.Item1, j.Item3, j.Item4));
            }
        }

        //external sort by avg similarity
        idsAdj = idsAdj.OrderByDescending(i => nodeSim[i.Value[0].Item1]).ToDictionary(pair => pair.Key, pair => pair.Value);
        
        // internal sort of each component by lines matched
        foreach (var id in idsAdj.Keys)
        {
           var tempList = idsAdj[id];
           
            //item5 => lines matched
           tempList = tempList.OrderByDescending(i => i.Item5).ToList();
            for (int i = 0; i < tempList.Count; i++)
            {
                mstList.Add(tempList[i]);
            }
        }
     
        Console.WriteLine("Time of Sorting MST: " + x.ElapsedMilliseconds);

        x = new Stopwatch();
        x.Start();
        outputStatList(statList);
        Console.WriteLine("Time of Saving Statistics File: " + x.ElapsedMilliseconds);

        x = new Stopwatch();
        x.Start();
        outputMSTFile(mstList);
        Console.WriteLine("Time of saving MST File: " + x.ElapsedMilliseconds);
        Console.WriteLine("Total Time: " + tot.ElapsedMilliseconds);
    }

    public static void outputMSTFile(List<Tuple<string, double, string, double, int>> mstList)
    {
        using (ExcelPackage excelPackage = new ExcelPackage())
        {
            ExcelWorksheet worksheet = excelPackage.Workbook.Worksheets.Add("Sheet1");

            worksheet.Cells["A1"].Value = "File 1";
            worksheet.Cells["B1"].Value = "File 2";
            worksheet.Cells["C1"].Value = "Line Matches";
            int itr = 2;
            for (int i = 0; i < mstList.Count; i++)
            {

                worksheet.Cells["A" + itr].Value = mstList[i].Item1 + " (" + mstList[i].Item2 + "%)";
                try
                {
                    if (links.ContainsKey(mstList[i].Item1))
                        worksheet.Cells["A" + itr].Hyperlink = new Uri(links[mstList[i].Item1]);
                }
                catch
                {
                }

                worksheet.Cells["B" + itr].Value = mstList[i].Item3 + " (" + mstList[i].Item4 + "%)";
                try
                {
                    if (links.ContainsKey(mstList[i].Item3))
                        worksheet.Cells["B" + itr].Hyperlink = new Uri(links[mstList[i].Item3]);
                }
                catch {
                }

                worksheet.Cells["C" + itr].Value = mstList[i].Item5;

                worksheet.Cells["A" + itr].Style.Font.Color.SetColor(System.Drawing.Color.Blue);
                worksheet.Cells["A" + itr].Style.Font.UnderLine = true;

                worksheet.Cells["B" + itr].Style.Font.UnderLine = true;
                worksheet.Cells["B" + itr].Style.Font.Color.SetColor(System.Drawing.Color.Blue);


                itr++;
            }
            worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();



            // Save the Excel package to a file
            FileInfo excelFile = new FileInfo(@"C:\Users\Dell\Desktop\mstList.xlsx");
            excelPackage.SaveAs(excelFile);
        }
    }

    public static void outputStatList(List<Tuple<List<string>, double>> statList)
    {
        using (ExcelPackage excelPackage = new ExcelPackage())
        {
            ExcelWorksheet worksheet = excelPackage.Workbook.Worksheets.Add("Sheet1");

            worksheet.Cells["A1"].Value = "Component Index";
            worksheet.Cells["B1"].Value = "Vertices";
            worksheet.Cells["C1"].Value = "Average Similarity";
            worksheet.Cells["D1"].Value = "Component Count";

            for (int i = 0; i < statList.Count; i++)
            {

                StringBuilder ver = new StringBuilder("", statList.Count * 100);
                
                List<int> nums = new List<int>();
                foreach (var vertex in statList[i].Item1)
                {
                    nums.Add(getID(vertex));
                }

                nums.Sort();
                for (int j = 0; j < nums.Count; j++)
                {
                    ver.Append(nums[j]);
                    if (j == nums.Count - 1)
                        break;
                    ver.Append(", ");
                }

                worksheet.Cells["A" + (i + 2)].Value = i + 1;
                worksheet.Cells["B" + (i + 2)].Value = ver.ToString();
                worksheet.Cells["C" + (i + 2)].Value = statList[i].Item2;
                worksheet.Cells["D" + (i + 2)].Value = statList[i].Item1.Count;

            }
            worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();

            // Save the Excel package to a file
            FileInfo excelFile = new FileInfo(@"C:\Users\Dell\Desktop\statList.xlsx");
            excelPackage.SaveAs(excelFile);
        }
    }

    public static int getID(string s)
    {
        int st = -1, e = -1;
        for (int i = s.Length - 1; i >= 0; i--)
        {
            if (s[i] == '/')
            {
                if (e == -1)
                    e = i;
                else
                {
                    st = i;
                    break;
                }
            }
            else if (s[i] >= 'a' && s[i] <= 'z')
            {
                st = i;
                break;
            }
        }
        return Convert.ToInt32(s.Substring(st + 1, e - st - 1));
    }

    public static void dfs(string node, Dictionary<string, List<Tuple<string, double>>> g, Dictionary<string, bool> vis, List<string> files)
    {
        vis[node] = true;
        files.Add(node);

        foreach (var ch in g[node])
        {
            avgSim += ch.Item2;
            nodesCount++;

            if (!vis[ch.Item1])
            {
                dfs(ch.Item1, g, vis, files);
            }

        }
    }
}
