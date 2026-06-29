using LinqToOneNote;
using System.Data.SQLite;
using System.Net.Http.Json;
using System.Net.NetworkInformation;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace onenoteconsole
{
    internal class Program
    {
        private static string nl = "\r\n";
        public static HttpClient httpClient = new HttpClient();
        private static String OLLAMA_URL = "http://localhost:11434/api/embed";
        private static String MODEL = "qwen3-embedding:latest";

        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine($"""
                    Usage:
                    onenoteconsole -search "search string"
                    onenoteconsole -index
                    """);
                return;
            }

            // This works using a page.Id!
            //NavItem page = new NavItem("{33795BF0-BC38-006C-3BD2-C7701EA4A7BE}{1}{E1882618170931213422720149936173042387456021}");
            //OneNote.Open(page);
            
            // Create the vector database that stores the embeddings
            if (!File.Exists("OneNoteVectors.db"))
                createVectorDatabase();

            httpClient.BaseAddress = new Uri(uriString: OLLAMA_URL);
            httpClient.Timeout = TimeSpan.FromSeconds(value: 300);
            // importNotebooks(); <--- don't do this again until you create logic to check if page exists before reinserting it

            //searchPages("dwarves pulling on beards");
            if (args.Length > 0)
            {
                if (args[0].Equals("-search", StringComparison.OrdinalIgnoreCase) && args.Length == 2)
                    searchPages(args[1]);
                if (args[0].Equals("-index"))
                    indexMyNotebooks();
            }
            else
            {
                searchPages("dwarves pulling on beards");
            }
        }

        internal static void searchPages(string text)
        {
            // Get embedding for the text of the query
            using (SQLiteConnection con = new SQLiteConnection("Data Source=OneNoteVectors.db; Mode=ReadWriteCreate"))
            {
                Console.WriteLine("Searching for documents similar to:");
                Console.WriteLine(text);
                Console.WriteLine();
                Console.WriteLine("Results ************************************************************************************");
                Task<string> strTask = Task.Run(() => getEmbeddingVectors(text));
                string aiResponse = strTask.Result;
                con.Open();
                con.EnableExtensions(true);
                con.LoadExtension("vec0.dll");
                SQLiteCommand cmd = con.CreateCommand();
                cmd.CommandText = """
                    select page_id, page_name, page_last_modified, page_rel_path, content_chunk, distance
                    from vec_onenote
                    where content_embedding match @aiResponse
                        and k = 3
                    """;
                cmd.Parameters.AddWithValue("@aiResponse", aiResponse);

                using (SQLiteDataReader dr = cmd.ExecuteReader()) 
                {
                    while(dr.Read())
                    {
                        SearchResult sr = new SearchResult();
                        sr.page_id = (string)dr["page_id"];
                        sr.page_name = (string)dr["page_name"];
                        sr.page_last_modified = (string)dr["page_last_modified"];
                        sr.page_rel_path = (string)dr["page_rel_path"];
                        sr.content_chunk = (string)dr["content_chunk"];
                        sr.distance = (double)dr["distance"];
                        Console.WriteLine($"Distance: {sr.distance}{nl}Page: {sr.page_name}{nl}Location: {sr.page_rel_path}{nl}Matched Text: {sr.content_chunk}");
                        Console.WriteLine();
                    }
                    dr.Close();
                }
                con.Close();
            }
        }

        /// <summary>
        /// Create a vector database
        /// See this documentation for some hints on how to use SQLite:
        /// https://learn.microsoft.com/en-us/dotnet/standard/data/sqlite/connection-strings
        /// See this documentation for some hints on how to query SQLite vector databases using sqlite-vec extension
        /// https://github.com/asg017/sqlite-vec/blob/main/test.sql
        /// </summary>
        internal static void createVectorDatabase()
        {
            using (SQLiteConnection con = new SQLiteConnection("Data Source=OneNoteVectors.db; Mode=ReadWriteCreate"))
            {
                con.Open();
                con.EnableExtensions(true);
                con.LoadExtension("vec0.dll");
                SQLiteCommand cmd = con.CreateCommand();
                cmd.CommandText = """
                    create virtual table vec_onenote using vec0(
                        rec_id int primary key,
                        content_embedding float[4096],
                        page_id text,
                        page_name text,
                        page_last_modified text,
                        page_rel_path text,
                        content_chunk text
                    );
                    """;
                cmd.ExecuteNonQuery();
            }
        }

        internal static void indexMyNotebooks()
        {
            Root root = OneNote.GetFullHierarchy();
            foreach (Notebook nb in root.Notebooks)
            {
                IEnumerable<Page> allPages = nb.GetAllPages();
                Regex r = new Regex(@"\[CDATA\[(.*?)\]\]");
                StringBuilder sb = new StringBuilder();

                foreach (Page p in allPages)
                {
                    string page_last_modified = p.LastModified.ToString("yyyy-MM-dd HH:mm:ss.ffffff");

                    // See if the page already exists in the database with same date
                    using (SQLiteConnection con = new SQLiteConnection("Data Source=OneNoteVectors.db; Mode=ReadWrite"))
                    {
                        con.Open();
                        con.EnableExtensions(true);
                        con.LoadExtension("vec0.dll");
                        SQLiteCommand cmdExists = con.CreateCommand();
                        cmdExists.CommandText = """
                            select page_last_modified from vec_onenote where page_id = @page_id limit 1
                            """;
                        cmdExists.Parameters.AddWithValue("@page_id", p.Id);

                        string? s = (string)cmdExists.ExecuteScalar();
                        if (s != null && s.Equals(page_last_modified))
                        {
                            // page exists with same modification date
                            Console.WriteLine($"Skipping: {p.GetRelativePath()}");
                            continue;
                        }
                        if (s != null)
                        {
                            // page exists but with different date, so reindex it
                            SQLiteCommand cmdDeletePage = con.CreateCommand();
                            cmdDeletePage.CommandText = """
                                delete from vec_onenote where page_id = @page_id
                                """;
                            cmdDeletePage.Parameters.AddWithValue("@page_id", p.Id);
                            cmdDeletePage.ExecuteNonQuery();
                            Console.WriteLine($"Deleted: {p.GetRelativePath()}");
                        }
                    }

                    Console.WriteLine($"Processing: {p.GetRelativePath()}");
                    string content = p.GetPageContent();
                    MatchCollection matches = r.Matches(content); //<--- Find CDATA matches the full XML of the page.
                    foreach (Match m in matches)
                    {
                        string matchedText = m.Groups[1].Value.Replace("&nbsp;","").Replace("&gt;","").Replace("&lt;","").Trim();
                        if (matchedText.Length == 0) continue;
                        Console.WriteLine($"Matched Value: {matchedText}");

                        // Splitter/Stack very small chunks of text together into a bite-sized blob
                        if (sb.Length < 1000)
                        {
                            sb.AppendLine(matchedText);
                            continue;
                        }
                        saveTheChunk(sb.ToString(), p);
                        sb.Clear();
                    }
                    if (sb.Length > 0)
                    {
                        saveTheChunk(sb.ToString(), p);
                        sb.Clear();
                    }
                }
                
            }
        }

        internal static void saveTheChunk(string text, Page p)
        {
            Console.WriteLine("Saving Chunk...");
            // Send the matched blob to qwen3-embedding model
            Task<string> strTask = Task.Run(() => getEmbeddingVectors(text));
            string aiResponse = strTask.Result;

            using (SQLiteConnection con = new SQLiteConnection("Data Source=OneNoteVectors.db; Mode=ReadWrite"))
            {
                con.Open();
                con.EnableExtensions(true);
                con.LoadExtension("vec0.dll");

                // Save the embedding result to the database
                SQLiteCommand cmd = con.CreateCommand();
                cmd.CommandText = """
                        insert into vec_onenote (content_embedding, page_id, page_name, page_last_modified, page_rel_path, content_chunk)
                        values (@content_embedding, @page_id, @page_name, @page_last_modified, @page_rel_path, @content_chunk)
                        """;
                cmd.Parameters.Add("@content_embedding", System.Data.DbType.String).Value = aiResponse;
                cmd.Parameters.Add("@page_id", System.Data.DbType.String).Value = p.Id;
                cmd.Parameters.Add("@page_name", System.Data.DbType.String).Value = p.Name; ;
                cmd.Parameters.Add("@page_last_modified", System.Data.DbType.String).Value = p.LastModified.ToString("yyyy-MM-dd HH:mm:ss.ffffff");
                cmd.Parameters.Add("@page_rel_path", System.Data.DbType.String).Value = p.GetRelativePath();
                cmd.Parameters.Add("@content_chunk", System.Data.DbType.String).Value = text;
                cmd.ExecuteNonQuery();
            }
        }

        internal static void importNotebooks2()
        { 
            // Output default locations
            string? defaultNotebookLocation = OneNote.GetDefaultNotebookLocation();
            string? defaultNotesLocation = OneNote.GetDefaultNotesLocation();
            string? defaultBackupLocation = OneNote.GetBackUpLocation();
            Console.WriteLine($"Default Notebook Location: {defaultNotebookLocation}");
            Console.WriteLine($"Default Notes Location: {defaultNotesLocation}");
            Console.WriteLine($"Default Backup Location: {defaultBackupLocation}");
            Console.WriteLine();

            // List of notebooks
            Console.WriteLine("List of notebooks:");
            Root root = OneNote.GetFullHierarchy();
            foreach (Notebook nb in root.Notebooks)
            {
                // Notebook details
                Console.WriteLine($"""
                    {nb.DisplayName}
                    Last Modified: {nb.LastModified.ToString("yyyy-MM-dd HH:mm")}
                    Name: {nb.Name} [Id: {nb.Id}]
                    PATH: {nb.Path}
                    """);

                ListSectionGroupsOfNotebook(nb);
                ListSectionsOfNotebook(nb);

                // Note: nb.GetAllPages() returns a flattened list of all pages
                // Perfect for importing them as embeddings into an SQLite Vector database

                Console.WriteLine();
            }
        }

        internal static void ListSectionGroupsOfNotebook(Notebook nb)
        {
            // Section Groups
            IReadOnlyList<SectionGroup> sectionGroups = nb.SectionGroups;
            if (sectionGroups.Count() != 0)
            {
                Console.WriteLine("Section Groups: ");
                foreach (SectionGroup sg in sectionGroups)
                {
                    Console.WriteLine($"  {sg.Name}");
                    ListSectionsOfSectionGroup(sg);
                }
            }
        }

        internal static void ListSectionsOfNotebook(Notebook nb)
        {
            IReadOnlyList<Section> sections = nb.Sections;
            if (sections.Count == 0) return;
            Console.WriteLine("Sections:");
            foreach (Section s in sections)
            {
                Console.WriteLine($"  {s.Name}");
                ListPagesOfSection(s);
            }
        }

        internal static void ListSectionsOfSectionGroup(SectionGroup sg)
        {
            IReadOnlyList<Section> sections = sg.Sections;
            if (sections.Count == 0) return;
            Console.WriteLine("    Sections:");
            foreach (Section s in sections)
            {
                Console.WriteLine($"      {s.Name}");
                ListPagesOfSection(s);
            }
        }

        internal static void ListPagesOfSection(Section s)
        {
            IReadOnlyList<Page> pages = s.Pages;
            if (pages.Count == 0) return;
            Console.WriteLine("      Pages:");

            using (SQLiteConnection con = new SQLiteConnection("Data Source=OneNoteVectors.db; Mode=ReadWriteCreate"))
            {
                con.Open();
                con.EnableExtensions(true);
                con.LoadExtension("vec0.dll");


                foreach (Page p in pages.Where<Page>((page) => page.IsInRecycleBin == false))
                {
                    Console.WriteLine($"        {p.Name} [Id: {p.Id}]"); // <--- need to store the page Id, p.Id, along with the vector record, (in the metadata field dictionary)
                    Console.WriteLine($"        Last Modified: {p.LastModified}");
                    Console.WriteLine($"        RelPath: {p.GetRelativePath()}");

                    // OneNote.Open() // <--- you need to create an INavagable class that exposes the ID of the page from the vector database.


                    // maybe we can just suck the whole XML into the vector database?????
                    // Full XML is probably so polluted with xml tags that it might hide the real context of the page.
                    // how can we easily just extract the text? All of the text is in <one:T><![CDATA[text here]]></one:T> blocks.
                    // Here we try regex expressions to get short phrases or paragraph matches:

                    Regex r = new Regex(@"\[CDATA\[(.*?)\]\]");
                    MatchCollection matches = r.Matches(p.GetPageContent()); //<--- Find CDATA matches the full XML of the page.
                    foreach (Match m in matches)
                    {
                        string matchedText = m.Groups[1].Value;
                        if (matchedText.Length == 0) continue;
                        Console.WriteLine($"Matched Value: {matchedText}");
                        if ((matchedText).Trim().Length < 15) continue;
                        // To do:
                        // if it's mostly numbers continue
                        // if it's got a lot of &nbsp; continue
                        // figure out how to release Interop resources between embeddings.

                        // Send the match to qwen3-embedding model
                        Task<string> strTask = Task.Run(() => getEmbeddingVectors(matchedText));
                        string aiResponse = strTask.Result;

                        //Console.WriteLine(aiResponse);
                        Console.WriteLine("Generating embedding...");

                        // Save the embedding result to the database
                        SQLiteCommand cmd = con.CreateCommand();
                        cmd.CommandText = """
                        insert into vec_onenote (content_embedding, page_id, page_name, page_last_modified, page_rel_path, content_chunk)
                        values (@content_embedding, @page_id, @page_name, @page_last_modified, @page_rel_path, @content_chunk)
                        """;
                        cmd.Parameters.AddWithValue("@content_embedding", aiResponse);
                        cmd.Parameters.Add("@page_id", System.Data.DbType.String).Value = p.Id;
                        cmd.Parameters.Add("@page_name", System.Data.DbType.String).Value = p.Name; ;
                        cmd.Parameters.Add("@page_last_modified", System.Data.DbType.String).Value = p.LastModified.ToString("yyyy-MM-dd HH:mm:ss.ffffff");
                        cmd.Parameters.Add("@page_rel_path", System.Data.DbType.String).Value = p.GetRelativePath();
                        cmd.Parameters.Add("@content_chunk", System.Data.DbType.String).Value = matchedText;
                        //cmd.Parameters["@content_embedding"].Value = aiResponse;
                        //cmd.Parameters["@page_id"].Value = p.Id;
                        //cmd.Parameters["@page_name"].Value = p.Name;
                        //cmd.Parameters["@page_last_modified"].Value = p.LastModified.ToString("yyyy-MM-dd HH:mm:ss.ffffff");
                        //cmd.Parameters["@page_rel_path"].Value = p.GetRelativePath();
                        //cmd.Parameters["@content_chunk"].Value = matchedText;
                        cmd.ExecuteNonQuery();

                    }

                    //File.AppendAllText("OneNoteXML.txt", p.GetPageContent()); // <--- Already exported.
                    //Console.WriteLine($"Page Content:{nl}{p.GetPageContent()}"); // <--- this is the full XML of the page

                }
            }
        }

        internal static async Task<string> getEmbeddingVectors(string text)
        {
            JsonObject requestBody = new JsonObject();
            requestBody.Add("model", MODEL);
            requestBody.Add("input", text);
            requestBody.Add("stream", false);
            JsonObject? jsonResponse = null;
            try
            {
                HttpResponseMessage? response = await Program.httpClient.PostAsJsonAsync("", requestBody);
                response.EnsureSuccessStatusCode();
                jsonResponse = await response.Content.ReadFromJsonAsync<JsonObject>();
            }
            catch (HttpRequestException ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                return "";
            }
            catch (JsonException ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                return "";
            }
            if (jsonResponse == null) return "Error: null response.";
            JsonNode? jn;
            bool success = jsonResponse.TryGetPropertyValue("embeddings", out jn);
            return jn == null ? "[]" : jn[0].ToJsonString();
        }
    }
}
