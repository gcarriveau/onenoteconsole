using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

/*
create virtual table vec_onenote using vec0(
    rec_id int primary key,
    content_embedding float[4096],
    page_id text,
    page_name text,
    page_last_modified text,
    page_rel_path text,
    content_chunk text
);
 */
namespace onenoteconsole
{
    internal class SearchResult
    {
        public string page_id { get; set; }
        public string page_name { get; set; }
        public string page_last_modified { get; set; }
        public string page_rel_path { get; set; }
        public string content_chunk { get; set; }
        public double distance { get; set; }
    }
}
