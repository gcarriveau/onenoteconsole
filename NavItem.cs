using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using LinqToOneNote;
using LinqToOneNote.Abstractions;

namespace onenoteconsole
{
    internal class NavItem : INavigable
    {
        public string Id { get; set; }

        public NavItem(string id)
        {
            Id = id;
        }
    }
}
