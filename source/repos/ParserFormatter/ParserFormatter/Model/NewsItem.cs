using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ParserFormatter.Model
{
    public class NewsItem
    {
        public string Title { get; set; }
        public string Description { get; set; }
        public string Link { get; set; }
        public string Source { get; set; }
        public DateTime Date { get; set; }
        public DateTime PeriodDate { get; set; }
    }
}
