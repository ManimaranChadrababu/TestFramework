using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace NewFrameWork.Generic
{
    public struct ConfigValues
    {  
        public string Browser { get; set; }
        public string BrowserType { get; set; }
        public string FFDriverPath => @"Drivers\geckodriver.exe";
        public string ChromeDriverPath => @"Drivers\chromedriver.exe";
        public string IEDriverPath { get; set; }
        public string AppURL { get; set; }
    }
}
