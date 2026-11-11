using RED.ViewModel;
using System.Collections.Generic;

namespace RED.Model
{
    public class AlertDetails:ViewModelBase
    {
        public class Tags
        {
            public string co_sec6_issuedby_time { get; set; }
            public string co_sec6_issuedby_date { get; set; }
            public string co_sec6_issuedby { get; set; }
            public string co_sec2_loc_state { get; set; }
            public string co_sec2_loc_proceed { get; set; }
            public string co_sec2_loc_no2 { get; set; }
            public string co_sec2_loc_no1 { get; set; }
            public string co_sec2_press { get; set; }
            public string co_sec2_sigloc { get; set; }
            public string co_sec2_title { get; set; }
            public string co_sec1_loc { get; set; }
            public string tech { get; set; }
            public string co_sec1_title { get; set; }
            public string prot_no { get; set; }
            public string co_form { get; set; }
            public string control { get; set; }
            public string line { get; set; }
            public string signal { get; set; }
            public string station { get; set; }
            public string road { get; set; }
        }

        public class Conv
        {
            public double start_sec { get; set; }
            public double end_sec { get; set; }
            public string text { get; set; }
            public string speaker { get; set; }
            public string wav { get; set; }
            public string channel { get; set; }
            public string control_center { get; set; }
            public string start_time { get; set; }
            public string end_time { get; set; }
            public double time_whisper { get; set; }
            public double time_pyannote { get; set; }
            public double time_stt { get; set; }
            public string text_correct { get; set; }
            public double time_correct { get; set; }
            public string Operator { get; set; }
            public string text_tagged { get; set; }
            public string form_type { get; set; }
            public List<object> sections { get; set; }
            public string text_tagged_qa { get; set; }
            public List<object> tags_qa { get; set; }
            public string text_tagged_rx { get; set; }
            public List<object> tags_rx { get; set; }
            public List<object> non_tagged_words { get; set; }
            public Tags tags { get; set; }
            public double non_tagged_count { get; set; }
            public double total_count { get; set; }
            public double time_tag { get; set; }
            public double processed_time { get; set; }
            
        }

        public class Conversation
        {
            public Conv conv1 { get; set; }
            public Conv conv2 { get; set; }
            public List<object> mismatch { get; set; }
            public string action { get; set; }
            public string action_at { get; set; }
        }
        public class Alert
        {
            public string Message { get; set; }
            public string Color { get; set; }
        }

        public class MismatchItem
        {
            public string Id { get; set; }
            public string Name { get; set; }
            public string Description { get; set; }
            public string AdditionalInfo { get; set; }
            public List<Alert> Alerts1 { get; set; }
            public List<Alert> Alerts2 { get; set; }
            public List<MismatchItem> SubItems { get; set; }
        }
    }
}
