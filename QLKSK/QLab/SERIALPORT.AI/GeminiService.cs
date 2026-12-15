using System;
using System.IO;
using System.Net;
using System.Text;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace SERIALPORT.AI
{
    public class GeminiService
    {
        private const string URL = "https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent";

        public static string DocKetQua(string prompt)
        {
            string apiKey = QLKhamsuckhoe.AppConfig.GeminiApiKey;
            if (string.IsNullOrWhiteSpace(apiKey))
            {
                return "Chưa cấu hình Gemini API Key. Vui lòng nhập API Key trong tab Cài đặt để dùng tính năng đọc kết quả AI.";
            }

            try
            {
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
                var body = new
                {
                    contents = new[]
                    {
                        new
                        {
                            parts = new[]
                            {
                                new { text = prompt }
                            }
                        }
                    }
                };

                string json = JsonConvert.SerializeObject(body);
                var req = (HttpWebRequest)WebRequest.Create(URL);
                req.Method = "POST";
                req.ContentType = "application/json";
                req.Headers.Add("X-goog-api-key", apiKey.Trim());
                req.Timeout = 30000;

                byte[] bytes = Encoding.UTF8.GetBytes(json);
                req.ContentLength = bytes.Length;
                using (var s = req.GetRequestStream())
                {
                    s.Write(bytes, 0, bytes.Length);
                }

                using (var resp = (HttpWebResponse)req.GetResponse())
                using (var sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    string respText = sr.ReadToEnd();
                    JObject jo = JObject.Parse(respText);
                    var token = jo.SelectToken("candidates[0].content.parts[0].text");
                    return token != null ? token.ToString() : "Không nhận được nội dung phản hồi từ AI.";
                }
            }
            catch (WebException wex)
            {
                if (wex.Response != null)
                {
                    using (var sr = new StreamReader(wex.Response.GetResponseStream(), Encoding.UTF8))
                        return "Lỗi API: " + sr.ReadToEnd();
                }
                return "Lỗi kết nối AI: " + wex.Message;
            }
            catch (Exception ex)
            {
                return "Lỗi xử lý AI: " + ex.Message;
            }
        }
    }
}
