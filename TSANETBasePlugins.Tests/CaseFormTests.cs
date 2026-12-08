extern alias PluginAsm;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;
using PluginJsonConvert = PluginAsm::Newtonsoft.Json.JsonConvert;
using CaseForm = PluginAsm::CaseForm;

namespace TSANETBasePlugins.Tests
{
    [TestClass]
    public class CaseFormTests
    {
        [TestMethod]
        public void RoundTrip_PreservesSubmitterContactDetails()
        {
            const string input = "{\"submitterContactDetails\":{\"name\":\"string\",\"email\":\"user@example.com\",\"phone\":\"string\"}}";

            var form = PluginJsonConvert.DeserializeObject<CaseForm>(input);
            JObject output = JObject.Parse(PluginJsonConvert.SerializeObject(form));

            Assert.IsTrue(JToken.DeepEquals(JObject.Parse(input)["submitterContactDetails"], output["submitterContactDetails"]));
        }

        [TestMethod]
        public void RoundTrip_WithoutSubmitterContactDetails_DoesNotAddProperty()
        {
            var form = PluginJsonConvert.DeserializeObject<CaseForm>("{}");
            JObject output = JObject.Parse(PluginJsonConvert.SerializeObject(form));

            Assert.IsNull(output.Property("submitterContactDetails"));
        }
    }
}
