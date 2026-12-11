extern alias PluginAsm;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using Newtonsoft.Json.Linq;
using PluginAsm::TSANETBasePlugins.E2ee;
using CaseNote = PluginAsm::CaseNote;
using CommonCasePlugin = PluginAsm::CommonCasePlugin;

namespace TSANETBasePlugins.Tests
{
    [TestClass]
    public class JtiGuardTests
    {
        private static VerificationInfo Info(string jti = "jti-1", string digest = "digest-1")
        {
            return new VerificationInfo { Jti = jti, Manifest = "manifest-" + jti, ManifestDigest = digest };
        }

        private static void Process(Store service, int id, string summary, string description, string priority, VerificationInfo info)
        {
            var notes = new List<CaseNote> { new CaseNote { Id = id, Summary = summary, Description = description, Priority = priority } };
            var metadata = info == null ? null : new Dictionary<string, VerificationInfo> { { id.ToString(), info } };
            new CommonCasePlugin().ProcessCaseNotes(service, new RecordingTrace(), notes, Guid.NewGuid(), "case-token", metadata);
        }

        [TestMethod]
        public void NewEncryptedNote_AndRefresh_PreserveProtectedFields()
        {
            var service = new Store();
            Process(service, 1, "original", "secret", "LOW", Info());
            Entity note = service.Notes.Single();
            Assert.AreEqual("jti-1", note.GetAttributeValue<string>("ap_jti"));
            Assert.AreEqual("manifest-jti-1", note.GetAttributeValue<string>("ap_manifest"));
            Assert.AreEqual("digest-1", note.GetAttributeValue<string>("ap_manifestdigest"));

            Process(service, 1, "changed", "changed", "HIGH", Info());
            Assert.AreEqual("original", note.GetAttributeValue<string>("ap_name"));
            Assert.AreEqual("secret", note.GetAttributeValue<string>("ap_description"));
            Assert.AreEqual(1, note.GetAttributeValue<OptionSetValue>("ap_priority").Value);
            Assert.AreEqual(1, service.Notes.Count);
        }

        [DataTestMethod]
        [DataRow(2, "jti-1", "digest-1", "jti replayed under another id")]
        [DataRow(1, "jti-2", "digest-2", "content changed under same id")]
        [DataRow(1, "jti-1", "digest-2", "content mutation")]
        public void ReplayOrMutation_IsLoggedAndDoesNotChangeNote(int id, string jti, string digest, string reason)
        {
            var service = new Store();
            Process(service, 1, "original", "secret", "LOW", Info());
            Process(service, id, "changed", "changed", "HIGH", Info(jti, digest));
            Assert.AreEqual(1, service.Notes.Count);
            Assert.AreEqual("secret", service.Notes[0].GetAttributeValue<string>("ap_description"));
            Assert.AreEqual(3, service.Notes[0].GetAttributeValue<OptionSetValue>("ap_priority").Value);
            Entity log = service.Logs.Single();
            Assert.AreEqual("Verification failed", log.GetAttributeValue<string>("ap_name"));
            StringAssert.Contains(log.GetAttributeValue<string>("ap_log"), "Case Token: case-token");
            StringAssert.Contains(log.GetAttributeValue<string>("ap_log"), "Error: " + reason);
            StringAssert.Contains(log.GetAttributeValue<string>("ap_log"), "jti: " + jti);
        }

        [TestMethod]
        public void LegacyNote_AdoptsMetadataWithoutReplacingContent()
        {
            var service = new Store();
            Process(service, 1, "original", "secret", "LOW", null);
            Process(service, 1, "changed", "changed", "HIGH", Info());
            Entity note = service.Notes.Single();
            Assert.AreEqual("secret", note.GetAttributeValue<string>("ap_description"));
            Assert.AreEqual("original", note.GetAttributeValue<string>("ap_name"));
            Assert.AreEqual("jti-1", note.GetAttributeValue<string>("ap_jti"));
            Assert.AreEqual("manifest-jti-1", note.GetAttributeValue<string>("ap_manifest"));
            Assert.AreEqual("digest-1", note.GetAttributeValue<string>("ap_manifestdigest"));
            Assert.AreEqual(1, note.GetAttributeValue<OptionSetValue>("ap_priority").Value);
        }

        [TestMethod]
        public void PlaintextNote_UsesLegacyOverwriteWithoutJtiQueries()
        {
            var service = new Store();
            Process(service, 1, "original", "secret", "LOW", null);
            Process(service, 1, "changed", "new description", "HIGH", null);
            Assert.AreEqual("new description", service.Notes.Single().GetAttributeValue<string>("ap_description"));
            Assert.AreEqual("changed", service.Notes[0].GetAttributeValue<string>("ap_name"));
            Assert.IsFalse(service.Notes[0].Contains("ap_jti"));
            Assert.AreEqual(0, service.JtiQueries);
        }

        [TestMethod]
        public void RejectedNote_DoesNotPreventOtherNotes()
        {
            var service = new Store();
            Process(service, 1, "original", "secret", "LOW", Info());
            var notes = new List<CaseNote> { new CaseNote { Id = 2 }, new CaseNote { Id = 3, Description = "other" } };
            var metadata = new Dictionary<string, VerificationInfo> { { "2", Info() }, { "3", Info("jti-3", "digest-3") } };
            new CommonCasePlugin().ProcessCaseNotes(service, new RecordingTrace(), notes, Guid.NewGuid(), "case-token", metadata);
            Assert.AreEqual(2, service.Notes.Count);
            Assert.AreEqual("other", service.Notes.Single(n => n.GetAttributeValue<string>("ap_tsanotecode") == "3").GetAttributeValue<string>("ap_description"));
            Assert.AreEqual(1, service.Logs.Count);
        }

        [TestMethod]
        public void RejectedCase_StopsBeforeProcessingNotesOrCallingIntegration()
        {
            var service = new Store();
            var existing = new Entity("ap_tsanetcase", Guid.NewGuid());
            existing["ap_tsacasetoken"] = "case-token";
            existing["ap_jti"] = "jti-1";
            existing["ap_manifestdigest"] = "digest-1";
            service.Cases.Add(existing);
            string json = "{\"token\":\"case-token\",\"caseNotes\":[{\"id\":2,\"description\":\"must not create\"}]}";
            var verified = new E2eeVerifiedPayload { PayloadJson = json, Case = Info("jti-2", "digest-2") };
            string result = new CommonCasePlugin().ProcessCaseResponse(service, new RecordingTrace(), json, null, null, null, verified: verified);
            Assert.IsNull(result);
            Assert.AreEqual(0, service.Notes.Count);
            StringAssert.Contains(service.Logs.Single().GetAttributeValue<string>("ap_log"), "content changed under same id");
        }

        [TestMethod]
        public void CaseRefresh_PreservesProtectedJsonAndUpdatesOperationalFields()
        {
            var service = new Store();
            var existing = new Entity("ap_tsanetcase", Guid.NewGuid());
            existing["ap_formjson"] = "{\"summary\":\"old\",\"description\":\"secret\",\"customFields\":[{\"id\":1,\"value\":\"old value\"}],\"priority\":\"LOW\"}";
            service.Cases.Add(existing);
            string incoming = "{\"summary\":\"new\",\"description\":\"changed\",\"customFields\":[{\"id\":1,\"value\":\"changed\"}],\"priority\":\"HIGH\"}";
            MethodInfo method = typeof(CommonCasePlugin).GetMethod("PreserveCaseFields", BindingFlags.NonPublic | BindingFlags.Static);
            var merged = JObject.Parse((string)method.Invoke(null, new object[] { service, existing.Id, incoming }));
            Assert.AreEqual("old", (string)merged["summary"]);
            Assert.AreEqual("secret", (string)merged["description"]);
            Assert.AreEqual("old value", (string)merged["customFields"][0]["value"]);
            Assert.AreEqual("HIGH", (string)merged["priority"]);
        }

        private sealed class RecordingTrace : ITracingService
        {
            public void Trace(string format, params object[] args) { }
        }

        private sealed class Store : IOrganizationService
        {
            public readonly List<Entity> Notes = new List<Entity>();
            public readonly List<Entity> Cases = new List<Entity>();
            public readonly List<Entity> Logs = new List<Entity>();
            public int JtiQueries;
            public Guid Create(Entity entity)
            {
                entity.Id = Guid.NewGuid();
                if (entity.LogicalName == "ap_tsanetnote") Notes.Add(entity);
                else if (entity.LogicalName == "ap_tsanetlog") Logs.Add(entity);
                else throw new InvalidOperationException(entity.LogicalName);
                return entity.Id;
            }
            public EntityCollection RetrieveMultiple(QueryBase queryBase)
            {
                var query = (QueryExpression)queryBase;
                var condition = query.Criteria.Conditions.Single();
                if (condition.AttributeName == "ap_jti") JtiQueries++;
                var entities = query.EntityName == "ap_tsanetcase" ? Cases : Notes;
                return new EntityCollection(entities.Where(n => n.GetAttributeValue<string>(condition.AttributeName) == (string)condition.Values[0]).ToList());
            }
            public void Update(Entity entity)
            {
                Entity existing = Notes.Single(n => n.Id == entity.Id);
                foreach (var attribute in entity.Attributes) existing[attribute.Key] = attribute.Value;
            }
            public Entity Retrieve(string entityName, Guid id, ColumnSet columnSet) { return Cases.Single(c => c.Id == id); }
            public void Delete(string entityName, Guid id) { throw new NotSupportedException(); }
            public OrganizationResponse Execute(OrganizationRequest request) { throw new NotSupportedException(); }
            public void Associate(string entityName, Guid entityId, Relationship relationship, EntityReferenceCollection relatedEntities) { throw new NotSupportedException(); }
            public void Disassociate(string entityName, Guid entityId, Relationship relationship, EntityReferenceCollection relatedEntities) { throw new NotSupportedException(); }
        }
    }
}
