extern alias PluginAsm;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using PluginAsm::TSANETBasePlugins.E2ee;

namespace TSANETBasePlugins.Tests
{
    [TestClass]
    public class E2eeRecipientTests
    {
        [TestMethod]
        public void NewCase_UnconfiguredRecipientRemainsPlaintext()
        {
            var service = new SettingsService();
            service.Add("encryptedRecipient", "11", "https://example.test/keys");
            string json = "{\"receiveCompanyId\":11}";
            string result = E2eeCaseEncryption.PrepareForPost(new Services(service), PayloadType.CollaborationRequest, json, null, "42");
            Assert.AreEqual(json, result);
            CollectionAssert.AreEqual(new[] { "encryptedRecipient", "42" }, service.RecipientConditions);
        }

        [TestMethod]
        public void NewCase_PluginUsesStringActionRecipientRatherThanPayloadRecipient()
        {
            var parameters = new ParameterCollection
            {
                { "CaseDetails", "{\"receiveCompanyId\":11}" },
                { "CaseID", "" },
                { "RecipientCompanyID", "42" }
            };
            var service = new SettingsService();
            service.Add("encryptedRecipient", "11", null);
            service.Add("encryptedRecipient", "42", "https://example.test/keys");
            var context = (IPluginExecutionContext)new PluginContextProxy(parameters).GetTransparentProxy();
            var ex = Assert.ThrowsException<InvalidPluginExecutionException>(() =>
                new PluginAsm::PostCasePlugin().Execute(new Services(service, context)));
            StringAssert.Contains(ex.Message, "Iss setting (ap_value)");
            CollectionAssert.AreEqual(new[] { "encryptedRecipient", "42" }, service.RecipientConditions);
        }

        [DataTestMethod]
        [DataRow(0, "11")]
        [DataRow(1, "22")]
        public void Note_UsesCounterpartyFromParentResponse(int direction, string expected)
        {
            var parent = new Entity("ap_tsanetcase");
            parent["ap_direction"] = new OptionSetValue(direction);
            parent["ap_companycode"] = 999;
            parent["ap_formjson"] = "{\"submitCompanyId\":11,\"receiveCompanyId\":22}";
            Assert.AreEqual(expected, E2eeCaseEncryption.GetNoteRecipientCompanyId(parent));
        }

        [TestMethod]
        public void MissingRecipientOrParentDirection_FailsInsteadOfGuessing()
        {
            var parent = new Entity("ap_tsanetcase");
            Assert.ThrowsException<InvalidPluginExecutionException>(() => E2eeCaseEncryption.GetNoteRecipientCompanyId(parent));
            parent["ap_direction"] = new OptionSetValue(1);
            parent["ap_formjson"] = "{\"submitCompanyId\":11}";
            Assert.ThrowsException<InvalidPluginExecutionException>(() => E2eeCaseEncryption.GetNoteRecipientCompanyId(parent));
        }

        [DataTestMethod]
        [DataRow(null)]
        [DataRow("")]
        [DataRow(" ")]
        public void NewCase_EmptyActionRecipientFailsBeforeSettingsQuery(string recipient)
        {
            var parameters = new ParameterCollection
            {
                { "CaseDetails", "{}" },
                { "CaseID", "" },
                { "RecipientCompanyID", recipient }
            };
            var service = new SettingsService();
            var context = (IPluginExecutionContext)new PluginContextProxy(parameters).GetTransparentProxy();
            var ex = Assert.ThrowsException<InvalidPluginExecutionException>(() =>
                new PluginAsm::PostCasePlugin().Execute(new Services(service, context)));
            StringAssert.Contains(ex.Message, "Recipient company ID");
            Assert.IsNull(service.RecipientConditions);
        }

        [TestMethod]
        public void UnconfiguredRecipient_RemainsPlaintextEvenWhenAnotherIsConfigured()
        {
            var service = new SettingsService();
            service.Add("encryptedRecipient", "11", "https://example.test/keys");
            const string json = "{\"summary\":\"secret\"}";
            string result = E2eeCaseEncryption.PrepareForPost(new Services(service), PayloadType.Note, json, "ref", "22");
            Assert.AreEqual(json, result);
            CollectionAssert.AreEqual(new[] { "encryptedRecipient", "22" }, service.RecipientConditions);
        }

        [TestMethod]
        public void MatchingRecipientWithoutUri_FailsRatherThanPostingPlaintext()
        {
            var service = new SettingsService();
            service.Add("encryptedRecipient", "11", "https://example.test/other");
            service.Add("encryptedRecipient", "22", null);
            service.Add("Iss", "1", null);
            var ex = Assert.ThrowsException<InvalidPluginExecutionException>(() =>
                E2eeCaseEncryption.PrepareForPost(new Services(service), PayloadType.Note, "{}", "ref", "22"));
            StringAssert.Contains(ex.Message, "encryptedRecipient (ap_uri)");
            CollectionAssert.AreEqual(new[] { "encryptedRecipient", "22" }, service.RecipientConditions);
        }

        [TestMethod]
        public void MatchingRecipientWithUri_RequiresEncryptionConfiguration()
        {
            var service = new SettingsService();
            service.Add("encryptedRecipient", "11", null);
            service.Add("encryptedRecipient", "22", "https://example.test/keys");
            var ex = Assert.ThrowsException<InvalidPluginExecutionException>(() =>
                E2eeCaseEncryption.PrepareForPost(new Services(service), PayloadType.Note, "{}", "ref", "22"));
            StringAssert.Contains(ex.Message, "Iss setting (ap_value)");
            CollectionAssert.AreEqual(new[] { "encryptedRecipient", "22" }, service.RecipientConditions);
        }

        [TestMethod]
        public void MissingRecipientId_FailsBeforeQuery()
        {
            var service = new SettingsService();
            Assert.ThrowsException<InvalidPluginExecutionException>(() =>
                E2eeCaseEncryption.PrepareForPost(new Services(service), PayloadType.Note, "{}", "ref", null));
            Assert.IsNull(service.RecipientConditions);
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void VerificationFailure_LogsOriginalCaseAndStopsProcessing(bool failedNote)
        {
            var service = new SettingsService();
            string padding = new string('x', 3000);
            string json = failedNote
                ? "{\"token\":\"case-token\",\"submitterCaseNumber\":\"S-1\",\"padding\":\"" + padding + "\",\"caseNotes\":[{\"encrypted\":true,\"manifest\":\"signed\"}]}"
                : "{\"token\":\"case-token\",\"submitterCaseNumber\":\"S-1\",\"padding\":\"" + padding + "\",\"encrypted\":true,\"manifest\":\"signed\"}";
            int calls = 0;

            string result = E2eeCaseDecryption.DecryptAndLog(new Services(service), json,
                PayloadType.CollaborationRequest, null, "case-token", (type, payload, reference) =>
                {
                    calls++;
                    Assert.AreEqual(failedNote ? PayloadType.Note : PayloadType.CollaborationRequest, type);
                    return new DecryptResult { IsVerified = false, Status = DecryptStatus.SignatureInvalid };
                });

            Assert.IsNull(result);
            Assert.AreEqual(1, calls);
            Assert.AreEqual(1, service.Created.Count);
            Entity log = service.Created[0];
            Assert.AreEqual("ap_tsanetlog", log.LogicalName);
            Assert.AreEqual("Verification failed", log.GetAttributeValue<string>("ap_name"));
            StringAssert.Contains(log.GetAttributeValue<string>("ap_log"), "Case Token: case-token");
            StringAssert.Contains(log.GetAttributeValue<string>("ap_log"), "SignatureInvalid");
            StringAssert.Contains(log.GetAttributeValue<string>("ap_log"), json);
        }

        [TestMethod]
        public void UnexpectedCaseSender_IsLoggedWithoutSigningKeyLookup()
        {
            var alice = new Party("alice");
            var bob = new Party("bob");
            var mallory = new Party("mallory");
            var context = new EncryptionContext
            {
                Iss = "11", Aud = "22", Ref = "S-1",
                OwnEncryptionKeyJwk = alice.EncJwk(), RecipientEncryptionKeyJwk = bob.EncJwk()
            };
            var payload = Newtonsoft.Json.Linq.JObject.Parse(alice.Encryptor().Encrypt(PayloadType.CollaborationRequest,
                "{\"submitterCaseNumber\":\"S-1\",\"submitCompanyId\":11,\"receiveCompanyId\":22}", context).PayloadJson);
            payload["manifest"] = mallory.Forge((string)payload["manifest"], claims => claims["iss"] = "33");
            var service = new SettingsService();
            service.Add("Iss", "22", null);

            E2eeVerifiedPayload result = E2eeCaseDecryption.Decrypt(new Services(service), payload.ToString(), caseToken: "token");

            Assert.IsNull(result);
            Assert.AreEqual(0, service.SigningKeyQueries);
            string log = service.Created.Single().GetAttributeValue<string>("ap_log");
            StringAssert.Contains(log, "BindingMismatch");
            StringAssert.Contains(log, "Manifest iss '33' is not the case counterpart '11'");
            StringAssert.Contains(log, "Failed to send collaboration request rejection");
        }

        [TestMethod]
        public void CasePartyMismatch_WithMalformedManifest_IsLoggedAsBindingMismatch()
        {
            var service = new SettingsService();
            service.Add("Iss", "22", null);
            const string json = "{\"submitterCaseNumber\":\"S-1\",\"submitCompanyId\":11,\"receiveCompanyId\":33,\"encrypted\":true,\"manifest\":\"invalid\"}";

            Assert.IsNull(E2eeCaseDecryption.Decrypt(new Services(service), json, caseToken: "token"));
            string log = service.Created.Single().GetAttributeValue<string>("ap_log");
            StringAssert.Contains(log, "BindingMismatch");
            StringAssert.Contains(log, "Unable to determine manifest sender for rejection");
            Assert.AreEqual(0, service.SigningKeyQueries);
        }

        [TestMethod]
        public void PlaintextStandaloneNote_DoesNotRequireCounterpart()
        {
            const string json = "{\"summary\":\"plain\"}";
            Assert.AreEqual(json, E2eeCaseDecryption.Decrypt(new Services(new SettingsService()), json, PayloadType.Note).PayloadJson);
        }

        [DataTestMethod]
        [DataRow(null)]
        [DataRow("")]
        [DataRow(" ")]
        public void EncryptedStandaloneNote_RequiresExpectedCounterpart(string counterpart)
        {
            var service = new SettingsService();
            const string json = "{\"encrypted\":true,\"manifest\":\"signed\"}";
            var error = Assert.ThrowsException<InvalidPluginExecutionException>(() =>
                E2eeCaseDecryption.Decrypt(new Services(service), json, PayloadType.Note, "S-1", "token", counterpart));
            StringAssert.Contains(error.Message, "Expected counterpart company ID");
        }

        [TestMethod]
        public void VerificationFailure_StandaloneNoteUsesParentToken()
        {
            var service = new SettingsService();
            const string json = "{\"encrypted\":true,\"manifest\":\"signed\"}";
            string result = E2eeCaseDecryption.DecryptAndLog(new Services(service), json, PayloadType.Note,
                "S-1", "parent-token", (type, payload, reference) =>
                    new DecryptResult { IsVerified = false, Status = DecryptStatus.FingerprintMismatch });

            Assert.IsNull(result);
            Assert.AreEqual("Verification failed", service.Created.Single().GetAttributeValue<string>("ap_name"));
            StringAssert.Contains(service.Created.Single().GetAttributeValue<string>("ap_log"), "Case Token: parent-token");
            StringAssert.Contains(service.Created.Single().GetAttributeValue<string>("ap_log"), "FingerprintMismatch");
            StringAssert.Contains(service.Created.Single().GetAttributeValue<string>("ap_log"), json);
        }

        [TestMethod]
        public void VerificationFailure_LogsRejectionFailureDetails()
        {
            var service = new SettingsService();
            const string json = "{\"submitterCaseNumber\":\"S-1\",\"encrypted\":true,\"manifest\":\"signed\"}";
            string result = E2eeCaseDecryption.DecryptAndLog(new Services(service), json,
                PayloadType.CollaborationRequest, null, "case-token", (type, payload, reference) =>
                    new DecryptResult
                    {
                        IsVerified = false,
                        Status = DecryptStatus.SignatureInvalid,
                        ErrorDetail = "Failed to send collaboration request rejection: unavailable"
                    });

            Assert.IsNull(result);
            StringAssert.Contains(service.Created.Single().GetAttributeValue<string>("ap_log"),
                "Failed to send collaboration request rejection: unavailable");
        }

        [TestMethod]
        public void VerificationFailure_LogsFieldSetDifference()
        {
            var service = new SettingsService();
            const string json = "{\"submitterCaseNumber\":\"S-1\",\"encrypted\":true,\"manifest\":\"signed\"}";
            const string detail = "Fields missing from response: [problemDescription]; fields not listed in manifest: []; duplicate manifest fields: []";

            string result = E2eeCaseDecryption.DecryptAndLog(new Services(service), json,
                PayloadType.CollaborationRequest, null, "case-token", (type, payload, reference) =>
                    new DecryptResult
                    {
                        IsVerified = false,
                        Status = DecryptStatus.FieldSetMismatch,
                        ErrorDetail = detail
                    });

            Assert.IsNull(result);
            StringAssert.Contains(service.Created.Single().GetAttributeValue<string>("ap_log"), detail);
        }

        [TestMethod]
        public void VerifiedResponse_IsReturnedWithoutLog()
        {
            var service = new SettingsService();
            const string json = "{\"submitterCaseNumber\":\"S-1\",\"encrypted\":true,\"manifest\":\"signed\"}";
            const string plaintext = "{\"submitterCaseNumber\":\"S-1\",\"summary\":\"verified\"}";
            string result = E2eeCaseDecryption.DecryptAndLog(new Services(service), json,
                PayloadType.CollaborationRequest, null, "case-token", (type, payload, reference) =>
                    new DecryptResult { IsVerified = true, PayloadJson = plaintext });

            Assert.AreEqual(plaintext, result);
            Assert.AreEqual(0, service.Created.Count);
        }

        [TestMethod]
        public void VerificationFailure_LogCreationFailureIsNotSuppressed()
        {
            var service = new SettingsService { FailCreate = true };
            const string json = "{\"encrypted\":true,\"manifest\":\"signed\"}";
            Assert.ThrowsException<InvalidOperationException>(() => E2eeCaseDecryption.DecryptAndLog(
                new Services(service), json, PayloadType.Note, "S-1", "case-token", (type, payload, reference) =>
                    new DecryptResult { IsVerified = false, Status = DecryptStatus.SignatureInvalid }));
        }

        private sealed class Services : IServiceProvider, IOrganizationServiceFactory
        {
            private readonly IOrganizationService service;
            private readonly IPluginExecutionContext context;
            public Services(IOrganizationService service, IPluginExecutionContext context = null)
            {
                this.service = service;
                this.context = context;
            }
            public object GetService(Type type)
            {
                if (type == typeof(IOrganizationServiceFactory)) return this;
                if (type == typeof(ITracingService)) return new TraceRecorder();
                if (type == typeof(IPluginExecutionContext)) return context;
                return null;
            }
            public IOrganizationService CreateOrganizationService(Guid? userId) { return service; }
        }

        private sealed class PluginContextProxy : RealProxy
        {
            private readonly ParameterCollection parameters;
            public PluginContextProxy(ParameterCollection parameters) : base(typeof(IPluginExecutionContext))
            {
                this.parameters = parameters;
            }
            public override IMessage Invoke(IMessage message)
            {
                var call = (IMethodCallMessage)message;
                object result;
                if (call.MethodName == "get_InputParameters") result = parameters;
                else if (call.MethodName == "get_UserId") result = Guid.Empty;
                else throw new NotSupportedException(call.MethodName);
                return new ReturnMessage(result, null, 0, call.LogicalCallContext, call);
            }
        }

        private sealed class SettingsService : IOrganizationService
        {
            private readonly List<Entity> settings = new List<Entity>();
            public readonly List<Entity> Created = new List<Entity>();
            public string[] RecipientConditions;
            public int SigningKeyQueries;
            public bool FailCreate;

            public void Add(string name, string value, string uri)
            {
                var setting = new Entity("ap_tsanetsetting");
                setting["ap_name"] = name;
                setting["ap_value"] = value;
                if (uri != null) setting["ap_uri"] = uri;
                settings.Add(setting);
            }

            public EntityCollection RetrieveMultiple(QueryBase queryBase)
            {
                var query = (QueryExpression)queryBase;
                if (query.EntityName == "systemuser")
                    return new EntityCollection(new List<Entity> { new Entity("systemuser", Guid.NewGuid()) });
                var name = query.Criteria.Conditions.Single(c => c.AttributeName == "ap_name").Values[0].ToString();
                var valueCondition = query.Criteria.Conditions.SingleOrDefault(c => c.AttributeName == "ap_value");
                string value = valueCondition == null ? null : valueCondition.Values[0].ToString();
                if (name == "encryptedRecipient") RecipientConditions = new[] { name, value };
                if (name == "signingKeyCounterParty") SigningKeyQueries++;
                return new EntityCollection(settings.Where(s => s.GetAttributeValue<string>("ap_name") == name &&
                    (value == null || s.GetAttributeValue<string>("ap_value") == value)).Take(1).ToList());
            }
            public Guid Create(Entity entity)
            {
                if (FailCreate) throw new InvalidOperationException("Log creation failed");
                Created.Add(entity);
                return Guid.NewGuid();
            }
            public Entity Retrieve(string entityName, Guid id, ColumnSet columnSet) { throw new NotSupportedException(); }
            public void Update(Entity entity) { throw new NotSupportedException(); }
            public void Delete(string entityName, Guid id) { throw new NotSupportedException(); }
            public OrganizationResponse Execute(OrganizationRequest request) { throw new NotSupportedException(); }
            public void Associate(string entityName, Guid entityId, Relationship relationship, EntityReferenceCollection relatedEntities) { throw new NotSupportedException(); }
            public void Disassociate(string entityName, Guid entityId, Relationship relationship, EntityReferenceCollection relatedEntities) { throw new NotSupportedException(); }
        }
    }
}
