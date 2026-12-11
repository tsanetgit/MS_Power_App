using Microsoft.Xrm.Sdk;
using Newtonsoft.Json.Linq;
using System;
using System.Globalization;

namespace TSANETBasePlugins.E2ee
{
    /// <summary>
    /// Verifies and decrypts incoming case and note payloads, including each caseNotes item.
    /// Plaintext payloads are returned unchanged. The manifest sender must be own 'Iss' or
    /// the case counterpart; signatures use the own signing key or the counterpart's JWKS.
    /// </summary>
    public static class E2eeCaseDecryption
    {
        /// <summary>Verifies a case or standalone note, returning null when verification fails and is logged.</summary>
        public static E2eeVerifiedPayload Decrypt(IServiceProvider serviceProvider, string payloadJson,
            PayloadType type = PayloadType.CollaborationRequest, string expectedRef = null, string caseToken = null,
            string expectedCounterpart = null)
        {
            bool rejectOnVerificationFailure = type == PayloadType.CollaborationRequest;
            if (string.IsNullOrWhiteSpace(caseToken) && rejectOnVerificationFailure)
            {
                caseToken = E2eeUtil.StringOrNull(E2eeUtil.ParseObject(payloadJson, "Response")["token"]);
            }
            return DecryptVerifiedAndLog(serviceProvider, payloadJson, type, expectedRef, caseToken,
                (payloadType, json, reference) => DecryptPayload(
                    serviceProvider, payloadType, json, reference, caseToken, rejectOnVerificationFailure,
                    rejectOnVerificationFailure ? payloadJson : null, expectedCounterpart));
        }

        /// <summary>Processes a response and logs a failed verification without returning unverified data.</summary>
        public static string DecryptAndLog(IServiceProvider serviceProvider, string payloadJson, PayloadType type,
            string expectedRef, string caseToken, Func<PayloadType, string, string, DecryptResult> decryptPayload)
        {
            return DecryptVerifiedAndLog(serviceProvider, payloadJson, type, expectedRef, caseToken, decryptPayload)?.PayloadJson;
        }

        public static E2eeVerifiedPayload DecryptVerifiedAndLog(IServiceProvider serviceProvider, string payloadJson, PayloadType type,
            string expectedRef, string caseToken, Func<PayloadType, string, string, DecryptResult> decryptPayload)
        {
            if (decryptPayload == null) throw new ArgumentNullException(nameof(decryptPayload));
            return DecryptVerified(payloadJson, type, expectedRef, (payloadType, json, reference) =>
            {
                DecryptResult result = decryptPayload(payloadType, json, reference);
                if (result.IsVerified) return result;

                string message = "Encrypted " + payloadType + " response could not be verified/decrypted: " + result.Status;
                if (!string.IsNullOrEmpty(result.ErrorDetail)) message += ". " + result.ErrorDetail;
                var tracing = (ITracingService)serviceProvider.GetService(typeof(ITracingService));
                var factory = (IOrganizationServiceFactory)serviceProvider.GetService(typeof(IOrganizationServiceFactory));
                IOrganizationService service = CommonIntegrationPlugin.CreateSystemContextService(factory);
                new CommonCasePlugin().LogError(service, tracing, "Verification failed", null,
                    "Case Token: " + caseToken + Environment.NewLine + "Error: " + message + Environment.NewLine + "Response: " + payloadJson);
                return null;
            });
        }

        public static E2eeVerifiedPayload DecryptVerified(string payloadJson, PayloadType type, string expectedRef,
            Func<PayloadType, string, string, DecryptResult> decryptPayload)
        {
            if (decryptPayload == null) throw new ArgumentNullException(nameof(decryptPayload));
            JObject payload = E2eeUtil.ParseObject(payloadJson, "Response");
            string reference = type == PayloadType.Note ? expectedRef : E2eeUtil.StringOrNull(payload["submitterCaseNumber"]);
            var verified = new E2eeVerifiedPayload();
            bool changed = false;
            if (RequiresDecryption(payload))
            {
                E2eeUtil.RequireValue(reference, "Parent submitterCaseNumber");
                DecryptResult result = decryptPayload(type, payloadJson, reference);
                if (result == null || !result.IsVerified) return null;
                verified.Case = Verification(result, payload);
                payload = E2eeUtil.ParseObject(result.PayloadJson, "Decrypted response");
                changed = true;
            }
            if (type == PayloadType.CollaborationRequest)
            {
                JToken notesToken = payload["caseNotes"];
                if (notesToken != null && notesToken.Type != JTokenType.Null)
                {
                    var notes = notesToken as JArray;
                    if (notes == null) throw new InvalidPluginExecutionException("caseNotes must be an array.");
                    for (int i = 0; i < notes.Count; i++)
                    {
                        var note = notes[i] as JObject;
                        if (note == null) throw new InvalidPluginExecutionException("caseNotes items must be objects.");
                        if (!RequiresDecryption(note)) continue;
                        E2eeUtil.RequireValue(reference, "Parent submitterCaseNumber");
                        DecryptResult result = decryptPayload(PayloadType.Note, E2eeUtil.Serialize(note), reference);
                        if (result == null || !result.IsVerified) return null;
                        string noteId = NormalizeNoteId(note["id"]);
                        if (noteId == null || verified.Notes.ContainsKey(noteId))
                            throw new InvalidPluginExecutionException("Encrypted case note id is invalid or duplicated.");
                        verified.Notes.Add(noteId, Verification(result, note));
                        notes[i] = E2eeUtil.ParseObject(result.PayloadJson, "Decrypted note");
                        changed = true;
                    }
                    if (verified.Notes.Count > 0)
                    {
                        var seen = new System.Collections.Generic.HashSet<string>();
                        foreach (JObject note in notes)
                        {
                            string noteId = NormalizeNoteId(note["id"]);
                            if (noteId == null) continue;
                            if (!seen.Add(noteId) && verified.Notes.ContainsKey(noteId))
                                throw new InvalidPluginExecutionException("Encrypted case note id is duplicated.");
                        }
                    }
                }
            }
            verified.PayloadJson = changed ? E2eeUtil.Serialize(payload) : payloadJson;
            return verified;
        }

        private static VerificationInfo Verification(DecryptResult result, JObject encrypted)
        {
            return new VerificationInfo { Jti = result.Jti, Manifest = E2eeUtil.StringOrNull(encrypted["manifest"]), ManifestDigest = result.ManifestDigest };
        }

        private static string NormalizeNoteId(JToken token)
        {
            if (token == null || (token.Type != JTokenType.Integer && token.Type != JTokenType.String)) return null;
            string value = Convert.ToString(((JValue)token).Value, CultureInfo.InvariantCulture);
            int id;
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out id)
                ? id.ToString(CultureInfo.InvariantCulture) : null;
        }

        /// <summary>Processes the response shape with a verifier that returns plaintext, null on failure, or throws.</summary>
        public static string Decrypt(string payloadJson, PayloadType type, string expectedRef,
            Func<PayloadType, string, string, string> decryptPayload)
        {
            if (decryptPayload == null) throw new ArgumentNullException(nameof(decryptPayload));
            JObject payload = E2eeUtil.ParseObject(payloadJson, "Response");
            string reference = type == PayloadType.Note
                ? expectedRef
                : E2eeUtil.StringOrNull(payload["submitterCaseNumber"]);
            bool changed = false;
            if (RequiresDecryption(payload))
            {
                E2eeUtil.RequireValue(reference, "Parent submitterCaseNumber");
                string decrypted = decryptPayload(type, payloadJson, reference);
                if (decrypted == null) return null;
                payload = E2eeUtil.ParseObject(decrypted, "Decrypted response");
                changed = true;
            }

            if (type == PayloadType.CollaborationRequest)
            {
                JToken notesToken = payload["caseNotes"];
                if (notesToken != null && notesToken.Type != JTokenType.Null)
                {
                    var notes = notesToken as JArray;
                    if (notes == null) throw new InvalidPluginExecutionException("caseNotes must be an array.");
                    for (int i = 0; i < notes.Count; i++)
                    {
                        var note = notes[i] as JObject;
                        if (note == null) throw new InvalidPluginExecutionException("caseNotes items must be objects.");
                        if (!RequiresDecryption(note)) continue;
                        E2eeUtil.RequireValue(reference, "Parent submitterCaseNumber");
                        string decrypted = decryptPayload(PayloadType.Note, E2eeUtil.Serialize(note), reference);
                        if (decrypted == null) return null;
                        notes[i] = E2eeUtil.ParseObject(decrypted, "Decrypted note");
                        changed = true;
                    }
                }
            }
            return changed ? E2eeUtil.Serialize(payload) : payloadJson;
        }

        private static bool RequiresDecryption(JObject payload)
        {
            JToken encrypted = payload["encrypted"];
            if (encrypted != null && encrypted.Type != JTokenType.Null && encrypted.Type != JTokenType.Boolean)
            {
                throw new InvalidPluginExecutionException("encrypted must be a boolean.");
            }
            JToken manifest = payload["manifest"];
            bool hasManifest = manifest != null && manifest.Type != JTokenType.Null
                && (manifest.Type != JTokenType.String || !string.IsNullOrEmpty((string)manifest));
            bool isEncrypted = encrypted != null && encrypted.Type == JTokenType.Boolean && (bool)encrypted;
            if (isEncrypted || hasManifest)
            {
                if (manifest == null || manifest.Type != JTokenType.String || string.IsNullOrWhiteSpace((string)manifest))
                {
                    throw new InvalidPluginExecutionException("Encrypted response has no valid manifest.");
                }
                return true;
            }
            return false;
        }

        private static DecryptResult DecryptPayload(IServiceProvider serviceProvider, PayloadType type, string payloadJson,
            string reference, string caseToken, bool rejectOnVerificationFailure, string parentCaseJson, string expectedCounterpart)
        {
            var tracing = (ITracingService)serviceProvider.GetService(typeof(ITracingService));
            if (parentCaseJson == null)
            {
                E2eeUtil.RequireValue(expectedCounterpart, "Expected counterpart company ID");
            }
            var serviceFactory = (IOrganizationServiceFactory)serviceProvider.GetService(typeof(IOrganizationServiceFactory));
            IOrganizationService systemService = CommonIntegrationPlugin.CreateSystemContextService(serviceFactory);

            Entity issSetting = E2eeUtil.GetSetting(systemService, "Iss");
            if (issSetting == null)
            {
                throw new InvalidPluginExecutionException("Response is encrypted but the 'Iss' setting is missing.");
            }

            string own = E2eeUtil.RequireValue(issSetting.GetAttributeValue<string>("ap_value"), "Iss setting (ap_value)");
            string sender;
            string jti;
            DecryptResult result = DecryptWithCounterpart(type, payloadJson, reference, own, parentCaseJson, expectedCounterpart,
                () => E2eeHelperFactory.CreateDecryptor(serviceProvider),
                (counterpart, kid, isOwn) =>
                {
                    if (isOwn)
                    {
                        E2eeConfig config = E2eeHelperFactory.ReadConfig(serviceProvider);
                        config.ValidateForDecrypt();
                        return new KeyVaultKeyClient(serviceProvider).GetEcPublicKeyJwk(config.SigningKeyId);
                    }
                    Entity signingSetting = E2eeUtil.GetSetting(systemService, "signingKeyCounterParty", counterpart);
                    if (signingSetting == null)
                    {
                        throw new InvalidPluginExecutionException("No 'signingKeyCounterParty' setting for sender '" + counterpart + "'.");
                    }
                    string jwksUrl = E2eeUtil.RequireValue(signingSetting.GetAttributeValue<string>("ap_uri"), "signingKeyCounterParty (ap_uri)");
                    return FindSigningKey(E2eeCaseEncryption.FetchJwks(jwksUrl), kid);
                }, out sender, out jti);

            if (!result.IsVerified)
            {
                if (rejectOnVerificationFailure && sender == null)
                {
                    try
                    {
                        string manifest = E2eeUtil.StringOrNull(E2eeUtil.ParseObject(payloadJson, "Response")["manifest"]);
                        ManifestClaims claims = new ManifestService(null, tracing).ParseUnverified(manifest);
                        sender = claims.Iss;
                        jti = claims.Jti;
                    }
                    catch (InvalidPluginExecutionException ex)
                    {
                        result.ErrorDetail += ". Unable to determine manifest sender for rejection: " + ex.Message;
                    }
                }
                E2eeUtil.Trace(tracing, "Decryption failed: " + result.Status + " (jti " + jti + ")");
                if (rejectOnVerificationFailure && !string.IsNullOrWhiteSpace(sender) && sender != own)
                {
                    try
                    {
                        RejectUnverifiedCollaborationRequest(serviceProvider, caseToken);
                    }
                    catch (Exception ex)
                    {
                        string detail = "Failed to send collaboration request rejection: " + ex.Message;
                        result.ErrorDetail = string.IsNullOrEmpty(result.ErrorDetail) ? detail : result.ErrorDetail + ". " + detail;
                        E2eeUtil.Trace(tracing, detail);
                    }
                }
            }
            return result;
        }

        private static DecryptResult DecryptWithCounterpart(PayloadType type, string payloadJson, string reference,
            string own, string parentCaseJson, string expectedCounterpart, Func<E2eePayloadDecryptor> createDecryptor,
            Func<string, string, bool, string> resolveSigningKey, out string sender, out string jti)
        {
            if (parentCaseJson != null)
            {
                JObject parent = E2eeUtil.ParseObject(parentCaseJson, "Response");
                string submit = CompanyId(parent["submitCompanyId"]);
                string receive = CompanyId(parent["receiveCompanyId"]);
                expectedCounterpart = own == submit ? receive : own == receive ? submit : null;
            }
            else
            {
                E2eeUtil.RequireValue(expectedCounterpart, "Expected counterpart company ID");
            }

            sender = null;
            jti = null;
            if (string.IsNullOrWhiteSpace(expectedCounterpart))
            {
                return new DecryptResult { Status = DecryptStatus.BindingMismatch,
                    ErrorDetail = "Own company ID is not associated with a valid case counterpart" };
            }

            JObject payload = E2eeUtil.ParseObject(payloadJson, "Response");
            string manifest = E2eeUtil.StringOrNull(payload["manifest"]);
            ManifestClaims claims = new ManifestService(null, null).ParseUnverified(manifest);
            sender = E2eeUtil.RequireValue(claims.Iss, "manifest iss");
            jti = claims.Jti;
            if (sender != own && sender != expectedCounterpart)
            {
                return new DecryptResult { Status = DecryptStatus.BindingMismatch,
                    ErrorDetail = "Manifest iss '" + sender + "' is not the case counterpart '" + expectedCounterpart + "'" };
            }

            string senderJwk = resolveSigningKey(expectedCounterpart, ReadManifestKid(manifest), sender == own);
            return createDecryptor().Decrypt(type, payloadJson, new DecryptionContext
            {
                SenderSigningKeyJwk = senderJwk,
                OwnCompanyId = own,
                CounterpartCompanyId = expectedCounterpart,
                ExpectedRef = reference,
                E2eeRequired = true
            });
        }

        private static string CompanyId(JToken token)
        {
            if (token == null) return null;
            if (token.Type == JTokenType.String) return (string)token;
            return token.Type == JTokenType.Integer
                ? Convert.ToString(((JValue)token).Value, CultureInfo.InvariantCulture)
                : null;
        }

        private static void RejectUnverifiedCollaborationRequest(IServiceProvider serviceProvider, string caseToken)
        {
            E2eeUtil.RequireValue(caseToken, "Case token for collaboration request rejection");
            var integration = new CommonIntegrationPlugin(serviceProvider);
            string accessToken = E2eeUtil.RequireValue(
                integration.Login().GetAwaiter().GetResult(), "Access token for collaboration request rejection");
            ApiResponse response = integration.PostCaseReject(
                caseToken,
                "SYSTEM",
                "",
                "no-reply@tsa",
                "The message signature wasn't verified",
                accessToken).GetAwaiter().GetResult();
            if (response.IsError)
            {
                throw new InvalidPluginExecutionException(
                    "PostCaseReject failed: " + response.Content);
            }
        }

        private static string ReadManifestKid(string compactJws)
        {
            string[] parts = compactJws.Split('.');
            if (parts.Length != 3)
            {
                throw new InvalidPluginExecutionException("Manifest is not a compact JWS.");
            }
            JObject header = JObject.Parse(System.Text.Encoding.UTF8.GetString(Base64UrlEncoding.Decode(parts[0])));
            return E2eeUtil.RequireValue(E2eeUtil.StringOrNull(header["kid"]), "manifest kid");
        }

        private static string FindSigningKey(JObject jwks, string kid)
        {
            var keys = jwks["keys"] as JArray;
            if (keys != null)
            {
                foreach (JToken key in keys)
                {
                    if (E2eeUtil.StringOrNull(key["kid"]) == kid && E2eeUtil.StringOrNull(key["kty"]) == "EC")
                    {
                        return key.ToString();
                    }
                }
            }
            throw new InvalidPluginExecutionException("Sender signing key '" + kid + "' not found in the counterpart JWKS.");
        }
    }
}
