using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using System;
using System.Collections.Generic;

namespace TSANETBasePlugins.E2ee
{
    public class DecryptionContext
    {
        /// <summary>EC P-256 public JWK of the expected sender (must contain "kid").</summary>
        public string SenderSigningKeyJwk { get; set; }
        public string OwnCompanyId { get; set; }
        public string CounterpartCompanyId { get; set; }
        public string ExpectedRef { get; set; }
        public string ExpectedCid { get; set; }
        public bool E2eeRequired { get; set; }
    }

    public class DecryptResult
    {
        public bool IsVerified { get; set; }
        public DecryptStatus Status { get; set; }
        public string ErrorDetail { get; set; }

        /// <summary>Plaintext payload; null unless verified.</summary>
        public string PayloadJson { get; set; }
        public string Jti { get; set; }
        public long? Iat { get; set; }
        public string ManifestDigest { get; set; }
    }

    public class VerificationInfo
    {
        public string Jti { get; set; }
        public string Manifest { get; set; }
        public string ManifestDigest { get; set; }
    }

    public class E2eeVerifiedPayload
    {
        public string PayloadJson { get; set; }
        public VerificationInfo Case { get; set; }
        public Dictionary<string, VerificationInfo> Notes { get; set; } = new Dictionary<string, VerificationInfo>();
    }

    public enum JtiDecision { Legacy, Create, UpdateNonProtected, Reject }

    public sealed class JtiCheckResult
    {
        public JtiDecision Decision { get; set; }
        public Entity Existing { get; set; }
        public string Reason { get; set; }
    }

    public static class JtiGuard
    {
        public static JtiCheckResult Check(IOrganizationService service, string entityName, string connectIdAttribute,
            string connectId, VerificationInfo info)
        {
            if (info == null) return new JtiCheckResult { Decision = JtiDecision.Legacy };
            E2eeUtil.RequireValue(connectId, "Connect id");
            E2eeUtil.RequireValue(info.Jti, "Verified jti");
            E2eeUtil.RequireValue(info.Manifest, "Verified manifest");
            E2eeUtil.RequireValue(info.ManifestDigest, "Verified manifest digest");

            EntityCollection byJti = Find(service, entityName, connectIdAttribute, "ap_jti", info.Jti);
            if (byJti.Entities.Count > 1) return Reject("jti replayed under another id");
            if (byJti.Entities.Count == 1)
            {
                Entity found = byJti.Entities[0];
                if (!string.Equals(found.GetAttributeValue<string>(connectIdAttribute), connectId, StringComparison.Ordinal))
                    return Reject("jti replayed under another id");
                if (!E2eeUtil.FixedTimeEquals(found.GetAttributeValue<string>("ap_manifestdigest"), info.ManifestDigest))
                    return Reject("content mutation");
                return new JtiCheckResult { Decision = JtiDecision.UpdateNonProtected, Existing = found };
            }

            EntityCollection byId = Find(service, entityName, connectIdAttribute, connectIdAttribute, connectId);
            if (byId.Entities.Count > 1) return Reject("content changed under same id");
            if (byId.Entities.Count == 0) return new JtiCheckResult { Decision = JtiDecision.Create };
            Entity existing = byId.Entities[0];
            if (!string.IsNullOrWhiteSpace(existing.GetAttributeValue<string>("ap_jti")))
                return Reject("content changed under same id");
            return new JtiCheckResult { Decision = JtiDecision.UpdateNonProtected, Existing = existing };
        }

        public static void Store(Entity entity, VerificationInfo info)
        {
            if (info == null) return;
            entity["ap_jti"] = info.Jti;
            entity["ap_manifest"] = info.Manifest;
            entity["ap_manifestdigest"] = info.ManifestDigest;
        }

        private static EntityCollection Find(IOrganizationService service, string entityName, string connectIdAttribute,
            string attribute, string value)
        {
            var query = new QueryExpression(entityName)
            {
                ColumnSet = new ColumnSet(connectIdAttribute, "ap_jti", "ap_manifestdigest"),
                TopCount = 2
            };
            query.Criteria.AddCondition(attribute, ConditionOperator.Equal, value);
            return service.RetrieveMultiple(query);
        }

        private static JtiCheckResult Reject(string reason)
        {
            return new JtiCheckResult { Decision = JtiDecision.Reject, Reason = reason };
        }
    }

    public class ManifestFieldClaim
    {
        public string Name { get; set; }
        public string Alg { get; set; }
        public string Dig { get; set; }
    }

    /// <summary>Claims of a manifest. Unless the manifest signature was verified, never trust these.</summary>
    public class ManifestClaims
    {
        public string Ver { get; set; }
        public string Iss { get; set; }
        public string Aud { get; set; }
        public string Jti { get; set; }
        public long Iat { get; set; }
        public string Ref { get; set; }
        public string Cid { get; set; }
        public List<ManifestFieldClaim> Fields { get; set; } = new List<ManifestFieldClaim>();
    }
}
