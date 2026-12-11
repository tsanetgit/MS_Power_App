using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using TSANETBasePlugins.E2ee;

public class PostCaseNoteOnCreatePlugin : IPlugin
{
    public void Execute(IServiceProvider serviceProvider)
    {
        ITracingService tracingService = (ITracingService)serviceProvider.GetService(typeof(ITracingService));
        IPluginExecutionContext context = (IPluginExecutionContext)serviceProvider.GetService(typeof(IPluginExecutionContext));
        IOrganizationServiceFactory serviceFactory = (IOrganizationServiceFactory)serviceProvider.GetService(typeof(IOrganizationServiceFactory));
        IOrganizationService service = serviceFactory.CreateOrganizationService(context.UserId);

        if (context.InputParameters.Contains("Target") && context.InputParameters["Target"] is Entity)
        {
            Entity entity = (Entity)context.InputParameters["Target"];

            string noteId = entity.Contains("ap_tsanotecode") ? entity["ap_tsanotecode"].ToString() : string.Empty;

            if (!string.IsNullOrEmpty(noteId))
            {
                return;
            }

            // Retrieve case note details from the entity fields
            string summary = entity.Contains("ap_name") ? entity["ap_name"].ToString() : string.Empty;
            string description = entity.Contains("ap_description") ? entity["ap_description"].ToString() : string.Empty;
            string priority = entity.Contains("ap_priority") ? GetPriority(entity.GetAttributeValue<OptionSetValue>("ap_priority").Value) : "LOW";
            OptionSetValue noteType = entity.GetAttributeValue<OptionSetValue>("ap_type");
            string typeCode = noteType != null ? CommonCasePlugin.GetCaseNoteTypeCode(noteType.Value) : null;

            // Retrieve the related tsanetcase record using ap_tsanetcaseid
            if (!entity.Contains("ap_tsanetcaseid"))
            {
                throw new InvalidPluginExecutionException("ap_tsanetcaseid is missing.");
            }

            EntityReference caseReference = (EntityReference)entity["ap_tsanetcaseid"];
            Entity tsaCaseEntity = service.Retrieve(caseReference.LogicalName, caseReference.Id,
                new ColumnSet("ap_name", "ap_tsacasetoken", "ap_submittercasenumber", "ap_direction", "ap_formjson"));

            if (!tsaCaseEntity.Contains("ap_tsacasetoken"))
            {
                throw new InvalidPluginExecutionException("ap_tsacasetoken is missing in the related tsanetcase record.");
            }

            string caseToken = tsaCaseEntity["ap_tsacasetoken"].ToString();

            // Retrieve user details
            Entity user = service.Retrieve("systemuser", context.UserId, new ColumnSet("firstname", "lastname", "address1_telephone1", "internalemailaddress", "address1_city", "domainname"));
            string userFirstName = user.GetAttributeValue<string>("firstname");
            string userLastName = user.GetAttributeValue<string>("lastname");
            string userName = user.GetAttributeValue<string>("domainname");
            string userPhone = user.GetAttributeValue<string>("address1_telephone1");
            string userEmail = user.GetAttributeValue<string>("internalemailaddress");
            string userCity = user.GetAttributeValue<string>("address1_city");

            // Initialize the common integration plugin
            CommonIntegrationPlugin commonIntegration = new CommonIntegrationPlugin(serviceProvider);

            // Login and get access token
            string accessToken = commonIntegration.Login().Result;

            // Create SubmittedBy object
            SubmittedBy submittedBy = new SubmittedBy
            {
                Username = userName,
                FirstName = userFirstName,
                LastName = userLastName,
                Phone = userPhone,
                Email = userEmail,
                City = userCity
            };

            string parentReference = tsaCaseEntity.GetAttributeValue<string>("ap_submittercasenumber");
            string recipientCompanyId = E2eeCaseEncryption.GetNoteRecipientCompanyId(tsaCaseEntity);
            var type = typeCode == null ? null : new { code = typeCode };
            string noteDetails = JsonConvert.SerializeObject(new { summary, description, priority, submittedBy, type });
            noteDetails = E2eeCaseEncryption.PrepareForPost(serviceProvider, PayloadType.Note, noteDetails, parentReference, recipientCompanyId);

            // Send case note details to the API
            ApiResponse response = commonIntegration.PostCaseNote(caseToken, noteDetails, accessToken).Result;
            if (response.IsError)
            {
                tracingService.Trace($"PostCaseNoteOnCreatePlugin: Error response received - {response.Content}");

                CommonCasePlugin commonCasePlugin = new CommonCasePlugin();

                var errorResponse = JsonConvert.DeserializeObject<Dictionary<string, string>>(response.Content);
                string errorMessage = errorResponse != null && errorResponse.ContainsKey("message")
                    ? errorResponse["message"]
                    : "An unknown error occurred when updating the collaboration request.";

                commonCasePlugin.LogError(
                    service,
                    tracingService,
                    "PostCaseNote Error",
                    tsaCaseEntity.Id,
                    $"Case Token: {caseToken}{Environment.NewLine}Error: {errorMessage}{Environment.NewLine}Response: {response.Content}");

                return;
            }
            else
            {
                E2eeVerifiedPayload verified = E2eeCaseDecryption.Decrypt(serviceProvider, response.Content, PayloadType.Note, parentReference, caseToken, recipientCompanyId);
                if (verified == null) return;
                var caseNote = JsonConvert.DeserializeObject<CaseNote>(verified.PayloadJson);

                if (caseNote != null)
                {
                    string connectId = caseNote.Id.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    JtiCheckResult check = JtiGuard.Check(service, "ap_tsanetnote", "ap_tsanotecode", connectId, verified.Case);
                    if (check.Decision == JtiDecision.Reject || (check.Existing != null && check.Existing.Id != entity.Id))
                    {
                        string reason = check.Reason ?? "content changed under same id";
                        new CommonCasePlugin().LogError(service, tracingService, "Verification failed", null,
                            "Case Token: " + caseToken + Environment.NewLine + "Error: " + reason + Environment.NewLine + "jti: " + verified.Case.Jti);
                        return;
                    }
                    Entity noteUpdate = new Entity(entity.LogicalName, entity.Id);
                    JtiGuard.Store(noteUpdate, verified.Case);
                    // Update the ap_tsanotecode field with the caseNoteId
                    noteUpdate["ap_tsanotecode"] = connectId;
                    noteUpdate["ap_creatorname"] = caseNote.CreatorName;
                    noteUpdate["ap_creatoremail"] = caseNote.CreatorEmail;
                    noteUpdate["ap_companyname"] = caseNote.CompanyName;
                    service.Update(noteUpdate);
                }
            }
        }
    }

    private string GetPriority(int priorityValue)
    {
        switch (priorityValue)
        {
            case 1:
                return "HIGH";
            case 2:
                return "MEDIUM";
            case 3:
                return "LOW";
            default:
                return "LOW";
        }
    }
}
