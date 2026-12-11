using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using Newtonsoft.Json;
using System;
using TSANETBasePlugins.E2ee;

public class PostCaseNotePlugin : IPlugin
{
    public void Execute(IServiceProvider serviceProvider)
    {
        ITracingService tracingService = (ITracingService)serviceProvider.GetService(typeof(ITracingService));
        IPluginExecutionContext context = (IPluginExecutionContext)serviceProvider.GetService(typeof(IPluginExecutionContext));
        IOrganizationServiceFactory serviceFactory = (IOrganizationServiceFactory)serviceProvider.GetService(typeof(IOrganizationServiceFactory));
        IOrganizationService service = serviceFactory.CreateOrganizationService(context.UserId);

        try
        {
            // Retrieve case note details from input parameters
            string summary = (string)context.InputParameters["Summary"];
            string description = (string)context.InputParameters["Description"];
            string priority = (string)context.InputParameters["Priority"];
            int caseId = (int)context.InputParameters["CaseID"];
            string caseToken = (string)context.InputParameters["CaseToken"];
            int? caseType = context.InputParameters.Contains("Type") && context.InputParameters["Type"] is int typeValue
                ? typeValue
                : (int?)null;

            string typeCode = caseType.HasValue ? CommonCasePlugin.GetCaseNoteTypeCode(caseType.Value) : null;

            // Create SubmittedBy object
            SubmittedBy submittedBy = new SubmittedBy
            {
            };

            var parentQuery = new QueryExpression("ap_tsanetcase")
            {
                ColumnSet = new ColumnSet("ap_submittercasenumber", "ap_direction", "ap_formjson"),
                TopCount = 2
            };
            parentQuery.Criteria.AddCondition("ap_tsacasetoken", ConditionOperator.Equal, caseToken);
            EntityCollection parents = service.RetrieveMultiple(parentQuery);
            if (parents.Entities.Count != 1)
            {
                throw new InvalidPluginExecutionException("The note must resolve to exactly one parent collaboration request.");
            }
            string parentReference = parents.Entities[0].GetAttributeValue<string>("ap_submittercasenumber");
            string recipientCompanyId = E2eeCaseEncryption.GetNoteRecipientCompanyId(parents.Entities[0]);
            var type = typeCode == null ? null : new { code = typeCode };
            string noteDetails = JsonConvert.SerializeObject(new { summary, description, priority, submittedBy, type });
            noteDetails = E2eeCaseEncryption.PrepareForPost(serviceProvider, PayloadType.Note, noteDetails, parentReference, recipientCompanyId);

            // Initialize the common integration plugin
            CommonIntegrationPlugin commonIntegration = new CommonIntegrationPlugin(serviceProvider);

            // Login and get access token
            string accessToken = commonIntegration.Login().Result;

            // Send case note details to the API
            ApiResponse response = commonIntegration.PostCaseNote(caseToken, noteDetails, accessToken).Result;
            if (!response.IsError)
            {
                E2eeVerifiedPayload verified = E2eeCaseDecryption.Decrypt(serviceProvider, response.Content, PayloadType.Note, parentReference, caseToken, recipientCompanyId);
                response.Content = verified?.PayloadJson;
                if (response.Content == null)
                {
                    response.IsError = true;
                    response.Content = CommonCasePlugin.VerificationFailureResponse;
                }
            }
            context.OutputParameters["IsError"] = response.IsError;
            context.OutputParameters["Response"] = response.Content;
        }
        catch (Exception ex)
        {
            tracingService.Trace($"Exception: {ex.Message}");
            throw;
        }
    }
}
