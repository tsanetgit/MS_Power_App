using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.Linq;
using TSANETBasePlugins.E2ee;

public class CommonCasePlugin
{
    public const string VerificationFailureResponse = "{\"message\":\"The response could not be verified or decrypted. See the TSANET log for details.\"}";

    public string ProcessCaseResponse(IOrganizationService service, ITracingService tracingService, string caseResponseJson, Guid? tsanetcaseId, CommonIntegrationPlugin integrationPlugin, string accessToken, IServiceProvider serviceProvider = null, string caseToken = null, E2eeVerifiedPayload verified = null)
    {
        try
        {

            tracingService.Trace("Starting to process case response JSON");

            if (serviceProvider != null && verified == null)
            {
                verified = E2eeCaseDecryption.Decrypt(serviceProvider, caseResponseJson, caseToken: caseToken);
                if (verified == null) return null;
            }
            if (verified != null) caseResponseJson = verified.PayloadJson;

            // Deserialize the case response JSON
            var caseResponse = JsonConvert.DeserializeObject<Case>(caseResponseJson);

            if (caseResponse == null)
            {
                throw new InvalidPluginExecutionException("Failed to deserialize case response JSON.");
            }

            VerificationInfo caseInfo = verified?.Case;
            JtiCheckResult caseCheck = JtiGuard.Check(service, "ap_tsanetcase", "ap_tsacasetoken", caseResponse.Token, caseInfo);
            if (caseCheck.Decision == JtiDecision.Reject)
            {
                LogVerificationFailure(service, tracingService, caseResponse.Token, caseInfo, caseCheck.Reason);
                return null;
            }
            if (caseInfo != null && tsanetcaseId.HasValue)
            {
                if (caseCheck.Existing != null && caseCheck.Existing.Id != tsanetcaseId.Value)
                {
                    LogVerificationFailure(service, tracingService, caseResponse.Token, caseInfo, "content changed under same id");
                    return null;
                }
                if (caseCheck.Decision == JtiDecision.Create)
                {
                    Entity target = service.Retrieve("ap_tsanetcase", tsanetcaseId.Value, new ColumnSet("ap_tsacasetoken", "ap_jti"));
                    string targetToken = target.GetAttributeValue<string>("ap_tsacasetoken");
                    if (!string.IsNullOrWhiteSpace(target.GetAttributeValue<string>("ap_jti")) ||
                        (!string.IsNullOrWhiteSpace(targetToken) && targetToken != caseResponse.Token))
                    {
                        LogVerificationFailure(service, tracingService, caseResponse.Token, caseInfo, "content changed under same id");
                        return null;
                    }
                    caseCheck.Decision = JtiDecision.UpdateNonProtected;
                    caseCheck.Existing = target;
                }
            }

            if (integrationPlugin == null || string.IsNullOrWhiteSpace(accessToken))
            {
                throw new InvalidPluginExecutionException("An authenticated integration is required to determine the case direction.");
            }

            ApiResponse meApiResponse = integrationPlugin.GetMe(accessToken).Result;
            if (meApiResponse.IsError)
            {
                throw new InvalidPluginExecutionException($"Unable to determine case direction because GET /v1/me failed: {meApiResponse.Content}");
            }

            var meResponse = JsonConvert.DeserializeObject<MeResponse>(meApiResponse.Content);
            if (meResponse?.Company?.Id == null)
            {
                throw new InvalidPluginExecutionException("GET /v1/me returned no company id; unable to determine the case direction.");
            }

            int direction = meResponse.Company.Id.Value == caseResponse.ReceiveCompanyId ? 0 : 1;
            tracingService.Trace($"Determined case direction: {direction}");

            // Update the tsanetcase record with the JSON content
            Entity tsanetcase = new Entity("ap_tsanetcase");
            tsanetcase["ap_formjson"] = caseCheck.Decision == JtiDecision.UpdateNonProtected
                ? PreserveCaseFields(service, caseCheck.Existing.Id, caseResponseJson) : caseResponseJson;
            JtiGuard.Store(tsanetcase, caseInfo);
            tsanetcase["ap_companyname"] = caseResponse.SubmitCompanyName;
            tsanetcase["ap_companycode"] = caseResponse.SubmitCompanyId;
            tsanetcase["ap_name"] = caseResponse.Id.ToString();
            tsanetcase["ap_tsacasetoken"] = caseResponse.Token;
            tsanetcase["ap_submittercasenumber"] = caseResponse.SubmitterCaseNumber;
            tsanetcase["ap_documentcode"] = caseResponse.ContactDocumentId;
            tsanetcase["ap_documentname"] = caseResponse.ContactDocumentName;
            tsanetcase["ap_direction"] = new OptionSetValue(direction);

            // Find existing case by token
            Guid? existingId = caseCheck.Existing?.Id ?? tsanetcaseId;
            if (caseCheck.Decision == JtiDecision.Legacy && !existingId.HasValue && !string.IsNullOrEmpty(caseResponse.Token))
            {
                var tokenQuery = new QueryExpression("ap_tsanetcase");
                tokenQuery.ColumnSet = new ColumnSet("ap_tsanetcaseid");
                tokenQuery.Criteria.AddCondition("ap_tsacasetoken", ConditionOperator.Equal, caseResponse.Token);
                tokenQuery.TopCount = 1;
                var found = service.RetrieveMultiple(tokenQuery);
                if (found.Entities.Count > 0)
                {
                    existingId = found.Entities[0].Id;
                }
            }

            if (existingId.HasValue)
            {
                tsanetcase.Id = existingId.Value;
                tsanetcaseId = existingId.Value;
                service.Update(tsanetcase);
            }
            else
            {
                tracingService.Trace("Case not found by token; creating new case");
                tsanetcaseId = service.Create(tsanetcase);
            }
            tracingService.Trace("Case response verified and saved");

            // Status is set as a separate step because an inactive record can't be created
            UpdateCaseStatus(service, tracingService, tsanetcaseId.Value, caseResponse.Status);

            // Process case notes
            ProcessCaseNotes(service, tracingService, caseResponse.CaseNotes, tsanetcaseId.Value, caseResponse.Token, verified?.Notes);
            tracingService.Trace("Processed case notes");

            // Process case responses
            ProcessCaseResponses(service, tracingService, caseResponse.CaseResponses, tsanetcaseId.Value, caseResponse);
            tracingService.Trace("Processed case responses");

            return caseResponseJson;

        }
        catch (Exception ex)
        {
            tracingService.Trace($"Exception: {ex.Message}");
            throw new InvalidPluginExecutionException($"An error occurred in the UpdateCasePlugin: {ex.Message}", ex);
        }
    }

    private void UpdateCaseStatus(IOrganizationService service, ITracingService tracingService, Guid tsanetcaseId, string status)
    {
        if (string.IsNullOrWhiteSpace(status))
        {
            tracingService.Trace("No status in case response; skipping status update");
            return;
        }

        int state;
        int statusCode;
        switch (status.Trim().ToLowerInvariant())
        {
            case "rejected":
                state = 1; statusCode = 120950002;
                break;
            case "closed":
                state = 1; statusCode = 2;
                break;
            case "information":
                state = 0; statusCode = 120950001;
                break;
            case "accepted":
                state = 0; statusCode = 120950003;
                break;
            default:
                state = 0; statusCode = 1;
                break;
        }

        Entity current = service.Retrieve("ap_tsanetcase", tsanetcaseId, new ColumnSet("statecode", "statuscode"));
        if (current.GetAttributeValue<OptionSetValue>("statecode")?.Value == state &&
            current.GetAttributeValue<OptionSetValue>("statuscode")?.Value == statusCode)
        {
            tracingService.Trace("Case status already up to date");
            return;
        }

        service.Execute(new SetStateRequest
        {
            EntityMoniker = new EntityReference("ap_tsanetcase", tsanetcaseId),
            State = new OptionSetValue(state),
            Status = new OptionSetValue(statusCode)
        });
        tracingService.Trace($"Case status set to '{status}'");
    }

    public void ProcessCaseNotes(IOrganizationService service, ITracingService tracingService, List<CaseNote> caseNotes, Guid tsanetcaseId, string caseToken, Dictionary<string, VerificationInfo> verifiedNotes)
    {
        if (caseNotes == null || caseNotes.Count == 0)
        {
            tracingService.Trace("No case notes to process");
            return;
        }

        foreach (var note in caseNotes)
        {
            tracingService.Trace($"Processing case note: {note.Id}");
            
            string noteId = note.Id.ToString(System.Globalization.CultureInfo.InvariantCulture);
            VerificationInfo info = null;
            verifiedNotes?.TryGetValue(noteId, out info);
            JtiCheckResult check = JtiGuard.Check(service, "ap_tsanetnote", "ap_tsanotecode", noteId, info);
            if (check.Decision == JtiDecision.Reject)
            {
                LogVerificationFailure(service, tracingService, caseToken, info, check.Reason);
                continue;
            }
            Entity existing = check.Existing;
            if (check.Decision == JtiDecision.Legacy)
            {
                var query = new QueryExpression("ap_tsanetnote");
                query.ColumnSet = new ColumnSet("ap_tsanetnoteid");
                query.Criteria.AddCondition("ap_tsanotecode", ConditionOperator.Equal, noteId);
                var existingNotes = service.RetrieveMultiple(query);
                if (existingNotes.Entities.Count > 0) existing = existingNotes.Entities[0];
            }

            Entity noteEntity;
            bool isNew = existing == null;
            OptionSetValue noteType = GetCaseNoteTypeValue(note.Type?.Code);

            if (isNew)
            {
                noteEntity = new Entity("ap_tsanetnote");
                tracingService.Trace($"Creating new note with ID: {note.Id}");

                // Set note properties
                noteEntity["ap_name"] = note.Summary;
                noteEntity["ap_priority"] = GetPriorityValue(note.Priority);
                noteEntity["ap_description"] = note.Description;
                noteEntity["ap_companyname"] = note.CompanyName;
                noteEntity["ap_creatoremail"] = note.CreatorEmail;
                noteEntity["ap_creatorname"] = note.CreatorName;
                noteEntity["ap_type"] = noteType;
                noteEntity["ap_source"] = new OptionSetValue(120950001); // External source
                noteEntity["ap_tsanotecode"] = noteId;
                JtiGuard.Store(noteEntity, info);

                if (note.CreatedAt != DateTime.MinValue)
                {
                    noteEntity["overriddencreatedon"] = note.CreatedAt;
                }

                // Link to parent record
                noteEntity["ap_tsanetcaseid"] = new EntityReference("ap_tsanetcase", tsanetcaseId);
                service.Create(noteEntity);
            }
            else
            {
                noteEntity = new Entity("ap_tsanetnote", existing.Id);
                if (check.Decision == JtiDecision.Legacy)
                {
                    noteEntity["ap_name"] = note.Summary;
                    noteEntity["ap_description"] = note.Description;
                }
                JtiGuard.Store(noteEntity, info);
                noteEntity["ap_priority"] = GetPriorityValue(note.Priority);
                noteEntity["ap_companyname"] = note.CompanyName;
                noteEntity["ap_creatoremail"] = note.CreatorEmail;
                noteEntity["ap_creatorname"] = note.CreatorName;
                noteEntity["ap_type"] = noteType;
                service.Update(noteEntity); 

                tracingService.Trace($"Existing note with ID: {note.Id}");
            }
        }
    }

    private void LogVerificationFailure(IOrganizationService service, ITracingService tracing, string caseToken, VerificationInfo info, string reason)
    {
        LogError(service, tracing, "Verification failed", null,
            "Case Token: " + caseToken + Environment.NewLine + "Error: " + reason + Environment.NewLine + "jti: " + info.Jti);
    }

    private static string PreserveCaseFields(IOrganizationService service, Guid id, string incomingJson)
    {
        Entity existing = service.Retrieve("ap_tsanetcase", id, new ColumnSet("ap_formjson"));
        string existingJson = existing.GetAttributeValue<string>("ap_formjson");
        if (string.IsNullOrWhiteSpace(existingJson)) return incomingJson;
        JObject previous = JObject.Parse(existingJson);
        JObject incoming = JObject.Parse(incomingJson);
        PayloadFieldMap.PreserveCaseFields(previous, incoming);
        return incoming.ToString(Formatting.None);
    }

    private void ProcessCaseResponses(IOrganizationService service, ITracingService tracingService, List<CaseResponse> caseResponses, Guid tsanetcaseId, Case caseData)
    {
        if (caseResponses == null || caseResponses.Count == 0)
        {
            tracingService.Trace("No case responses to process");
            return;
        }
        
        // Get the ap_direction value from the parent tsanetcase
        Entity tsanetcase = service.Retrieve("ap_tsanetcase", tsanetcaseId, new ColumnSet("ap_direction"));
        int? direction = tsanetcase.Contains("ap_direction") && tsanetcase["ap_direction"] is OptionSetValue directionValue ? 
            directionValue.Value : (int?)null;
        
        foreach (var response in caseResponses)
        {
            tracingService.Trace($"Processing case response: {response.Id}");
            
            // Check if the response exists
            var query = new QueryExpression("ap_tsanetresponse");
            query.ColumnSet = new ColumnSet("ap_tsanetresponseid");
            query.Criteria.AddCondition("ap_tsaresponsecode", ConditionOperator.Equal, response.Id.ToString());
            
            var existingResponses = service.RetrieveMultiple(query);
            bool isExisting = existingResponses.Entities.Count > 0;
            
            // For existing records:
            // Only patch if ap_direction is 1 (outbound) and type is approval
            if (isExisting)
            {
                if (direction == 1 && response.Type.ToLower() == "approval")
                {
                    tracingService.Trace($"Updating existing response with ID: {response.Id}");
                    
                    Entity responseEntity = existingResponses.Entities[0];
                    
                    // Update fields
                    responseEntity["ap_type"] = GetResponseTypeValue(response.Type);
                    responseEntity["ap_tsaresponsecode"] = response.Id.ToString();
                    responseEntity["ap_engineername"] = response.EngineerName;
                    responseEntity["ap_engineerphone"] = response.EngineerPhone;
                    responseEntity["ap_engineeremail"] = response.EngineerEmail;
                    responseEntity["ap_internalcasenumber"] = response.CaseNumber;
                    responseEntity["ap_description"] = response.NextSteps;
                    
                    if (response.CreatedAt != DateTime.MinValue)
                    {
                        responseEntity["overriddencreatedon"] = response.CreatedAt;
                    }
                    
                    responseEntity["ap_source"] = new OptionSetValue(120950001); // External source
                    
                    service.Update(responseEntity);
                }
                else
                {
                    tracingService.Trace($"Skipping update for response: {response.Id} - not an outbound approval");
                }
            }
            // For new records: always create
            else
            {
                tracingService.Trace($"Creating new response with ID: {response.Id}");
                
                Entity responseEntity = new Entity("ap_tsanetresponse");
                
                // Set response properties
                responseEntity["ap_type"] = GetResponseTypeValue(response.Type);
                responseEntity["ap_tsaresponsecode"] = response.Id.ToString();
                responseEntity["ap_engineername"] = response.EngineerName;
                responseEntity["ap_engineerphone"] = response.EngineerPhone;
                responseEntity["ap_engineeremail"] = response.EngineerEmail;
                responseEntity["ap_internalcasenumber"] = response.CaseNumber;
                responseEntity["ap_description"] = response.NextSteps;
                
                if (response.CreatedAt != DateTime.MinValue)
                {
                    responseEntity["overriddencreatedon"] = response.CreatedAt;
                }
                
                responseEntity["ap_source"] = new OptionSetValue(120950001); // External source
                responseEntity["ap_tsanetcaseid"] = new EntityReference("ap_tsanetcase", tsanetcaseId);
                
                service.Create(responseEntity);
            }
        }
    }

    private OptionSetValue GetPriorityValue(string priority)
    {
        if (string.IsNullOrEmpty(priority)) return new OptionSetValue(3); // Default to LOW
        
        switch (priority.ToUpper())
        {
            case "HIGH":
                return new OptionSetValue(1);
            case "MEDIUM":
                return new OptionSetValue(2);
            case "LOW":
            default:
                return new OptionSetValue(3);
        }
    }

    private OptionSetValue GetCaseNoteTypeValue(string type)
    {
        if (string.IsNullOrWhiteSpace(type))
        {
            return null;
        }

        switch (type.ToLowerInvariant())
        {
            case "partner":
                return new OptionSetValue(0);
            case "public":
                return new OptionSetValue(1);
            case "escalation":
                return new OptionSetValue(2);
            case "status":
                return new OptionSetValue(3);
            default:
                return null; // Return null if type is not recognized
        }
    }

    public static string GetCaseNoteTypeCode(int typeValue)
    {
        switch (typeValue)
        {
            case 0:
                return "partner";
            case 1:
                return "public";
            case 2:
                return "escalation";
            case 3:
                return "status";
            default:
                throw new InvalidPluginExecutionException($"Unsupported case note type option value: {typeValue}.");
        }
    }

    private OptionSetValue GetResponseTypeValue(string type)
    {
        if (string.IsNullOrEmpty(type)) return new OptionSetValue(1); // Default to APPROVAL

        switch (type.ToUpper())
        {
            case "REJECTION":
                return new OptionSetValue(0);
            case "APPROVAL":
                return new OptionSetValue(1);
            case "INFORMATION_REQUEST":
                return new OptionSetValue(2);
            case "INFORMATION_RESPONSE":
                return new OptionSetValue(3);
            case "CLOSURE":
                return new OptionSetValue(4);
            case "UPDATE_APPROVAL":
                return new OptionSetValue(5);
            default:
                return new OptionSetValue(1);
        }
    }

    //Get settings from ap_setting table
    public Entity GetIntegrationSettings(IOrganizationService service, ITracingService tracingService)
    {

        tracingService.Trace("Retrieving settings from ap_setting table");

        var query = new QueryExpression("ap_tsanetsetting");
        query.ColumnSet = new ColumnSet("ap_uri", "ap_clientid", "ap_secret", "ap_tenantid", "ap_authorizationtype", "ap_scope");
        query.Criteria.AddCondition("ap_name", ConditionOperator.Equal, "settings");
        query.TopCount = 1;

        var results = service.RetrieveMultiple(query);

        if (results.Entities.Count > 0)
        {
            tracingService.Trace("Settings retrieved successfully");
            return results.Entities[0];
        }

        tracingService.Trace("No settings found with ap_name 'settings'");
        return null;
    }
    //Log errors to a custom log entity
    public void LogError(IOrganizationService service, ITracingService tracingService, string name, Guid? tsanetcaseId, string logMessage)
    {
        try
        {
            tracingService.Trace($"LogError: Creating log record - {name}");

            Entity logEntity = new Entity("ap_tsanetlog");
            logEntity["ap_name"] = name;
            logEntity["ap_log"] = logMessage;

            if (tsanetcaseId.HasValue)
            {
                logEntity["ap_tsanetcaseid"] = new EntityReference("ap_tsanetcase", tsanetcaseId.Value);
            }

            service.Create(logEntity);
            tracingService.Trace("LogError: Log record created successfully");
        }
        catch (Exception ex)
        {
            tracingService.Trace($"LogError: Failed to create log record - {ex.Message}");
            throw;
        }
    }
}