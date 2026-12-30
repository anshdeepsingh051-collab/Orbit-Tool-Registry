// ==UserScript==
// @name         Orbit Tool Registry
// @namespace    orbit-review-tools
// @version      1.5.2
// @description  Read-only Orbit tool lookup with manual refresh from the shared SharePoint workbook.
// @match        https://abc-mlops.harmony.a2z.com/reviewer*
// @match        https://orbit-audit-hub.beta.harmony.a2z.com/*
// @run-at       document-idle
// @noframes
// @grant        GM_xmlhttpRequest
// @grant        GM_getValue
// @grant        GM_setValue
// @connect      amazon.sharepoint.com
// ==/UserScript==

(() => {
  'use strict';
  const onReviewer = location.hostname === 'abc-mlops.harmony.a2z.com' && /^\/reviewer(?:\/|$)/.test(location.pathname);
  const onAuditHub = location.hostname === 'orbit-audit-hub.beta.harmony.a2z.com';
  if ((!onReviewer && !onAuditHub) || document.getElementById('orbit-tool-registry')) return;

  // Bundled fallback verified against the SharePoint workbook on 30 Dec 2026, both tabs. Field order: domain, tool name, launch status,
  // action type, description, examples, limitations, non-examples.
  const registry = [
  [
    "Guided Buying",
    "explain_guided_buying_policy_behavior",
    "Launch",
    "READ",
    "Answer reasoning-heavy and conceptual questions about Guided Buying (GB) policy behavior, including conflict resolution, matching rules, policy precedence, misconfigurations and restriction logic. Read-only \u2014 cannot create, update, or delete policies.",
    "1. Why does this policy apply to my group?\n2. How does conflict resolution work in GB?\n3. Explain how GB matching rules work\n4. Is there any policy misconfiguration in my group?\n5. Why is this product being blocked by a policy?\n6. How does GB determine which policy takes precedence?\n7. Why is this brand restricted for my group?\n8. How does GB handle overlapping policies?\n9. Why is my buyer seeing a restriction on this item?\n10. Explain the restriction logic for my group\n11. How does GB evaluate policies at checkout?\n12. Why is this seller preferred for my group?\n13. Explain how GB policy inheritance works\n14. Why is this item showing as preferred?\n15. How does GB handle policy conflicts between parent and child groups?\n16. Why is my buyer unable to purchase this item?\n17. Explain the matching rules for my blocked brands policy\n18. How does GB apply spend limit policies?\n19. Why is this keyword triggering a restriction?",
    "1. Cannot create, update, or delete policies\n2. Cannot list existing policies\n3. Cannot evaluate a concrete product, offer or order\n4. Cannot handle approval workflows\n5. Cannot create purchase orders or invoices",
    "1. Create a new blocked brands policy for my group\n2. Delete this Guided Buying policy\n3. Update the spend limit in this policy\n4. Add a new brand to my preferred brands policy\n5. Apply this policy to my subgroup\n6. Edit the UNSPSC codes in this restriction policy\n7. Remove a seller from my blocked sellers policy\n8. Activate this Guided Buying policy\n9. Duplicate this policy to another group\n10. Disable this preferred list policy\n11. Add a new keyword to my blocked keywords policy\n12. Change the spend limit threshold in this policy\n13. Assign this policy to a different group\n14. Remove this policy from my parent group\n15. Create a negotiated agreement policy for my group\n16. Add a new UNSPSC code to this restriction policy\n17. Update the price threshold in this blocked price policy\n18. Create a preferred sellers policy for my group\n19. Remove a brand from my restricted brands policy\n20. Set this policy as inherited for all subgroups"
  ],
  [
    "Guided Buying",
    "explain_guided_buying_priorities",
    "Launch",
    "READ",
    "Explain how Guided Buying (GB) policy types priorities work for a business group: which policy type wins the conflict resolution when several apply to the same product, and why the others are superseded.",
    "1. Which policy wins between these?\n2. Would a block categories policy win over a preferred list one?\n3. How do the Guided Buying policy priorities work?\n4. Which policy takes precedence, blocked brands or preferred brands?\n5. How are conflicts between overlapping policies resolved?\n6. If I have both a blocked UNSPSC and a preferred list policy, which wins?\n7. Does a restricted items policy override a preferred brands policy?\n8. Which policy type has the highest priority in GB?\n9. How does GB rank policies when multiple apply to the same product?\n10. Would a spend limit policy override a preferred seller policy?\n11. If I have a blocked keyword and a preferred list policy, which takes precedence?\n12. How does GB resolve conflicts between parent and child group policies?\n13. Which wins \u2014 a blocked brands policy or a negotiated agreement policy?\n14. Does a restricted UNSPSC policy override a preferred list?\n15. How does GB prioritize policies for the same product?\n16. Which policy type supersedes all others in GB?\n17. If a product is both preferred and restricted, what happens?\n18. How does GB handle conflicting policies from different groups?\n19. Does a blocked sellers policy override a preferred sellers policy?\n20. Which has higher priority \u2014 a spend limit or a blocked categories policy?",
    "1. Cannot list existing policies or available policy types\n2. Cannot create or edit policies\n3. Cannot evaluate a concrete product, offer, or order\n4. Cannot handle purchase orders, invoices, or approval workflows\n5. Cannot retrieve actual policy data for a group",
    "1. Create a new policy to override my existing blocked brands policy\n2. Delete the lower priority policy from my group\n3. Change the priority order of my Guided Buying policies\n4. Update the policy that is winning the conflict\n5. Assign a higher priority to my preferred list policy\n6. Remove the conflicting policy from my group\n7. Add a new policy that overrides existing restrictions\n8. Change the precedence of my spend limit policy\n9. Create a policy that takes priority over all others\n10. Update the conflict resolution settings for my group\n11. Disable the lower priority policy in my group\n12. Assign a priority rank to each policy in my group\n13. Create a policy exception for a specific product\n14. Override the blocked brands policy for a specific buyer\n15. Update the policy inheritance settings for my subgroup\n16. Remove the policy conflict by deleting one of the policies\n17. Create a new policy type that supersedes all existing ones\n18. Change the policy evaluation order for my group\n19. Add an exception to my blocked categories policy\n20. Update the priority settings for my negotiated agreement policy"
  ],
  [
    "Guided Buying",
    "get_guided_buying_policies",
    "Launch",
    "READ",
    "Retrieve one or more specific Guided Buying (GB) policies by their resource policy id, in human-readable form. At most 10 policies processed per call. Returns title, resource policy id, intent, description, group info, link, and criteria.",
    "1. Explain this Guided Buying policy \"policy name\"\n2. What does this policy do?\n3. Tell me about the selected policies\n4. What is the intent of policy \"name\"?\n5. What criteria does this policy evaluate?\n6. Which group was this policy created in?\n7. Which group does this policy apply to?\n8. What brands are included in this preferred brands policy?\n9. What UNSPSC codes are blocked by this policy?\n10. What is the spend limit set in this policy?\n11. What sellers are restricted by this policy?\n12. What is the title of this Guided Buying policy?\n13. What Amazon list is referenced in this policy?\n14. What price threshold is set in this policy?\n15. What keywords are blocked by this policy?\n16. What is the link to view this policy?\n17. When was this policy last modified?\n18. Who created this policy?\n19. What is the description of this policy?\n20. What seller list is referenced in this policy?",
    "1. Cannot create or edit policies\n2. Cannot handle purchase orders, invoices, or approval workflows\n3. Cannot process more than 10 policies per call\n4. Cannot list all policies for a group (use list_applicable_guided_buying_policies)\n5. Cannot answer conceptual questions about how GB works (use explain_guided_buying_policy_behavior)",
    "1. Create a new preferred brands policy for my group\n2. Delete this Guided Buying policy\n3. Update the UNSPSC codes in this restriction policy\n4. Add a new brand to this preferred brands policy\n5. Change the spend limit in this policy\n6. Remove a seller from this blocked sellers policy\n7. Activate this Guided Buying policy\n8. Duplicate this policy to another group\n9. Disable this preferred list policy\n10. Add a new keyword to this blocked keywords policy\n11. Change the price threshold in this policy\n12. Assign this policy to a different group\n13. Remove this policy from my parent group\n14. Update the policy name\n15. Add a new Amazon list to this policy\n16. Change the policy intent from restricted to blocked\n17. Update the merchant list in this policy\n18. Add a new UNSPSC code to this restriction policy\n19. Remove a brand from this restricted brands policy\n20. Change the policy scope to include subgroups"
  ],
  [
    "Guided Buying",
    "list_applicable_guided_buying_policies",
    "Launch",
    "READ",
    "List and search the actual Guided Buying (GB) policies that apply to a business group, returning their contents in human-readable form. Use for 'what / which / list / search' questions about concrete policy data.",
    "1. Which policies are blocking UNSPSC code 43211503?\n2. What are the preferred brands for this group?\n3. List the policies that apply to this group\n4. List the policies that block this supplier\n5. Show me the restricted policies for this group\n6. What blocked policies apply to my group?\n7. Are there any preferred list policies for my group?\n8. What spend limit policies apply to my group?\n9. What keyword restriction policies apply to my group?\n10. Are there any seller restriction policies for my group?\n11. What sustainability policies apply to my group?\n12. Show me all preferred seller policies for my group\n13. What price threshold policies apply to my group?\n14. Are there any import restriction policies for my group?\n15. What adult product blocking policies apply to my group?\n16. Show me all policies with a restricted intent for my group\n17. What policies are inherited from my parent group?\n18. Are there any Prime-only policies for my group?\n19. What policies apply to my group for UNSPSC category 44121500?",
    "1. Cannot create or edit policies\n2. Cannot handle purchase orders, invoices, or approval workflows\n3. Cannot answer conceptual or reasoning questions about GB (use explain_guided_buying_policy_behavior)\n4. Cannot retrieve policies when customer lacks access or group is not found\n5. Cannot retrieve policies for groups outside the customer's account",
    "1. Create a new blocked brands policy for my group\n2. Delete this policy from my group\n3. Update the UNSPSC codes in this restriction policy\n4. Add a new brand to this preferred brands policy\n5. Change the spend limit in this policy\n6. Remove a seller from this blocked sellers policy\n7. Activate this Guided Buying policy\n8. Duplicate this policy to another group\n9. Disable this preferred list policy\n10. Add a new keyword to this blocked keywords policy\n11. Change the price threshold in this policy\n12. Assign this policy to a different group\n13. Remove this policy from my parent group\n14. Update the policy name\n15. Add a new Amazon list to this policy\n16. Change the policy intent from restricted to blocked\n17. Update the merchant list in this policy\n18. Add a new UNSPSC code to this restriction policy\n19. Remove a brand from this restricted brands policy\n20. Change the policy scope to include subgroups"
  ],
  [
    "Guided Buying",
    "list_available_guided_buying_templates",
    "Launch",
    "READ",
    "List the Guided Buying (GB) policy types that are available for a business group. Returns the policy types the customer can create, based on their context (Business Prime tier, marketplace, credentials).",
    "1. What policies can I create?\n2. How can I restrict purchases for my group?\n3. What templates are available for my group?\n4. Can I create a preferred list policy?\n5. How do I block a category for this group?\n6. What policy types can I set up for my group?\n7. Can I create a spend limit policy for my group?\n8. What blocking policies are available for my group?\n9. Can I set up a preferred brands policy?\n10. What restriction templates are available for my Business Prime tier?\n11. Can I create a keyword blocking policy?\n12. What preferred seller policy templates are available?\n13. Can I set up a sustainability certification policy?\n14. What spend limit templates can I use for my group?\n15. Can I create a policy to block non-Prime products?\n16. Can I set up a local sellers preference policy?\n17. What import restriction templates are available for my group?\n18. Can I create a policy to restrict adult products?\n19. What policy templates are available based on my marketplace?",
    "1. Cannot list existing policies already created (use list_applicable_guided_buying_policies)\n2. Cannot create or edit policies\n3. Cannot handle purchase orders, invoices, or approval workflows\n4. Cannot retrieve templates for groups outside the customer's account\n5. Cannot answer conceptual questions about how GB works (use explain_guided_buying_policy_behavior)",
    "1. Create a new policy using this template\n2. Delete a policy template from my account\n3. Update the template settings for my group\n4. Add a new policy template to my account\n5. Change the default template for my group\n6. Remove a template from my available options\n7. Activate a policy template for my group\n8. Duplicate a template to another group\n9. Disable a policy template for my group\n10. Add a new template type to my account\n11. Change the template priority for my group\n12. Assign a template to a specific group\n13. Remove a template from my parent group\n14. Update the template name\n15. Add a new policy type to my available templates\n16. Change the template intent from restricted to blocked\n17. Update the template configuration for my marketplace\n18. Add a new template for my Business Prime tier\n19. Remove a template from my available options\n20. Change the template scope to include subgroups"
  ],
  [
    "Approvals",
    "diagnose_approval_execution",
    "Launch",
    "READ",
    "Diagnose approval execution details for a specific order, including approval status, applied policy, approver identity, buyer identity, delegator, checkout group name, and approval timeline. Requires orderId.",
    "1. Who approved my order 112-7127919-4150610?\n2. What is the approval status of my order?\n3. Which approval policy was applied to my order?\n4. When was my order approved?\n5. Who delegated the approval for my order?\n6. Why was my order auto-approved?\n7. What checkout group is associated with my order for approval?\n8. What is the approval timeline for my order?\n9. Was my order approved or rejected?\n10. Which policy triggered the approval requirement for my order?\n11. Who is the approver for order 112-7127919-4150610?\n12. When was the approval decision made for my order?\n13. Why did my order go through approval?\n14. What is the name of the approval policy applied to my order?\n15. Was my order pending approval?\n16. What group name is associated with my order approval?\n17. Why was my order rejected by the approver?\n18. What was the approval status at the time of my order?",
    "1. Cannot approve or reject orders\n2. Cannot modify approval policies\n3. Cannot create or delete approval workflows\n4. Cannot expose internal identifiers like policyId, checkoutGroup, groupId or UUIDs\n5. Cannot retrieve data for orders outside the customer's account",
    "1. Approve this pending order on my behalf\n2. Reject this order that is waiting for approval\n3. Create a new approval policy for my group\n4. Update the spend limit in my approval policy\n5. Delete this approval policy\n6. Add a new approver to my group\n7. Change the approver for my checkout group\n8. Set up a new approval workflow for my team\n9. Remove an approver from my group\n10. Update the approval threshold for my group\n11. Create a multi-level approval workflow\n12. Assign a new approval policy to my group\n13. Disable the approval requirement for my group\n14. Add a new checkout group for approvals\n15. Update the approval policy name\n16. Remove the approval requirement from this policy\n17. Create an auto-approval rule for orders under $100\n18. Change the approval policy type for my group\n19. Add a delegate approver for my group\n20. Update the approval escalation settings for my group"
  ],
  [
    "Approvals",
    "get_approval_delegations",
    "Launch",
    "READ",
    "Retrieve active approval delegations and related configuration for an approver, including delegate assignments, delegation start and end times, and delegation history. Requires approverId.",
    "1. What are the active delegations for this approver?\n2. When was the delegation set up?\n3. What is the delegation start and end time?\n4. Who can approve on behalf of this approver?\n5. Is there an active delegation for approver john@company.com?\n6. When does the current delegation expire?\n7. Who is the delegate for this approver?\n8. What is the delegation history for this approver?\n9. Has a delegation been configured for my approver?\n10. When did the delegation start for this approver?\n11. Who is currently acting as delegate for the approver?\n12. What delegations are active for my team's approver?\n13. Is there a temporary delegate set up for this approver?\n14. What is the end date of the current delegation?\n15. Who set up the delegation for this approver?\n16. Is the delegation still active for this approver?\n17. What is the delegation configuration for approver jane@company.com?\n18. When was the last delegation created for this approver?\n19. Who has been assigned as delegate for the approver this week?\n20. What is the full delegation history for this approver?",
    "1. Cannot create or modify delegation settings\n2. Cannot approve or reject orders on behalf of a delegator\n3. Cannot expose internal identifiers like delegationId or system-generated UUIDs\n4. Cannot retrieve delegations without an approverId\n5. Cannot access delegation data outside the customer's account",
    "1. Create a new delegation for this approver\n2. Delete the existing delegation for this approver\n3. Update the delegation end date for this approver\n4. Add a new delegate for my team's approver\n5. Remove the current delegate for this approver\n6. Change the delegation start date\n7. Extend the delegation period for this approver\n8. Create a permanent delegation for this approver\n9. Update the delegate's email address\n10. Cancel the active delegation for this approver\n11. Set up a new delegation for multiple approvers at once\n12. Change the delegate for this approver\n13. Create a delegation for all approvers in my group\n14. Update the delegation settings for my entire team\n15. Remove all delegations for my group\n16. Create a delegation that covers all approval types\n17. Update the notification settings for this delegation\n18. Add a backup delegate for this approver\n19. Change the delegation scope for this approver\n20. Create a recurring delegation for this approver"
  ],
  [
    "Approvals",
    "get_approval_notifications",
    "Launch",
    "READ",
    "Retrieve all approval notification records for an order, including notification types, recipient names, and processing times. Requires orderId.",
    "1. When was the first notification sent for this purchase?\n2. How many approval notifications were sent?\n3. Was the approver notified about this purchase?\n4. When was the approval notification processed?\n5. What type of notification was sent for my order?\n6. Who received the approval notification for this order?\n7. How many times was the approver notified about this order?\n8. When was the approval reminder sent for my order?\n9. Was a notification sent to the delegate for this order?\n10. What is the approval notification history for order 112-7127919-4150610?\n11. When was the escalation notification sent for my order?\n12. Who was the recipient of the approval notification?\n13. Was the buyer notified when their order was approved?\n14. How long after the order was placed was the notification sent?\n15. What notifications were triggered for my pending order?\n16. When was the auto-approval notification processed?\n17. How many reminder notifications were sent for this order?\n18. What was the processing time for the approval notification?",
    "1. Cannot send or resend approval notifications\n2. Cannot modify notification settings or preferences\n3. Cannot expose internal identifiers like messageId (URN), recipientId, or system-generated UUIDs\n4. Cannot retrieve notifications without an orderId\n5. Cannot access notification data outside the customer's account",
    "1. Send an approval notification to my approver now\n2. Resend the approval notification for my order\n3. Change the notification frequency for approvals\n4. Disable approval notifications for my group\n5. Update the notification email template for approvals\n6. Add a new recipient to the approval notification list\n7. Remove a recipient from the approval notification list\n8. Change the notification language for my group\n9. Set up a reminder notification for pending approvals\n10. Update the escalation notification settings\n11. Disable reminder notifications for my approver\n12. Add a CC recipient to approval notification emails\n13. Change the notification trigger for my approval workflow\n14. Set up a daily digest for pending approvals\n15. Update the notification settings for auto-approved orders\n16. Disable rejection notifications for my group\n17. Add a mobile notification for pending approvals\n18. Change the notification schedule for my approver\n19. Set up Slack notifications for pending approvals\n20. Update the notification preferences for my entire group"
  ],
  [
    "Approvals",
    "get_approval_account_insights",
    "Not Launched",
    "READ",
    "Retrieves admin insights for the Approvals page: delegate needed, missing approvers, and policy simplification suggestions.",
    "1. Why does the Delegate needed card suggest a delegate?\n2. How many of my groups are missing default approvers?\n3. Should I simplify this approval rule?\n4. What threshold do you suggest for this approval rule?\n5. How do I fix the missing approvers on this card?",
    "1. Cannot retrieve workload of selected approvers (use get_selected_approver_stats) 2. Cannot retrieve customer's own delegations (use get_approval_delegations) 3. Cannot modify approval policies or add approvers 4. Cannot expose internal identifiers like groupId or UUIDs 5. Cannot access data outside the customer's account",
    "1. Add a new approver to my group 2. Change the approval threshold for my group 3. Delete this approval policy"
  ],
  [
    "Approvals",
    "get_pending_approvals_by_approver",
    "Not Launched",
    "READ",
    "List the orders currently waiting for the logged-in customer's own approval, including orders they are covering as a delegate.",
    "1. What orders are waiting for my approval?\n2. How many orders do I need to approve?\n3. Are any of my pending approvals expiring soon?\n4. Which orders am I approving on someone else's behalf?\n5. What is expiring in my approval queue?",
    "1. Cannot retrieve other approvers' workload (use get_selected_approver_stats) 2. Cannot retrieve approval status of a specific order (use diagnose_approval_execution) 3. Cannot approve or reject orders 4. Cannot expose internal identifiers like requesterId or UUIDs 5. Cannot retrieve more than 50 pending orders per page",
    "1. Approve this pending order 2. Reject this order 3. Show me another approver's pending queue"
  ],
  [
    "Approvals",
    "get_selected_approver_stats",
    "Not Launched",
    "READ",
    "Retrieve approval statistics for one or more selected approvers: approved/rejected/expired counts for the last 30 days, pending orders, orders expiring within 24 hours, and the most recent approve/reject.",
    "1. How are my selected approvers doing?\n2. Which of these approvers has the most pending orders?\n3. Do any of the selected approvers need a delegate?\n4. Are any orders for these approvers expiring in the next 24 hours?\n5. When did these approvers last approve or reject an order?",
    "1. Cannot retrieve the logged-in customer's own pending approvals (use get_pending_approvals_by_approver) 2. Cannot retrieve delegations (use get_approval_delegations) 3. Cannot approve or reject orders 4. Cannot expose internal identifiers like approverId or UUIDs 5. Cannot retrieve stats for approvers outside the customer's business",
    "1. Approve this pending order 2. Add a delegate for this approver 3. Show me my own pending approvals"
  ],
  [
    "Custom Order Fields (COF)/Business order information (BOI)",
    "diagnose_custom_order_fields",
    "Launch",
    "READ",
    "Diagnose Custom Order Fields (COF), also known as Business Order Information (BOI), for a specific order. Retrieves checkout group configuration, field settings, and field values including PO number, cost center, GL code, project code, department code, location, and custom fields. Requires orderId.",
    "1. What custom order fields are on my order 111-0034784-9915415\n2. What PO number was applied to my order 111-0034784-9915415\n3. What cost center is assigned to this order 111-0034784-9915415\n4. Why were custom fields required at checkout 111-0034784-9915415\n5. What GL code was used on my order 111-0034784-9915415\n6. What project code is associated with my order 111-0034784-9915415\n7. What department code was applied to my order 111-0034784-9915415\n8. What location was assigned to my order at checkout 111-0034784-9915415\n9. Why did I see custom fields at checkout for this order 111-0034784-9915415\n10. What business order information is attached to my order 111-0034784-9915415\n11. What custom fields are configured for my group\n12. Why was the PO number field mandatory for my order?\n13. What value was entered for the cost center on my order 111-0034784-9915415\n14. What COF settings are applied to my checkout group?\n15. What custom field values were submitted with my order 111-0034784-9915415\n16. Why is the GL code field showing at checkout 111-0034784-9915415\n17. What BOI fields are configured for my group?",
    "1. Cannot create or modify custom order fields\n2. Cannot update COF configuration\n3. Cannot expose internal identifiers like checkoutGroupId, fieldId, configId or UUIDs\n4. Cannot retrieve COF data without an orderId\n5. Cannot manage group-level COF settings",
    "1. Create a new custom order field for my group\n2. Delete the PO number field from my checkout group\n3. Make the cost center field mandatory for my group\n4. Update the GL code field label for my group\n5. Add a new department code field to my checkout group\n6. Remove the project code field from my group\n7. Change the order of custom fields at checkout\n8. Add a dropdown option to my cost center field\n9. Make the PO number field optional for my group\n10. Create a new checkout group with custom fields\n11. Update the custom field configuration for my group\n12. Add a new location field to my checkout group\n13. Remove all custom fields from my checkout group\n14. Change the field type of my PO number field\n15. Add validation rules to my cost center field\n16. Update the default value for my GL code field\n17. Assign a custom field configuration to a new group\n18. Remove a dropdown option from my department code field\n19. Make all custom fields optional for my group\n20. Create a new custom field for tracking project codes"
  ],
  [
    "Tax Exemption (ATEP)",
    "diagnose_tax_exemption_issue",
    "Launch",
    "READ",
    "Diagnose why a tax exemption is not applying at checkout. Requires at least one of shipping_state or order_id. Use for root-cause diagnosis. Returns root_cause, severity, explanation, resolution steps, action_url, diagnostic_path.",
    "1. Why am I being charged tax?\n2. Why isn't my tax exemption working at checkout?\n3. My buyer is being charged tax even though we're tax exempt\n4. Why is sales tax being applied to my order in Texas?\n5. My exemption is not applying at checkout in California\n6. Why is tax being charged on my order even though we have an exemption?\n7. My buyer in Florida is seeing tax at checkout\n8. Why is my tax exemption certificate not working?\n9. Tax is being applied to my order in New York \u2014 why?\n10. My exemption should cover this purchase but it's not applying\n11. Why is my buyer being charged sales tax in Ohio?\n12. Our organization is tax exempt but we're still being charged\n13. Why is tax showing up at checkout for my group?\n14. My exemption expired \u2014 why am I being charged tax?\n15. Why isn't my exemption applying for orders shipped to Georgia?\n16. My buyer doesn't have checkout permissions for tax exemption\n17. Why is tax being charged even though we enrolled in ATEP?\n18. Our exemption certificate is pending \u2014 why is tax being applied?\n19. Why is my exemption not covering orders in Washington state?\n20. Tax is being charged on my order 903-2729501-7699861 \u2014 why?",
    "1. Cannot retrieve plain exemption data (use get_enrollment_status or list_exemptions)\n2. Cannot answer general 'how do exemptions work' questions\n3. Cannot access data for any account other than the permitted customer's\n4. Cannot diagnose issues outside the US marketplace\n5. Cannot create or update exemptions",
    "1. Enroll my organization in ATEP\n2. Add a new tax exemption certificate for Texas\n3. Renew my expired tax exemption for California\n4. Assign my tax exemption to a specific group\n5. Remove the tax exemption from my engineering group\n6. Upload a new exemption certificate for New York\n7. Change the exemption type for my organization\n8. Add a new state to my tax exemption coverage\n9. Expire my tax exemption for Florida\n10. Update my organization's exemption certificate\n11. Re-enroll my organization after exemption expiry\n12. Assign tax exemption to a new buyer group\n13. Remove tax exemption from a specific group\n14. Upload a bulk exemption document for multiple states\n15. Change the checkout behavior for my tax exemptions\n16. Enable tax exemption opt-out for my buyers\n17. Disable tax exemption for a specific group\n18. Add a new legal entity to my ATEP enrollment\n19. Update the exemption certificate for my organization\n20. Change the tax exemption settings for my checkout group"
  ],
  [
    "Tax Exemption (ATEP)",
    "get_atep_checkout_configuration",
    "Launch",
    "READ",
    "Get the ATEP account settings, configuration, and checkout permissions for a business group. Primary tool for questions about how ATEP is set up, current ATEP settings, or how tax exemptions behave at checkout.",
    "1. How are ATEP exemptions configured in my account?\n2. What are my ATEP settings?\n3. Can you explain my ATEP configuration?\n4. Tell me about my ATEP setup\n5. Are my tax exemptions automatically applied at checkout?\n6. Can my buyers remove tax exemptions at checkout?\n7. Are tax exemptions enabled for my group?\n8. What is the checkout behavior for my tax exemptions?\n9. Are exemptions locked or removable at checkout for my group?\n10. Is tax exemption disabled for my group at checkout?\n11. Can buyers opt out of tax exemption at checkout?\n12. What are the checkout permissions for my tax exemptions?\n13. Are my exemptions set to auto-apply at checkout?\n14. What is the current tax exemption setting for my group?\n15. Can my buyers choose to remove exemptions per item at checkout?\n16. Is tax exemption turned on for my group?\n17. What does my ATEP checkout configuration look like?\n18. Are exemptions applied automatically or manually at checkout?\n19. What is the group name associated with my ATEP configuration?\n20. How does tax exemption behave at checkout for my organization?",
    "1. Cannot return enrollment status or exemption counts (use get_enrollment_status)\n2. Cannot list individual exemptions (use list_exemptions)\n3. Cannot change checkout settings directly \u2014 must direct user to Tax Exemption Management page\n4. Cannot access data for any account other than the permitted customer's\n5. Cannot diagnose why an exemption is not applying (use diagnose_tax_exemption_issue)",
    "1. Enable tax exemption for my group\n2. Disable tax exemption at checkout for my buyers\n3. Change the checkout behavior to auto-apply locked\n4. Allow my buyers to remove exemptions at checkout\n5. Prevent my buyers from opting out of tax exemption\n6. Update the tax exemption settings for my group\n7. Change the checkout permission for my tax exemptions\n8. Enable item-level exemption removal for my buyers\n9. Disable tax exemption opt-out for my checkout group\n10. Update the ATEP configuration for my legal entity group\n11. Change the tax exemption behavior for a specific group\n12. Enable tax exemption for a new checkout group\n13. Update the exemption settings for my subgroup\n14. Change the auto-apply setting for my tax exemptions\n15. Disable tax exemption for a specific buyer group\n16. Update the checkout permissions for my ATEP configuration\n17. Enable tax exemption for my entire organization\n18. Change the exemption opt-out setting for my group\n19. Update the ATEP checkout behavior for all groups\n20. Disable item-level exemption control for my buyers"
  ],
  [
    "Tax Exemption (ATEP)",
    "get_enrollment_status",
    "Launch",
    "READ",
    "Check whether an organization is enrolled in ATEP (Amazon Tax Exemption Program). Returns enrollment status (ENROLLED, NOT_ENROLLED, or PARTIALLY_ENROLLED), exemption counts by status, jurisdictions covered, and relevant URLs.",
    "1. Is my organization enrolled in ATEP?\n2. Can you tell me if we're enrolled in the tax exemption program?\n3. Are we enrolled in ATEP?\n4. How many valid exemptions do we have?\n5. How many expired exemptions do we have?\n6. How many pending exemptions do we have?\n7. What jurisdictions are covered by our exemptions?\n8. Are any of our exemptions expired?\n9. What is our current ATEP enrollment status?\n10. Do we have any active tax exemptions?\n11. Are we partially enrolled in ATEP?\n12. How many states are covered by our tax exemptions?\n13. Do we need to re-enroll in ATEP?\n14. What is the total count of our exemptions?\n15. Are all our exemptions still valid?\n16. Has our ATEP enrollment lapsed?\n17. How many exemptions are pending verification?\n18. What is the breakdown of our exemptions by status?\n19. Are we fully enrolled or partially enrolled in ATEP?\n20. Do we have exemptions covering all the states we operate in?",
    "1. Cannot return checkout settings or configuration (use get_atep_checkout_configuration)\n2. Cannot list individual exemptions in detail (use list_exemptions)\n3. Cannot enroll or unenroll an organization in ATEP\n4. Cannot delete exemptions \u2014 only unassign or expire them\n5. Cannot access data for any account other than the permitted customer's",
    "1. Enroll my organization in ATEP\n2. Add a new tax exemption certificate for my organization\n3. Renew my expired ATEP enrollment\n4. Remove my organization from ATEP\n5. Upload a new exemption certificate for my organization\n6. Re-enroll my organization after exemption expiry\n7. Add a new state to my ATEP enrollment\n8. Update my organization's exemption certificate\n9. Change the exemption type for my organization\n10. Assign my ATEP enrollment to a specific group\n11. Remove a state from my ATEP enrollment\n12. Update the legal entity for my ATEP enrollment\n13. Add a new legal entity to my ATEP enrollment\n14. Change the enrollment status for my organization\n15. Upload a bulk exemption document for multiple states\n16. Update the exemption certificate expiry date\n17. Remove an expired exemption from my enrollment\n18. Add a new exemption type to my organization\n19. Change the primary contact for my ATEP enrollment\n20. Update the organization name in my ATEP enrollment"
  ],
  [
    "Tax Exemption (ATEP)",
    "get_exemption_assignment_snapshot",
    "Launch",
    "READ",
    "Check if tax exemptions apply for a customer at a specific time (or right now if no timestamp provided). Returns whether exemptions apply and which exemption IDs are assigned.",
    "1. Will my tax exemption apply if I order now?\n2. Check if my exemptions are active for checkout\n3. Are my exemptions currently active?\n4. Will my exemption apply to an order placed right now?\n5. Are my tax exemptions valid at this moment?\n6. Which exemption IDs are currently assigned to my account?\n7. Will my exemption apply to an order placed tomorrow?\n8. Are my exemptions active for my current checkout group?\n9. Will tax be waived if I place an order right now?\n10. Are my exemptions assigned and active for today?\n11. Which exemptions will apply if I order at 3pm today?\n12. Are my exemptions currently assigned to my group?\n13. Will my exemption apply to an order placed next week?\n14. Are my exemptions valid for the current timestamp?\n15. Which exemption IDs are active right now for my account?\n16. Will my tax exemption apply to an order placed this afternoon?\n17. Are my exemptions currently in effect for my checkout group?\n18. Will my exemption be active for an order placed in 2 hours?\n19. Are my tax exemptions assigned and valid right now?\n20. Which exemptions are currently active for my legal entity group?",
    "1. Cannot return full exemption details or listing (use list_exemptions)\n2. Cannot return checkout configuration settings (use get_atep_checkout_configuration)\n3. Cannot create, update, or delete exemptions\n4. Cannot access data for any account other than the permitted customer's\n5. Cannot diagnose root cause of exemption issues (use diagnose_tax_exemption_issue)",
    "1. Assign a tax exemption to my checkout group\n2. Remove a tax exemption from my group\n3. Add a new exemption to my account\n4. Update the exemption assignment for my group\n5. Change the exemption assigned to my checkout group\n6. Remove all exemptions from my group\n7. Assign a new exemption certificate to my legal entity group\n8. Update the exemption validity period\n9. Change the exemption type assigned to my group\n10. Add a new state exemption to my account\n11. Remove an expired exemption from my group\n12. Assign multiple exemptions to my checkout group\n13. Update the exemption assignment for all groups\n14. Change the exemption assignment for my subgroup\n15. Remove a specific exemption from my account\n16. Assign a federal exemption to my group\n17. Update the exemption certificate for my group\n18. Change the exemption assignment for a specific buyer\n19. Remove the resale exemption from my group\n20. Assign a new nonprofit exemption to my organization"
  ],
  [
    "Tax Exemption (ATEP)",
    "list_exemptions",
    "Launch",
    "READ",
    "List tax exemptions for a customer's organization with filtering and optional detail fields. Returns exemptions with id, name, status, expiration, exemption_type, and jurisdiction_state. Supports filtering by status, jurisdiction, expiring_within_days, and sorting.",
    "1. What exemption types do I have on my account?\n2. Which states are my exemptions active in?\n3. Do we have an exemption for Texas?\n4. When do my exemption certificates expire?\n5. Are any of my exemption certificates expiring soon?\n6. Show me all active exemptions for my account\n7. Which exemptions are expiring in the next 90 days?\n8. Do we have an exemption for California?\n9. Show me all expired exemptions for my account\n10. Which groups have access to our tax exemptions?\n11. Show me exemptions sorted by expiration date\n12. Do we have a resale exemption on our account?\n13. Show me all pending exemptions for my account\n14. Which exemptions are assigned to my engineering group?\n15. Do we have a nonprofit exemption on our account?\n16. Show me exemptions for the state of New York\n17. Which exemptions are expiring in the next 30 days?\n18. Do we have an education institution exemption?\n19. Show me exemptions sorted by jurisdiction state\n20. Which exemptions are account-level vs group-level?",
    "1. Cannot delete exemptions \u2014 only unassign or expire them\n2. Cannot create or update exemptions\n3. Cannot return checkout settings or configuration (use get_atep_checkout_configuration)\n4. Cannot access data for any account other than the permitted customer's\n5. Cannot return more than 100 exemptions per call",
    "1. Add a new tax exemption certificate for Texas\n2. Delete my tax exemption for California\n3. Renew my expired exemption for New York\n4. Upload a new exemption certificate for my organization\n5. Change the exemption type for my Texas exemption\n6. Assign my exemption to a new buyer group\n7. Remove the exemption from my engineering group\n8. Update the expiry date for my California exemption\n9. Change the jurisdiction for my exemption\n10. Add a new state to my exemption coverage\n11. Remove a state from my exemption coverage\n12. Update the legal entity for my exemption\n13. Change the exemption certificate number\n14. Add a new exemption type to my account\n15. Remove an expired exemption from my account\n16. Update the organization name on my exemption certificate\n17. Change the primary contact for my exemption\n18. Add a new legal entity to my exemption\n19. Remove a group from my exemption assignment\n20. Update the exemption certificate for my nonprofit organization"
  ],
  [
    "Payments & Cards",
    "get_amazon_card_benefits",
    "Launch",
    "READ",
    "Retrieves customer's personalized Amazon card benefit and eligibility details. Takes absolute priority over help pages for any personalized question about card benefits, cashback rates, benefit tiers, or benefit eligibility. PREREQUISITE: Always invoke get_available_payment_methods first.",
    "1. What benefits does my card have?\n2. What is my Amazon card cashback rate?\n3. Why am I getting 3% instead of 5% on my card?\n4. Am I getting 5% back on my business card?\n5. What cashback rate does my Amazon Business card offer?\n6. Why did my card benefits change?\n7. What benefit tier am I on for my Amazon card?\n8. Am I eligible for the 5% cashback on my card?\n9. Why is my cashback rate lower than expected?\n10. What are the eligibility requirements for my card benefits?\n11. Has my card been downgraded to a lower benefit tier?\n12. What additional details apply to my card benefits?\n13. Why am I only getting 1% back on my Amazon card?\n14. What benefits does my Amazon Business Prime card have?\n15. Am I getting the maximum cashback rate on my card?\n16. What is the cashback rate for my card ending in 1234?\n17. Why did my card convert to a different benefit tier?\n18. What are the eligibility criteria for my current card benefits?\n19. Has my card issuer changed and affected my benefits?\n20. What is the current benefit status of my Amazon card?",
    "1. Cannot answer general questions about Amazon card benefits not related to the customer's own card\n2. Cannot be called without first calling get_available_payment_methods\n3. Cannot retrieve benefits for a payment method whose productName is null or empty\n4. Cannot fabricate, infer, or speculate on benefit data\n5. Cannot manage or update card benefits",
    "1. Upgrade my Amazon card to a higher benefit tier\n2. Change my cashback rate on my Amazon card\n3. Add a new Amazon card to my account\n4. Cancel my Amazon Business card\n5. Apply for a higher cashback tier on my card\n6. Update my card billing address\n7. Increase my Amazon card credit limit\n8. Change my card payment due date\n9. Dispute a charge on my Amazon card\n10. Request a replacement for my Amazon card\n11. Change my Amazon card PIN\n12. Add an authorized user to my Amazon card\n13. Remove an authorized user from my Amazon card\n14. Convert my Amazon card to a different product\n15. Update my Amazon card rewards redemption preference\n16. Change my Amazon card statement closing date\n17. Request a credit limit increase on my Amazon card\n18. Set up autopay for my Amazon card\n19. Change my Amazon card cashback redemption method\n20. Apply for a new Amazon Business Prime card"
  ],
  [
    "Payments & Cards",
    "get_available_payment_methods",
    "Launch",
    "READ",
    "Retrieves the customer's available payment methods from their wallet including card details, brand, last digits, and product name. Must always be called first when the customer asks about their cards, payment methods, or any personalized card query.",
    "1. Show me my available payment methods\n2. What payment methods do I have?\n3. List my cards on file\n4. What cards are in my wallet?\n5. Do I have an Amazon Business card on file?\n6. What is the last 4 digits of my card on file?\n7. What credit cards do I have linked to my account?\n8. Do I have a Visa card in my wallet?\n9. What is the brand of my card on file?\n10. Do I have an Amazon card linked to my account?\n11. What payment methods are available for my account?\n12. Is my corporate card linked to my Amazon Business account?\n13. What cards do I have saved in my account?\n14. Do I have a Mastercard on file?\n15. What is the product name of my Amazon card?\n16. How many payment methods do I have linked?\n17. Is my debit card linked to my Amazon Business account?\n18. What payment methods can I use for my next order?\n19. Do I have an Amex card linked to my account?\n20. What cards are available for checkout?",
    "1. Cannot be used for order-related queries\n2. Cannot be used for invoice payments or Business Credit Account (BCA) inquiries\n3. Cannot add, update, or delete payment methods\n4. Cannot assume or guess which cards the customer has\n5. Cannot retrieve payment methods for a different customer's account",
    "1. Add a new credit card to my Amazon Business account\n2. Remove a payment method from my account\n3. Set a default payment method for my account\n4. Update the billing address for my card\n5. Change the expiry date for my card on file\n6. Add a bank account for ACH payments\n7. Remove my corporate card from my account\n8. Set my Visa as the default payment method\n9. Update the card number for my payment method\n10. Add a new debit card to my account\n11. Remove an expired card from my wallet\n12. Change the billing address for my Amazon card\n13. Add a shared payment method for my group\n14. Remove a shared payment method from my group\n15. Set a payment method as preferred for my checkout group\n16. Update the payment method for my Business Credit Account\n17. Add a new payment method for my organization\n18. Remove a payment method from my checkout group\n19. Change the default payment method for my group\n20. Update the card details for my corporate card"
  ],
  [
    "Payments & Cards",
    "get_payment_decline_details (old version)",
    "Launch",
    "READ",
    "Explains why a customer's card payments were declined: fetches declined transactions with decline reason and resolution guidance per payment. (T1 variant \u2014 weblab treatment T1)",
    "1. Why was my payment declined?\n2. Why did my payment fail?\n3. My order says there is a payment problem \u2014 what does that mean?\n4. Show me my declined payments\n5. Do I have any failed payments?\n6. My order was cancelled because of a payment issue",
    "1. Cannot retrieve money actually charged (use search_payment_transactions) 2. Cannot retrieve BCA/Pay By Invoice invoices or balances 3. Cannot assert whether a charge is legitimate or fraudulent 4. Cannot retrieve non-declined transactions 5. Cannot retrieve more than 30 declined payments per call",
    "1. Why did Amazon charge me? 2. Show me my recent charges 3. What is this charge on my card?"
  ],
  [
    "Payments & Cards",
    "get_payment_decline_details_v2 (new version)",
    "Launch",
    "READ",
    "Fetches declined card AND BCA/bank/direct-debit payments with decline reason and action needed. Supports Payment # lookup. (T2 variant \u2014 weblab treatment T2)",
    "1. Why was my BCA payment declined?\n2. My direct debit was rejected \u2014 what do I do?\n3. Why was PBI Payment 260526-093548-dbc246 declined?\n4. My invoice payment failed \u2014 what do I need to do?\n5. My bank declined my invoice payment. What happened?",
    "1. Cannot retrieve money actually charged (use search_payment_transactions) 2. Cannot filter by amount \u2014 no amountRangeFilter 3. Cannot retrieve non-declined transactions 4. Cannot retrieve more than 30 declined payments per call 5. Cannot be used for BCA invoices, balances, or non-failure payments",
    "1. Why did Amazon charge me? 2. Show me my recent charges 3. What is this charge on my card?"
  ],
  [
    "Payments & Cards",
    "get_rewards_balance",
    "Launch",
    "READ",
    "Retrieves the customer's current rewards points balance for eligible reward-earning cards: per account, the rewards program display name, points balance, and approximate monetary value.",
    "1. How many rewards points do I have?\n2. How much cashback do I have?\n3. What is my Shop with Points balance?\n4. How many points do I have on my Amazon Business Prime card?\n5. What is the monetary value of my rewards points?\n6. How many points have I accumulated on my card?\n7. What is my current rewards balance?\n8. How much are my rewards points worth in dollars?\n9. How many points do I have on my Amazon card?\n10. What is the approximate cash value of my points?\n11. How many rewards points do I have across all my cards?\n12. What is the balance of my Amazon Business card rewards program?\n13. What is my current cashback balance on my Amazon card?\n14. How much is my rewards balance worth approximately?\n15. What is the rewards program name for my card?\n16. What is the total rewards balance across all my eligible cards?",
    "1. Cannot answer questions about where, how, or whether points are redeemed\n2. Cannot explain why a balance is zero or not accumulating\n3. Cannot retrieve cashback rates or benefit tiers (use get_amazon_card_benefits)\n4. Cannot fabricate, infer, or speculate on rewards data\n5. Cannot manage, transfer, or redeem rewards points",
    "1. Redeem my rewards points for a purchase\n2. Transfer my rewards points to another account\n3. Change my rewards redemption preference\n4. Enroll in the Shop with Points program\n5. Apply my rewards points to my current order\n6. Request a cash redemption of my rewards points\n7. Change the rewards program associated with my card\n8. Set up automatic rewards redemption for my card\n9. Transfer my Amex points to airline miles\n10. Request a statement credit using my rewards points\n11. Change the rewards earning rate on my card\n12. Enroll my card in a bonus rewards program\n13. Apply my rewards points as a payment method\n14. Request a gift card using my rewards points\n15. Change my rewards program tier\n16. Set up a rewards points expiry notification\n17. Transfer rewards points from one card to another\n18. Request a rewards points bonus for my card\n19. Change the rewards currency for my card\n20. Set up a minimum rewards balance alert"
  ],
  [
    "Payments & Cards",
    "search_payment_transactions (old version)",
    "Launch",
    "READ",
    "Retrieves and explains a customer's payment transactions (charges). Use when the customer points at charge evidence \u2014 a charge or debit on a card/bank statement, a statement descriptor, a dollar amount, a payment reference id, or 'why did Amazon charge me'. Covers unrecognized, unexpected, duplicate, or wrong-amount charges.",
    "1. Show me my recent charges\n2. Why did Amazon charge me?\n3. I have an unrecognized charge of $30 on my account\n4. I have a charge for $4.18 from Amazon, what for?\n5. Show me the last transactions on my card ending in 3506\n6. Why was I charged twice for the same order?\n7. I see a AMZN MKTP US charge on my statement \u2014 what is it?\n8. What is this charge with reference XH4364643?\n9. I have a fraud charge on my account from Amazon\n10. Amazon charged a wrong amount for my last order\n11. I see a charge for $23.2X \u2014 what is it?\n12. What is the AMZN MKTP charge on my card ending in 4045?\n13. Show me charges on my Visa card ending in 0991\n14. Was this charge made on a shared card?\n15. Show me all unrecognized charges from last month\n16. I have some unexpected charges from Amazon this week\n17. Something looks off with my billing",
    "1. Cannot retrieve wallet or card management details (use get_available_payment_methods)\n2. Cannot retrieve BCA/Pay By Invoice balances, invoices, invoice payments, or credit memos (use pay_by_invoice tools)\n3. Cannot retrieve declined or cancelled payment transactions\n4. Cannot assert whether a charge is legitimate or fraudulent\n5. Cannot retrieve more than 30 transactions per call (page size is fixed at 30)",
    "1. Add a new credit card to my account\n2. Remove a payment method from my wallet\n3. Dispute a charge on my Business Credit Account\n4. Make a payment for my outstanding invoices\n5. Change the default payment method for my account\n6. Apply a credit memo to my outstanding invoices\n7. Set up autopay for my Business Credit Account\n8. Request a refund for a declined payment\n9. Change the billing address for my card\n10. Cancel a pending payment on my account\n11. Apply my rewards points to a charge on my account\n12. Request a chargeback for a fraudulent transaction\n13. Change the payment method for a pending order\n14. Set up a payment plan for my outstanding charges\n15. Request a statement of all charges for my account\n16. Change the credit limit on my card\n17. Apply a promotional credit to my account\n18. Cancel a scheduled payment on my account\n19. Request a copy of my payment statement\n20. Change the payment due date for my account"
  ],
  [
    "Payments & Cards",
    "search_payment_transactions_v2 (new version)",
    "Launch",
    "READ",
    "Same as search_payment_transactions but uses PaymentTransactionsMapperV2. (T2 variant of same weblab).",
    "1. Show me my recent charges\n2. Why did Amazon charge me?\n3. I have an unrecognized charge of $30 on my account\n4. Why was I charged twice for the same order?\n5. I see a AMZN MKTP US charge on my statement \u2014 what is it?",
    "1. Cannot retrieve wallet or card management details (use get_available_payment_methods) 2. Cannot retrieve BCA/Pay By Invoice balances, invoices, invoice payments, or credit memos 3. Cannot retrieve declined or cancelled payment transactions 4. Cannot assert whether a charge is legitimate or fraudulent 5. Cannot retrieve more than 30 transactions per call",
    "1. Add a new credit card to my account 2. Remove a payment method from my wallet 3. Dispute a charge on my Business Credit Account"
  ],
  [
    "Order Management",
    "get_orders_info (new version)",
    "Launch",
    "READ",
    "Retrieve multiple or single order related information including order IDs, status, item details, tracking, returns, refunds, and cancellations. Returns up to 3 most relevant/recent matching orders. (CloudAuth version \u2014 weblab T1)",
    "1. Show me my recent orders\n2. Find order 112-7127919-4150610\n3. Search for laptop orders\n4. What's the status of my order?\n5. Check return status\n6. Search by PO number\n7. Where is my order?\n8. Track my shipment\n9. Show me cancelled orders\n10. When will my order be delivered?\n11. Show me orders placed this week\n12. Find orders for charging cable\n13. What is the shipping address for my order?\n14. Check refund status for my order\n15. Show me orders arriving this week\n16. Find my order by ASIN B0BWF9XDK2\n17. What items are in my order 112-7127919-4150610?\n18. What is the PO number for order 112-7127919-4150610?",
    "1. Cannot modify, cancel, or update orders already placed\n2. Cannot apply price revisions, quantity modifications, discount applications, or shipping speed changes\n3. Cannot handle bulk document downloads (invoices, credit memos, purchase orders)\n4. Cannot access payments, account balances, financial reports, or savings programs\n5. Cannot return more than 3 most relevant/recent matching orders",
    "1. Change the delivery address on my order\n2. Update the quantity of items in my order\n3. Apply a discount code to my order\n4. Change the shipping speed for my order\n5. Update the payment method for my order\n6. Add an item to my existing order\n7. Remove an item from my order\n8. Change the seller for an item in my order\n9. Apply a coupon to my order\n10. Update the PO number on my order after placement\n11. Change the invoice details for my order\n12. Negotiate a custom price for my order\n13. Change the shipping carrier for my order\n14. Update the delivery instructions for my order\n15. Add a gift message to my order\n16. Change the billing address for my order\n17. Split my order into multiple shipments\n18. Combine two orders into one shipment\n19. Change the order priority for my order\n20. Update the cost center on my order after placement"
  ],
  [
    "Order Management",
    "get_orders_information (old version)",
    "Launch",
    "READ",
    "Retrieve multiple or single order related information including order IDs, status, item details, tracking, returns, refunds, and cancellations. Same as get_orders_info but uses API Gateway executor (weblab Control \u2014 C treatment).",
    "1. Show me my recent orders\n2. Find order 112-7127919-4150610\n3. Search for laptop orders\n4. What's the status of my order?\n5. Check return status\n6. Search by PO number\n7. Where is my order?\n8. Track my shipment\n9. Show me cancelled orders\n10. When will my order be delivered?\n11. Show me orders placed this week\n12. Find orders for charging cable\n13. What is the shipping address for my order?\n14. Check refund status for my order\n15. Show me orders arriving this week\n16. Find my order by ASIN B0BWF9XDK2\n17. What items are in my order 112-7127919-4150610?\n18. What is the PO number for order 112-7127919-4150610?",
    "1. Cannot modify, cancel, or update orders already placed\n2. Cannot apply price revisions, quantity modifications, discount applications, or shipping speed changes\n3. Cannot handle bulk document downloads (invoices, credit memos, purchase orders)\n4. Cannot access payments, account balances, financial reports, or savings programs\n5. Cannot return more than 3 most relevant/recent matching orders",
    "1. Change the delivery address on my order\n2. Update the quantity of items in my order\n3. Apply a discount code to my order\n4. Change the shipping speed for my order\n5. Update the payment method for my order\n6. Add an item to my existing order\n7. Remove an item from my order\n8. Change the seller for an item in my order\n9. Apply a coupon to my order\n10. Update the PO number on my order after placement\n11. Change the invoice details for my order\n12. Negotiate a custom price for my order\n13. Change the shipping carrier for my order\n14. Update the delivery instructions for my order\n15. Add a gift message to my order\n16. Change the billing address for my order\n17. Split my order into multiple shipments\n18. Combine two orders into one shipment\n19. Change the order priority for my order\n20. Update the cost center on my order after placement"
  ],
  [
    "Order Management",
    "execute_cancel_action",
    "Launch",
    "WRITE",
    "Cancel a delayed shipment only. Only invoked for verified delayed shipments. Returns whether the cancellation was submitted.",
    "1. Cancel my delayed order\n2. Cancel the delayed shipment",
    "1. Cannot cancel non-delayed orders 2. Cannot be invoked without verified DELAYED context 3. Cannot ask customer for order/shipment identifiers 4. Cannot undo a submitted cancellation 5. Cannot cancel multiple shipments at once",
    "1. Cancel my regular order 2. Cancel an order that hasn't shipped yet 3. Undo my cancellation request"
  ],
  [
    "Order Management",
    "execute_cancel_and_reorder",
    "Launch",
    "WRITE",
    "Cancel a delayed shipment and repurchase its item in one action. Only invoked for verified delayed shipments.",
    "1. Cancel and repurchase my delayed order\n2. Cancel and reorder my delayed shipment",
    "1. Cannot cancel non-delayed orders 2. Cannot be invoked without verified DELAYED context 3. Cannot ask customer for parameters 4. Cannot undo a submitted cancellation 5. Cannot change items or quantities during reorder",
    "1. Cancel and reorder a regular order 2. Cancel my order and buy a different item 3. Undo my cancel and reorder"
  ],
  [
    "Order Management",
    "execute_reorder_action",
    "Launch",
    "WRITE",
    "Repurchase the item from a delayed shipment. Only invoked for verified delayed shipments.",
    "1. Reorder the items from my delayed shipment\n2. Repurchase my delayed order items",
    "1. Cannot reorder non-delayed orders 2. Cannot be invoked without verified DELAYED context 3. Cannot ask customer for parameters 4. Cannot change items or quantities 5. Cannot guarantee new delivery date without checkout",
    "1. Reorder a regular order 2. Reorder and change the quantity 3. Reorder to a different address"
  ],
  [
    "Pay By Invoice (BCA)",
    "get_pay_by_invoice_account_summary",
    "Launch",
    "READ",
    "Get a comprehensive Business Credit Account (BCA) account summary including total due, past due amount, available purchasing limit, unapplied credits and payments, pending charges, and payment terms. Also known as Pay By Invoice (PBI).",
    "1. What is my account balance for my Business Credit Account?\n2. Show me my credit limit for my Business Credit Account\n3. What are my unapplied credits for my BCA account?\n4. How much BCA credit do I have?\n5. Tell me my available credit\n6. What is my total amount due for my BCA?\n7. How much is past due on my Business Credit Account?\n8. What is my available purchasing limit for my BCA?\n9. How much in pending charges do I have on my BCA?\n10. What are my unapplied payments on my Business Credit Account?\n11. What are my payment terms for my BCA?\n12. How much credit do I have left on my Pay By Invoice account?\n13. What is my current due amount on my BCA?\n14. How much in pending refunds do I have on my BCA?\n15. What is my total unapplied funds balance?\n16. Is my Business Credit Account in good standing?\n17. What is my purchasing limit for my Pay By Invoice account?\n18. How much of my BCA credit has been used?\n19. What is my net-30 balance on my Business Credit Account?\n20. Show me the account summary for my Pay By Invoice account",
    "1. Cannot retrieve individual order refund status\n2. Cannot retrieve specific invoices or overdue invoice details (use get_pay_by_invoice_transactions)\n3. Cannot retrieve individual payments or transactions (use get_pay_by_invoice_transactions)\n4. Cannot make payments or modify account settings\n5. Cannot access accounts outside US, DE, or UK marketplaces",
    "1. Make a payment on my Business Credit Account\n2. Increase my BCA credit limit\n3. Set up autopay for my Business Credit Account\n4. Dispute a charge on my BCA\n5. Apply a credit memo to my outstanding invoices\n6. Request a disbursement of my unapplied funds\n7. Change my payment terms from Net-30 to Net-60\n8. Close my Business Credit Account\n9. Add a new legal entity to my BCA\n10. Update my billing address for my BCA\n11. Change the primary contact for my BCA\n12. Request a credit limit review for my BCA\n13. Apply an unapplied payment to a specific invoice\n14. Set up a payment schedule for my BCA\n15. Change the bank account linked to my BCA\n16. Request a statement for my BCA\n17. Update the payment method for my BCA\n18. Cancel a pending payment on my BCA\n19. Change the payment due date for my BCA\n20. Request an extension on my payment terms"
  ],
  [
    "Pay By Invoice (BCA)",
    "get_pay_by_invoice_payment_allocation",
    "Launch",
    "READ",
    "Get payment allocation details showing which invoices and credit memos were applied to a specific payment. Use when the customer asks about payment breakdown, what a payment covered, or which invoices were paid by a specific payment.",
    "1. Show me what payment covered IA96876746\n2. What invoices were paid by my recent payment?\n3. Break down payment allocation for payment ID xyz123\n4. Which invoices did this payment apply to?\n5. Show me the payment breakdown\n6. What credit memos were applied to this payment?\n7. How was my payment allocated across invoices?\n8. Which invoices were covered by payment ID IA96876746?\n9. What is the open balance remaining on this payment?\n10. How much of this payment was applied to invoices?\n11. What is the total amount of this payment?\n12. Which invoices were cleared by this payment?\n13. What is the status of the invoices paid by this payment?\n14. How many invoices were covered by this payment?\n15. What PO numbers are associated with the invoices paid by this payment?\n16. Was this payment fully allocated or is there an open balance?\n17. What transactions were applied to payment ID xyz123?\n18. How was my most recent payment distributed across outstanding invoices?",
    "1. Cannot retrieve overall account balance or summary (use get_pay_by_invoice_account_summary)\n2. Cannot retrieve transaction listings (use get_pay_by_invoice_transactions)\n3. Cannot make or modify payments\n4. Cannot retrieve allocation details without a payment_id\n5. Cannot access data outside the permitted customer's account",
    "1. Apply this payment to a specific invoice\n2. Change the allocation of this payment to different invoices\n3. Remove the allocation of this payment from an invoice\n4. Reallocate this payment to a different invoice\n5. Apply a credit memo to this payment\n6. Cancel the allocation of this payment\n7. Change the payment amount allocated to invoice 14NH-TYL4-16FN\n8. Apply this payment to my oldest invoice first\n9. Reallocate unapplied funds to a specific invoice\n10. Change the allocation priority for my payments\n11. Apply this payment to multiple invoices at once\n12. Remove a credit memo from this payment allocation\n13. Change the allocation method for my payments\n14. Apply a partial payment to invoice 14NH-TYL4-16FN\n15. Reallocate this payment to clear my past due invoices first\n16. Cancel a pending payment allocation\n17. Change the invoice applied to this payment\n18. Apply this payment to my most recent invoice\n19. Update the payment allocation for my legal entity group\n20. Reallocate this payment to a different legal entity"
  ],
  [
    "Pay By Invoice (BCA)",
    "get_pay_by_invoice_transactions",
    "Launch",
    "READ",
    "Get Business Credit Account (BCA) transactions such as invoice, invoice payments, and credit memo transaction records, optionally filtered by specific transaction numbers. Also known as Pay By Invoice (PBI).",
    "1. List invoice transactions for my business account\n2. Show me the transaction record for invoice 14NH-TYL4-16FN\n3. Show payments needing review\n4. Show past due invoices\n5. Which invoices are past due?\n6. What payments need my immediate attention?\n7. Show me all current invoices\n8. Show me closed invoices from last month\n9. What is the status of transaction IA96876746?\n10. Look up transactions 14NH-TYL4-16FN and IA96876746\n11. Show me unapplied payments\n12. Show me unapplied credit memos\n13. Show me failed payments\n14. Show me processing payments\n15. How many days past due is my oldest invoice?\n16. Show me invoice transactions from January to March 2026\n17. What credit memos do I have on my account?\n18. Show me payments under review\n19. What is the due date for invoice 14NH-TYL4-16FN?",
    "1. Cannot retrieve payment allocation breakdowns (use get_pay_by_invoice_payment_allocation)\n2. Cannot make or modify payments\n3. Cannot retrieve account balance or credit limit (use get_pay_by_invoice_account_summary)\n4. Cannot retrieve data older than the available transaction history\n5. Cannot generate, download, or email transaction reports",
    "1. Make a payment for my outstanding invoices\n2. Apply a credit memo to my invoice 14NH-TYL4-16FN\n3. Dispute invoice 14NH-TYL4-16FN\n4. Request a credit memo for my overpayment\n5. Cancel a pending payment on my BCA\n6. Set up autopay for my Business Credit Account\n7. Apply an unapplied payment to invoice 14NH-TYL4-16FN\n8. Request a refund for invoice 14NH-TYL4-16FN\n9. Change the due date for invoice 14NH-TYL4-16FN\n10. Request an extension on invoice 14NH-TYL4-16FN\n11. Apply a partial payment to my past due invoice\n12. Cancel invoice 14NH-TYL4-16FN\n13. Request a copy of invoice 14NH-TYL4-16FN\n14. Change the PO number on invoice 14NH-TYL4-16FN\n15. Apply my unapplied credit memo to invoice 14NH-TYL4-16FN\n16. Request a payment plan for my past due invoices\n17. Change the billing address on invoice 14NH-TYL4-16FN\n18. Apply a discount to invoice 14NH-TYL4-16FN\n19. Request a statement of account for my BCA\n20. Change the payment method for invoice 14NH-TYL4-16FN"
  ],
  [
    "Pay By Invoice (BCA)",
    "get_bca_configuration",
    "Not Launched",
    "READ",
    "Reads the customer's Business Credit Account (Pay By Invoice) configuration: lifecycle status, invoice settings, and settings page link.",
    "1. Is Pay By Invoice set up for my business?\n2. Show my Pay By Invoice settings\n3. How often do we get invoiced?\n4. Is my organization approved for Pay By Invoice?\n5. What is the invoice frequency for my BCA?",
    "1. Cannot change billing address or invoice email (use change_settings_url) 2. Cannot set up or activate BCA (use setup_bca) 3. Cannot change invoice frequency (use update_bca) 4. Cannot retrieve balance, credit limit, or amounts due (use get_pay_by_invoice_account_summary) 5. Cannot access accounts outside the permitted customer's",
    "1. Change my invoice frequency to weekly 2. Update my billing address for Pay By Invoice 3. Set up Pay By Invoice for my organization"
  ],
  [
    "Pay By Invoice (BCA)",
    "apply_pay_by_invoice_payments",
    "Launch",
    "WRITE",
    "Apply one or more unapplied cash-transfer payments (EFT/Wire/Check) and/or credit memos to open BCA invoices. State-changing WRITE; funds move immediately.",
    "1. Apply $500 to invoice INV-987654321 from payment PMT-123456789\n2. Apply $100 to invoice 4321 and $200 to invoice INV-987654321\n3. Apply credit memo CM-456789123 to invoice INV-987654321",
    "1. Cannot move or reapply a payment that is already applied (use reapply_pay_by_invoice_payments) 2. Cannot look up balances or transactions 3. Cannot be reversed from chat \u2014 contact support to reverse 4. Cannot apply payments without at least one invoice 5. Cannot access accounts outside the permitted customer's",
    "1. Move my payment from invoice A to invoice B 2. Reverse my payment application 3. Show me my unapplied payments"
  ],
  [
    "Pay By Invoice (BCA)",
    "reapply_pay_by_invoice_payments",
    "Launch",
    "WRITE",
    "Reverse the current application of a BCA payment and reapply it to different invoices specified by the customer. State-changing WRITE.",
    "1. Yes, go ahead and reverse and reapply my payment to these invoices\n2. Move payment IA123 from invoice A to invoice B now\n3. Reallocate my payment to the correct invoices\n4. Yes, reapply this payment to invoices X and Y now",
    "1. Cannot apply a payment that has never been applied (use apply_pay_by_invoice_payments) 2. Cannot look up a payment's current allocation 3. Cannot be reversed from chat \u2014 contact support to reverse 4. Cannot reapply without at least one invoice 5. Cannot access accounts outside the permitted customer's",
    "1. Apply a new payment to an invoice 2. Show me my payment allocation 3. Reverse my payment application"
  ],
  [
    "Pay By Invoice (BCA)",
    "setup_bca",
    "Not Launched",
    "WRITE",
    "Sets up (activates) Pay By Invoice for an organization that is approved but not yet configured. Irreversible WRITE.",
    "1. Yes, set up Pay By Invoice for my organization now\n2. Confirmed - activate Pay By Invoice with monthly invoices\n3. Go ahead and set up Pay By Invoice",
    "1. Cannot set up on already-active, suspended, or ineligible accounts 2. Cannot change billing address or invoice email 3. Cannot be reversed from chat 4. Cannot set up without customer confirmation 5. Cannot access accounts outside the permitted customer's",
    "1. Show me my Pay By Invoice settings 2. Change my invoice frequency 3. Deactivate my Pay By Invoice account"
  ],
  [
    "Pay By Invoice (BCA)",
    "update_bca",
    "Not Launched",
    "WRITE",
    "Changes the invoice frequency on an ACTIVE Pay By Invoice (BCA) configuration. Reversible WRITE.",
    "1. Yes, switch my Pay By Invoice invoices to weekly\n2. Confirmed - change our invoice frequency to monthly\n3. Go ahead and update the invoice frequency",
    "1. Cannot change billing address or invoice email (use change_settings_url) 2. Cannot set up a new BCA (use setup_bca) 3. Cannot update non-ACTIVE accounts 4. Cannot accept HOURLY as a frequency on update 5. Cannot access accounts outside the permitted customer's",
    "1. Update my billing address for Pay By Invoice 2. Set up Pay By Invoice for my organization 3. Cancel my Pay By Invoice account"
  ],
  [
    "Pay By Invoice (BCA)",
    "ConfirmPayByInvoicePaymentAllocation",
    "Launch",
    "WRITE",
    "Confirms a BCA (Pay By Invoice) payment allocation by marking the allocation already proposed for a cash-transfer payment as verified.",
    "1. Confirm application for this cash transfer\n2. Confirm application for payment\n3. Confirm payment",
    "1. Cannot change which invoices a payment covers 2. Cannot move a payment between invoices 3. Cannot apply an unapplied payment 4. Cannot be reversed from chat \u2014 contact support to change 5. Cannot confirm without a valid payment_id",
    "1. Apply my payment to a different invoice 2. Move my payment from invoice A to invoice B 3. Show me my payment allocation"
  ],
  [
    "Savings & Recommendations",
    "get_savings_recommendation",
    "Launch",
    "READ",
    "Get savings recommendations for the customer covering quantity discounts, bulk discounts, Subscribe and Save discounts.",
    "1. What are my savings recommendations based on my purchase history?\n2. Can I save more on printer paper?\n3. Show me my potential savings from the last 3 months.\n4. Based on my last 6 months of purchases, where can I save?\n5. What savings can I get looking at my last 12 months of purchase history?\n6. Can I save more on my frequently purchased items?\n7. What quantity discounts can I unlock based on how I buy?\n8. Are there bulk discount opportunities in my recent purchases?\n9. Which of my items qualify for Subscribe & Save savings?\n10. Show me savings recommendations at the business level.\n11. What are the potential savings for my group?\n12. Can you show my savings recommendations at the customer level?\n13. How much could I save on office supplies based on my history?\n14. Where am I overspending and how can I save on it?\n15. Can I save more on laptops I order regularly?\n16. What are my top potential savings opportunities?\n17. Based on my purchase patterns, what discounts am I missing?\n18. Show me quantity discount savings for my organization's purchases.\n19. How much can my group save with Subscribe & Save?\n20. What are my estimated savings if I switch my frequent buys to bulk?",
    "1. Cannot apply or activate savings/discounts directly\n2. Cannot modify pricing or negotiate custom pricing\n3. Cannot retrieve order history or account data independently\n4. Cannot generate savings reports or download recommendations\n5. Cannot provide savings recommendations for specific products or ASINs",
    "Apply a quantity discount to my current order\nEnroll me in Subscribe and Save for my frequent items\nApply a bulk discount to my cart\nSet up automatic reordering to save on my top items\nActivate the savings recommendation on my account\nHow much have I saved last year?\nHow much have I saved so far this year?\nWhat are my total savings to date?\nHow much did I save last month with Subscribe and Save?\nHow much has my organization saved this year?"
  ],
  [
    "Spend Anomaly",
    "get_spend_anomaly_recommendations",
    "Launch",
    "READ",
    "Get policy recommendations to PREVENT future spend anomalies. Use when user asks about preventing anomalies, setting up policies, restricting categories/items, or what policies to create based on flagged purchases.",
    "1. What recommendations do I have?\n2. How can I prevent unusual purchases?\n3. What policies should I set up?\n4. What categories should I restrict?\n5. How do I stop repeat purchases?\n6. What actions can I take on my flagged purchases?\n7. What policy should I create to prevent unusual category purchases?\n8. How can I restrict abnormal repurchases?\n9. What spend limit adjustments are recommended for my buyers?\n10. What group spend limit changes are suggested?\n11. How can I add shared addresses to prevent anomalies?\n12. What is the recommended policy for my flagged purchases?\n13. What UNSPSC categories should I restrict based on anomalies?\n14. What keyword restrictions are recommended for my account?\n15. How can I prevent split purchases in my organization?\n16. What is the recommended action for my excessive daily spend anomaly?\n17. How can I adjust buyer spend limits based on anomaly data?\n18. What policies are suggested based on my confirmed unusual purchases?",
    "1. Cannot view or list unusual purchases (use get_spend_anomaly_reviews)\n2. Cannot create policies directly \u2014 only provides paths to create them\n3. Cannot generate recommendations if no anomalies have been confirmed as Unusual\n4. Cannot provide savings, discount, or pricing recommendations\n5. Cannot access anomaly data older than 90 days",
    "1. Mark this purchase as unusual in the anomaly dashboard\n2. Dismiss this spend anomaly from my dashboard\n3. Approve this flagged purchase as normal\n4. Create the recommended policy directly from this tool\n5. Remove this anomaly from my review queue\n6. Change the anomaly detection sensitivity for my account\n7. Disable spend anomaly monitoring for my group\n8. Mark all pending anomalies as normal at once\n10. Change the anomaly review status for this purchase\n11. Approve all flagged purchases from last week\n12. Dismiss all anomaly recommendations for my account\n13. Update the anomaly detection rules for my group\n14. Change the flagging threshold for excessive daily spend\n15. Disable split purchase detection for my account\n16. Mark this purchase as unusual and create a policy automatically\n17. Remove all dismissed anomalies from my dashboard\n18. Change the anomaly notification settings for my account\n19. Approve the flagged purchase for buyer john@company.com\n20. Disable nonstandard address anomaly detection for my group"
  ],
  [
    "Spend Anomaly",
    "get_spend_anomaly_reviews",
    "Launch",
    "READ",
    "VIEW spend anomalies or unusual orders/purchases for a business. Use when the user asks to view, see, check, or list flagged purchases, unusual spending, spending anomalies, suspicious transactions, split purchases. Defaults to last 30 days, max 90 days.",
    "1. Show me unusual spending\n2. What anomalies do I have?\n3. Are there any flagged purchases?\n4. Show me split purchases\n5. Show me flagged purchases from the last 7 days\n6. What unusual purchases were made last month?\n7. Show me all unresolved anomalies\n8. Are there any excessive daily spend anomalies?\n9. Show me unusual category purchases from last week\n10. What anomalies were flagged in the last 30 days?\n11. Show me abnormal repurchases from last quarter\n12. Are there any nonstandard address anomalies?\n13. Show me all anomalies marked as unusual\n14. How many flagged purchases do I have this month?\n15. Show me anomalies for buyer john@company.com\n16. What is the total amount of flagged spend this month?\n17. Show me anomalies from my engineering group\n18. How many split purchases were detected last week?\n19. Show me week-over-week anomaly trends for the last 2 weeks\n20. What is the breakdown of anomalies by type for last month?",
    "1. Cannot generate or suggest policy recommendations (use get_spend_anomaly_recommendations)\n2. Cannot access anomaly data older than 90 days\n3. Cannot mark or confirm anomalies as Unusual or Normal\n4. Cannot retrieve data for a specific buyer directly \u2014 must filter from returned results\n5. Cannot retrieve anomaly data for more than 90 days in a single call",
    "1. Mark this purchase as unusual in the anomaly dashboard\n2. Dismiss this spend anomaly from my review queue\n3. Approve this flagged purchase as normal\n4. Create a policy to prevent this type of anomaly\n5. Remove this anomaly from my account\n6. Change the review status of this anomaly to normal\n7. Approve all flagged purchases from last week\n8. Dismiss all unresolved anomalies for my account\n9. Mark all split purchases as unusual\n10. Change the anomaly detection sensitivity for my account\n11. Delete this anomaly from my dashboard\n12. Approve the flagged purchase for buyer john@company.com\n13. Mark all excessive daily spend anomalies as unusual\n14. Dismiss the nonstandard address anomaly for my account\n15. Change the review status for all anomalies from last month\n16. Approve all anomalies from my engineering group\n17. Mark this abnormal repurchase as unusual\n18. Dismiss all anomalies older than 30 days\n19. Change the anomaly status for order 112-7127919-4150610\n20. Approve all flagged purchases under $100"
  ],
  [
    "Integrations & Documentation",
    "read_ab_documentation",
    "Launch",
    "READ",
    "Retrieve the complete content of a specific Amazon Business (AB) customer-facing integration or API document using the documentReference returned by search_ab_documentation. Call after search_ab_documentation when the user needs full text.",
    "1. Get the complete Coupa Punchout integration guide\n2. Show me the full SAP SRM Punchout setup instructions\n3. Open the complete MLE bulk-copy configuration guide\n4. Read the full cXML e-invoicing integration guide for the EU\n5. Show me the complete Ariba Punchout setup instructions\n6. Get the full Workday Punchout integration guide\n7. Show me the complete Oracle Fusion Punchout setup\n8. Get the full NetSuite Punchout integration guide\n9. Show me the complete Microsoft Dynamics 365 Punchout guide\n10. Get the full ServiceNow Punchout integration guide\n11. Show me the complete MLE self-serve configuration guide\n12. Get the full cXML e-invoicing guide for the US\n13. Show me the complete eProcurement order confirmation guide\n14. Get the full Jaggaer Punchout integration guide\n15. Show me the complete Basware Punchout setup instructions\n16. Get the full Procurify Punchout integration guide\n17. Show me the complete BirchStreet Punchout guide\n18. Get the full Zycus Punchout integration guide\n19. Show me the complete MLE bulk-copy configuration documentation\n20. Get the full integration identifier mapping guide for legal entities",
    "1. Cannot be called without a documentReference from search_ab_documentation\n2. Cannot retrieve internal or non-customer-facing documentation\n3. Cannot create, update, or delete integration configurations\n4. Cannot retrieve documentation outside the supported platforms (Punchout, MLE, cXML)\n5. Cannot perform live integration testing or validation",
    "1. Search for Punchout integration guides for Coupa\n2. Configure my Coupa Punchout integration automatically\n3. Test my cXML integration connection\n4. Set up my Punchout integration directly from this tool\n5. Update my MLE configuration automatically\n6. Create a new Punchout connection for my account\n7. Delete my existing Punchout configuration\n8. Activate my cXML e-invoicing integration\n9. Update my integration identifier mapping\n10. Configure my eProcurement order confirmation automatically\n11. Test my Ariba Punchout connection\n12. Set up my SAP SRM integration automatically\n13. Create a new legal entity mapping for my integration\n14. Delete my existing MLE configuration\n15. Activate my Workday Punchout integration\n16. Update my Oracle Fusion integration settings\n17. Configure my NetSuite Punchout automatically\n18. Test my Microsoft Dynamics 365 integration\n19. Set up my ServiceNow Punchout automatically\n20. Create a new cXML e-invoicing connection for my account"
  ],
  [
    "Integrations & Documentation",
    "search_ab_documentation",
    "Launch",
    "READ",
    "Search Amazon Business (AB) customer-facing integration and API documentation for procurement setup guides, self-serve configuration, and API references. Covers Punchout guides for 40 platforms, MLE configuration, and cXML e-invoicing.",
    "1. How do I set up Punchout with Coupa?\n2. What are the steps to configure Ariba Punchout integration?\n3. How to connect Amazon Business to Workday?\n4. How to map integration identifiers to legal entities?\n5. How to Set up cXML e-invoicing for Amazon Business?\n6. How do I configure SAP SRM Punchout?\n7. What are the prerequisites for Oracle Fusion Punchout?\n8. How do I set up NetSuite Punchout with Amazon Business?\n9. What are the steps to configure Microsoft Dynamics 365 Punchout?\n10. How do I integrate ServiceNow with Amazon Business?\n11. What is the MLE self-serve configuration process?\n12. How do I set up cXML e-invoicing for the US?\n13. What are the steps to configure eProcurement order confirmation?\n14. How do I set up Jaggaer Punchout with Amazon Business?\n15. What are the prerequisites for Basware Punchout integration?\n16. How do I configure Procurify Punchout?\n17. What are the steps to set up BirchStreet Punchout?\n18. How do I integrate Zycus with Amazon Business?\n19. What is the MLE bulk-copy configuration process?\n20. How do I onboard my ERP system to Amazon Business?",
    "1. Cannot retrieve full document content \u2014 only returns chunks (use read_ab_documentation for full content)\n2. Cannot retrieve internal or non-customer-facing documentation\n3. Cannot create, update, or delete integration configurations\n4. Cannot retrieve documentation outside the supported scope (Punchout, MLE, cXML e-invoicing)\n5. Cannot perform live integration testing or validation",
    "1. Configure my Coupa Punchout integration automatically\n2. Test my cXML integration connection\n3. Set up my Punchout integration directly from this tool\n4. Update my MLE configuration automatically\n5. Create a new Punchout connection for my account\n6. Delete my existing Punchout configuration\n7. Activate my cXML e-invoicing integration\n8. Update my integration identifier mapping\n9. Configure my eProcurement order confirmation automatically\n10. Test my Ariba Punchout connection\n11. Set up my SAP SRM integration automatically\n12. Create a new legal entity mapping for my integration\n13. Delete my existing MLE configuration\n14. Activate my Workday Punchout integration\n15. Update my Oracle Fusion integration settings\n16. Configure my NetSuite Punchout automatically\n17. Test my Microsoft Dynamics 365 integration\n18. Set up my ServiceNow Punchout automatically\n19. Create a new cXML e-invoicing connection for my account\n20. Delete my existing integration identifier mapping"
  ],
  [
    "Analytics & Reporting",
    "aggregate_purchasing_data",
    "Launch",
    "READ",
    "Computes aggregate metrics over purchasing data \u2014 totals, counts, averages, breakdowns, and trends (last ~2 yrs). Use for total/average spend, order/return/unit counts, savings & promotion totals. AGGREGATE Only \u2014 not for listing individual records.",
    "1. What is my total spend in Q1 2025?\n2. What is my spend by UNSPSC Segment?\n3. How many orders have I placed between Jan 1 and Jan 31, 2025?\n4. How has my spend changed month over month from Feb to April?\n5. Analyze cost savings by savings type (bp/qp/cp)\n6. Who are my top spending users?\n7. What is my total spend in the last 6 months?\n8. Top 5 UNSPSC Families by quantity ordered\n9. What is the spend on items marked as preferred?\n10. How much was spent towards small businesses?\n11. How has refund volume changed month over month?\n12. How many orders were cancelled over 12 months time period?\n13. What is average order value trend over last 6 months?\n14. Show me aggregated spend by approver\n15. What is our spend by seller?\n16. Did I have any spends towards products promoting sustainability?\n17. Total spend by payment instrument type in may month\n18. How many of my purchases were tax exempt?\n19. Top 10 commodities by spend in Q1\n20. Year over year spend comparison 2025 and 2026",
    "1. Cannot list or find individual records (e.g. show all returned items)\n2. Cannot generate, download, or email reports\n3. Cannot look up specific orders or charges\n4. Cannot perform record-level lookups regardless of time period\n5. Cannot run more than one aggregate query per call",
    "Download my spend breakdown by UNSPSC Segment as a report\nEmail me my month-over-month spend trend\nExport my top 5 spenders report to CSV\nSchedule a weekly savings summary to my inbox\nGenerate a compliance adherence report for my account group\nShare my responsible purchasing spend report with my team\nSend my tax exemption summary to my finance team\nCreate an alert when small business spend drops below 10%\nExport my refund volume trend for last 6 months\nSet a savings target for Business Price discounts\nGenerate a PDF of my UNSPSC segment spend breakdown\nSubscribe me to a monthly sustainability spend digest\nExport my policy adherence data for Q1 2025\nSend my top sellers report to my procurement team\nSchedule a quarterly spend by payment method report\nCreate a budget threshold for my account group spend\nExport cancelled order counts by quarter to Excel\nEmail my average order value trend to my manager\nSet up an alert when tax-exempt orders reach a threshold\nGenerate a year-over-year spend comparison report"
  ],
  [
    "Analytics & Reporting",
    "lookup_statement_charge",
    "Launch",
    "READ",
    "Identify a specific, unrecognized charge on a card or bank statement and return the individual charge record plus a summary of what it was for. Use when the user wants to find, match, or identify a specific charge by transaction date, amount, payment reference, or charge identifier.",
    "1. What is this $84.20 charge on my card from May 3?\n2. I don't recognize a $212.50 charge on April 12 \u2014 what was it for?\n3. Find the charge for payment reference 1Z-4471\n4. Match this charge on my statement to an order\n5. What charges hit my Visa last month?\n6. What is this $45.00 charge from Amazon on my statement?\n7. I see an unrecognized charge of $120 from April \u2014 what was it?\n8. Find the charge with reference ANDLX1289 on my statement\n9. What order is linked to this $67.50 charge?\n10. I have a charge of $23.2X on my card \u2014 what is it?\n11. What is this charge from AMZN MKTP US on my bank statement?\n12. Find the charge for payment reference ABX4L29\n13. What items were purchased in this $150 charge?\n14. I see a charge of around $50 from last week \u2014 what was it for?\n15. What order is associated with this charge on my Visa ending in 4829?\n16. Find the charge from March 15th for approximately $89\n17. What is this $34.99 charge on my corporate card?\n18. I have an unrecognized charge from Amazon on April 20th\n19. What purchase is linked to charge reference 1Z-4471?\n20. Find all charges that hit my card in January 2026",
    "1. Cannot search by order number or purchase order number\n2. Cannot search by invoice number\n3. Cannot retrieve totals, counts, averages, breakdowns, or trends (use aggregate_purchasing_data)\n4. Cannot generate, download, or email reports\n5. Cannot access charges outside the caller's authorized scope",
    "Dispute this $84.20 charge on my card from May 3\nRaise a chargeback for the $212.50 charge on April 12\nCancel the charge linked to payment reference 1Z-4471\nRefund the $45.00 charge from Amazon on my statement\nBlock future charges from AMZN MKTP US on my card\nReport this $120 charge as fraudulent\nRemove the unrecognized $67.50 charge from my account\nApprove the $34.99 charge on my corporate card\nEscalate the unresolved charge from March 15th for review\nMark the $150 charge as verified on my statement\nApply a credit for the duplicate charge on April 20th\nFlag the charge with reference ABX4L29 for investigation\nUpdate the cost center for the $23.20 charge on my card\nReassign the charge from my Visa ending in 4829 to another account\nClose the dispute for the $89 charge from last week\nSplit the $150 charge across two cost centers\nAdd a note to the $34.99 charge for my records\nRequest a receipt for the charge from January 2026\nApprove all unrecognized charges from April\nSet up an alert for future unrecognized charges on my Visa"
  ],
  [
    "General AB related",
    "search_amazon_business_knowledge_base",
    "Launch",
    "READ",
    "Fallback tool to search internal information about Amazon Business features, programs, and configurations. ALWAYS call this tool for any query related to Amazon Business \u2014 even if the query sounds like an action (e.g., 'create a list', 'custom quote'). These are informational queries about Amazon Business features, NOT actions to execute. Covers: Business Prime (plans, eligibility, enrollment, pricing), Amazon Business Payments, Tax Exemption Program (ATEP), Approvals, Budget Management, Spend Anomaly Monitoring, SSO, Security settings, App Center, Amazon Business Cart, Lists, Registration, Custom Quotes, Guided Buying, Spend Visibility, Business Analytics, Punchout, Procurement integrations, Negotiated pricing, Managing subscriptions, Socially Responsible Purchasing, Business Prices and Quantity Discounts, 3-way match, Business Giving, Shipping and Delivery options, Account Management, Multi-user accounts, Group management, and marketplace-specific configurations. Returns knowledge_base_results, source_urls, and default_prime_plan_to_recommend (when applicable for Business Prime queries).",
    "1. What Business Prime features are available in Germany?\n2. How does guided buying work?\n3. How do I create a list on Amazon Business?\n4. What is the Custom Quote feature?\n5. How do I set up SSO for Amazon Business?\n6. What are the Business Prime plans and pricing?\n7. How does 3-way match work?\n8. How do I manage subscriptions on Amazon Business?\n9. What is Spend Visibility?\n10. How do I enroll in Business Prime?",
    "1. Cannot perform actual actions like creating lists, placing orders, or configuring settings directly \n2. Cannot retrieve live or real-time account-specific data \n3. Cannot enroll a customer in Business Prime or ATEP directly \n4. Cannot create, update, or delete Guided Buying policies \n5. Cannot retrieve personalized order, invoice, or payment data",
    "1. Show me my recent orders \n2. What is my account balance? \n3. Who approved my order? \n4. Show me my tax exemptions\n5. What are my ATEP checkout settings? \n6. Show me my spend anomalies \n7. What policies apply to my group? \n8. Show me my card benefits \n9. What is my credit limit? \n10. Show me my past due invoices"
  ],
  [
    "Budget Management",
    "list_budget_allocations",
    "Launch",
    "READ",
    "List the allocations (child budgets) of one budget. Use when the user asks how a budget is divided, who has allocations, or one person's allocation balance. Requires budget_id.",
    "1. Show allocations for this budget\n2. Which members have allocations on my budget?\n3. Which allocations are low on funds?\n4. How is my budget divided among team members?\n5. What is the remaining balance on my allocation?",
    "1. Cannot create or modify budget allocations 2. Cannot retrieve budget overview without a budget_id (use get_budget_overview) 3. Cannot retrieve more than 5 rows at a time 4. Cannot access budgets outside the permitted customer's account 5. Cannot generate or download allocation reports",
    "1. Create a new budget allocation for my team 2. Delete a budget allocation 3. Change the allocation amount for a team member"
  ],
  [
    "Budget Management",
    "get_budget_overview",
    "Launch",
    "READ",
    "View a group's budgets, or the user's own budget allocation when they cannot manage the group's budgets. Use when the user asks which budgets a group has, which are active/inactive/expired, how much is left or spent, or for details of one budget.",
    "1. Show me all active budgets in my group\n2. How much is left in my Classroom Supplies budget?\n3. How many budgets does my group have?\n4. Show expired budgets\n5. Which budgets are running low on funds?",
    "1. Cannot create, update, or delete budgets 2. Cannot list budget allocations (use list_budget_allocations) 3. Cannot access budgets outside the permitted customer's account 4. Cannot return more than 5 rows at a time 5. Cannot generate or download budget reports",
    "1. Create a new budget for my group 2. Delete this budget 3. Change the budget amount for my group"
  ],
  [
    "System",
    "get_current_time",
    "Launch",
    "READ",
    "Get the current system time as an ISO 8601 timestamp. A lightweight system utility tool used internally by the agent to determine the current date and time in UTC. Useful when the agent needs to calculate relative dates, check expiry timelines, or timestamp any time-sensitive operations. Returns current UTC time in ISO 8601 format (e.g., 2026-07-08T10:30:00+00:00).",
    "1. What is the current time?\n2. What is today's date?\n3. (Used internally by agent for time-sensitive calculations)",
    "",
    ""
  ],
  [
    "Order Management",
    "get_order_action_info",
    "Launch",
    "API",
    "Retrieve the data an execute_* tool needs for a delayed-shipment action: order and shipment identifiers, eligible actions, item details, and price comparison. Internal/system use only.",
    "(Internal/system use \u2014 not customer-facing)",
    "1. Cannot be invoked without verified DELAYED context 2. Cannot ask customer for parameters 3. Cannot be reused across turns (single use only) 4. Cannot support non-delayed order contexts 5. Cannot return data for non-delayed shipments",
    "1. Show me my order details 2. What is the status of my order? 3. Track my shipment"
  ],
  [
    "Pay By Invoice (BCA)",
    "preview_apply_pay_by_invoice_payments",
    "Launch",
    "API",
    "Validates applying BCA payments/credit memos to invoices WITHOUT moving funds. Pre-execution gate before apply_pay_by_invoice_payments. Runs automatically; not called by the model.",
    "Dry-run: would payment PMT-123 cover invoice INV-456? Validate my payment allocation before committing. Pre-check if these credit memos can settle invoices A and B.",
    "1. Cannot move funds \u2014 validation only 2. Cannot be called directly by the model 3. Cannot replace apply_pay_by_invoice_payments for actual application 4. Cannot validate without at least one funding source 5. Cannot access accounts outside the permitted customer's",
    "1. Apply my payment to invoice INV-456 2. Show me my payment history 3. Make a payment on my BCA"
  ],
  [
    "Pay By Invoice (BCA)",
    "preview_reapply_pay_by_invoice_payments",
    "Launch",
    "API",
    "Validates a BCA payment reapplication without moving funds. Runs automatically before the reapply confirmation card. Not called by the model.",
    "(System/internal use \u2014 not customer-facing)",
    "1. Cannot move funds \u2014 validation only 2. Cannot be called directly by the model 3. Cannot replace reapply_pay_by_invoice_payments for actual reapplication 4. Cannot validate without at least one payment and invoice 5. Cannot access accounts outside the permitted customer's",
    "1. Reapply my payment to invoice INV-456 2. Show me my payment allocation 3. Move my payment from invoice A to invoice B"
  ],
  [
    "Pay By Invoice (BCA)",
    "preview_update_bca",
    "Not Launched",
    "API",
    "Preview a change to the invoice frequency of an ACTIVE BCA configuration. Makes NO changes. Pre-execution step before update_bca confirmation card. Not called by the model.",
    "(System/internal use \u2014 not customer-facing)",
    "1. Cannot change invoice frequency \u2014 preview only 2. Cannot be called directly by the model 3. Cannot change billing address or email 4. Cannot preview on non-ACTIVE accounts 5. Cannot access accounts outside the permitted customer's",
    "1. Change my invoice frequency to weekly 2. Update my billing address for Pay By Invoice 3. Set up Pay By Invoice for my organization"
  ],
  [
    "Pay By Invoice (BCA)",
    "preview_setup_bca",
    "Not Launched",
    "API",
    "Preview the activation of an approved-but-not-yet-configured BCA. Makes NO changes. Pre-execution step before setup_bca confirmation card. Not called by the model.",
    "(System/internal use \u2014 not customer-facing)",
    "1. Cannot activate BCA \u2014 preview only 2. Cannot be called directly by the model 3. Cannot change billing address or email 4. Cannot preview on already-active or ineligible accounts 5. Cannot access accounts outside the permitted customer's",
    "1. Set up Pay By Invoice for my organization 2. Change my invoice frequency 3. Update my billing address"
  ]
];

  // Only workbook bytes are downloaded. No Orbit form values or credentials are sent.
  const workbookUrl = 'https://amazon.sharepoint.com/sites/OrbitToolRegistry/Shared%20Documents/Orbit%20Tool%20Registry.xlsx';
  const workbookPath = '/sites/OrbitToolRegistry/Shared Documents/Orbit Tool Registry.xlsx';
  const cacheKey = 'orbit-tool-registry:sharepoint-cache:v1';
  const sourceId = workbookUrl;
  const maxFileBytes = 8 * 1024 * 1024;
  const maxXmlBytes = 32 * 1024 * 1024;
  function validateRegistry(rows) {
    if (!Array.isArray(rows) || !rows.length || rows.length > 10000) throw new Error('The workbook has no tools or exceeds 10,000 rows.');
    for (const row of rows) {
      if (!Array.isArray(row) || row.length !== 8 || row.some(value => typeof value !== 'string') ||
          !row[0].trim() || !row[1].trim() || !['READ', 'WRITE', 'API'].includes(row[3])) {
        throw new Error('A tool row is missing its domain/name or has an unsupported action type.');
      }
    }
    return rows;
  }
  let initialRows = registry;
  let cachedAt = '';
  try {
    const saved = GM_getValue(cacheKey, null);
    if (saved?.source === sourceId && saved.schema === 1 && Number.isFinite(Date.parse(saved.updatedAt))) {
      initialRows = validateRegistry(saved.rows);
      cachedAt = saved.updatedAt;
    }
  } catch { /* The verified bundled copy remains available when cache storage is unavailable. */ }

  async function readWorkbook(buffer) {
    const bytes = new Uint8Array(buffer);
    if (bytes.length < 22 || bytes.length > maxFileBytes || bytes[0] !== 80 || bytes[1] !== 75) {
      throw new Error('SharePoint did not return an XLSX file. Open workbook, sign in, then refresh again.');
    }
    const view = new DataView(buffer);
    const u16 = p => view.getUint16(p, true);
    const u32 = p => view.getUint32(p, true);
    let end = -1;
    for (let p = bytes.length - 22; p >= Math.max(0, bytes.length - 65557); p--) {
      if (u32(p) === 0x06054b50 && p + 22 + u16(p + 20) === bytes.length) { end = p; break; }
    }
    if (end < 0 || u16(end + 4) || u16(end + 6) || u16(end + 8) !== u16(end + 10)) throw new Error('Unsupported or incomplete XLSX archive.');
    const count = u16(end + 10), directorySize = u32(end + 12), directoryStart = u32(end + 16);
    if (count > 2000 || directoryStart + directorySize > end) throw new Error('Unsupported XLSX archive size.');
    const entries = new Map();
    const decoder = new TextDecoder('utf-8', {fatal: true});
    let cursor = directoryStart;
    for (let i = 0; i < count; i++) {
      if (cursor + 46 > directoryStart + directorySize || u32(cursor) !== 0x02014b50) throw new Error('Invalid XLSX directory.');
      const nameLength = u16(cursor + 28), extraLength = u16(cursor + 30), commentLength = u16(cursor + 32);
      const next = cursor + 46 + nameLength + extraLength + commentLength;
      if (next > directoryStart + directorySize) throw new Error('Invalid XLSX entry.');
      const name = decoder.decode(bytes.subarray(cursor + 46, cursor + 46 + nameLength));
      if (entries.has(name)) throw new Error('Duplicate XLSX archive entry.');
      entries.set(name, {flags: u16(cursor + 8), method: u16(cursor + 10), compressed: u32(cursor + 20), size: u32(cursor + 24), offset: u32(cursor + 42)});
      cursor = next;
    }
    let expanded = 0;
    async function xml(name) {
      const entry = entries.get(name);
      if (!entry || entry.flags & 1 || entry.size > maxXmlBytes || entry.offset + 30 > directoryStart || u32(entry.offset) !== 0x04034b50) {
        throw new Error('A required workbook part is missing, protected, or too large.');
      }
      const start = entry.offset + 30 + u16(entry.offset + 26) + u16(entry.offset + 28);
      if (start + entry.compressed > directoryStart || ![0, 8].includes(entry.method)) throw new Error('Unsupported XLSX compression.');
      const compressed = bytes.subarray(start, start + entry.compressed);
      let output;
      if (entry.method === 0) {
        output = compressed;
        expanded += output.length;
      } else {
        if (typeof DecompressionStream === 'undefined') throw new Error('Workbook refresh needs a current Chrome or Edge browser.');
        const stream = new Blob([compressed]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
        const reader = stream.getReader(), chunks = [];
        let length = 0;
        try {
          while (true) {
            const part = await reader.read();
            if (part.done) break;
            length += part.value.length;
            expanded += part.value.length;
            if (length > entry.size || expanded > maxXmlBytes) throw new Error('Workbook XML exceeds the size limit.');
            chunks.push(part.value);
          }
        } finally { await reader.cancel().catch(() => {}); }
        output = new Uint8Array(length);
        let p = 0;
        for (const chunk of chunks) { output.set(chunk, p); p += chunk.length; }
      }
      if (output.length !== entry.size || expanded > maxXmlBytes) throw new Error('Incomplete or oversized workbook XML.');
      const text = decoder.decode(output);
      if (/<!DOCTYPE|<!ENTITY/i.test(text)) throw new Error('Unsupported workbook XML declarations.');
      const doc = new DOMParser().parseFromString(text, 'application/xml');
      if (doc.getElementsByTagName('parsererror').length) throw new Error('Invalid workbook XML.');
      return doc;
    }
    const mainNS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const relNS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const elements = (parent, tag) => [...parent.getElementsByTagNameNS(mainNS, tag)];
    function richText(parent) {
      return [...parent.children].map(child => child.localName === 't' ? child.textContent :
        child.localName === 'r' ? [...child.children].filter(t => t.localName === 't').map(t => t.textContent).join('') : '').join('');
    }
    const workbook = await xml('xl/workbook.xml');
    const relationships = await xml('xl/_rels/workbook.xml.rels');
    const links = new Map([...relationships.getElementsByTagNameNS(relNS, 'Relationship')].map(rel => [rel.getAttribute('Id'), rel]));
    function partPath(rel) {
      if (!rel || rel.getAttribute('TargetMode') === 'External') throw new Error('Unsupported workbook relationship.');
      const url = new URL(rel.getAttribute('Target'), 'https://xlsx.invalid/xl/workbook.xml');
      if (url.origin !== 'https://xlsx.invalid' || !url.pathname.startsWith('/xl/') || url.search || url.hash) throw new Error('Invalid workbook part path.');
      return decodeURIComponent(url.pathname.slice(1));
    }
    const stringRel = [...links.values()].find(rel => /\/sharedStrings$/.test(rel.getAttribute('Type')));
    const strings = stringRel ? elements(await xml(partPath(stringRel)), 'si').map(richText) : [];
    const sheets = elements(workbook, 'sheet');
    const rows = [];
    for (const expected of ['tools', 'api tools']) {
      const matches = sheets.filter(sheet => sheet.getAttribute('name').trim().toLowerCase() === expected);
      if (matches.length !== 1) throw new Error('Keep both workbook tabs named Tools and API Tools.');
      const id = matches[0].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const sheet = await xml(partPath(links.get(id)));
      let columns = null;
      const before = rows.length;
      for (const row of elements(sheet, 'row')) {
        const cells = new Map();
        for (const cell of [...row.children].filter(c => c.localName === 'c')) {
          const column = (cell.getAttribute('r') || '').match(/^[A-Z]+/)?.[0];
          if (!column) throw new Error('Unsupported workbook cell reference.');
          const type = cell.getAttribute('t');
          const children = [...cell.children];
          const valueNode = children.find(c => c.localName === 'v');
          if (type === 'e' || (children.some(c => c.localName === 'f') && !valueNode)) {
            throw new Error(`Invalid or uncalculated cell on ${expected === 'tools' ? 'Tools' : 'API Tools'}, row ${row.getAttribute('r') || '?'}.`);
          }
          const raw = valueNode?.textContent || '';
          let value = type === 'inlineStr' ? richText([...cell.children].find(c => c.localName === 'is') || cell) : raw;
          if (type === 's') {
            if (!/^\d+$/.test(raw) || Number(raw) >= strings.length) throw new Error('Invalid workbook text reference.');
            value = strings[Number(raw)];
          }
          cells.set(column, value.trim());
        }
        if (![...cells.values()].some(Boolean)) continue;
        if (!columns) {
          const required = ['domain', 'tool name', 'launch status', 'action type', 'description', 'example queries', 'cannot do', 'non-example queries'];
          columns = new Map();
          for (const [column, text] of cells) {
            const field = text.toLowerCase().replace(/\s+/g, ' ');
            if (required.includes(field) && columns.has(field)) throw new Error(`Duplicate ${field} column on ${expected === 'tools' ? 'Tools' : 'API Tools'}.`);
            columns.set(field, column);
          }
          for (const field of required) {
            if (!columns.has(field)) throw new Error(`Missing ${field} column on ${expected === 'tools' ? 'Tools' : 'API Tools'}.`);
          }
          continue;
        }
        const get = field => cells.get(columns.get(field)) || '';
        // Ignore numbered blank/template rows, but never silently drop a partially filled tool.
        if (!['domain', 'tool name', 'launch status', 'action type', 'description', 'example queries', 'cannot do', 'non-example queries'].some(field => get(field))) continue;
        const action = expected === 'api tools' ? 'API' : get('action type').toUpperCase();
        if (!get('domain') || !get('tool name') || !['READ', 'WRITE', 'API'].includes(action)) {
          throw new Error(`Check domain, tool name and action type on ${expected === 'tools' ? 'Tools' : 'API Tools'}, row ${row.getAttribute('r') || '?'}.`);
        }
        rows.push([get('domain'), get('tool name'), get('launch status'), action,
          get('description'), get('example queries'), get('cannot do'), get('non-example queries')]);
      }
      if (!columns || rows.length === before) throw new Error(`No tools found on ${expected === 'tools' ? 'Tools' : 'API Tools'}. Last good data retained.`);
    }
    return validateRegistry(rows);
  }

  function downloadWorkbook() {
    const endpoint = new URL('https://amazon.sharepoint.com/sites/OrbitToolRegistry/_api/web/getfilebyserverrelativeurl(\'' + workbookPath.replace(/'/g, "''") + '\')/$value');
    endpoint.searchParams.set('_registryRefresh', String(Date.now()));
    return new Promise((resolve, reject) => {
      GM_xmlhttpRequest({
        method: 'GET', url: endpoint.href, responseType: 'arraybuffer', timeout: 30000,
        anonymous: false, headers: {Accept: 'application/octet-stream'},
        onload: response => {
          if (response.status === 401 || response.status === 403) return reject(new Error('Sign in through Open workbook and check view access, then refresh again.'));
          if (response.status !== 200) return reject(new Error(`SharePoint returned HTTP ${response.status}. Last good data retained.`));
          try {
            if (response.finalUrl && new URL(response.finalUrl).origin !== 'https://amazon.sharepoint.com') throw new Error('Sign in through Open workbook, then refresh again.');
            if (Object.prototype.toString.call(response.response) !== '[object ArrayBuffer]') throw new Error('No workbook bytes received.');
            resolve(response.response);
          } catch (error) { reject(error); }
        },
        onerror: () => reject(new Error('Cannot reach SharePoint. Check the connection and Tampermonkey permission, or sign in through Open workbook.')),
        ontimeout: () => reject(new Error('SharePoint request timed out. Last good data retained.')),
        onabort: () => reject(new Error('Refresh canceled. Last good data retained.')),
      });
    });
  }

  const statuses = ['Launched', 'Not launched'];
  const actionTypes = ['READ', 'WRITE', 'API'];
  const statusName = raw => ({launch: 'Launched', launched: 'Launched', 'not launched': 'Not launched'})[raw.trim().toLowerCase()] || raw.trim() || 'Not specified';
  const fold = value => value.normalize('NFKC').toLowerCase().replace(/[_\s-]+/g, ' ').trim();
  const prepareTools = rows => rows.map(([domain, name, rawStatus, type, description, examples, limits, nonExamples]) => ({
    domain, name, status: statusName(rawStatus), type, description, examples, limits, nonExamples,
    search: fold([domain, name, description, examples].join(' ')),
  }));
  let tools = prepareTools(initialRows);

  function make(tag, text, className) {
    const el = document.createElement(tag);
    if (text) el.textContent = text;
    if (className) el.className = className;
    return el;
  }

  const host = make('div');
  host.id = 'orbit-tool-registry';
  const root = host.attachShadow({ mode: 'open' });
  const css = new CSSStyleSheet();
  css.replaceSync(`
    :host { all: initial; color: #192c42; font: 14px/1.45 "Segoe UI", sans-serif; }
    :host(.beside-updates) { display: inline-block; vertical-align: middle; margin-left: 16px; }
    *, *::before, *::after { box-sizing: border-box; }
    button, input, select { font: inherit; color: inherit; }
    button, select, summary { cursor: pointer; }
    [hidden] { display: none !important; }
    :focus-visible { outline: 2px solid #006bbb; outline-offset: 2px; }
    .launcher { user-select: none; cursor: pointer; position: fixed; z-index: 2147483000; inset: auto auto 16px 16px;
      min-height: 40px; display: flex; align-items: center; gap: 9px; padding: 7px 13px;
      border: 1px solid #245482; border-radius: 9px; background: #172e47;
      color: #f6faff; font-weight: 700; box-shadow: 0 3px 10px #14263833; }
    :host(.beside-updates) .launcher { position: static; }
    .launcher:hover, .launcher[aria-expanded="true"] { background: #244766; }
    .heading.dragging, .heading.dragging .move { cursor: grabbing; }
    .launcher svg { width: 16px; height: 16px; }
    .panel { position: fixed; margin: 0; inset: auto auto 66px 16px; width: min(530px, calc(100% - 32px));
      max-width: none; max-height: min(680px, calc(100dvh - 16px), var(--anchor-room, 680px));
      border: 1px solid #a3b6ca; border-radius: 12px; padding: 0; background: #fdfefe;
      color: #192c42; box-shadow: 0 12px 36px #14263838; overflow: hidden; }
    .panel:popover-open { display: flex; flex-direction: column; }
    .panel.short { overflow-y: auto; overscroll-behavior: contain; }
    .panel.short .heading { position: sticky; top: 0; z-index: 1; }
    .panel.short .results { flex: none; overflow: visible; }
    .heading { flex: none; display: flex; gap: 9px; align-items: center; padding: 12px 12px 12px 10px;
      border-top: 3px solid #62b0ec; background: #172e47; color: #f6faff;
      touch-action: none; user-select: none; cursor: grab; }
    .title-block { flex: 1; min-width: 0; }
    h2 { margin: 0; font-size: 19px; line-height: 1.25; }
    .source { margin: 2px 0 0; color: #c8dcef; font-size: 12px; }
    .toolbar { display: flex; flex: none; gap: 3px; align-items: center; }
    .icon-button { display: inline-grid; place-items: center; width: 33px; height: 33px;
      padding: 0; background: transparent; border: 1px solid transparent; border-radius: 6px;
      color: #e1edfa; }
    .icon-button svg { width: 17px; height: 17px; }
    .icon-button:hover { background: #284764; border-color: #567999; }
    .icon-button:focus-visible { outline-color: #a9d7ff; }
    .move { cursor: grab; color: #b1d5f4; }
    .connection { flex: none; padding: 9px 16px; border-bottom: 1px solid #cdd8e3; background: #fdfefe; }
    .connection-actions { display: flex; flex-wrap: wrap; align-items: center; gap: 14px; }
    .refresh { padding: 5px 10px; min-height: 32px; border: 1px solid #265d92; border-radius: 5px; background: #e5f0fb; font-size: 12px; font-weight: 700; }
    .refresh:hover { background: #d4e7fa; }
    .refresh:disabled { opacity: .65; cursor: progress; }
    .connection a { color: #26527c; font-size: 12px; }
    .refresh-status { margin: 6px 0 0; font-size: 12px; overflow-wrap: anywhere; color: #315c49; }
    .refresh-status.error { color: #8a4019; }
    .filters { flex: none; padding: 11px 16px 10px; border-bottom: 1px solid #cdd8e3; background: #f1f6fb; }
    .fields { display: grid; grid-template-columns: minmax(0, 1.1fr) minmax(110px, .64fr) minmax(0, 1fr); gap: 10px; }
    label { display: block; font-size: 12px; font-weight: 700; }
    label > :is(input, select) { display: block; width: 100%; margin-top: 3px; min-height: 36px;
      border: 1px solid #9eb1c6; border-radius: 5px; background: #fdfefe; font-size: 13px;
      font-weight: 400; padding: 4px 8px; }
    .status-filters { display: flex; gap: 5px; flex-wrap: wrap; margin-top: 9px; }
    .filter { padding: 4px 8px; min-height: 30px; border: 1px solid #a2b5ca;
      border-radius: 5px; background: #fdfefe; font-size: 12px; }
    .filter:hover { background: #e5eef8; }
    .filter[aria-pressed="true"] { border-color: #265d92; background: #dcebf9;
      color: #173451; font-weight: 700; }
    .results { min-height: 0; overflow: auto; overscroll-behavior: contain; padding: 4px 16px 14px; }
    .group { display: flex; align-items: center; gap: 8px; margin: 12px 0 0; padding: 0 0 6px;
      border-bottom: 1px solid #cdd8e3; font-size: 12px; line-height: 1.4; }
    .group::before { content: ""; width: 7px; height: 7px; border-radius: 50%; background: #65809b; }
    .group-launched::before { background: #2c815a; }
    .group-not-launched::before { background: #aa641b; }
    .tool { border-bottom: 1px solid #e1e8ef; }
    .tool > summary { display: flex; align-items: start; gap: 7px; flex-wrap: wrap;
      padding: 9px 2px; list-style: none; }
    .tool > summary::-webkit-details-marker { display: none; }
    .tool > summary::before { content: ""; width: 6px; height: 6px; margin: 7px 5px 0 2px;
      border-right: 1.5px solid #3a5777; border-bottom: 1.5px solid #3a5777; transform: rotate(-45deg); }
    .tool[open] > summary::before { transform: rotate(45deg); }
    .tool > summary:hover { background: #f1f6fb; }
    .tool-label { flex: 1 1 138px; min-width: 0; }
    .tool-name { font-family: Consolas, "Courier New", monospace; font-size: 13px;
      font-weight: 700; overflow-wrap: anywhere; }
    .tool-domain { display: block; margin-top: 1px; font-size: 12px; color: #48627d; overflow-wrap: anywhere; }
    .tag { padding: 1px 6px; border-radius: 4px; font-size: 11px; font-weight: 700; white-space: nowrap; }
    .launched { background: #e2f4e9; color: #17583b; }
    .not-launched { background: #fcebd9; color: #794209; }
    .badges { display: inline-flex; flex-wrap: wrap; gap: 5px; }
    .unspecified, .action-api { background: #e8eff7; color: #344d69; }
    .action-read { background: #e1edfc; color: #174f86; }
    .action-write { background: #f1e7fb; color: #663381; }
    .detail { padding: 0 1px 11px 20px; overflow-wrap: anywhere; }
    .detail h4 { margin: 9px 0 3px; font-size: 12px; }
    .detail p { margin: 0; }
    .detail .lines { white-space: pre-wrap; line-height: 1.55; }
    .examples { margin: 10px 0 0; padding: 8px 10px; border: 1px solid #e0eaf4;
      border-radius: 6px; background: #f1f6fc; }
    .examples h4 { margin-top: 0; }
    .footer { flex: none; margin: 0; padding: 6px 16px; background: #f1f6fb;
      border-top: 1px solid #dce5ee; color: #415971; font-size: 12px; font-variant-numeric: tabular-nums; }
    .extra { margin-top: 9px; }
    .extra > summary { color: #26527c; font-weight: 600; }
    .empty { padding: 10px 0; }
    @media (max-width: 500px) {
      .fields { grid-template-columns: minmax(0, 1fr) minmax(110px, .65fr); }
      .fields > label:last-child { grid-column: 1 / -1; }
    }
    @media (max-width: 430px) {
      .launcher { left: 8px; bottom: 8px; }
      .panel { left: 8px; bottom: 56px; width: calc(100% - 16px); }
      .connection, .filters, .results, .footer { padding-inline: 10px; }
      .heading { gap: 4px; padding-inline: 5px 8px; }
      .badges { justify-content: end; }
    }
  `);
  root.adoptedStyleSheets = [css];
  // Bulletin Board makes this left-header button block-level. Let the two
  // launchers share a line without changing the header or the Updates script.
  const updatesLayout = new CSSStyleSheet();
  updatesLayout.replaceSync('#bb-float-btn.bb-btn-topbarleft:not([hidden]) { display: inline-flex; }');
  document.adoptedStyleSheets = [...document.adoptedStyleSheets, updatesLayout];

  const launcher = make('button', '', 'launcher');
  launcher.type = 'button';
  launcher.setAttribute('aria-controls', 'registry-panel');
  launcher.setAttribute('aria-expanded', 'false');
  launcher.setAttribute('aria-label', 'Tool Registry');

  function glyph(path, className) {
    const ns = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(ns, 'svg');
    svg.setAttribute('viewBox', '0 0 20 20');
    svg.setAttribute('aria-hidden', 'true');
    if (className) svg.setAttribute('class', className);
    const shape = document.createElementNS(ns, 'path');
    shape.setAttribute('d', path);
    shape.setAttribute('stroke', 'currentColor');
    shape.setAttribute('stroke-width', '1.5');
    shape.setAttribute('stroke-linecap', 'round');
    shape.setAttribute('stroke-linejoin', 'round');
    shape.setAttribute('fill', 'none');
    svg.append(shape);
    return svg;
  }

  const grip = 'M7 5h.1 M13 5h.1 M7 10h.1 M13 10h.1 M7 15h.1 M13 15h.1';
  launcher.append(glyph('M3 4h14v12H3z M7 4v12 M10 8h4 M10 12h4'), document.createTextNode('Tool Registry'));

  function iconButton(label, path, className = '') {
    const button = make('button', '', `icon-button ${className}`);
    button.type = 'button';
    button.setAttribute('aria-label', label);
    button.append(glyph(path));
    return button;
  }

  const panel = make('section', '', 'panel');
  panel.id = 'registry-panel';
  panel.setAttribute('popover', 'manual');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-labelledby', 'registry-title');
  const heading = make('header', '', 'heading');
  const title = make('h2', 'Tool Registry');
  title.id = 'registry-title';
  const titleBlock = make('div', '', 'title-block');
  const source = make('p', '', 'source');
  const sourceLabel = () => cachedAt ? `Saved copy: ${new Date(cachedAt).toLocaleString()}` : 'Bundled copy: 30 Dec 2026';
  source.textContent = sourceLabel();
  titleBlock.append(title, source);
  const move = iconButton('Move panel with arrow keys', grip, 'move');
  move.setAttribute('aria-keyshortcuts', 'ArrowUp ArrowDown ArrowLeft ArrowRight');
  const reset = iconButton('Reset panel position', 'M4 9a6 6 0 1 1 .9 5 M4 4v5h5');
  const close = iconButton('Close Tool Registry', 'M5 5l10 10 M15 5L5 15');
  const toolbar = make('div', '', 'toolbar');
  toolbar.append(reset, close);
  heading.append(move, titleBlock, toolbar);

  const connection = make('div', '', 'connection');
  const connectionActions = make('div', '', 'connection-actions');
  const refresh = make('button', 'Refresh registry', 'refresh');
  refresh.type = 'button';
  const openWorkbook = make('a', 'Open workbook');
  openWorkbook.href = `${workbookUrl}?web=1`;
  openWorkbook.target = '_blank';
  openWorkbook.rel = 'noopener noreferrer';
  connectionActions.append(refresh, openWorkbook);
  const refreshStatus = make('p', '', 'refresh-status');
  refreshStatus.setAttribute('role', 'status');
  refreshStatus.setAttribute('aria-live', 'polite');
  refreshStatus.hidden = true;
  connection.append(connectionActions, refreshStatus);
  const filters = make('div', '', 'filters');
  const fields = make('div', '', 'fields');
  const domainLabel = make('label', 'Domain');
  const domainSelect = make('select');
  domainLabel.append(domainSelect);
  const actionLabel = make('label', 'Action type');
  const actionSelect = make('select');
  actionSelect.add(new Option('All actions', ''));
  for (const type of actionTypes) actionSelect.add(new Option(type, type));
  actionLabel.append(actionSelect);
  const searchLabel = make('label', 'Search tools');
  const search = make('input');
  search.type = 'search';
  search.placeholder = 'Tool name or example';
  search.autocomplete = 'off';
  search.spellcheck = false;
  searchLabel.append(search);
  fields.append(domainLabel, actionLabel, searchLabel);

  const toggles = make('div', '', 'status-filters');
  toggles.setAttribute('role', 'group');
  toggles.setAttribute('aria-label', 'Launch status');
  const resultStatus = make('p', '', 'footer');
  resultStatus.setAttribute('role', 'status');
  const results = make('div', '', 'results');
  filters.append(fields, toggles);
  panel.append(heading, connection, filters, results, resultStatus);
  root.append(launcher, panel);
  document.body.append(host);

  let launchFilter = '';
  const statusButtons = new Map();
  function rebuildFilters() {
    const selected = domainSelect.value;
    const totals = new Map();
    for (const tool of tools) totals.set(tool.domain, (totals.get(tool.domain) || 0) + 1);
    domainSelect.replaceChildren(new Option(`All domains (${tools.length})`, ''));
    for (const domain of [...totals.keys()].sort((a, b) => a.localeCompare(b, 'en'))) {
      domainSelect.add(new Option(`${domain} (${totals.get(domain)})`, domain));
    }
    domainSelect.value = totals.has(selected) ? selected : '';
    const availableStatuses = ['', ...statuses, ...new Set(tools.map(tool => tool.status).filter(status => !statuses.includes(status)))];
    if (!availableStatuses.includes(launchFilter)) launchFilter = '';
    statusButtons.clear();
    toggles.replaceChildren();
    for (const status of availableStatuses) {
      const button = make('button', '', 'filter');
      button.type = 'button';
      button.addEventListener('click', () => { launchFilter = status; render(); });
      statusButtons.set(status, button);
      toggles.append(button);
    }
  }
  rebuildFilters();
  let refreshing = false;
  refresh.addEventListener('click', async () => {
    if (refreshing) return;
    refreshing = true;
    const restoreFocus = root.activeElement === refresh;
    refresh.disabled = true;
    refresh.textContent = 'Refreshing...';
    refreshStatus.hidden = false;
    refreshStatus.classList.remove('error');
    refreshStatus.textContent = 'Reading SharePoint workbook...';
    try {
      const rows = await readWorkbook(await downloadWorkbook());
      const updatedAt = new Date().toISOString();
      let saved = true;
      try { GM_setValue(cacheKey, {schema: 1, source: sourceId, updatedAt, rows}); }
      catch { saved = false; }
      tools = prepareTools(rows);
      cachedAt = updatedAt;
      source.textContent = saved ? sourceLabel() : `Refreshed: ${new Date(updatedAt).toLocaleString()} (not saved)`;
      rebuildFilters();
      render();
      refreshStatus.textContent = saved ? `Updated ${tools.length} tools from SharePoint.` : `Updated ${tools.length} tools for this page. Cache could not be saved.`;
    } catch (error) {
      refreshStatus.classList.add('error');
      refreshStatus.textContent = `Refresh failed. Showing the current copy. ${error.message || 'Please try again.'}`;
    } finally {
      refreshing = false;
      refresh.disabled = false;
      refresh.textContent = 'Refresh registry';
      if (restoreFocus && panel.matches(':popover-open')) refresh.focus({preventScroll: true});
      applyLayout();
    }
  });

  function detailBlock(parent, titleText, content, preserveLines) {
    parent.append(make('h4', titleText), make('p', content, preserveLines ? 'lines' : ''));
  }

  function toolRow(tool) {
    const details = make('details', '', 'tool');
    const summary = make('summary');
    const label = make('span', '', 'tool-label');
    label.append(make('span', tool.name, 'tool-name'));
    if (!domainSelect.value) label.append(make('span', tool.domain, 'tool-domain'));
    summary.append(label);
    const badges = make('span', '', 'badges');
    badges.append(make('span', tool.type, `tag action-${tool.type.toLowerCase()}`));
    const variant = tool.status === 'Launched' ? 'launched' : tool.status === 'Not launched' ? 'not-launched' : 'unspecified';
    badges.append(make('span', tool.status, `tag ${variant}`));
    summary.append(badges);

    const detail = make('div', '', 'detail');
    if (tool.description) detail.append(make('p', tool.description));
    const examples = make('div', '', 'examples');
    detailBlock(examples, 'Example queries', tool.examples || 'No examples in the workbook.', true);
    detail.append(examples);
    if (tool.limits || tool.nonExamples) {
      const extra = make('details', '', 'extra');
      extra.append(make('summary', tool.limits && tool.nonExamples ? 'Limits and non-examples' : tool.limits ? 'Limits' : 'Non-examples'));
      if (tool.limits) detailBlock(extra, 'Cannot do', tool.limits, true);
      if (tool.nonExamples) detailBlock(extra, 'Non-example queries', tool.nonExamples, true);
      detail.append(extra);
    }
    details.append(summary, detail);
    return details;
  }

  function render() {
    const words = fold(search.value).split(' ').filter(Boolean);
    const base = tools.filter(tool => (!domainSelect.value || tool.domain === domainSelect.value) &&
      (!actionSelect.value || tool.type === actionSelect.value) &&
      words.every(word => tool.search.includes(word)));
    const groups = new Map();
    for (const tool of base) {
      if (!groups.has(tool.status)) groups.set(tool.status, []);
      groups.get(tool.status).push(tool);
    }
    const fragment = document.createDocumentFragment();
    let shown = 0;
    for (const [status, button] of statusButtons) {
      const matches = groups.get(status) || [];
      button.textContent = `${status || 'All'} (${status ? matches.length : base.length})`;
      button.setAttribute('aria-pressed', String(launchFilter === status));
      if (status && matches.length && (!launchFilter || launchFilter === status)) {
        fragment.append(make('h3', `${status} (${matches.length})`, `group group-${status.toLowerCase().replace(/ /g, '-')}`));
        for (const tool of matches) fragment.append(toolRow(tool));
        shown += matches.length;
      }
    }
    if (!shown) fragment.append(make('p', 'No tools match these filters.', 'empty'));
    results.replaceChildren(fragment);
    results.scrollTop = 0;
    resultStatus.textContent = `${shown} ${shown === 1 ? 'tool' : 'tools'} shown`;
  }

  domainSelect.addEventListener('change', () => {
    launchFilter = '';
    render();
  });
  actionSelect.addEventListener('change', render);
  search.addEventListener('input', render);

  // The launcher follows the Updates control. Old saved launcher positions are ignored.
  // If Updates has not loaded (or is not installed), keep a usable corner launcher.
  const layout = { panel: null };
  let updates = null;
  let anchorFrame = 0;
  const anchorResize = new ResizeObserver(scheduleAnchor);
  const updatesObserver = new MutationObserver(scheduleAnchor);

  function scheduleAnchor() {
    if (!anchorFrame) anchorFrame = requestAnimationFrame(() => {
      anchorFrame = 0;
      syncAnchor();
    });
  }
  function syncAnchor() {
    const next = document.getElementById('bb-float-btn');
    if (next !== updates) {
      if (updates) anchorResize.unobserve(updates);
      updatesObserver.disconnect();
      updates = next;
      if (updates) {
        anchorResize.observe(updates);
        updatesObserver.observe(updates, {attributes: true, attributeFilter: ['class', 'style', 'hidden']});
      }
    }
    const rect = updates?.getBoundingClientRect();
    const style = updates && getComputedStyle(updates);
    const visible = rect?.width > 0 && rect?.height > 0 && style.visibility === 'visible';
    const fixed = style?.position === 'fixed';
    const wasOpen = launcher.getAttribute('aria-expanded') === 'true';
    const focused = root.activeElement;
    const panelScroll = panel.scrollTop;
    const resultScroll = results.scrollTop;
    if (visible && !fixed && updates.parentNode) {
      if (updates.nextSibling !== host) updates.after(host);
      host.classList.add('beside-updates');
      launcher.style.removeProperty('inset');
    } else {
      if (host.parentNode !== document.body) document.body.append(host);
      host.classList.remove('beside-updates');
      if (visible && fixed && rect.bottom > 0 && rect.top < window.innerHeight && rect.right > 0 && rect.left < document.documentElement.clientWidth) {
        const {width, height} = launcher.getBoundingClientRect();
        const viewport = document.documentElement.clientWidth;
        const right = rect.right + 12;
        const left = rect.left - width - 12;
        const hasRightRoom = right + width + margin <= viewport;
        const hasLeftRoom = left >= margin;
        const x = hasRightRoom ? right : hasLeftRoom ? left : rect.left;
        const y = hasRightRoom || hasLeftRoom ? rect.top + (rect.height - height) / 2 : rect.top - height - 8;
        place(launcher, {x, y});
      } else launcher.style.removeProperty('inset');
    }
    // Moving a shadow host dismisses its popover. Restore an already-open
    // lookup without losing the user's focus, search, or scroll position.
    if (wasOpen && !panelIsOpen()) {
      panel.showPopover();
      applyLayout();
      if (focused?.isConnected) focused.focus({preventScroll: true});
      else if (document.activeElement === document.body) search.focus({preventScroll: true});
      panel.scrollTop = panelScroll;
      results.scrollTop = resultScroll;
    } else applyLayout();
  }

  const panelIsOpen = () => panel.matches(':popover-open');
  const margin = 8;
  function place(element, point) {
    const {width, height} = element.getBoundingClientRect();
    const clamp = (value, size, viewport) => Math.min(Math.max(margin, value), Math.max(margin, viewport - size - margin));
    const x = Math.round(clamp(point.x, width, document.documentElement.clientWidth));
    const y = Math.round(clamp(point.y, height, window.innerHeight));
    element.style.inset = `${y}px auto auto ${x}px`;
    return {x, y};
  }

  let dragging = false;
  function applyLayout() {
    if (!panelIsOpen() || dragging) return;
    if (layout.panel) {
      if (panel.style.getPropertyValue('--anchor-room')) panel.style.removeProperty('--anchor-room');
      panel.classList.toggle('short', window.innerHeight < 326);
      place(panel, layout.panel);
      return;
    }
    const button = launcher.getBoundingClientRect();
    const width = panel.getBoundingClientRect().width;
    const gap = 10;
    const viewportHeight = window.innerHeight;
    const viewportWidth = document.documentElement.clientWidth;
    const anchorTop = Math.max(0, Math.min(button.top, viewportHeight));
    const anchorBottom = Math.max(0, Math.min(button.bottom, viewportHeight));
    const above = Math.floor(anchorTop - gap - margin);
    const below = Math.floor(viewportHeight - anchorBottom - gap - margin);
    const openAbove = above >= below;
    const room = Math.max(0, openAbove ? above : below);
    const left = Math.round(Math.max(margin, Math.min(button.left, viewportWidth - width - margin)));
    // A bottom inset keeps the lower edge next to the button as the list expands.
    const top = openAbove ? 'auto' : `${Math.ceil(anchorBottom + gap)}px`;
    const bottom = openAbove ? `${Math.ceil(viewportHeight - anchorTop + gap)}px` : 'auto';
    panel.style.setProperty('--anchor-room', `${room}px`);
    panel.classList.toggle('short', room < 310);
    panel.style.inset = `${top} auto ${bottom} ${left}px`;
  }

  function nudgePanel(e) {
    const direction = {ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0]}[e.key];
    if (!direction) return;
    e.preventDefault();
    e.stopPropagation();
    const rect = panel.getBoundingClientRect();
    const step = e.shiftKey ? 40 : 10;
    layout.panel = {x: rect.left + direction[0] * step, y: rect.top + direction[1] * step};
    applyLayout();
  }

  function enablePanelDrag(handle) {
    let active;
    handle.addEventListener('pointerdown', e => {
      if (!e.isPrimary || e.button !== 0 || active || dragging || e.target.closest('.toolbar')) return;
      const rect = panel.getBoundingClientRect();
      active = {id: e.pointerId, x: e.clientX, y: e.clientY, left: rect.left, top: rect.top, moved: false};
      handle.setPointerCapture(e.pointerId);
    });
    handle.addEventListener('pointermove', e => {
      if (e.pointerId !== active?.id) return;
      const dx = e.clientX - active.x;
      const dy = e.clientY - active.y;
      if (!active.moved && Math.hypot(dx, dy) < 5) return;
      if (!active.moved) {
        panel.style.removeProperty('--anchor-room');
        panel.classList.toggle('short', window.innerHeight < 326);
      }
      active.moved = true;
      dragging = true;
      handle.classList.add('dragging');
      layout.panel = place(panel, {x: active.left + dx, y: active.top + dy});
    });
    function end(e) {
      if (e.pointerId !== active?.id) return;
      const {moved} = active;
      active = null;
      dragging = false;
      handle.classList.remove('dragging');
      if (moved) applyLayout();
    }
    handle.addEventListener('pointerup', end);
    handle.addEventListener('pointercancel', end);
    handle.addEventListener('lostpointercapture', end);
  }

  enablePanelDrag(heading);
  move.addEventListener('keydown', nudgePanel);
  reset.addEventListener('click', () => {
    layout.panel = null;
    applyLayout();
  });
  window.addEventListener('resize', scheduleAnchor);
  window.addEventListener('scroll', scheduleAnchor, true);
  const anchorObserver = new MutationObserver(scheduleAnchor);
  anchorObserver.observe(document.body, {childList: true, subtree: true});
  syncAnchor();

  function hide() {
    panel.hidePopover();
    launcher.setAttribute('aria-expanded', 'false');
    launcher.focus({ preventScroll: true });
  }
  launcher.addEventListener('click', e => {
    e.stopPropagation();
    if (panelIsOpen()) {
      hide();
    } else {
      layout.panel = null;
      panel.showPopover();
      panel.scrollTop = 0;
      applyLayout();
      launcher.setAttribute('aria-expanded', 'true');
      search.focus({ preventScroll: true });
    }
  });
  close.addEventListener('click', hide);
  root.addEventListener('keydown', event => {
    if (!panel.matches(':popover-open')) return;
    event.stopPropagation();
    if (event.key === 'Escape' && ![domainSelect, actionSelect].includes(root.activeElement)) {
      event.preventDefault();
      hide();
    }
  });
  render();
})();
