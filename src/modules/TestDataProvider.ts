import { TFSServices } from '../helpers/tfs';
import { Helper, suiteData } from '../helpers/helper';
import { TestSteps, createMomRelation, createRequirementRelation } from '../models/tfs-data';
import { TestCase } from '../models/tfs-data';
import * as xml2js from 'xml2js';
import logger from '../utils/logger';
import { logCaughtError } from '../helpers/requestContext';
import Utils from '../utils/testStepParserHelper';
import DataProviderUtils from '../utils/DataProviderUtils';
import { fetchSettledBounded } from '../utils/boundedFetch';
const pLimit = require('p-limit');

export default class TestDataProvider {
  orgUrl: string = '';
  token: string = '';
  private testStepParserHelper: Utils;
  private cache = new Map<string, any>(); // Cache for API responses
  private limit = pLimit(10);
  private relatedItemsLookupMap: Map<string, any>;
  private static readonly CACHE_TTL_MS = 60000;
  private static readonly CONTINUATION_HEADER_NAMES = ['x-ms-continuationtoken', 'x-ms-continuation-token'];

  constructor(orgUrl: string, token: string) {
    this.orgUrl = orgUrl;
    this.token = token;
    this.testStepParserHelper = new Utils(orgUrl, token);
    this.relatedItemsLookupMap = new Map<string, any>();
  }

  private isBearerToken(): boolean {
    const raw = String(this.token || '').trim();
    if (!raw) return false;
    if (/^bearer:/i.test(raw) || /^bearer\s+/i.test(raw)) return true;
    return /^[A-Za-z0-9-_]+\.[A-Za-z0-9-_]+\.[A-Za-z0-9-_]+$/.test(raw);
  }

  private joinOrgProject(project: string): string {
    const base = String(this.orgUrl || '').replace(/\/+$/, '');
    const proj = String(project || '').replace(/^\/+/, '');
    return `${base}/${proj}`;
  }

  private async fetchWithCache(url: string, ttlMs = 60000): Promise<any> {
    if (this.cache.has(url)) {
      const cached = this.cache.get(url);
      if (cached.timestamp + ttlMs > Date.now()) {
        return cached.data;
      }
    }

    try {
      const result = await TFSServices.getItemContent(url, this.token);

      this.cache.set(url, {
        data: result,
        timestamp: Date.now(),
      });

      return result;
    } catch (error: any) {
      logCaughtError(`Error fetching ${url}:`, error);
      throw error;
    }
  }

  // Fetches independent GETs with a small bounded pool (see fetchSettledBounded) so the loop that
  // then reads the same URLs sequentially keeps its ordering and error semantics but pays no further
  // round trip. Not this.limit: callers already run inside it, and nesting would deadlock once every
  // slot is held by an outer task. A failed URL is remembered in `failures` so the loop rethrows it
  // instead of fetching and logging it a second time.
  private async prefetchUrls(
    urls: string[],
    prefetched: Map<string, any>,
    failures: Map<string, any>
  ): Promise<void> {
    const outcomes = await fetchSettledBounded(
      urls.filter((url) => !prefetched.has(url)),
      (url) => this.fetchWithCache(url)
    );
    outcomes.forEach((outcome, url) => {
      if (outcome.ok) prefetched.set(url, outcome.value);
      else failures.set(url, outcome.error);
    });
  }

  private async fetchPrefetched(url: string, prefetched: Map<string, any>, failures: Map<string, any>): Promise<any> {
    if (prefetched.has(url)) return prefetched.get(url);
    if (failures.has(url)) throw failures.get(url);
    return this.fetchWithCache(url);
  }

  private getSuiteDescription(suite: any): string {
    return String(suite?.description || suite?.suiteDescription || '').trim();
  }

  private async getSuiteDescriptionsFromWorkItems(
    project: string,
    suiteIds: Array<string | number>
  ): Promise<Map<string, string>> {
    const ids = Array.from(
      new Set(
        suiteIds
          .map((id) => Number(id))
          .filter((id) => Number.isFinite(id) && id > 0)
      )
    );
    if (ids.length === 0) {
      return new Map<string, string>();
    }

    const url = `${this.joinOrgProject(project)}/_apis/wit/workitemsbatch?api-version=7.1`;
    const maxBatchSize = 200;
    const chunks: number[][] = [];
    for (let i = 0; i < ids.length; i += maxBatchSize) {
      chunks.push(ids.slice(i, i + maxBatchSize));
    }
    const descriptions = new Map<string, string>();

    const settled = await Promise.allSettled(
      chunks.map((chunkIds) =>
        TFSServices.getItemContent(
          url,
          this.token,
          'post',
          { ids: chunkIds, fields: ['System.Description'], errorPolicy: 'Omit' },
          { 'Content-Type': 'application/json' }
        )
      )
    );
    for (const result of settled) {
      if (result.status === 'rejected') {
        logger.warn(`Failed to enrich suite descriptions chunk: ${result.reason?.message || result.reason}`);
        continue;
      }
      const items = Array.isArray(result.value?.value) ? result.value.value : [];
      items.forEach((wi: any) => {
        const desc = String(wi?.fields?.['System.Description'] ?? '').trim();
        if (wi?.id && desc) {
          descriptions.set(String(wi.id), desc);
        }
      });
    }
    return descriptions;
  }

  // DFS pre-order flatten of a suite payload that may be a nested tree (asTreeView=true),
  // a flat list whose elements also carry populated `children[]`, or a plain flat list.
  // The `seen` guard means a suite is only emitted once even if it appears both in the
  // top-level array and nested under a `children` array, so tree order always wins when
  // available, with no duplicates and no change in behavior when `children` is absent.
  private flattenSuitesTreeOrder(suites: any[]): any[] {
    const flat: any[] = [];
    const seen = new Set<any>();

    const visit = (suite: any) => {
      if (!suite || seen.has(suite.id)) return;
      seen.add(suite.id);
      const { children, ...rest } = suite;
      flat.push(rest);
      if (Array.isArray(children)) {
        children.forEach(visit);
      }
    };

    suites.forEach(visit);
    return flat;
  }

  private async normalizeAndEnrichSuitesResponse(project: string, data: any): Promise<any> {
    const rawSuites = Array.isArray(data?.testSuites)
      ? data.testSuites
      : Array.isArray(data?.value)
      ? data.value
      : Array.isArray(data)
      ? data
      : [];
    const suites = this.flattenSuitesTreeOrder(rawSuites);

    const mapped = suites.map((suite: any, index: number) => ({
      ...suite,
      title: suite?.title || suite?.name || '',
      parentSuiteId: suite?.parentSuiteId ?? suite?.parentSuite?.id ?? 0,
      description: this.getSuiteDescription(suite),
      treeOrder: index,
    }));

    const missingDescriptionIds = mapped
      .filter((suite: any) => !String(suite?.description || '').trim())
      .map((suite: any) => suite?.id);
    const descriptionBySuiteId = await this.getSuiteDescriptionsFromWorkItems(project, missingDescriptionIds);
    const enriched = mapped.map((suite: any) => ({
      ...suite,
      description: suite?.description || descriptionBySuiteId.get(String(suite?.id)) || '',
    }));

    if (Array.isArray(data)) {
      return { value: data, testSuites: enriched };
    }
    return { ...(data || {}), testSuites: enriched };
  }

  async GetTestSuiteByTestCase(testCaseId: string): Promise<any> {
    const base = String(this.orgUrl || '').replace(/\/+$/, '');
    let url = `${base}/_apis/testplan/suites?testCaseId=${testCaseId}`;
    return await this.fetchWithCache(url);
  }

  async GetTestPlans(project: string): Promise<string> {
    let testPlanUrl: string = `${this.joinOrgProject(project)}/_apis/test/plans`;
    return await this.fetchWithCache(testPlanUrl);
  }

  async GetTestSuites(project: string, planId: string): Promise<any> {
    let testsuitesUrl: string = `${this.joinOrgProject(project)}/_apis/test/Plans/${planId}/suites`;
    try {
      return await this.fetchWithCache(testsuitesUrl);
    } catch (e: any) {
      logCaughtError('Failed to get test suites:', e);
      return null;
    }
  }

  async GetTestSuitesForPlan(project: string, planid: string): Promise<any> {
    if (!project) {
      throw new Error('Project not selected');
    }
    if (!planid) {
      throw new Error('Plan not selected');
    }

    if (!this.isBearerToken()) {
      const rawUrl = `${this.joinOrgProject(project)}/_api/_testManagement/GetTestSuitesForPlan?__v=5&planId=${planid}`;
      const enrichedKey = `${rawUrl}__enriched`;
      if (this.cache.has(enrichedKey)) {
        const cached = this.cache.get(enrichedKey);
        if (cached.timestamp + TestDataProvider.CACHE_TTL_MS > Date.now()) return cached.data;
      }
      const data = await this.fetchWithCache(rawUrl);
      const enriched = await this.normalizeAndEnrichSuitesResponse(project, data);
      this.cache.set(enrichedKey, { data: enriched, timestamp: Date.now() });
      return enriched;
    }

    // Bearer branch — follow x-ms-continuationtoken until the server stops returning it.
    // Doc: https://learn.microsoft.com/en-us/rest/api/azure/devops/testplan/test-suites/get-test-suites-for-plan?view=azure-devops-rest-7.0
    const base = `${this.joinOrgProject(project)}/_apis/testplan/Plans/${planid}/suites?expand=children&asTreeView=true&api-version=7.0`;
    const cacheKey = `${base}__all_pages`;

    if (this.cache.has(cacheKey)) {
      const cached = this.cache.get(cacheKey);
      if (cached.timestamp + TestDataProvider.CACHE_TTL_MS > Date.now()) {
        return cached.data;
      }
    }

    const MAX_PAGES = 50;

    const aggregated: any[] = [];
    let continuationToken: string | undefined;
    let pages = 0;

    do {
      const url = continuationToken
        ? `${base}&continuationToken=${encodeURIComponent(continuationToken)}`
        : base;
      const { data, headers } = await TFSServices.getItemContentWithHeaders(url, this.token, 'get', {}, {}, false);
      const rows = Array.isArray(data?.value) ? data.value : Array.isArray(data) ? data : [];
      aggregated.push(...rows);

      continuationToken = (
        headers?.[TestDataProvider.CONTINUATION_HEADER_NAMES[0]] ||
        headers?.[TestDataProvider.CONTINUATION_HEADER_NAMES[1]]
      ) as string | undefined;
      pages += 1;
    } while (continuationToken && pages < MAX_PAGES);

    if (continuationToken) {
      logger.warn(`GetTestSuitesForPlan: reached MAX_PAGES (${MAX_PAGES}) for plan=${planid}; ${aggregated.length} suites collected but server still has more`);
    }

    const enriched = await this.normalizeAndEnrichSuitesResponse(project, { value: aggregated, count: aggregated.length });
    this.cache.set(cacheKey, { data: enriched, timestamp: Date.now() });
    return enriched;
  }

  async GetTestSuitesByPlan(
    project: string,
    planId: string,
    recursive: boolean,
    suiteIdsFilter?: number[] // NEW: Pass through suite filter
  ): Promise<any> {
    let suiteId: string;

    if (suiteIdsFilter && suiteIdsFilter.length > 0) {
      // When we have suite filtering, we need to find the "root" suite among the filtered suites
      // This is the suite that is highest in the hierarchy (i.e., its parent is not in the filter)

      // First get all suites to analyze the hierarchy
      let allTestSuites = await this.GetTestSuitesForPlan(project, planId);
      let allSuites = allTestSuites.testSuites;

      // Create a map for quick lookup
      const suiteMap = new Map();
      allSuites.forEach((suite: any) => suiteMap.set(suite.id, suite));

      // Find ALL top-level suites in the filter (those whose parent is not in the filter)
      // These represent separate hierarchies that need to be processed independently

      const topLevelSuites: string[] = [];
      const filterAsStrings = new Set(suiteIdsFilter.map((id) => id.toString()));
      const filterAsNumbers = new Set(
        suiteIdsFilter
          .map((id) => Number(id))
          .filter((id) => Number.isFinite(id))
      );

      for (const filterSuiteId of suiteIdsFilter) {
        const suite = suiteMap.get(filterSuiteId) || suiteMap.get(parseInt(filterSuiteId.toString()));
        if (suite) {
          const parentSuiteIdString = String(suite.parentSuiteId);
          const parentSuiteIdNumber = Number(parentSuiteIdString);
          // Check if this suite's parent is NOT in our filter (making it a top-level suite for our selection)
          const parentInFilter =
            filterAsStrings.has(parentSuiteIdString) ||
            (Number.isFinite(parentSuiteIdNumber) && filterAsNumbers.has(parentSuiteIdNumber));

          if (!parentInFilter && suite.parentSuiteId !== 0) {
            topLevelSuites.push(filterSuiteId.toString());
          }
        }
      }

      // Multiple hierarchies must be emitted in tree order, not in the order the
      // caller happened to list suiteIdsFilter.
      topLevelSuites.sort((a, b) => {
        const orderA = suiteMap.get(a)?.treeOrder ?? suiteMap.get(parseInt(a))?.treeOrder ?? 0;
        const orderB = suiteMap.get(b)?.treeOrder ?? suiteMap.get(parseInt(b))?.treeOrder ?? 0;
        return orderA - orderB;
      });

      if (topLevelSuites.length === 0) {
        // Fallback: use first suite if no clear top-level suites found
        const selectedSuiteId = suiteIdsFilter[0].toString();

        return this.GetTestSuiteById(project, planId, selectedSuiteId, recursive, suiteIdsFilter);
      } else if (topLevelSuites.length === 1) {
        // Single hierarchy: use existing logic
        const selectedSuiteId = topLevelSuites[0];

        return this.GetTestSuiteById(project, planId, selectedSuiteId, recursive, suiteIdsFilter);
      } else {
        // Multiple hierarchies: process each separately and combine results

        const allSuites: any[] = [];

        for (const topLevelSuiteId of topLevelSuites) {
          const hierarchySuites = await this.GetTestSuiteById(
            project,
            planId,
            topLevelSuiteId,
            recursive,
            suiteIdsFilter
          );

          allSuites.push(...hierarchySuites);
        }

        return allSuites;
      }
    } else {
      suiteId = (Number(planId) + 1).toString();
    }

    return this.GetTestSuiteById(project, planId, suiteId, recursive, suiteIdsFilter);
  }

  async GetTestSuiteById(
    project: string,
    planId: string,
    suiteId: string,
    recursive: boolean,
    suiteIdsFilter?: number[]
  ): Promise<any> {
    let testSuites = await this.GetTestSuitesForPlan(project, planId);
    let filteredSuites = testSuites.testSuites;

    // Apply suite filtering if provided
    if (suiteIdsFilter && suiteIdsFilter.length > 0) {
      const filterAsStrings = suiteIdsFilter.map((id) => id.toString());

      filteredSuites = testSuites.testSuites.filter((suite: any) => {
        const suiteIdString = suite.id.toString();

        // Check if suite ID matches the starting suite
        const isStartingSuite = suiteIdString === suiteId;

        // Check if suite ID is in the target filter list
        const isTargetSuite = filterAsStrings.includes(suiteIdString);

        const shouldInclude = isStartingSuite || isTargetSuite;

        return shouldInclude;
      });
    }

    let dataSuites: any = Helper.findSuitesRecursive(
      planId,
      this.orgUrl,
      project,
      filteredSuites,
      suiteId,
      recursive
    );

    return dataSuites;
  }

  async GetTestCasesBySuites(
    project: string,
    planId: string,
    suiteId: string,
    recursive: boolean,
    includeRequirements: boolean,
    CustomerRequirementId: boolean,
    isByRelatedItems: boolean,
    stepResultDetailsMap?: Map<string, any>,
    testCaseToRelatedItemsLookup?: Map<number, any>,
    preFilteredSuites?: Array<suiteData>
  ): Promise<any> {
    let testCasesList: Array<any> = new Array<any>();
    const requirementToTestCaseTraceMap: Map<string, string[]> = new Map();
    const testCaseToRequirementsTraceMap: Map<string, string[]> = new Map();
    // const startTime = performance.now();

    // Use pre-filtered suites if provided, otherwise fetch them (for backward compatibility)
    let suitesTestCasesList: Array<suiteData>;
    if (preFilteredSuites && preFilteredSuites.length > 0) {
      suitesTestCasesList = preFilteredSuites;
    } else {
      suitesTestCasesList = await this.GetTestSuiteById(project, planId, suiteId, recursive);
    }

    // Create array of promises that each return their test cases
    const testCaseListPromises = suitesTestCasesList.map((suite) =>
      this.limit(async () => {
        try {
          const testCases = await this.GetTestCases(project, planId, suite.id);
          // const structureStartTime = performance.now();
          const testCasesWithSteps = await this.StructureTestCase(
            project,
            testCases,
            suite,
            includeRequirements,
            CustomerRequirementId,
            isByRelatedItems,
            requirementToTestCaseTraceMap,
            testCaseToRequirementsTraceMap,
            stepResultDetailsMap,
            testCaseToRelatedItemsLookup
          );
          // logger.debug(
          //   `Performance: structured suite ${suite.id} in ${performance.now() - structureStartTime}ms`
          // );

          // Return the results instead of modifying shared array
          return testCasesWithSteps || [];
        } catch (error) {
          logger.error(`Error processing suite ${suite.id}: ${error}`);
          return []; // Return empty array on error
        }
      })
    );

    // Wait for all promises and only then combine the results
    const results = await Promise.all(testCaseListPromises);
    testCasesList = results.flat(); // Combine all results into a single array
    // logger.debug(`Performance: GetTestCasesBySuites completed in ${performance.now() - startTime}ms`);
    return { testCasesList, requirementToTestCaseTraceMap, testCaseToRequirementsTraceMap };
  }

  async StructureTestCase(
    project: string,
    testCases: any,
    suite: suiteData,
    includeRequirements: boolean,
    CustomerRequirementId: boolean,
    isByRelatedItems: boolean,
    requirementToTestCaseTraceMap: Map<string, string[]>,
    testCaseToRequirementsTraceMap: Map<string, string[]>,
    stepResultDetailsMap?: Map<string, any>,
    testCaseToRelatedItemsLookup?: Map<number, Set<any>>
  ): Promise<any[]> {
    let url = this.orgUrl + project + '/_workitems/edit/';
    let testCasesUrlList: any[] = [];
    logger.debug(`Trying to structure Test case for ${project} suite: ${suite.id}:${suite.name}`);
    try {
      if (!testCases || !testCases.value || testCases.count === 0) {
        logger.warn(`No test cases found for suite: ${suite.id}`);
        return [];
      }

      const buildCaseUrl = (index: number): string => {
        const stepDetail = stepResultDetailsMap?.get(testCases.value[index].testCase.id.toString());
        return !stepDetail?.testCaseRevision
          ? testCases.value[index].testCase.url + '?$expand=All'
          : `${testCases.value[index].testCase.url}/revisions/${stepDetail.testCaseRevision}?$expand=All`;
      };
      // The test cases, then their related work items, are independent GETs: fetch each wave with
      // bounded concurrency up front. The loop below is unchanged and reads them from the cache.
      const prefetched = new Map<string, any>();
      const prefetchFailures = new Map<string, any>();
      const caseUrls: string[] = [];
      for (let i = 0; i < testCases.count; i++) {
        try {
          caseUrls.push(buildCaseUrl(i));
        } catch {
          // Malformed entry: the loop below reports it as it always did.
        }
      }
      await this.prefetchUrls(caseUrls, prefetched, prefetchFailures);
      const relationUrls: string[] = [];
      for (const caseUrl of caseUrls) {
        const relations = prefetched.get(caseUrl)?.relations;
        if (!Array.isArray(relations)) continue;
        for (const relation of relations) {
          if (typeof relation?.url === 'string' && relation.url.includes('/workItems/')) {
            relationUrls.push(relation.url);
          }
        }
      }
      await this.prefetchUrls(relationUrls, prefetched, prefetchFailures);

      for (let i = 0; i < testCases.count; i++) {
        try {
          let stepDetailObject =
            stepResultDetailsMap?.get(testCases.value[i].testCase.id.toString()) || undefined;

          let newurl = buildCaseUrl(i);
          let test: any = await this.fetchPrefetched(newurl, prefetched, prefetchFailures);
          let testCase: TestCase = new TestCase();

          testCase.title = test.fields['System.Title'];
          testCase.area = test.fields['System.AreaPath'];
          testCase.description = test.fields['System.Description'];
          testCase.testPhase = this.extractTestPhase(test.fields);
          testCase.url = url + test.id;
          //testCase.steps = test.fields["Microsoft.VSTS.TCM.Steps"];
          testCase.id = test.id;
          testCase.suit = suite.id;

          if (!stepDetailObject && test.fields['Microsoft.VSTS.TCM.Steps'] != null) {
            let steps = await this.testStepParserHelper.parseTestSteps(
              test.fields['Microsoft.VSTS.TCM.Steps'],
              new Map<number, number>()
            );
            testCase.steps = steps;
            //In case its already parsed during the STR
          } else if (stepDetailObject) {
            testCase.steps = stepDetailObject.stepList;
            testCase.caseEvidenceAttachments = stepDetailObject.caseEvidenceAttachments;
          }
          if (test.relations) {
            for (const relation of test.relations) {
              // Only proceed if the URL contains 'workItems'
              if (relation.url.includes('/workItems/')) {
                try {
                  let relatedItemContent: any = await this.fetchPrefetched(relation.url, prefetched, prefetchFailures);
                  // Check if the WorkItemType is "Requirement" before adding to relations
                  if (relatedItemContent.fields['System.WorkItemType'] === 'Requirement') {
                    const newRequirementRelation = this.createNewRequirement(
                      CustomerRequirementId,
                      relatedItemContent
                    );

                    const stringifiedTestCase = JSON.stringify({
                      id: testCase.id,
                      title: testCase.title,
                    });
                    const stringifiedRequirement = JSON.stringify(newRequirementRelation);

                    // Add the test case to the requirement-to-test-case trace map
                    DataProviderUtils.addToTraceMap(
                      requirementToTestCaseTraceMap,
                      stringifiedRequirement,
                      stringifiedTestCase
                    );

                    // Add the requirement to the test-case-to-requirements trace map
                    DataProviderUtils.addToTraceMap(
                      testCaseToRequirementsTraceMap,
                      stringifiedTestCase,
                      stringifiedRequirement
                    );

                    if (includeRequirements) {
                      testCase.relations.push(newRequirementRelation);
                    }
                  }
                  if (isByRelatedItems) {
                    const workItemType = relatedItemContent.fields['System.WorkItemType'] || '';
                    if (
                      workItemType === 'Task' ||
                      workItemType === 'Bug' ||
                      workItemType === 'Code Review Request' ||
                      workItemType === 'Change Request' ||
                      workItemType === 'Code Review Response' ||
                      workItemType === 'Epic' ||
                      workItemType === 'Feature' ||
                      workItemType === 'User Story' ||
                      workItemType === 'Feedback Request' ||
                      workItemType === 'Feedback Response' ||
                      workItemType === 'Issue' ||
                      workItemType === 'Risk' ||
                      workItemType === 'Review' ||
                      workItemType === 'Test Plan' ||
                      workItemType === 'Test Suite'
                    ) {
                      const momRelation = createMomRelation(
                        relatedItemContent.id,
                        workItemType,
                        relatedItemContent.fields['System.Title'],
                        relatedItemContent._links['html'].href,
                        //TODO: consult for more fields to add
                        relatedItemContent.fields['System.State']
                      );
                      testCase.relations.push(momRelation);
                    }
                  }
                } catch (fetchError) {
                  // Log error silently or handle as needed
                  logger.error(`Failed to fetch relation content for URL ${relation.url}: ${fetchError}`);
                }
              }
            }
          }
          if (testCaseToRelatedItemsLookup?.size) {
            const momItems = testCaseToRelatedItemsLookup.get(Number(testCase.id));
            if (momItems) {
              for (const momItem of momItems) {
                const momRelation = createMomRelation(
                  momItem.id,
                  momItem.fields['System.WorkItemType'],
                  momItem.fields['System.Title'],
                  momItem._links['html'].href,
                  momItem.fields['System.State']
                );
                testCase.relations.push(momRelation);
              }
            }
          }
          testCasesUrlList.push(testCase);
        } catch {
          const errorMsg = `ran into an issue while retrieving testCase ${testCases.value[i].testCase.id}`;
          logger.error(`Error: ${errorMsg}`);
          throw new Error(errorMsg);
        }
      }
    } catch (err: any) {
      logCaughtError(`Error while trying to structure testCases for test suite ${suite.id}:`, err);
    }

    return testCasesUrlList;
  }

  private createNewRequirement(CustomerRequirementId: boolean, relatedItemContent: any) {
    let customerId = undefined;
    // Check if CustomerRequirementId is true and set customerId
    if (CustomerRequirementId) {
      // Here we check for either of the two potential fields for customer ID
      customerId =
        relatedItemContent.fields['Custom.CustomerRequirementId'] ||
        relatedItemContent.fields['Custom.CustomerID'] ||
        relatedItemContent.fields['Elisra.CustomerRequirementId'] ||
        ' ';
    }
    const newRequirementRelation = createRequirementRelation(
      relatedItemContent.id,
      relatedItemContent.fields['System.Title'],
      customerId
    );
    return newRequirementRelation;
  }

  private extractTestPhase(fields: any): string {
    if (!fields || typeof fields !== 'object') return '';

    const direct =
      fields['Custom.TestPhase'] ??
      fields['Custom.Phase'] ??
      fields['Microsoft.VSTS.Common.TestPhase'];
    if (direct !== undefined && direct !== null) {
      const value = typeof direct === 'object' ? direct?.displayName ?? direct?.name ?? direct : direct;
      const normalized = String(value).trim();
      if (normalized) return normalized;
    }

    const normalizedKey = Object.keys(fields).find((key) => key.toLowerCase().includes('testphase'));
    if (normalizedKey) {
      const value = fields[normalizedKey];
      const normalized =
        value && typeof value === 'object'
          ? String(value.displayName ?? value.name ?? '').trim()
          : String(value ?? '').trim();
      if (normalized) return normalized;
    }

    return '';
  }

  ParseSteps(steps: string) {
    let stepsLsist: Array<TestSteps> = new Array<TestSteps>();
    const start: string = ';P&gt;';
    const end: string = '&lt;/P';
    let totalString: String = steps;
    xml2js.parseString(steps, function (err, result) {
      if (err) console.log(err);
      if (result.steps.step != null)
        for (let i = 0; i < result.steps.step.length; i++) {
          let step: TestSteps = new TestSteps();
          try {
            if (result.steps.step[i].parameterizedString[0]._ != null)
              step.action = result.steps.step[i].parameterizedString[0]._;
          } catch (e) {
            logger.warn(`No test step action data to parse for testcase `);
          }
          try {
            if (result.steps.step[i].parameterizedString[1]._ != null)
              step.expected = result.steps.step[i].parameterizedString[1]._;
          } catch (e) {
            logger.warn(`No test step expected data to parse for testcase `);
          }
          stepsLsist.push(step);
        }
    });

    return stepsLsist;
  }

  async GetTestCases(project: string, planId: string, suiteId: string): Promise<any> {
    let testCaseUrl: string =
      this.orgUrl + project + '/_apis/test/Plans/' + planId + '/suites/' + suiteId + '/testcases/';
    let testCases: any = await this.fetchWithCache(testCaseUrl);
    logger.debug(`test cases for plan ${planId} and ${suiteId} were ${testCases ? 'found' : 'not found'}`);
    return testCases;
  }

  async GetTestPoint(project: string, planId: string, suiteId: string, testCaseId: string): Promise<any> {
    let testPointUrl: string = `${this.orgUrl}${project}/_apis/test/Plans/${planId}/Suites/${suiteId}/points?testCaseId=${testCaseId}`;
    return await this.fetchWithCache(testPointUrl);
  }

  async CreateTestRun(
    projectName: string,
    testRunName: string,
    testPlanId: string,
    testPointId: string
  ): Promise<any> {
    try {
      logger.info(`Create test run op test point  ${testPointId} ,test planId : ${testPlanId}`);
      let Url = `${this.orgUrl}${projectName}/_apis/test/runs`;
      let data = {
        name: testRunName,
        plan: {
          id: testPlanId,
        },
        pointIds: [testPointId],
      };
      let res = await TFSServices.postRequest(Url, this.token, 'Post', data, null);
      return res;
    } catch (err) {
      logger.error(`Error : ${err}`);
      throw new Error(String(err));
    }
  }

  async UpdateTestRun(projectName: string, runId: string, state: string): Promise<any> {
    logger.info(`Update runId : ${runId} to state : ${state}`);
    let Url = `${this.orgUrl}${projectName}/_apis/test/Runs/${runId}?api-version=5.0`;
    let data = {
      state: state,
    };
    let res = await TFSServices.postRequest(Url, this.token, 'PATCH', data, null);
    return res;
  }

  async UpdateTestCase(projectName: string, runId: string, state: number): Promise<any> {
    let data: any;
    logger.info(`Update test case, runId : ${runId} to state : ${state}`);
    let Url = `${this.orgUrl}${projectName}/_apis/test/Runs/${runId}/results?api-version=5.0`;
    switch (state) {
      case 0:
        logger.info(`Reset test case to Active state `);
        data = [
          {
            id: 100000,
            outcome: '0',
          },
        ];
        break;
      case 1:
        logger.info(`Update test case to complite state `);
        data = [
          {
            id: 100000,
            state: 'Completed',
            outcome: '1',
          },
        ];
        break;
      case 2:
        logger.info(`Update test case to passed state `);
        data = [
          {
            id: 100000,
            state: 'Completed',
            outcome: '2',
          },
        ];
        break;
      case 3:
        logger.info(`Update test case to failed state `);
        data = [
          {
            id: 100000,
            state: 'Completed',
            outcome: '3',
          },
        ];
        break;
    }
    let res = await TFSServices.postRequest(Url, this.token, 'PATCH', data, null);
    return res;
  }

  async UploadTestAttachment(
    runID: string,
    projectName: string,
    stream: any,
    fileName: string,
    comment: string,
    attachmentType: string
  ): Promise<any> {
    logger.info(`Upload attachment to test run : ${runID}`);
    let Url = `${this.orgUrl}${projectName}/_apis/test/Runs/${runID}/attachments?api-version=5.0-preview.1`;
    let data = {
      stream: stream,
      fileName: fileName,
      comment: comment,
      attachmentType: attachmentType,
    };
    let res = await TFSServices.postRequest(Url, this.token, 'Post', data, null);
    return res;
  }

  async GetTestRunById(projectName: string, runId: string): Promise<any> {
    logger.info(`getting test run id: ${runId}`);
    let url = `${this.orgUrl}${projectName}/_apis/test/Runs/${runId}`;
    let res = await TFSServices.getItemContent(url, this.token, 'get', null, null);
    return res;
  }

  async GetTestPointByTestCaseId(projectName: string, testCaseId: string): Promise<any> {
    logger.info(`get test points at project ${projectName} , of testCaseId : ${testCaseId}`);
    let url = `${this.orgUrl}${projectName}/_apis/test/points`;
    let data = {
      PointsFilter: {
        TestcaseIds: [testCaseId],
      },
    };
    let res = await TFSServices.postRequest(url, this.token, 'Post', data, null);
    return res;
  }

  private addToMap = (map: Map<string, string[]>, key: string, value: string) => {
    if (!map.has(key)) {
      map.set(key, []);
    }
    map.get(key)?.push(value);
  };

  /**
   * Clears the cache to free memory
   */
  public clearCache(): void {
    this.cache.clear();
    logger.debug('Cache cleared');
  }
}
